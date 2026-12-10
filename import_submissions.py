#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Công cụ nhập và kiểm duyệt dữ liệu đóng góp từ Google Form / Google Sheet (.csv hoặc URL)
vào data/plants.json và data/images/<slug>/.
Hỗ trợ chạy tự động trong GitHub Actions (--csv-url ... --approved-only).
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import io
import json
import re
import sys
import urllib.request
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

import parse_docs as pd_core

APPROVED_STORE_PATH = pd_core.DATA_DIR / "submissions_approved.json"
IMPORTED_HASHES_PATH = pd_core.DATA_DIR / "imported_row_hashes.json"
DEFAULT_MEDIA_DIR = pd_core.BASE_DIR / "submissions_files"

DRIVE_ID_PATTERNS = [
    re.compile(r"[?&]id=([A-Za-z0-9_-]{10,})"),
    re.compile(r"/file/d/([A-Za-z0-9_-]{10,})"),
    re.compile(r"/d/([A-Za-z0-9_-]{10,})"),
]


def _match_column_role(header: str) -> Optional[str]:
    nk = pd_core.norm_key(header)
    if not nk:
        return None

    if nk in {"dau thoi gian", "timestamp"}:
        return "timestamp"
    if any(k in nk for k in ("trang thai", "duyet", "status", "approved")):
        return "approval"
    if any(k in nk for k in ("ten nguoi gui", "nguoi dong gop", "nguon tham khao", "ghi chu")):
        return "contributor"

    if "ten viet nam" in nk or nk in {"ten chinh", "ten cay", "ten duoc lieu"}:
        return "ten_chinh"
    if "ten khac" in nk or "ten dia phuong" in nk:
        return "ten_khac"
    if "ten khoa hoc" in nk or "ten latin" in nk:
        return "ten_khoa_hoc"
    if "bo phan" in nk:
        return "bo_phan_dung"

    if "ho" in nk.split() and "lop" in nk.split():
        return "taxonomy_combo"
    if nk == "ho" or nk.startswith("ho "):
        return "ho"
    if nk == "lop" or nk.startswith("lop "):
        return "lop"
    if nk == "nganh" or nk.startswith("nganh "):
        return "nganh"

    if "sinh canh" in nk:
        return "sinh_canh"
    if "canh tac" in nk:
        return "dieu_kien_canh_tac"
    if "tinh vi" in nk or "tvqk" in nk or "quy kinh" in nk:
        return "tvqk"

    if ("cong nang" in nk or "cong dung" in nk) and "chu tri" in nk:
        return "cong_nang_combo"
    if "cong nang" in nk or "cong dung" in nk:
        return "cong_nang"
    if "chu tri" in nk:
        return "chu_tri"

    if ("lieu luong" in nk or "cach dung" in nk) and ("bao che" in nk or "luu y" in nk):
        return "usage_combo"
    if "lieu luong" in nk or "cach dung" in nk:
        return "lieu_luong"
    if "bao che" in nk:
        return "bao_che"
    if "luu y" in nk or "kieng ky" in nk:
        return "luu_y"

    if "bai tho" in nk or "tho duoc lieu" in nk:
        return "bai_tho"
    if any(k in nk for k in ("hinh anh", "tai tep", "tai anh", "file", "anh cay")):
        return "files"

    if any(k in nk for k in ("ten viet nam", "ten tieng viet", "ten cay", "ten loai", "ten duoc lieu")) or nk == "ten chinh":
        return "ten_chinh"

    return None


def _split_combo_field(raw_text: str, default_key: str) -> Dict[str, str]:
    result: Dict[str, str] = {}
    cleaned = pd_core.clean_glued_and_punct(raw_text)
    if not cleaned:
        return result

    parts = pd_core.split_inline_labels(cleaned)
    has_explicit_label = any(lbl in pd_core.FIELD_KEYS for lbl, _ in parts)
    if not has_explicit_label:
        result[default_key] = cleaned
        return result

    buckets: Dict[str, List[str]] = {}
    cur_key = default_key
    for lbl, val in parts:
        if lbl in pd_core.FIELD_KEYS:
            cur_key = lbl
            if val:
                buckets.setdefault(cur_key, []).append(val)
        elif val:
            buckets.setdefault(cur_key, []).append(val)

    for k, vals in buckets.items():
        result[k] = pd_core.dedup_clauses_strong(" ".join(vals))
    return result


def _extract_drive_ids(cell_value: str) -> List[str]:
    ids: List[str] = []
    seen: Set[str] = set()
    for token in re.split(r"[\s,;]+", cell_value or ""):
        token = token.strip()
        if not token:
            continue
        for pat in DRIVE_ID_PATTERNS:
            m = pat.search(token)
            if m:
                fid = m.group(1)
                if fid not in seen:
                    seen.add(fid)
                    ids.append(fid)
                break
    return ids


def _try_download_drive_image(file_id: str) -> Optional[Tuple[str, bytes]]:
    urls = [
        f"https://drive.google.com/uc?export=download&confirm=t&id={file_id}",
        f"https://lh3.googleusercontent.com/d/{file_id}",
    ]
    for url in urls:
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        try:
            with urllib.request.urlopen(req, timeout=20) as resp:
                ctype = (resp.headers.get("Content-Type") or "").lower()
                data = resp.read()
                if not data or "text/html" in ctype:
                    continue
                ext = ".jpg"
                if "png" in ctype:
                    ext = ".png"
                elif "webp" in ctype:
                    ext = ".webp"
                elif "gif" in ctype:
                    ext = ".gif"
                return f"drive_{file_id}{ext}", data
        except Exception:
            continue
    return None


def _find_local_media_for_species(
    media_dir: Optional[Path],
    slug: str,
    ten_chinh: str,
    drive_ids: List[str],
) -> List[Tuple[str, bytes]]:
    found: List[Tuple[str, bytes]] = []
    if not media_dir or not media_dir.exists():
        return found

    seen_paths: Set[Path] = set()
    ten_nk = pd_core.norm_key(ten_chinh)

    for sub in media_dir.iterdir():
        if not sub.is_dir():
            continue
        sub_nk = pd_core.norm_key(sub.name)
        if sub.name.lower() == slug or (ten_nk and sub_nk == ten_nk):
            for f in sorted(sub.rglob("*")):
                if f.is_file() and f.suffix.lower() in pd_core.IMAGE_EXTENSIONS and f not in seen_paths:
                    seen_paths.add(f)
                    found.append((f.name, f.read_bytes()))

    for f in sorted(media_dir.iterdir()):
        if not f.is_file() or f.suffix.lower() not in pd_core.IMAGE_EXTENSIONS or f in seen_paths:
            continue
        fname_low = f.name.lower()
        if any(fid.lower() in fname_low for fid in drive_ids) or (
            ten_nk and ten_nk.replace(" ", "-") in pd_core.slugify(f.stem)
        ):
            seen_paths.add(f)
            found.append((f.name, f.read_bytes()))

    return found


def _save_images_append(
    slug: str,
    existing_paths: List[str],
    new_candidates: List[Tuple[str, bytes]],
) -> List[str]:
    out_dir = pd_core.IMAGES_DIR / slug
    out_dir.mkdir(parents=True, exist_ok=True)

    seen_bytes: Set[str] = set()
    seen_pixels: Set[str] = set()
    kept_paths: List[str] = []

    for rel_p in existing_paths:
        kept_paths.append(rel_p)
        abs_p = pd_core.BASE_DIR / rel_p
        if abs_p.exists():
            norm_old = pd_core.normalize_image_candidate(abs_p.read_bytes(), abs_p.name, "external")
            if norm_old:
                seen_bytes.add(norm_old["byte_hash"])
                seen_pixels.add(norm_old["pixel_sig"])

    next_idx = len(kept_paths) + 1
    for orig_name, raw_bytes in new_candidates:
        norm_new = pd_core.normalize_image_candidate(raw_bytes, orig_name, "external")
        if not norm_new:
            continue
        if norm_new["byte_hash"] in seen_bytes or norm_new["pixel_sig"] in seen_pixels:
            continue
        seen_bytes.add(norm_new["byte_hash"])
        seen_pixels.add(norm_new["pixel_sig"])
        file_name = f"img_{next_idx}{norm_new['ext']}"
        while (out_dir / file_name).exists():
            next_idx += 1
            file_name = f"img_{next_idx}{norm_new['ext']}"
        (out_dir / file_name).write_bytes(norm_new["bytes"])
        kept_paths.append(f"data/images/{slug}/{file_name}")
        next_idx += 1

    return kept_paths


def _row_signature(row: Dict[str, str]) -> str:
    canonical = "|".join(f"{k}={row.get(k, '').strip()}" for k in sorted(row.keys()))
    return hashlib.sha256(canonical.encode("utf-8")).hexdigest()


def parse_csv_row(
    row: Dict[str, str],
    col_roles: Dict[str, Optional[str]],
    media_dir: Optional[Path],
) -> Optional[Dict[str, Any]]:
    mapped: Dict[str, str] = {}
    approval_val = ""
    files_cell = ""
    poem_cell = ""

    for col_name, raw_val in row.items():
        role = col_roles.get(col_name)
        val = (raw_val or "").strip()
        if not role or not val:
            continue
        if role == "approval":
            approval_val = val
        elif role == "files":
            files_cell = (files_cell + " " + val).strip()
        elif role == "bai_tho":
            poem_cell = val
        elif role == "taxonomy_combo":
            for k, v in _split_combo_field(val, "ho").items():
                mapped[k] = v
        elif role == "cong_nang_combo":
            for k, v in _split_combo_field(val, "cong_nang").items():
                mapped[k] = v
        elif role == "usage_combo":
            for k, v in _split_combo_field(val, "lieu_luong").items():
                mapped[k] = v
        elif role not in {"timestamp", "contributor"}:
            mapped[role] = val

    raw_ten = mapped.get("ten_chinh", "").strip()
    if not raw_ten:
        return None

    if not pd_core.has_vi_diacritics(raw_ten):
        ref = pd_core._lookup_species_reference(raw_ten)
        ten_chinh = ref["ten_chinh"] if ref else pd_core.title_case_vi(raw_ten)
    else:
        ten_chinh = pd_core.title_case_vi(pd_core.collapse_repeated_caps_and_phrases(raw_ten))

    slug = pd_core.slugify(ten_chinh)
    ten_khoa_hoc = pd_core.sanitize_scientific_name(mapped.get("ten_khoa_hoc", ""))

    bo_phan_dung = pd_core.dedup_comma_list_items(
        pd_core.dedup_clauses_strong(mapped.get("bo_phan_dung", ""))
    )
    bo_phan_loc = pd_core.extract_bo_phan_loc(bo_phan_dung)

    bai_tho: List[str] = []
    if poem_cell:
        seen_p: Set[str] = set()
        for line in poem_cell.splitlines():
            line_clean = pd_core.clean_glued_and_punct(line)
            nk = pd_core.norm_key(line_clean)
            if line_clean and nk and nk not in seen_p:
                seen_p.add(nk)
                bai_tho.append(line_clean)

    drive_ids = _extract_drive_ids(files_cell)
    img_candidates = _find_local_media_for_species(media_dir, slug, ten_chinh, drive_ids)
    unfetched_links: List[str] = []
    if drive_ids:
        for fid in drive_ids:
            dl = _try_download_drive_image(fid)
            if dl:
                img_candidates.append(dl)
            else:
                unfetched_links.append(f"https://drive.google.com/open?id={fid}")

    ref_meta = pd_core._lookup_species_reference(ten_chinh)
    sinh_canh = pd_core.dedup_clauses_strong(mapped.get("sinh_canh", "")) or (
        ref_meta["sinh_canh"] if ref_meta else ""
    )
    dieu_kien_canh_tac = pd_core.dedup_clauses_strong(mapped.get("dieu_kien_canh_tac", "")) or (
        ref_meta["dieu_kien_canh_tac"] if ref_meta else ""
    )

    record = {
        "id": slug,
        "nguon_thu_muc": False,
        "ten_chinh": ten_chinh,
        "ten_khac": pd_core.dedup_comma_list_items(pd_core.dedup_clauses_strong(mapped.get("ten_khac", ""))),
        "ten_khoa_hoc": ten_khoa_hoc,
        "bo_phan_dung": bo_phan_dung,
        "bo_phan_loc": bo_phan_loc,
        "ho": pd_core.dedup_clauses_strong(mapped.get("ho", "")),
        "lop": pd_core.dedup_clauses_strong(mapped.get("lop", "")),
        "nganh": pd_core.dedup_clauses_strong(mapped.get("nganh", "")),
        "sinh_canh": sinh_canh,
        "dieu_kien_canh_tac": dieu_kien_canh_tac,
        "tvqk": pd_core.dedup_comma_list_items(pd_core.dedup_clauses_strong(mapped.get("tvqk", ""))),
        "cong_nang": pd_core.dedup_clauses_strong(mapped.get("cong_nang", "")),
        "chu_tri": pd_core.dedup_clauses_strong(mapped.get("chu_tri", "")),
        "lieu_luong": pd_core.dedup_clauses_strong(mapped.get("lieu_luong", "")),
        "bao_che": pd_core.dedup_clauses_strong(mapped.get("bao_che", "")),
        "luu_y": pd_core.dedup_clauses_strong(mapped.get("luu_y", "")),
        "bai_tho": bai_tho,
        "hinh_anh": [],
    }

    return {
        "record": record,
        "img_candidates": img_candidates,
        "unfetched_links": unfetched_links,
        "approval_val": approval_val,
        "row_sig": _row_signature(row),
    }


def merge_record_into_plants(
    plants: List[Dict[str, Any]],
    incoming: Dict[str, Any],
    img_candidates: List[Tuple[str, bytes]],
    overwrite_existing: bool = False,
) -> Tuple[List[Dict[str, Any]], str]:
    inc_id = incoming["id"]
    inc_nk = pd_core.norm_key(incoming["ten_chinh"])

    target_idx: Optional[int] = None
    for idx, pl in enumerate(plants):
        if pl.get("id") == inc_id or pd_core.norm_key(pl.get("ten_chinh", "")) == inc_nk:
            target_idx = idx
            break

    if target_idx is None:
        saved_imgs = _save_images_append(inc_id, [], img_candidates)
        incoming["hinh_anh"] = saved_imgs
        plants.append(incoming)
        return plants, "ADDED"

    existing = plants[target_idx]
    text_fields = [
        "ten_khac",
        "ten_khoa_hoc",
        "bo_phan_dung",
        "ho",
        "lop",
        "nganh",
        "sinh_canh",
        "dieu_kien_canh_tac",
        "tvqk",
        "cong_nang",
        "chu_tri",
        "lieu_luong",
        "bao_che",
        "luu_y",
    ]
    for f in text_fields:
        new_v = incoming.get(f, "")
        old_v = existing.get(f, "")
        if new_v and (overwrite_existing or not old_v):
            existing[f] = new_v

    if incoming.get("bo_phan_dung"):
        existing["bo_phan_loc"] = pd_core.extract_bo_phan_loc(existing.get("bo_phan_dung", ""))

    if incoming.get("bai_tho") and (overwrite_existing or not existing.get("bai_tho")):
        if not existing.get("nguon_thu_muc"):
            existing["bai_tho"] = incoming["bai_tho"]

    if img_candidates:
        existing["hinh_anh"] = _save_images_append(
            existing.get("id", inc_id),
            existing.get("hinh_anh", []),
            img_candidates,
        )

    return plants, "UPDATED"


def _load_plants() -> List[Dict[str, Any]]:
    if not pd_core.OUTPUT_JSON_PATH.exists():
        return []
    return json.loads(pd_core.OUTPUT_JSON_PATH.read_text(encoding="utf-8"))


def _save_plants(plants: List[Dict[str, Any]]) -> None:
    plants.sort(key=lambda r: pd_core.strip_diacritics(r.get("ten_chinh", "")).lower())
    pd_core.DATA_DIR.mkdir(parents=True, exist_ok=True)
    pd_core.OUTPUT_JSON_PATH.write_text(
        json.dumps(plants, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def _load_imported_hashes() -> Set[str]:
    if not IMPORTED_HASHES_PATH.exists():
        return set()
    try:
        data = json.loads(IMPORTED_HASHES_PATH.read_text(encoding="utf-8"))
        return set(data) if isinstance(data, list) else set()
    except Exception:
        return set()


def _save_imported_hashes(hashes: Set[str]) -> None:
    pd_core.DATA_DIR.mkdir(parents=True, exist_ok=True)
    IMPORTED_HASHES_PATH.write_text(
        json.dumps(sorted(hashes), ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def _save_approved_store(records: List[Dict[str, Any]]) -> None:
    by_id: Dict[str, Dict[str, Any]] = {}
    if APPROVED_STORE_PATH.exists():
        try:
            old_list = json.loads(APPROVED_STORE_PATH.read_text(encoding="utf-8"))
            if isinstance(old_list, list):
                for item in old_list:
                    if isinstance(item, dict) and item.get("id"):
                        by_id[item["id"]] = item
        except Exception:
            pass
    for rec in records:
        by_id[rec["id"]] = rec
    APPROVED_STORE_PATH.write_text(
        json.dumps(list(by_id.values()), ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def reapply_approved(overwrite_existing: bool = False) -> None:
    if not APPROVED_STORE_PATH.exists():
        print("Chưa có file data/submissions_approved.json để áp dụng lại.")
        return
    approved = json.loads(APPROVED_STORE_PATH.read_text(encoding="utf-8"))
    plants = _load_plants()
    cnt = 0
    for rec in approved:
        plants, _ = merge_record_into_plants(plants, rec, [], overwrite_existing=overwrite_existing)
        cnt += 1
    _save_plants(plants)
    print(f"Đã áp dụng lại {cnt} loài từ {APPROVED_STORE_PATH} vào {pd_core.OUTPUT_JSON_PATH}.")


def _read_csv_rows(csv_file: Optional[str], csv_url: Optional[str]) -> Tuple[Dict[str, Optional[str]], List[Dict[str, str]]]:
    if csv_url:
        req = urllib.request.Request(csv_url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=25) as resp:
            raw_text = resp.read().decode("utf-8-sig")
        stripped = raw_text.lstrip().lower()
        if stripped.startswith("<!doctype") or stripped.startswith("<html"):
            raise ValueError(
                "SHEET_CSV_URL đang trả về trang HTML thay vì CSV. "
                "Hãy kiểm tra lại link ?output=csv hoặc /export?format=csv&gid=0 và quyền Xem của Google Sheet."
            )
        stream = io.StringIO(raw_text)
        reader = csv.DictReader(stream)
        if not reader.fieldnames:
            raise ValueError("CSV từ URL không có tiêu đề cột.")
        col_roles = {h: _match_column_role(h) for h in reader.fieldnames}
        rows = list(reader)
        print(f"[INFO] Đọc được {len(rows)} dòng từ Google Sheet. Các cột nhận diện: {col_roles}")
        return col_roles, rows


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Nhập và kiểm duyệt dữ liệu đóng góp từ Google Form (.csv hoặc URL) vào data/plants.json"
    )
    parser.add_argument("csv_file", nargs="?", help="Đường dẫn tới file CSV tải từ Google Sheet")
    parser.add_argument("--csv-url", help="Link CSV công khai của Google Sheet (dùng cho tự động hóa)")
    parser.add_argument(
        "--media-dir",
        default=str(DEFAULT_MEDIA_DIR),
        help="Thư mục chứa ảnh tải từ Google Drive (mặc định: submissions_files/)",
    )
    parser.add_argument(
        "--all",
        action="store_true",
        help="Tự động duyệt tất cả các dòng hợp lệ (không hỏi từng dòng)",
    )
    parser.add_argument(
        "--approved-only",
        action="store_true",
        help="Chế độ tự động: chỉ nhập các dòng có cột Trạng thái = Duyệt/OK/Yes/1 và chưa nhập trước đó",
    )
    parser.add_argument(
        "--overwrite",
        action="store_true",
        help="Cho phép ghi đè trường đã có nếu trùng loài",
    )
    parser.add_argument(
        "--reapply",
        action="store_true",
        help="Áp dụng lại data/submissions_approved.json sau khi chạy lại parse_docs.py",
    )
    args = parser.parse_args()

    if args.reapply:
        reapply_approved(overwrite_existing=args.overwrite)
        return

    try:
        col_roles, rows = _read_csv_rows(args.csv_file, args.csv_url)
    except Exception as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        sys.exit(1)

    if not rows:
        print("Không có dòng dữ liệu nào.")
        return

    media_dir = Path(args.media_dir) if args.media_dir else None
    plants = _load_plants()
    imported_hashes = _load_imported_hashes()
    approved_now: List[Dict[str, Any]] = []
    approve_all = args.all or args.approved_only
    added_cnt = 0
    updated_cnt = 0

    for idx, row in enumerate(rows, start=1):
        parsed = parse_csv_row(row, col_roles, media_dir)
        if not parsed:
            continue

        row_sig = parsed["row_sig"]
        if args.approved_only and row_sig in imported_hashes:
            continue

        rec = parsed["record"]
        img_cands = parsed["img_candidates"]
        unfetched = parsed["unfetched_links"]
        approval_val = pd_core.norm_key(parsed["approval_val"])
        is_marked_approved = approval_val in {"ok", "duyet", "da duyet", "yes", "1", "true", "x"}

        if args.approved_only:
            if not is_marked_approved:
                continue
        elif approval_val and not is_marked_approved:
            print(f"[{idx}] Bỏ qua '{rec['ten_chinh']}' (trạng thái: {parsed['approval_val']})")
            continue

        if not approve_all:
            print("\n" + "=" * 60)
            print(f"[{idx}/{len(rows)}] Tên loài: {rec['ten_chinh']} (id: {rec['id']})")
            if rec["ten_khoa_hoc"]:
                print(f"  - Tên khoa học: {rec['ten_khoa_hoc']}")
            if rec["bo_phan_dung"]:
                print(f"  - Bộ phận dùng: {rec['bo_phan_dung']}")
            print(f"  - Ảnh tìm thấy: {len(img_cands)} ảnh")
            if unfetched:
                print(f"  - Link Drive chưa tải được:")
                for u in unfetched:
                    print(f"      {u}")
            ans = input("Duyệt nhập loài này? [y = có / n = bỏ qua / a = duyệt tất cả / q = dừng]: ").strip().lower()
            if ans == "q":
                break
            if ans == "a":
                approve_all = True
            elif ans != "y":
                continue

        plants, status = merge_record_into_plants(
            plants, rec, img_cands, overwrite_existing=args.overwrite
        )
        approved_now.append(rec)
        imported_hashes.add(row_sig)
        if status == "ADDED":
            added_cnt += 1
        else:
            updated_cnt += 1
        print(f"  -> {status}: {rec['ten_chinh']} (+{len(img_cands)} ảnh)")

    if approved_now:
        _save_plants(plants)
        _save_approved_store(approved_now)
        _save_imported_hashes(imported_hashes)
        print(
            f"\nHoàn tất! Thêm mới {added_cnt} loài, cập nhật {updated_cnt} loài -> {pd_core.OUTPUT_JSON_PATH}"
        )
    else:
        print("\nKhông có dữ liệu mới nào cần cập nhật.")


if __name__ == "__main__":
    main()
