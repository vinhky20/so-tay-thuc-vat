#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from __future__ import annotations

import io
import json
from pathlib import Path
from typing import Dict

from PIL import Image, ImageOps

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
IMAGES_DIR = DATA_DIR / "images"
PLANTS_JSON = DATA_DIR / "plants.json"

MAX_SIDE = 1200
JPEG_QUALITY = 82
RESAMPLE_LANCZOS = getattr(Image, "Resampling", Image).LANCZOS


def has_transparency(im: Image.Image) -> bool:
    if im.mode in ("RGBA", "LA"):
        alpha = im.getchannel("A")
        return alpha.getextrema()[0] < 255
    if im.mode == "P" and "transparency" in im.info:
        return True
    return False


def compress_all_images() -> None:
    if not IMAGES_DIR.exists():
        print("Không tìm thấy thư mục data/images/")
        return

    before_total = 0
    after_total = 0
    converted_count = 0
    path_remap: Dict[str, str] = {}

    for img_path in sorted(IMAGES_DIR.rglob("*")):
        if not img_path.is_file():
            continue
        ext = img_path.suffix.lower()
        if ext not in {".jpg", ".jpeg", ".png", ".webp"}:
            continue

        orig_bytes = img_path.read_bytes()
        orig_size = len(orig_bytes)
        before_total += orig_size

        try:
            with Image.open(io.BytesIO(orig_bytes)) as im:
                im = ImageOps.exif_transpose(im)
                w, h = im.size
                if max(w, h) > MAX_SIDE:
                    im.thumbnail((MAX_SIDE, MAX_SIDE), RESAMPLE_LANCZOS)

                buf = io.BytesIO()
                keep_png = ext == ".png" and has_transparency(im)

                if keep_png:
                    im.save(buf, format="PNG", optimize=True)
                    new_bytes = buf.getvalue()
                    if len(new_bytes) < orig_size:
                        img_path.write_bytes(new_bytes)
                        after_total += len(new_bytes)
                        converted_count += 1
                    else:
                        after_total += orig_size
                else:
                    rgb_im = im.convert("RGB")
                    rgb_im.save(
                        buf,
                        format="JPEG",
                        quality=JPEG_QUALITY,
                        optimize=True,
                        progressive=True,
                    )
                    new_bytes = buf.getvalue()

                    if ext in {".jpg", ".jpeg"}:
                        if len(new_bytes) < orig_size:
                            img_path.write_bytes(new_bytes)
                            after_total += len(new_bytes)
                            converted_count += 1
                        else:
                            after_total += orig_size
                    else:
                        # PNG/WebP không trong suốt -> chuyển sang .jpg nếu nhẹ hơn
                        if len(new_bytes) < orig_size:
                            new_path = img_path.with_suffix(".jpg")
                            new_path.write_bytes(new_bytes)
                            old_rel = img_path.relative_to(BASE_DIR).as_posix()
                            new_rel = new_path.relative_to(BASE_DIR).as_posix()
                            path_remap[old_rel] = new_rel
                            img_path.unlink()
                            after_total += len(new_bytes)
                            converted_count += 1
                        else:
                            after_total += orig_size
        except Exception as exc:
            print(f"[WARN] Bỏ qua {img_path}: {exc}")
            after_total += orig_size

    # Cập nhật plants.json và submissions_approved.json nếu có file đổi đuôi sang .jpg
    if path_remap:
        for json_file in (PLANTS_JSON, DATA_DIR / "submissions_approved.json"):
            if not json_file.exists():
                continue
            data = json.loads(json_file.read_text(encoding="utf-8"))
            if isinstance(data, list):
                for rec in data:
                    imgs = rec.get("hinh_anh")
                    if isinstance(imgs, list):
                        rec["hinh_anh"] = [path_remap.get(p, p) for p in imgs]
                json_file.write_text(
                    json.dumps(data, ensure_ascii=False, indent=2),
                    encoding="utf-8",
                )

    print(f"Đã nén/tối ưu: {converted_count} ảnh")
    print(f"Tổng dung lượng trước: {before_total / (1024 * 1024):.2f} MB")
    print(f"Tổng dung lượng sau  : {after_total / (1024 * 1024):.2f} MB")


if __name__ == "__main__":
    compress_all_images()