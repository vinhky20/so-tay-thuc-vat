#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Pipeline chuyển đổi tài liệu .docx và thư mục ảnh dược liệu sang data/plants.json
và trích xuất hình ảnh vào data/images/<slug>/.
"""

from __future__ import annotations

import base64
import hashlib
import io
import json
import re
import shutil
import subprocess
import sys
import unicodedata
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

try:
    from PIL import Image, ImageOps
except ImportError:  # pragma: no cover
    Image = None  # type: ignore


BASE_DIR = Path(__file__).resolve().parent
RAW_DOCS_DIR = BASE_DIR / "raw_docs"
DATA_DIR = BASE_DIR / "data"
IMAGES_DIR = DATA_DIR / "images"
OVERRIDES_PATH = DATA_DIR / "overrides.json"
OUTPUT_JSON_PATH = DATA_DIR / "plants.json"

IMAGE_EXTENSIONS = {
    ".jpg",
    ".jpeg",
    ".jfif",
    ".png",
    ".webp",
    ".gif",
    ".bmp",
    ".tif",
    ".tiff",
    ".wmf",
    ".emf",
}
RASTER_EXTENSIONS = {
    ".jpg",
    ".jpeg",
    ".jfif",
    ".png",
    ".webp",
    ".gif",
    ".bmp",
    ".tif",
    ".tiff",
}
METAFILE_EXTENSIONS = {".wmf", ".emf"}

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
V_NS = "urn:schemas-microsoft-com:vml"
O_NS = "urn:schemas-microsoft-com:office:office"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"

FIELD_KEYS = [
    "ten_chinh",
    "ten_khac",
    "ten_khoa_hoc",
    "bo_phan_dung",
    "ho",
    "lop",
    "nganh",
    "tvqk",
    "cong_nang",
    "chu_tri",
    "lieu_luong",
    "bao_che",
    "luu_y",
]

LABEL_PATTERNS: List[Tuple[str, re.Pattern[str]]] = [
    (
        "ten_chinh",
        re.compile(
            r"^\s*(?:tên\s*(?:việt\s*nam|chính|gọi|cây|dược\s*liệu|thường\s*gọi)|tên\s*tiếng\s*việt)\s*[:：\-–]?\s*",
            re.IGNORECASE,
        ),
    ),
    (
        "ten_khac",
        re.compile(
            r"^\s*(?:tên\s*khác(?:\s*/\s*tên\s*địa\s*phương)?|tên\s*gọi\s*khác|tên\s*tiếng\s*việt\s*khác|tên\s*địa\s*phương|tên\s*dân\s*gian|đồng\s*nghĩa)\s*[:：\-–]?\s*",
            re.IGNORECASE,
        ),
    ),
    (
        "ten_khoa_hoc",
        re.compile(
            r"^\s*(?:tên\s*khoa\s*học|tên\s*la\s*tinh|tên\s*latin|danh\s*pháp\s*khoa\s*học)\s*[:：\-–]?\s*",
            re.IGNORECASE,
        ),
    ),
    (
        "bo_phan_dung",
        re.compile(
            r"^\s*(?:bộ\s*phận\s*(?:dùng|sử\s*dụng|thu\s*hái)|bpd)\s*[:：\-–]?\s*",
            re.IGNORECASE,
        ),
    ),
    (
        "ho",
        re.compile(
            r"^\s*(?:họ(?:\s*(?:thực\s*vật|cây))?|familia|family)\s*[:：\-–]?\s*",
            re.IGNORECASE,
        ),
    ),
    (
        "lop",
        re.compile(
            r"^\s*(?:lớp(?:\s*(?:thực\s*vật|cây))?|classis|class)\s*[:：\-–]?\s*",
            re.IGNORECASE,
        ),
    ),
    (
        "nganh",
        re.compile(
            r"^\s*(?:ngành(?:\s*(?:thực\s*vật|cây))?|phylum|divisio)\s*[:：\-–]?\s*",
            re.IGNORECASE,
        ),
    ),
    (
        "tvqk",
        re.compile(
            r"^\s*(?:tính\s*vị\s*(?:[-–,]\s*|\s*và\s*)?(?:quy\s*kinh)?|tvqk|quy\s*kinh)\s*[:：\-–]?\s*",
            re.IGNORECASE,
        ),
    ),
    (
        "cong_nang",
        re.compile(
            r"^\s*(?:công\s*năng(?:\s*[/\-–]\s*công\s*dụng)?|công\s*dụng|tác\s*dụng(?:\s*dược\s*lý)?)\s*[:：\-–]?\s*",
            re.IGNORECASE,
        ),
    ),
    (
        "chu_tri",
        re.compile(
            r"^\s*(?:chủ\s*trị|trị\s*liệu|chữa\s*bệnh)\s*[:：\-–]?\s*",
            re.IGNORECASE,
        ),
    ),
    (
        "lieu_luong",
        re.compile(
            r"^\s*(?:liều\s*lượng(?:\s*[/\-–]\s*cách\s*dùng)?|cách\s*dùng(?:\s*[/\-–]\s*liều\s*lượng)?|liều\s*dùng|cách\s*dùng)\s*[:：\-–]?\s*",
            re.IGNORECASE,
        ),
    ),
    (
        "bao_che",
        re.compile(
            r"^\s*\*?\s*(?:bào\s*chế(?:\s*[/\-–]\s*chế\s*biến)?|chế\s*biến|sơ\s*chế(?:\s*và\s*bào\s*chế)?)\s*[:：\-–]?\s*",
            re.IGNORECASE,
        ),
    ),
    (
        "luu_y",
        re.compile(
            r"^\s*(?:lưu\s*ý(?:\s*[/\-–]\s*kiêng\s*kỵ)?|kiêng\s*kỵ|chú\s*ý|thận\s*trọng)\s*[:：\-–]?\s*",
            re.IGNORECASE,
        ),
    ),
]

INLINE_LABEL_SPLIT_RE = re.compile(
    r"(?<!\w)(?:\*\s*)?"
    r"(?:"
    r"tên\s*(?:việt\s*nam|chính|gọi|cây|dược\s*liệu|thường\s*gọi|tiếng\s*việt)"
    r"|tên\s*khác(?:\s*/\s*tên\s*địa\s*phương)?|tên\s*gọi\s*khác|tên\s*tiếng\s*việt\s*khác|tên\s*địa\s*phương|tên\s*dân\s*gian|đồng\s*nghĩa"
    r"|tên\s*khoa\s*học|tên\s*la\s*tinh|tên\s*latin|danh\s*pháp\s*khoa\s*học"
    r"|bộ\s*phận\s*(?:dùng|sử\s*dụng|thu\s*hái)|bpd"
    r"|họ(?:\s*(?:thực\s*vật|cây))?|lớp(?:\s*(?:thực\s*vật|cây))?|ngành(?:\s*(?:thực\s*vật|cây))?"
    r"|tính\s*vị\s*(?:[-–,]\s*|\s*và\s*)?(?:quy\s*kinh)?|tvqk|quy\s*kinh"
    r"|công\s*năng(?:\s*[/\-–]\s*công\s*dụng)?|công\s*dụng|tác\s*dụng(?:\s*dược\s*lý)?"
    r"|chủ\s*trị|trị\s*liệu|chữa\s*bệnh"
    r"|liều\s*lượng(?:\s*[/\-–]\s*cách\s*dùng)?|cách\s*dùng(?:\s*[/\-–]\s*liều\s*lượng)?|liều\s*dùng|cách\s*dùng"
    r"|bào\s*chế(?:\s*[/\-–]\s*chế\s*biến)?|chế\s*biến|sơ\s*chế(?:\s*và\s*bào\s*chế)?"
    r"|lưu\s*ý(?:\s*[/\-–]\s*kiêng\s*kỵ)?|kiêng\s*kỵ|chú\s*ý|thận\s*trọng"
    r"|bài\s*thơ|thơ\s*ca|thơ\s*dược\s*liệu"
    r")\s*[:：]",
    re.IGNORECASE,
)

EXACT_STANDALONE_LABEL_RE = re.compile(
    r"^\s*\*?\s*"
    r"(?:"
    r"tên\s*(?:việt\s*nam|chính|gọi|cây|dược\s*liệu|thường\s*gọi|tiếng\s*việt)"
    r"|tên\s*khác(?:\s*/\s*tên\s*địa\s*phương)?|tên\s*gọi\s*khác|tên\s*tiếng\s*việt\s*khác|tên\s*địa\s*phương|tên\s*dân\s*gian|đồng\s*nghĩa"
    r"|tên\s*khoa\s*học|tên\s*la\s*tinh|tên\s*latin|danh\s*pháp\s*khoa\s*học"
    r"|bộ\s*phận\s*(?:dùng|sử\s*dụng|thu\s*hái)|bpd"
    r"|họ(?:\s*(?:thực\s*vật|cây))?|lớp(?:\s*(?:thực\s*vật|cây))?|ngành(?:\s*(?:thực\s*vật|cây))?"
    r"|tính\s*vị\s*(?:[-–,]\s*|\s*và\s*)?(?:quy\s*kinh)?|tvqk|quy\s*kinh"
    r"|công\s*năng(?:\s*[/\-–]\s*công\s*dụng)?|công\s*dụng|tác\s*dụng(?:\s*dược\s*lý)?"
    r"|chủ\s*trị|trị\s*liệu|chữa\s*bệnh"
    r"|liều\s*lượng(?:\s*[/\-–]\s*cách\s*dùng)?|cách\s*dùng(?:\s*[/\-–]\s*liều\s*lượng)?|liều\s*dùng|cách\s*dùng"
    r"|bào\s*chế(?:\s*[/\-–]\s*chế\s*biến)?|chế\s*biến|sơ\s*chế(?:\s*và\s*bào\s*chế)?"
    r"|lưu\s*ý(?:\s*[/\-–]\s*kiêng\s*kỵ)?|kiêng\s*kỵ|chú\s*ý|thận\s*trọng"
    r")\s*[:：\-–]?\s*$",
    re.IGNORECASE,
)

BAO_CHE_EMBEDDED_RE = re.compile(
    r"(?:^|[\s;,.]+)\*?\s*(?:bào\s*chế(?:\s*[/\-–]\s*chế\s*biến)?|chế\s*biến)\s*[:：]\s*(.+)$",
    re.IGNORECASE,
)

POEM_HEADER_RE = re.compile(
    r"^\s*(?:bài\s*thơ|thơ\s*ca|thơ\s*dược\s*liệu)\s*[:：\-–]?\s*(.*)$",
    re.IGNORECASE,
)

RUNNING_PAGE_NO_RE = re.compile(r"^\s*(?:trang|tr\.|page)\s*\d+\s*$", re.IGNORECASE)

PART_CANONICAL_MAP: List[Tuple[str, str]] = [
    ("bộ phận trên mặt đất", "Bộ phận trên mặt đất"),
    ("toàn thân", "Toàn thân"),
    ("toàn cây", "Toàn cây"),
    ("toàn dây", "Toàn dây"),
    ("trên mặt đất", "Trên mặt đất"),
    ("thân rễ", "Thân rễ"),
    ("đọt non", "Đọt non"),
    ("cành non", "Cành non"),
    ("rễ", "Rễ"),
    ("lá", "Lá"),
    ("thân", "Thân"),
    ("dây", "Dây"),
    ("trái", "Trái"),
    ("quả", "Quả"),
    ("hoa", "Hoa"),
    ("bông", "Bông"),
    ("hạt", "Hạt"),
    ("củ", "Củ"),
    ("vỏ", "Vỏ"),
    ("ngọn", "Ngọn"),
    ("chồi", "Chồi"),
    ("nụ", "Nụ"),
    ("hành", "Hành"),
    ("cành", "Cành"),
    ("nhựa", "Nhựa"),
    ("mủ", "Mủ"),
]

VI_LOWER = "aàảãáạăằẳẵắặâầẩẫấbcdđeèẻẽéẹêềểễếfghiìỉĩíịjklmnoòỏõóọôồổỗốơờởỡớpqrstuùủũúụưừửữứvwxyỳỷỹýỵz"
VI_UPPER = "AÀẢÃÁẠĂẰẲẴẮẶÂẦẨẪẤBCDĐEÈẺẼÉẸÊỀỂỄẾFGHIÌỈĨÍỊJKLMNOÒỎÕÓỌÔỒỔỖỐƠỜỞỠỚPQRSTUÙỦŨÚỤƯỪỬỮỨVWXYỲỶỸÝỴZ"


# ==============================================================================
# CƠ SỞ DỮ LIỆU THAM KHẢO: PHỤC HỒI DẤU TÊN LOÀI, SINH CẢNH & CANH TÁC (160 LOÀI)
# ==============================================================================

SPECIES_REFERENCE_RAW: List[Tuple[str, str, str]] = [
    (
        "Ba Gạc",
        "Mọc hoang hoặc trồng ở ven rừng, bụi rậm, đất cát pha vùng đồng bằng và trung du nhiệt đới; ưa sáng đến chịu bóng bán phần.",
        "Trồng bằng hạt hoặc giâm cành vào mùa mưa; ưa đất tơi xốp, thoát nước tốt, ẩm vừa, ít sâu bệnh.",
    ),
    (
        "Bá Bệnh",
        "Rừng thưa, rừng thứ sinh, đồi núi thấp đến trung bình dưới tán rừng cây gỗ ở vùng nhiệt đới.",
        "Nhân giống bằng hạt; ưa đất rừng giàu mùn, thoát nước tốt, chịu hạn tốt khi trưởng thành, không chịu ngập úng.",
    ),
    (
        "Bình Bát",
        "Ven sông rạch, kênh mương, vùng đất ngập phèn nhẹ, đất phù sa ẩm ở đồng bằng Nam Bộ.",
        "Trồng bằng hạt hoặc chiết cành; ưa ẩm, chịu được ngập úng định kỳ và đất phèn mặn nhẹ, ít cần chăm sóc.",
    ),
    (
        "Bòng Bong",
        "Mọc leo bò trên các bụi cây, hàng rào, bờ kênh, ven rừng ẩm ở vùng đồng bằng và trung du.",
        "Tái sinh tự nhiên bằng bào tử hoặc tách bụi thân rễ; ưa ẩm, đất mùn tơi xốp và có giàn/cây tựa để leo.",
    ),
    (
        "Bùm Sụm",
        "Ven đường, bờ bụi, gò đồi, hàng rào, đất cát ven biển và đồng bằng nhiều nắng.",
        "Dễ trồng bằng giâm cành, chiết cành hoặc hạt; chịu hạn và chịu cắt tỉa tốt, phù hợp nhiều loại đất thoát nước.",
    ),
    (
        "Bưởi",
        "Vườn nhà, vùng đất phù sa ven sông, đất thịt nhẹ giàu hữu cơ ở đồng bằng và trung du.",
        "Nhân giống bằng chiết hoặc ghép cành; ưa khí hậu nhiệt đới ấm áp, đất tơi xốp pH 5,5–6,5, thoát nước tốt, tưới đủ ẩm.",
    ),
    (
        "Bạc Thau",
        "Bụi rậm, ven rừng, nương rẫy, hàng rào và đất trống vùng trung du, miền núi thấp và đồng bằng.",
        "Nhân giống bằng hạt hoặc giâm đoạn dây bánh tẻ; ưa sáng, cần giàn leo hoặc cây đỡ, đất thoát nước tốt.",
    ),
    (
        "Bạc Đầu",
        "Bãi cỏ ẩm, ruộng lúa, ven bờ kênh, đất hoang ẩm ướt nơi nhiều ánh sáng.",
        "Mọc tự nhiên và phát tán nhanh bằng hạt; ưa đất ẩm, ánh sáng đầy đủ, dễ sinh trưởng trong mùa mưa.",
    ),
    (
        "Bạch Đàn Hương",
        "Rừng khô thưa, đồi núi thấp, vùng khí hậu nhiệt đới có mùa khô rõ rệt.",
        "Trồng bằng hạt (cần cây ký chủ cho rễ non bám hút); ưa nắng hoàn toàn, đất cát pha hoặc đất đỏ thoát nước tốt.",
    ),
    (
        "Bắp",
        "Đồng ruộng, bãi bồi ven sông, nương rẫy vùng đồng bằng và trung du nhiều nắng.",
        "Gieo hạt trực tiếp; ưa sáng mạnh, đất thịt nhẹ giàu dinh dưỡng, thoát nước tốt, cần đủ ẩm giai đoạn trổ cờ phun râu.",
    ),
    (
        "Bằng Lăng",
        "Rừng thứ sinh, ven suối, dọc đường phố và công viên ở vùng nhiệt đới ẩm.",
        "Trồng bằng hạt hoặc cây con; ưa sáng hoàn toàn, thích đất phù sa hoặc đất thịt ẩm nhưng thoát nước tốt.",
    ),
    (
        "Bồ Bồ",
        "Ruộng cao, bờ cỏ, đồi trọc, bãi đất trống hơi ẩm ở trung du và đồng bằng.",
        "Gieo hạt vào đầu mùa mưa; ưa sáng, đất thịt pha cát thoát nước tốt, không chịu úng kéo dài.",
    ),
    (
        "Bồ Ngót",
        "Vườn gia đình, hàng rào, ven bờ đất ẩm ở hầu khắp các vùng đồng bằng và trung du.",
        "Trồng rất dễ bằng giâm cành già; ưa đất giàu hữu cơ, ẩm nhưng không ngập úng, ưa sáng đến bóng nhẹ.",
    ),
    (
        "Cam Thảo Dây",
        "Bụi rậm, ven rừng, hàng rào, bờ đất cát vùng đồng bằng và duyên hải.",
        "Gieo hạt (xử lý ngâm nước ấm trước khi gieo) hoặc giâm cành; ưa nắng, đất tơi xốp thoát nước tốt, cần cây/giàn leo.",
    ),
    (
        "Cam Thảo Núi",
        "Ven rừng, nương rẫy, sườn đồi núi thấp và bãi đất hoang ở vùng nhiệt đới.",
        "Nhân giống bằng hạt hoặc tách gốc; ưa sáng, chịu hạn khá, thích đất đồi tơi xốp thoát nước tốt.",
    ),
    (
        "Cam Thảo Đất",
        "Bãi cỏ, ven đường, bờ ruộng, đất hoang vùng đồng bằng và trung du.",
        "Phát tán tự nhiên mạnh bằng hạt; ưa sáng, đất ẩm nhẹ đến khô vừa, dễ trồng và ít sâu bệnh.",
    ),
    (
        "Cau",
        "Vườn nhà, bờ ao, ven kênh rạch và vùng đất phù sa ẩm vùng nhiệt đới.",
        "Trồng bằng hạt từ quả chín già; ưa ẩm, ánh sáng tốt, đất phù sa giàu mùn và giữ ẩm tốt.",
    ),
    (
        "Chân Chim",
        "Rừng ẩm thứ sinh, ven suối, hàng rào hoặc trồng làm cảnh trong vườn.",
        "Giâm cành hoặc gieo hạt; ưa khí hậu mát ẩm, chịu bóng bán phần tốt, đất giàu mùn thoát nước.",
    ),
    (
        "Chân Vịt",
        "Bờ ruộng, đất hoang ẩm, ven đường, bãi cỏ vùng đồng bằng và trung du.",
        "Mọc khỏe từ hạt hoặc tách nhánh; ưa ẩm và ánh sáng đầy đủ, thích nghi nhiều loại đất.",
    ),
    (
        "Chè Lóng",
        "Ven rừng, bờ rạch, vườn tạp và vùng đất ẩm vùng đồng bằng Nam Bộ.",
        "Nhân giống bằng giâm cành hoặc hạt; ưa ẩm, chịu bóng nhẹ, thích đất thịt giàu mùn.",
    ),
    (
        "Chòi Mòi",
        "Ven rừng thứ sinh, bờ sông rạch, gò đồi cây bụi vùng đồng bằng và trung du.",
        "Trồng bằng hạt hoặc chiết cành; ưa sáng, chịu được đất nghèo dinh dưỡng và hạn nhẹ, phát triển tốt đất thoát nước.",
    ),
    (
        "Chó Đẻ",
        "Vườn nhà, bờ ruộng, ven đường, đất trống ẩm khắp đồng bằng và trung du.",
        "Phát tán tự nhiên rất mạnh bằng hạt; ưa ẩm và ánh sáng, sinh trưởng nhanh vào mùa mưa.",
    ),
    (
        "Chùm Gởi",
        "Sống bán ký sinh trên cành nhiều loài cây gỗ lớn trong vườn cây ăn trái và ven rừng.",
        "Phát tán tự nhiên nhờ chim ăn quả mang hạt bám lên vỏ cây chủ; ưa khí hậu ẩm ấm và thông thoáng.",
    ),
    (
        "Chùm Gởi Dâu",
        "Sống bán ký sinh chuyên biệt trên thân và cành cây dâu tằm ở vườn bãi ven sông.",
        "Hạt nảy mầm và bám rễ giác mút trực tiếp trên vỏ cây dâu tằm khỏe mạnh, ưa ẩm và ánh sáng tán xạ.",
    ),
    (
        "Chỉ Thiên",
        "Bãi cỏ, ven đường, nương rẫy, đồi trọc và đất hoang nhiều ánh sáng.",
        "Gieo hạt hoặc mọc tự nhiên; chịu hạn tốt, ưa đất cát pha hay đất thịt thoát nước tốt, ít kén đất.",
    ),
    (
        "Chổi Đực",
        "Đồi trọc, đất cát, ven đường, bãi đất trống nắng nhiều vùng trung du và đồng bằng.",
        "Nhân giống bằng hạt; chịu hạn và chịu đất nghèo dinh dưỡng rất tốt, ưa sáng hoàn toàn.",
    ),
    (
        "Cỏ Cức Heo",
        "Ven đường, bờ ruộng, vườn tạp, nương rẫy vùng đồng bằng đến miền núi.",
        "Mọc tự nhiên mạnh bằng hạt; ưa đất ẩm tơi xốp giàu mùn và ánh sáng đầy đủ, vòng đời ngắn.",
    ),
    (
        "Cà Gai Leo",
        "Bụi rậm, ven đường, bờ rào, đất bãi bồi và nương rẫy vùng đồng bằng đến trung du.",
        "Trồng bằng hạt hoặc giâm cành; ưa sáng, chịu hạn tốt, thích đất thịt nhẹ hoặc đất cát pha thoát nước tốt.",
    ),
    (
        "Cách",
        "Ven sông rạch, vườn ẩm, hàng rào và rừng ngập lợ nhẹ vùng đồng bằng Nam Bộ.",
        "Giâm cành hoặc trồng bằng hạt; ưa ẩm, chịu được đất phèn nhẹ hoặc mặn nhẹ, dễ tái sinh chồi.",
    ),
    (
        "Cát Lồi",
        "Ven suối, khe ẩm dưới tán rừng thưa, bờ rạch râm mát giàu mùn.",
        "Nhân giống bằng đoạn thân rễ hoặc giâm cành; ưa ẩm cao, chịu bóng bán phần, đất mùn ẩm thoát nước.",
    ),
    (
        "Cây Nổ",
        "Ven đường, bờ kênh, bãi cỏ, vườn ẩm vùng đồng bằng nhiệt đới.",
        "Trồng dễ dàng bằng tách gốc củ hoặc hạt phát tán; ưa ẩm và ánh sáng bán phần đến toàn phần.",
    ),
    (
        "Còng Cọng",
        "Bờ rạch, đất ẩm ven vườn, bụi rậm vùng đồng bằng và ven biển.",
        "Nhân giống bằng giâm cành hoặc tách bụi; ưa ẩm vừa, chịu nắng tốt và đất thoát nước.",
    ),
    (
        "Cóc Kèn",
        "Ven sông rạch nước lợ, rừng ngập mặn, bờ kênh vùng đồng bằng ven biển.",
        "Mọc tự nhiên hoặc giâm cành, gieo hạt; chịu ngập triều và đất phèn mặn rất tốt, ưa sáng.",
    ),
    (
        "Cù Nèo",
        "Ruộng trũng, ao hồ, kênh rạch nước ngọt nông ngập bùn vùng đồng bằng.",
        "Trồng bằng tách nhánh hoặc hạt; ưa nước ngập nông (10–30 cm), đất bùn giàu hữu cơ và nắng nhiều.",
    ),
    (
        "Cù Đèn",
        "Ven rừng, gò đất cao, bờ rào và bãi cây bụi vùng đồng bằng đến trung du.",
        "Trồng bằng hạt hoặc giâm cành; ưa sáng, chịu hạn khá, phát triển tốt trên đất thịt pha cát.",
    ),
    (
        "Cúc Tần",
        "Ven bờ ao, hàng rào, đất hoang ẩm hoặc đất nhiễm mặn nhẹ vùng đồng bằng.",
        "Giâm cành bánh tẻ rất dễ sống; ưa sáng, chịu hạn và chịu mặn nhẹ, ít sâu bệnh.",
    ),
    (
        "Cườm Gạo",
        "Ven suối, bờ kênh rạch, đất ẩm giàu phù sa vùng đồng bằng và trung du.",
        "Gieo hạt trực tiếp vào đầu mùa mưa; ưa đất ẩm, ánh sáng đầy đủ và nhiều dinh dưỡng.",
    ),
    (
        "Cỏ Cú",
        "Ruộng vườn, bãi cỏ, ven đường, đất cát và đất thịt vùng đồng bằng đến trung du.",
        "Tái sinh cực mạnh bằng thân rễ và củ; chịu hạn, chịu ngập tạm thời và thích nghi nhiều loại đất.",
    ),
    (
        "Cỏ Mực",
        "Bờ ruộng, ven mương, bãi đất ẩm ướt khắp vùng đồng bằng và trung du.",
        "Gieo hạt hoặc tách nhánh; ưa đất ẩm ướt giàu hữu cơ, ánh sáng đầy đủ đến bán phần.",
    ),
    (
        "Cỏ Sữa",
        "Sân vườn, ven đường, kẽ gạch, bãi cỏ và nương rẫy nhiều nắng.",
        "Phát tán nhanh bằng hạt; ưa sáng, đất tơi xốp thoáng ẩm, sinh trưởng quanh năm.",
    ),
    (
        "Cỏ The",
        "Bãi đất trống, bờ ruộng, ven đường vùng đồng bằng nhiệt đới.",
        "Mọc tự nhiên từ hạt; ưa sáng, chịu được đất cát khô đến ẩm nhẹ.",
    ),
    (
        "Cỏ Vườn Trầu",
        "Bãi cỏ ẩm, vườn cây, bờ rạch râm mát vùng đồng bằng.",
        "Nhân giống bằng tách bụi hoặc hạt; ưa ẩm, chịu bóng nhẹ, đất thịt giàu mùn.",
    ),
    (
        "Cỏ Xước",
        "Ven đường, bờ bụi, nương rẫy, bãi đất hoang khắp đồng bằng và trung du.",
        "Gieo hạt vào đầu mùa mưa; ưa sáng, chịu hạn tốt, thích đất thoát nước giàu mùn.",
    ),
    (
        "Cổ Rùa",
        "Ven rừng ẩm, bờ suối, gò đất râm mát vùng trung du và đồng bằng.",
        "Tách bụi thân rễ hoặc giâm đoạn thân; ưa ẩm, bóng bán phần và đất nhiều mùn.",
    ),
    (
        "Cứt Quả Lá Nhỏ",
        "Bờ rào, bụi rậm, ven rừng thứ sinh vùng đồng bằng và trung du.",
        "Trồng bằng hạt hoặc đoạn dây; cần giàn leo, ưa đất thịt nhẹ thoát nước tốt.",
    ),
    (
        "Dàn Xay",
        "Ven đường, bãi đất trống, bờ bụi vùng đồng bằng và duyên hải nhiều nắng.",
        "Gieo hạt hoặc giâm cành; chịu hạn tốt, ưa sáng hoàn toàn và đất cát pha thoát nước.",
    ),
    (
        "Dành Dành Tây",
        "Vườn nhà, công viên, ven suối vùng khí hậu nhiệt đới ẩm.",
        "Trồng bằng giâm cành hoặc chiết cành; ưa đất chua nhẹ giàu hữu cơ, ẩm vừa và nắng sáng.",
    ),
    (
        "Dâu Tằm Ăn",
        "Bãi bồi ven sông, vườn nhà vùng đồng bằng và trung du.",
        "Giâm cành già rất dễ bén rễ; ưa đất phù sa tơi xốp thoát nước tốt, cần cắt tỉa định kỳ.",
    ),
    (
        "Dây Cóc",
        "Bụi rậm, ven rừng thưa, hàng rào vùng đồng bằng và đồi thấp.",
        "Nhân giống bằng giâm đoạn thân già; chịu hạn giỏi, cần cây tựa hoặc giàn leo, ưa nắng.",
    ),
    (
        "Dây Giác",
        "Bờ sông rạch, bụi rậm ẩm ướt, rừng tràm hoặc hàng rào vùng đồng bằng Nam Bộ.",
        "Giâm đoạn dây hoặc tách củ; ưa ẩm, leo khỏe, phát triển mạnh vào mùa mưa.",
    ),
    (
        "Dây Guồi",
        "Rừng thứ sinh, ven suối, đồi cây bụi vùng trung du và miền núi thấp.",
        "Trồng bằng hạt hoặc giâm hom; ưa đất đồi giàu mùn thoát nước, cần cây gỗ tựa để leo.",
    ),
    (
        "Dậy Trắng",
        "Ven rừng, bụi rậm, hàng rào và bờ đất vùng nhiệt đới ẩm.",
        "Nhân giống bằng giâm cành hoặc hạt; ưa sáng đến bán râm, đất thoát nước tốt.",
    ),
    (
        "Dậy Đỏ",
        "Ven rừng, bờ rạch, vườn cây tạp vùng đồng bằng và trung du.",
        "Trồng bằng giâm cành hoặc hạt; ưa ẩm vừa, đất tơi xốp giàu hữu cơ.",
    ),
    (
        "Dền Gai",
        "Bãi đất hoang, ven đường, vườn rẫy vùng đồng bằng nhiều ánh sáng.",
        "Mọc tự nhiên mạnh bằng hạt; chịu hạn và chịu nắng tốt, không kén đất.",
    ),
    (
        "Dền Tía",
        "Vườn rau, đất bãi bồi, ruộng cao giàu dinh dưỡng ở khắp các vùng.",
        "Gieo hạt trực tiếp; ưa sáng, đất tơi xốp giàu hữu cơ, giữ ẩm vừa và thoát nước tốt.",
    ),
    (
        "Dứa Biển",
        "Bờ biển cát, ven sông rạch nước lợ và đầm phá vùng duyên hải.",
        "Trồng bằng tách nhánh hoặc hạt; chịu gió biển, đất cát nghèo và độ mặn cao rất tốt.",
    ),
    (
        "Dứa Gai",
        "Bờ kênh rạch, vùng đất phèn, hàng rào và bãi cát ven biển.",
        "Tách cây con từ gốc hoặc thân; chịu úng nhẹ, đất phèn mặn và nắng nóng tốt.",
    ),
    (
        "Dứa Thơm",
        "Đồi đất đỏ, đất xám, vùng đất phèn nhẹ vùng trung du và đồng bằng Nam Bộ.",
        "Trồng bằng chồi ngọn, chồi nách hoặc chồi cuống; ưa nắng, đất chua nhẹ thoát nước tốt, sợ úng.",
    ),
    (
        "Dừa Cạn",
        "Bãi cát ven biển, vườn hoa, ven đường và đất trống nhiều nắng.",
        "Gieo hạt hoặc giâm cành; chịu hạn và nắng nóng tốt, ưa đất cát pha thoát nước nhanh.",
    ),
    (
        "Gối Hạc",
        "Ven rừng ẩm, bờ suối, bụi cây vùng trung du và miền núi thấp.",
        "Nhân giống bằng tách củ gốc hoặc giâm cành; ưa đất ẩm giàu mùn, bóng bán phần.",
    ),
    (
        "Gừng",
        "Vườn nhà, đất đồi bãi bồi, nương rẫy vùng nhiệt đới ẩm.",
        "Trồng bằng nhánh thân rễ (củ giống có mầm); ưa đất tơi xốp nhiều mùn, thoát nước tốt, bóng nhẹ.",
    ),
    (
        "Gừng Gió",
        "Dưới tán rừng ẩm, ven suối, vườn râm mát vùng trung du và đồng bằng.",
        "Tách thân rễ trồng đầu mùa mưa; ưa ẩm và râm mát bán phần, đất mùn tơi xốp.",
    ),
    (
        "Hoàn Ngọc",
        "Vườn gia đình, hàng rào, vùng đất ẩm mát ở đồng bằng và trung du.",
        "Giâm cành bánh tẻ rất dễ sống; ưa đất tơi xốp ẩm vừa, ánh sáng tán xạ đến nắng nhẹ.",
    ),
    (
        "Hoắc Hương",
        "Vườn thuốc, đất bãi bồi nhẹ vùng khí hậu nóng ẩm nhiệt đới.",
        "Giâm cành ngọn trong điều kiện che nắng nhẹ; ưa đất thịt nhẹ giàu mùn, ẩm đều nhưng thoát nước.",
    ),
    (
        "Huyết Rồng",
        "Rừng ẩm nhiệt đới, ven suối, vùng đồi núi trung du.",
        "Trồng bằng hạt hoặc đoạn thân già; cần cây tựa lớn để leo, ưa đất rừng ẩm giàu mùn.",
    ),
    (
        "Huỳnh Anh",
        "Hàng rào, vườn cảnh, ven đường vùng đồng bằng nhiều ánh sáng.",
        "Giâm cành bánh tẻ dễ ra rễ; ưa nắng hoàn toàn, đất thoát nước tốt, cần giàn leo.",
    ),
    (
        "Huỳnh Bá",
        "Rừng ẩm vùng núi trung bình đến cao có khí hậu mát mẻ.",
        "Gieo hạt hoặc tách cây con; ưa đất sâu giàu mùn, độ ẩm không khí cao và thoáng nước.",
    ),
    (
        "Hà Thủ Ô Trắng",
        "Bờ bụi, ven rừng, hàng rào, đồi cây bụi khắp đồng bằng và trung du.",
        "Trồng bằng hạt hoặc giâm đoạn dây bánh tẻ; ưa sáng, đất thoát nước tốt, cần giàn tựa.",
    ),
    (
        "Hàn The",
        "Bãi cỏ ẩm, bờ ruộng, ven đường mòn ở vùng đồng bằng và trung du.",
        "Mọc bò lan tự nhiên bằng hạt và rễ phụ ở đốt; ưa ẩm vừa và ánh sáng đầy đủ.",
    ),
    (
        "Húng Cây",
        "Vườn rau gia vị, bờ mương, ruộng ẩm vùng đồng bằng.",
        "Giâm cành ngọn nhanh bén rễ; ưa đất ẩm giàu hữu cơ, tưới thường xuyên và nắng sáng.",
    ),
    (
        "Hậu Phát",
        "Rừng lá rộng ẩm vùng núi có khí hậu mát mẻ quanh năm.",
        "Nhân giống bằng hạt hoặc chiết cành; ưa đất sâu ẩm giàu mùn, không chịu nắng gắt lúc nhỏ.",
    ),
    (
        "Khổ Qua",
        "Vườn rẫy, ruộng cao vùng đồng bằng và trung du nhiều nắng.",
        "Gieo hạt trực tiếp; cần làm giàn leo, ưa đất thịt nhẹ giàu phân hữu cơ và thoát nước tốt.",
    ),
    (
        "Kim Tiền Thảo",
        "Đồi cỏ, ven đường, nương rẫy vùng trung du và miền núi thấp.",
        "Gieo hạt hoặc giâm đoạn thân bò; ưa sáng, đất thịt pha cát thoát nước tốt, chịu hạn khá.",
    ),
    (
        "Kim Vàng",
        "Bờ bụi, hàng rào, ven đường vùng đồng bằng và ven biển.",
        "Giâm cành hoặc gieo hạt; chịu hạn giỏi, ưa nắng hoàn toàn, đất thoát nước tốt.",
    ),
    (
        "Kinh Giới",
        "Vườn rau, ruộng màu vùng đồng bằng và trung du khí hậu ấm áp.",
        "Gieo hạt hoặc giâm cành; ưa đất tơi xốp giàu dinh dưỡng, đủ ẩm và nắng nhẹ đến toàn phần.",
    ),
    (
        "Kiến Cò",
        "Hàng rào, vườn nhà, ven đường râm mát vùng đồng bằng.",
        "Giâm cành rất dễ mọc; ưa đất ẩm giàu hữu cơ, chịu bóng bán phần tốt.",
    ),
    (
        "Ké Đầu Ngựa",
        "Bãi đất trống, ven sông, nương rẫy, đường làng vùng đồng bằng và trung du.",
        "Gieo hạt đầu mùa mưa; ưa sáng hoàn toàn, đất thịt pha cát ẩm vừa, sinh trưởng nhanh.",
    ),
    (
        "Lá Dày",
        "Vườn gia đình, chậu cảnh, hàng rào vùng đồng bằng nhiệt đới.",
        "Giâm cành hay lá có cuống đều dễ sống; ưa nắng nhẹ đến vừa, đất thoát nước tốt, tránh úng.",
    ),
    (
        "Liễu Đỏ",
        "Bờ ao, ven sông rạch, công viên vùng đồng bằng ẩm mát.",
        "Chiết cành hoặc giâm cành; ưa ẩm cao, ánh sáng đầy đủ, đất phù sa sâu.",
    ),
    (
        "Lá Cẩm",
        "Vườn ẩm râm mát, chân núi, bờ rào ở đồng bằng và miền núi.",
        "Giâm cành cực dễ sống; ưa ẩm, chịu bóng bán phần rất tốt, thích đất nhiều mùn.",
    ),
    (
        "Lá Lốt",
        "Dưới tán vườn cây ăn trái, bờ rạch, nơi đất ẩm râm mát.",
        "Giâm đoạn thân có đốt rễ; ưa bóng bán phần, đất thịt ẩm giàu hữu cơ, không chịu nắng gắt.",
    ),
    (
        "Lẻ Bạn",
        "Vườn cảnh, công viên, bồn hoa nơi đất ráo nước ở vùng nhiệt đới.",
        "Tách cây con từ bụi gốc; rất dễ sống, chịu hạn tốt, ưa nắng nhẹ đến toàn phần.",
    ),
    (
        "Lức Bò",
        "Ven sông rạch nước lợ, đất phèn ẩm vùng đồng bằng ven biển.",
        "Tái sinh tự nhiên bằng hạt hoặc đoạn thân bò; chịu mặn nhẹ và ngập triều tốt.",
    ),
    (
        "Lức Cây",
        "Đất hoang ẩm, ven kênh rạch phèn mặn vùng đồng bằng Nam Bộ.",
        "Mọc khỏe từ hạt hoặc giâm cành; ưa sáng, chịu đất phèn và mặn nhẹ tốt.",
    ),
    (
        "Lữ Đồng",
        "Vườn nhà, bờ đất ẩm, ven bụi rậm vùng đồng bằng nhiệt đới.",
        "Trồng bằng giâm cành hoặc tách bụi; ưa ẩm vừa, bóng bán phần và đất tơi xốp.",
    ),
    (
        "Móng Tay",
        "Vườn nhà, hàng rào, ven đường vùng khí hậu nóng ẩm đến khô ấm.",
        "Giâm cành hoặc gieo hạt; ưa nắng mạnh, chịu hạn giỏi, đất thoát nước tốt.",
    ),
    (
        "Muống Biển",
        "Bãi cát ven biển, đụn cát dọc bờ biển nhiều nắng gió.",
        "Trồng bằng đoạn dây bò có rễ đốt; chịu cát nóng, gió biển và độ mặn cao rất tốt.",
    ),
    (
        "Muồng Lá Nhỏ",
        "Đất trống, ven đường, bãi cỏ, nương rẫy vùng đồng bằng đến trung du.",
        "Gieo hạt; ưa sáng, chịu hạn tốt, phát triển tốt trên đất thịt pha cát thoát nước.",
    ),
    (
        "Muồng Trâu",
        "Bờ kênh, đất hoang ẩm, ven sông vùng đồng bằng và trung du.",
        "Gieo hạt trực tiếp vào đầu mùa mưa; ưa ẩm và nắng nhiều, sinh trưởng rất khỏe.",
    ),
    (
        "Màn Màn Tím",
        "Bãi đất trống, ven đường, ruộng khô vùng đồng bằng nhiều nắng.",
        "Mọc tự nhiên rất nhanh bằng hạt; ưa sáng hoàn toàn, đất tơi xốp thoáng ẩm.",
    ),
    (
        "Màn Ri Dây",
        "Ven bụi rậm, bờ rào, đất trống vùng đồng bằng và trung du.",
        "Gieo hạt hoặc trồng đoạn dây; ưa nắng, cần giàn tựa nhẹ, đất thoát nước tốt.",
    ),
    (
        "Mã Đề",
        "Vườn ẩm, ven đường mòn, bãi cỏ vùng đồng bằng đến vùng núi mát.",
        "Gieo hạt hoặc tách cây con; ưa đất ẩm giàu mùn, sáng đến bóng bán phần.",
    ),
    (
        "Mía Lao",
        "Bờ sông, bãi cát ẩm, đất ngập nước theo mùa vùng đồng bằng.",
        "Trồng bằng tách bụi thân rễ; ưa sáng hoàn toàn, chịu úng và hạn nhẹ đều tốt.",
    ),
    (
        "Móp Gai",
        "Đầm lầy, ven kênh rạch ngập bùn, dưới tán rừng ngập ngọt vùng Nam Bộ.",
        "Tách đoạn thân rễ có mầm trồng nơi bùn ẩm; ưa ngập nước nông và bóng nhẹ.",
    ),
    (
        "Mù U",
        "Ven sông rạch, vùng đất phèn, bờ biển cát ở đồng bằng Nam Bộ và duyên hải.",
        "Trồng bằng hạt chín; chịu gió bão, đất phèn, đất cát mặn nhẹ và nắng gắt rất tốt.",
    ),
    (
        "Măng Cụt",
        "Vườn cây ăn trái vùng khí hậu nhiệt đới ẩm quanh năm, ít gió mạnh.",
        "Trồng bằng hạt hoặc cây ghép; cây con cần che bóng, ưa đất phù sa giàu hữu cơ ẩm đều.",
    ),
    (
        "Mạch Lạc",
        "Bờ bụi, ven đường, bãi đất trống ẩm vùng đồng bằng nhiệt đới.",
        "Mọc từ hạt hoặc giâm thân; ưa sáng đến bán râm, đất thoát nước.",
    ),
    (
        "Mạch Lạc Đuôi Chuột",
        "Ven đường, bãi cỏ, bờ kênh rạch, đất hoang nhiều ánh sáng.",
        "Phát tán tự nhiên bằng hạt hoặc giâm cành; ưa nắng, chịu hạn khá và ít sâu bệnh.",
    ),
    (
        "Mắc Cỡ",
        "Ven đường, bãi cỏ, bờ ruộng, đất trống nhiều ánh nắng.",
        "Mọc tự nhiên rất mạnh bằng hạt; chịu hạn và đất xấu tốt, ưa sáng hoàn toàn.",
    ),
    (
        "Mọi Lựu",
        "Ven rừng, bờ rào, đất gò vùng đồng bằng và trung du.",
        "Trồng bằng giâm cành hoặc hạt; ưa sáng, đất thịt pha cát thoát nước tốt.",
    ),
    (
        "Nghệ",
        "Vườn nhà, đất bãi bồi, nương rẫy vùng đồng bằng và trung du.",
        "Trồng bằng củ (thân rễ) đầu mùa mưa; ưa đất tơi xốp giàu mùn, thoát nước tốt, sợ úng.",
    ),
    (
        "Ngó Bần Già",
        "Bãi bùn ven sông lớn, cửa sông nước lợ vùng đồng bằng Nam Bộ.",
        "Tái sinh tự nhiên bằng hạt hoặc rễ thở vùng bãi triều; chịu ngập nước lợ thường xuyên.",
    ),
    (
        "Ngũ Trảo Cây",
        "Ven bờ sông rạch, hàng rào, bãi cát ven biển và đồng bằng.",
        "Giâm cành hoặc gieo hạt; ưa nắng, chịu hạn và đất phèn mặn nhẹ rất tốt.",
    ),
    (
        "Ngải Cứu",
        "Vườn nhà, bờ đất cao vùng đồng bằng, trung du và miền núi.",
        "Tách nhánh gốc hoặc giâm cành; ưa đất thịt nhẹ thoát nước, giàu hữu cơ và đủ ẩm.",
    ),
    (
        "Ngải Xanh",
        "Vườn thuốc, bờ đất ẩm râm mát vùng đồng bằng nhiệt đới.",
        "Trồng bằng tách thân rễ hoặc chồi gốc; ưa đất tơi xốp giàu mùn, bóng bán phần.",
    ),
    (
        "Ngọc Anh",
        "Vườn cảnh, công viên, hàng rào vùng nhiệt đới ấm áp.",
        "Giâm cành hoặc chiết cành; ưa sáng đến bán râm, đất tơi xốp thoát nước tốt.",
    ),
    (
        "Nha Đam",
        "Vùng đất cát khô, vườn nhà, chậu cảnh nơi có nhiều ánh nắng.",
        "Tách cây con mọc từ gốc; chịu hạn cực tốt, ưa đất cát pha thoát nước nhanh, sợ úng.",
    ),
    (
        "Nhàu Ta",
        "Bờ ao, ven kênh rạch, vườn cây vùng đồng bằng và ven biển.",
        "Trồng bằng hạt hoặc giâm cành; ưa ẩm, chịu được đất phèn nhẹ và mặn nhẹ, dễ sống.",
    ),
    (
        "Nhãn Lồng",
        "Bờ rào, đất hoang, nương rẫy, ven rừng vùng đồng bằng và trung du.",
        "Phát tán tự nhiên mạnh bằng hạt; cần cây/giàn leo, ưa nắng và đất thoát nước tốt.",
    ),
    (
        "Quao Nước",
        "Ven sông rạch, rừng ngập ngọt hoặc lợ nhẹ vùng đồng bằng Nam Bộ.",
        "Trồng bằng hạt hoặc tách rễ chồi; ưa ẩm cao, chịu ngập triều tốt và ưa sáng.",
    ),
    (
        "Quế Chi",
        "Rừng ẩm nhiệt đới, sườn đồi núi đất sâu giàu mùn và mưa nhiều.",
        "Trồng bằng hạt (ươm bầu có che bóng lúc nhỏ); ưa đất chua nhẹ thoát nước, tránh gió mạnh.",
    ),
    (
        "Quýt",
        "Vườn phù sa ven sông, đất thịt nhẹ vùng đồng bằng và trung du.",
        "Nhân giống bằng ghép hoặc chiết cành; ưa nắng ấm, đất tơi xốp thoát nước tốt, bón hữu cơ đều.",
    ),
    (
        "Quế Ta",
        "Đồi núi thấp đến trung bình vùng nhiệt đới ẩm mưa nhiều.",
        "Gieo hạt trong vườn ươm che bóng nhẹ; ưa đất đỏ hoặc đất thịt sâu thoát nước tốt.",
    ),
    (
        "Rau Diếp Cá",
        "Nơi ẩm ướt, bờ mương, dưới tán cây vườn nhà râm mát.",
        "Tách đoạn thân rễ có rễ đốt; ưa ẩm rất cao, đất bùn tơi giàu hữu cơ và bóng râm.",
    ),
    (
        "Rau Má",
        "Bãi cỏ ẩm, bờ ruộng, ven mương, vườn nhà khắp đồng bằng đến miền núi.",
        "Trồng bằng dây thân bò tách nhánh; ưa đất thịt ẩm giàu mùn, bóng bán phần đến nắng nhẹ.",
    ),
    (
        "Rau Mơ",
        "Hàng rào, bụi rậm, vườn nhà vùng đồng bằng và trung du.",
        "Giâm đoạn dây bánh tẻ rất dễ sống; ưa ẩm vừa, cần giàn/hàng rào leo, chịu bóng nhẹ.",
    ),
    (
        "Rau Ngổ",
        "Ruộng trũng, mương rạch, ao hồ nước ngọt nông vùng đồng bằng.",
        "Giâm đoạn thân nổi hoặc bám bùn; ưa ngập nước nông giàu hữu cơ và nắng vừa.",
    ),
    (
        "Rau Om",
        "Ruộng nước, bờ mương ẩm, bùn lầy vùng đồng bằng Nam Bộ.",
        "Giâm cành ngọn xuống đất bùn ẩm; ưa ẩm ướt thường xuyên, nắng nhẹ đến bán râm.",
    ),
    (
        "Rau Đắng Biển",
        "Ruộng ẩm, ven kênh mương nước ngọt đến lợ nhẹ vùng đồng bằng.",
        "Giâm đoạn thân bò; ưa ẩm ướt hoặc ngập nông, ánh sáng đầy đủ đến bán phần.",
    ),
    (
        "Rau Đắng Đất",
        "Đất ruộng sau thu hoạch, bãi cát ẩm, bờ đất vùng đồng bằng.",
        "Phát tán tự nhiên bằng hạt; ưa đất cát pha ẩm nhẹ đến khô ráo, nắng nhiều.",
    ),
    (
        "Riềng Củ",
        "Vườn nhà, ven rừng, nương rẫy đất tơi xốp vùng đồng bằng và trung du.",
        "Tách củ (thân rễ) có mầm trồng đầu mùa mưa; chịu hạn khá, ưa sáng đến bán râm.",
    ),
    (
        "Râu Bắp",
        "Thu hái từ cây bắp trồng trên ruộng đồng, bãi bồi ven sông nhiều nắng.",
        "Canh tác theo vụ bắp (gieo hạt, chăm sóc đủ ẩm và phân bón đến giai đoạn trổ cờ phun râu).",
    ),
    (
        "Râu Mèo",
        "Vườn thuốc, ven suối, đất ẩm giàu mùn vùng đồng bằng và trung du.",
        "Giâm cành ngọn rất dễ ra rễ; ưa đất thịt nhẹ giàu hữu cơ, đủ ẩm và nắng nhẹ.",
    ),
    (
        "Rễ Tranh",
        "Đồi trọc, bãi hoang, ven đường, đất cát pha nhiều nắng.",
        "Tái sinh cực mạnh bằng thân rễ ngầm; chịu hạn, chịu đất xấu và cháy rừng rất tốt.",
    ),
    (
        "Sa",
        "Dưới tán rừng ẩm, ven khe suối nhiều mùn vùng đồi núi.",
        "Tách thân rễ hoặc gieo hạt; ưa khí hậu ẩm mát, bóng râm tán rừng và đất giàu mùn.",
    ),
    (
        "Sen",
        "Ao hồ, đầm lầy, ruộng trũng nước ngọt có tầng bùn dày.",
        "Trồng bằng ngó sen (thân rễ) hoặc hạt đã mài vỏ; ưa nước tĩnh sâu 0,3–1,2 m và nắng hoàn toàn.",
    ),
    (
        "Sài Lang",
        "Bờ bụi, ven suối, đồi đất ẩm vùng trung du và đồng bằng.",
        "Giâm đoạn dây hoặc hạt; ưa đất tơi xốp thoát nước, cần cây/giàn leo.",
    ),
    (
        "Sâm Nam",
        "Đồi đất cát pha, ven rừng thưa vùng trung du và đồng bằng.",
        "Trồng bằng hạt hoặc hom thân; ưa nắng nhẹ, đất sâu tơi xốp thoát nước tuyệt đối.",
    ),
    (
        "Sâm Đại Hành",
        "Vườn nhà, đất cát pha, ruộng cao thoát nước vùng nhiệt đới.",
        "Trồng bằng củ hành giống; ưa nắng hoàn toàn, đất tơi xốp nhiều cát pha, không chịu úng.",
    ),
    (
        "Sầu Đâu",
        "Vùng đất khô hạn, ven đường, gò đồi cát vùng đồng bằng và bán khô hạn.",
        "Trồng bằng hạt hoặc chồi rễ; chịu hạn và nắng nóng cực tốt, phát triển khỏe đất thoát nước.",
    ),
    (
        "Sứ Trắng",
        "Sân đình, công viên, vườn nhà nơi đất cao ráo nhiều ánh sáng.",
        "Giâm cành già (để ráo nhựa 1–2 ngày trước khi trồng); chịu hạn tốt, sợ ngập úng.",
    ),
    (
        "Thuốc Vòi",
        "Bãi đất trống, ven đường, ruộng khô vùng đồng bằng nhiều nắng.",
        "Mọc tự nhiên mạnh bằng hạt; ưa sáng hoàn toàn, đất ẩm vừa đến khô ráo.",
    ),
    (
        "Thuốc Vũ",
        "Vườn nhà, bờ bụi, ven rừng vùng đồng bằng và trung du.",
        "Giâm cành hoặc gieo hạt; ưa ẩm vừa, đất tơi xốp thoát nước tốt.",
    ),
    (
        "Thù Lù",
        "Nương rẫy, ven đường, đất trống giàu mùn vùng đồng bằng và trung du.",
        "Mọc tự nhiên hoặc gieo hạt; ưa sáng, đất tơi xốp ẩm vừa, vòng đời ngắn.",
    ),
    (
        "Tiêu",
        "Vùng đất đỏ bazan, đất thịt nhẹ thoát nước tốt ở Đông Nam Bộ và Tây Nguyên.",
        "Giâm dây lươn hoặc dây thân; cần trụ sống/trụ chết, bóng nhẹ lúc nhỏ, thoát nước tuyệt đối.",
    ),
    (
        "Tra Nhớt",
        "Ven sông rạch nước lợ, bờ biển, rừng ngập mặn vùng duyên hải và Nam Bộ.",
        "Giâm cành hoặc gieo hạt; chịu mặn, chịu gió biển và ngập triều rất tốt.",
    ),
    (
        "Trang Trắng",
        "Vườn nhà, công viên, hàng rào vùng đồng bằng nhiệt đới.",
        "Giâm cành hoặc chiết cành; ưa nắng đến bán râm, đất hơi chua giàu hữu cơ thoát nước.",
    ),
    (
        "Trinh Nữ Hoàng Cung",
        "Vườn thuốc, bờ đất cao, công viên vùng đồng bằng nhiều nắng.",
        "Trồng bằng tách củ con từ gốc mẹ; ưa đất thịt pha cát giàu hữu cơ, đủ ẩm và thoát nước.",
    ),
    (
        "Trung Quân",
        "Ven rừng thứ sinh, đồi đất ẩm, bờ rạch vùng trung du và Nam Bộ.",
        "Trồng bằng hạt hoặc đoạn thân; ưa nắng đến bán râm, cần cây đỡ để leo.",
    ),
    (
        "Trắc Bá Diệp",
        "Vườn cảnh, chùa chiền, vùng đồi núi đất đá vôi thoáng mát.",
        "Gieo hạt hoặc giâm cành; chịu hạn và nắng tốt, ưa đất thoát nước hoàn toàn.",
    ),
    (
        "Tu Hú",
        "Ven rừng, bờ rào, vườn tạp vùng đồng bằng và trung du.",
        "Giâm cành hoặc gieo hạt; ưa sáng, dễ thích nghi nhiều loại đất thoát nước.",
    ),
    (
        "Tía Tô",
        "Vườn rau, ruộng màu vùng đồng bằng và trung du.",
        "Gieo hạt trực tiếp; ưa đất thịt nhẹ giàu mùn, ẩm đều, nắng nhẹ đến toàn phần.",
    ),
    (
        "Tầm Gửi",
        "Sống bán ký sinh trên cành cây gỗ (dâu, bưởi, mít, chanh...) ở vườn và rừng.",
        "Hạt bám lên vỏ cành cây chủ nhờ chim phát tán; cần cây chủ khỏe và độ ẩm vừa phải.",
    ),
    (
        "Tắc",
        "Vườn cây ăn trái, chậu cảnh vùng đồng bằng nhiều ánh sáng.",
        "Chiết cành hoặc ghép mắt; ưa đất tơi xốp giàu hữu cơ, thoát nước tốt, tưới đủ ẩm.",
    ),
    (
        "Từ Bi",
        "Ven đường, đồi cây bụi, bờ sông rạch vùng đồng bằng và trung du.",
        "Trồng bằng hạt hoặc tách gốc; ưa sáng, chịu hạn tốt, phát triển khỏe trên đất thoát nước.",
    ),
    (
        "Vang",
        "Rừng thưa, đồi núi thấp, hàng rào vùng nhiệt đới ấm.",
        "Trồng bằng hạt (xử lý ngâm nước ấm); ưa nắng, đất đồi thoát nước tốt, chịu hạn khá.",
    ),
    (
        "Vông Nem",
        "Bờ rào, ven sông rạch, hàng rào vùng đồng bằng nhiều ánh nắng.",
        "Giâm cành lớn rất dễ sống; ưa đất ẩm thoát nước, chịu nắng gió tốt.",
    ),
    (
        "Vạn Thọ",
        "Vườn hoa, đồng ruộng cao ráo vùng đồng bằng nhiều ánh sáng.",
        "Gieo hạt hoặc giâm ngọn; ưa nắng hoàn toàn, đất tơi xốp giàu phân hữu cơ, tránh úng.",
    ),
    (
        "Xích Đồng Nam",
        "Ven rừng, bờ bụi, hàng rào, bãi hoang vùng đồng bằng và trung du.",
        "Tách chồi rễ hoặc gieo hạt; ưa ẩm vừa, bóng bán phần đến nắng nhẹ, đất giàu mùn.",
    ),
    (
        "Xương Khô",
        "Hàng rào, bãi cát ven biển, vườn cảnh nơi khô ráo nhiều nắng.",
        "Giâm đoạn thân (để khô nhựa 1–2 ngày); chịu hạn rất giỏi, đất cát thoát nước tuyệt đối.",
    ),
    (
        "Xạ Can",
        "Bãi đất trống, vườn nhà, sườn đồi vùng đồng bằng và trung du.",
        "Tách thân rễ hoặc gieo hạt; ưa nắng, đất thịt nhẹ thoát nước tốt, chịu hạn khá.",
    ),
    (
        "Xạ Đen",
        "Ven rừng núi, đồi cây bụi vùng trung du và miền núi phía Bắc/Trung.",
        "Giâm cành hoặc gieo hạt; ưa đất đồi giàu mùn thoát nước, cần giàn/cọc đỡ nhẹ.",
    ),
    (
        "É Tía",
        "Vườn rau, bãi đất cao, nương rẫy vùng đồng bằng nhiều nắng.",
        "Gieo hạt trực tiếp; ưa sáng hoàn toàn, đất tơi xốp ẩm vừa, chịu hạn nhẹ.",
    ),
    (
        "Ích Mẫu",
        "Bãi sông, ven đường, ruộng màu vùng đồng bằng và trung du.",
        "Gieo hạt đầu vụ; ưa đất thịt nhẹ thoát nước tốt, đủ ẩm và ánh sáng đầy đủ.",
    ),
    (
        "Ích Mẫu Rừng",
        "Ven rừng, bờ suối, bụi rậm vùng trung du và miền núi thấp.",
        "Trồng bằng hạt hoặc tách gốc; ưa đất ẩm giàu mùn, ánh sáng bán phần.",
    ),
    (
        "Ô Rô",
        "Ven kênh rạch nước lợ, rừng ngập mặn vùng đồng bằng ven biển.",
        "Tái sinh bằng hạt hoặc giâm đoạn thân; chịu đất bùn ngập triều và độ mặn cao rất tốt.",
    ),
    (
        "Đinh Lăng",
        "Vườn nhà, đình chùa, vùng đất bãi cao ráo ở khắp các tỉnh.",
        "Giâm cành bánh tẻ; ưa đất thịt nhẹ tơi xốp, thoát nước tốt, nắng nhẹ đến vừa, sợ úng.",
    ),
    (
        "Điệp Cúng",
        "Vườn cảnh, công viên, hàng rào vùng nhiệt đới nhiều nắng.",
        "Gieo hạt hoặc giâm cành; ưa sáng hoàn toàn, chịu hạn tốt, đất thoát nước nhanh.",
    ),
    (
        "Đậu Săng",
        "Nương rẫy, bờ đê, bãi đất trống vùng đồi và đồng bằng nhiều nắng.",
        "Gieo hạt trực tiếp; chịu hạn cực giỏi, cải tạo đất nghèo nhờ nốt sần cố định đạm.",
    ),
]


def strip_diacritics(text: str) -> str:
    """Loại bỏ dấu tiếng Việt nhưng giữ nguyên chữ Đ/đ -> D/d."""
    if not text:
        return ""
    text = text.replace("đ", "d").replace("Đ", "D")
    normalized = unicodedata.normalize("NFD", text)
    return "".join(ch for ch in normalized if unicodedata.category(ch) != "Mn")


def has_vi_diacritics(text: str) -> bool:
    """Kiểm tra chuỗi có chứa ký tự tiếng Việt có dấu hay không."""
    if not text:
        return False
    return strip_diacritics(text) != text


def norm_key(text: str) -> str:
    """Khóa chuẩn hóa không dấu, thường hóa, gom khoảng trắng và bỏ ký tự đặc biệt."""
    if not text:
        return ""
    s = strip_diacritics(text).lower()
    s = re.sub(r"[^a-z0-9\s]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


SPECIES_METADATA_BY_NORM: Dict[str, Dict[str, str]] = {
    norm_key(name): {
        "ten_chinh": name,
        "sinh_canh": habitat,
        "dieu_kien_canh_tac": cultivation,
    }
    for name, habitat, cultivation in SPECIES_REFERENCE_RAW
}

# Bổ sung bí danh không dấu phổ biến nếu có biến thể chính tả nhẹ
SPECIES_ALIAS_NORM: Dict[str, str] = {
    "hau phac": "hau phat",
    "luoi dong": "lu dong",
    "cut qua la nho": "cut qua la nho",
    "co cut heo": "co cuc heo",
    "ngo ban": "ngo ban gia",
    "day trang": "day trang",
    "la day": "la day",
}


def slugify(text: str, fallback: str = "cay-thuoc") -> str:
    """Tạo slug ASCII không dấu phục vụ id và thư mục ảnh."""
    if not text:
        return fallback
    s = strip_diacritics(text).lower()
    s = re.sub(r"[^a-z0-9]+", "-", s).strip("-")
    return s or fallback


def title_case_vi(text: str) -> str:
    """Định dạng chữ hoa đầu từ tiếng Việt tự nhiên (so sánh từ phụ có dấu chính xác)."""
    cleaned = re.sub(r"\s+", " ", (text or "").strip())
    if not cleaned:
        return ""
    words = cleaned.split(" ")
    out_words: List[str] = []
    minor_words = {"và", "hay", "hoặc", "của", "ở", "trên", "dưới", "trong"}
    for idx, w in enumerate(words):
        if not w:
            continue
        if re.fullmatch(r"[IVXLCDM]{1,4}", w):
            out_words.append(w)
            continue
        low = w.lower()
        if idx > 0 and low in minor_words:
            out_words.append(low)
        else:
            out_words.append(low[0].upper() + low[1:])
    return " ".join(out_words)


def map_label_to_key(label_text: str) -> Optional[str]:
    """Ánh xạ chuỗi nhãn sang khóa trường chuẩn hóa hoặc 'bai_tho'."""
    s = re.sub(r"^\*?\s*", "", (label_text or "").strip())
    s = re.sub(r"\s*[:：\-–]+\s*$", "", s)
    if re.match(r"^(?:bài\s*thơ|thơ\s*ca|thơ\s*dược\s*liệu)$", s, re.IGNORECASE):
        return "bai_tho"
    for key, pat in LABEL_PATTERNS:
        if pat.match(s + ":"):
            return key
    return None


def split_inline_labels(text: str) -> List[Tuple[Optional[str], str]]:
    """
    Tách một đoạn/dòng có thể chứa nhiều nhãn liền nhau thành danh sách
    các cặp (field_key_hoac_bai_tho_hoac_None, noi_dung_sau_nhan).
    """
    cleaned = clean_glued_and_punct(text)
    if not cleaned:
        return []

    if EXACT_STANDALONE_LABEL_RE.match(cleaned):
        mapped_single = map_label_to_key(cleaned)
        if mapped_single:
            return [(mapped_single, "")]

    matches = list(INLINE_LABEL_SPLIT_RE.finditer(cleaned))
    if not matches:
        return [(None, cleaned)]

    segments: List[Tuple[Optional[str], str]] = []
    first_start = matches[0].start()
    if first_start > 0:
        prefix = cleaned[:first_start].strip(" ,;-")
        if prefix:
            segments.append((None, prefix))

    for idx, m in enumerate(matches):
        label_raw = m.group(0).strip()
        start_val = m.end()
        end_val = matches[idx + 1].start() if idx + 1 < len(matches) else len(cleaned)
        val = cleaned[start_val:end_val].strip(" ,;-")
        mapped = map_label_to_key(label_raw)
        segments.append((mapped, val))

    return segments


# ==============================================================================
# TẦNG 2: VỆ SINH VĂN BẢN & KHỬ TRÙNG
# ==============================================================================

def clean_glued_and_punct(text: str) -> str:
    """
    Sửa chữ dính liền kiểu aB -> a B, tách sau dấu câu khi dính từ tiếp theo
    (tránh phá vỡ số thập phân 1,5), và chuẩn hóa khoảng trắng.
    """
    if not text:
        return ""
    s = text.replace("\u00a0", " ")
    s = re.sub(r"[ \t]+", " ", s)

    s = re.sub(rf"([{VI_LOWER}])([{VI_UPPER}])", r"\1 \2", s)
    s = re.sub(rf"([{VI_UPPER}]{{2,}})([{VI_UPPER}][{VI_LOWER}])", r"\1 \2", s)
    s = re.sub(r"([;!?\)\]])([^\s,.;:!?\)\]'\"])", r"\1 \2", s)
    s = re.sub(r"(?<!\d),([^\s,.;:!?\)\]'\"])", r", \1", s)
    s = re.sub(rf"(\d),([{VI_LOWER}{VI_UPPER}])", r"\1, \2", s)
    s = re.sub(rf"\.([{VI_UPPER}])", r". \1", s)
    s = re.sub(r"\s+([,.;:!?\)])", r"\1", s)
    s = re.sub(r"([\(\[])\s+", r"\1", s)
    s = re.sub(r"[ \t]{2,}", " ", s)
    return s.strip()


def _collapse_consecutive_token_repeats(text: str) -> str:
    """
    Khử lặp cụm nhiều từ liên tiếp dựa trên khóa chuẩn hóa không dấu (ví dụ:
    'Rauvolfia tetraphylla L Rauvolfia tetraphylla L' -> 'Rauvolfia tetraphylla L',
    'rễ, cây, lá rễ, cây, lá' -> 'rễ, cây, lá').
    Không tác động vào danh pháp kép dạng 'Cajanus cajan' (k=1) hay từ láy đơn 2 âm tiết giống nhau.
    """
    if not text:
        return ""
    tokens = text.split(" ")
    tokens = [t for t in tokens if t]
    if len(tokens) < 4:
        return text

    changed = True
    while changed:
        changed = False
        n = len(tokens)
        norms = [norm_key(t) for t in tokens]
        max_k = n // 2
        for k in range(max_k, 1, -1):
            i = 0
            while i + 2 * k <= len(tokens):
                left = norms[i : i + k]
                right = norms[i + k : i + 2 * k]
                if all(left) and left == right:
                    # Tránh xóa nhầm trường hợp cả 2 từ trong cụm đều giống hệt nhau (kiểu láy)
                    if k == 2 and left[0] == left[1]:
                        i += 1
                        continue
                    # Giữ cụm có dấu câu đầy đủ hơn nếu một bên có dấu chấm/phẩy cuối
                    left_raw = " ".join(tokens[i : i + k])
                    right_raw = " ".join(tokens[i + k : i + 2 * k])
                    if len(right_raw) > len(left_raw) and right_raw.endswith(".") and not left_raw.endswith((".", ",")):
                        del tokens[i : i + k]
                    else:
                        del tokens[i + k : i + 2 * k]
                    changed = True
                    break
                i += 1
            if changed:
                break

    res = " ".join(tokens).strip()
    # Dọn dấu phẩy dư thừa ở cuối nếu phần lặp phía sau bị cắt bỏ
    res = re.sub(r",\s*$", "", res)
    return res


def collapse_repeated_caps_and_phrases(text: str, check_token_repeats: bool = True) -> str:
    """
    Loại bỏ các cụm chữ viết hoa lặp liên tiếp, cụm từ lặp liên tiếp hoặc câu lặp.
    """
    if not text:
        return ""
    s = clean_glued_and_punct(text)

    s = re.sub(
        rf"\b((?:[{VI_UPPER}0-9]+\s+){{1,6}}[{VI_UPPER}0-9]+)(?:\s+\1)+\b",
        r"\1",
        s,
    )
    s = re.sub(rf"\b([{VI_UPPER}]{{2,}})(?:\s+\1)+\b", r"\1", s)

    if check_token_repeats:
        s = _collapse_consecutive_token_repeats(s)

    parts = re.split(r"(?<=[.!?])\s+", s)
    if len(parts) >= 2:
        dedup_parts: List[str] = []
        for p in parts:
            if dedup_parts and norm_key(dedup_parts[-1]) == norm_key(p):
                continue
            dedup_parts.append(p)
        s = " ".join(dedup_parts)

    return s.strip()


def split_into_clean_clauses(text: str) -> List[str]:
    """Tách chuỗi thành các vế/câu nhỏ để kiểm tra trùng lặp mệnh đề."""
    if not text:
        return []
    raw_clauses = re.split(r"\s*(?:;|[.!?]+(?:\s+|$))\s*", text.strip())
    return [c.strip(" ,;:-") for c in raw_clauses if c.strip(" ,;:-")]


def dedup_clauses_strong(text: str) -> str:
    """
    Khử trùng lặp vế câu/mệnh đề dựa trên chuỗi chuẩn hóa không dấu:
    - Chỉ loại bỏ khi trùng hoàn toàn hoặc một vế dài chứa trọn vế kia theo ranh giới từ.
    - Nếu không có vế nào bị loại/thay thế, giữ nguyên văn bản gốc.
    """
    if not text:
        return ""
    s = collapse_repeated_caps_and_phrases(text)
    clauses = split_into_clean_clauses(s)
    if len(clauses) <= 1:
        return s

    kept: List[str] = []
    kept_norms: List[str] = []
    changed = False

    for clause in clauses:
        nk = norm_key(clause)
        if not nk:
            changed = True
            continue
        skip = False
        replaced_idx: Optional[int] = None

        for idx, prev_nk in enumerate(kept_norms):
            if nk == prev_nk:
                skip = True
                break
            if len(nk) >= 12 and re.search(rf"(?<![a-z0-9]){re.escape(nk)}(?![a-z0-9])", prev_nk):
                skip = True
                break
            if (
                len(prev_nk) >= 12
                and re.search(rf"(?<![a-z0-9]){re.escape(prev_nk)}(?![a-z0-9])", nk)
                and len(nk) > len(prev_nk)
            ):
                replaced_idx = idx
                break

        if skip:
            changed = True
            continue
        if replaced_idx is not None:
            kept[replaced_idx] = clause
            kept_norms[replaced_idx] = nk
            changed = True
        else:
            kept.append(clause)
            kept_norms.append(nk)

    if not changed:
        return s
    if not kept:
        return s

    if ";" in s and "." not in s:
        return "; ".join(kept)
    return ". ".join(kept) + ("." if s.endswith(".") else "")


def dedup_comma_list_items(text: str) -> str:
    """
    Khử trùng các mục lặp trong danh sách ngắn phân tách bằng dấu phẩy/chấm phẩy
    (ví dụ cho bộ phận dùng, tính vị quy kinh, tên khác).
    """
    if not text or "," not in text:
        return text
    # Nếu có nhiều câu dài tách bằng dấu chấm thì chỉ chạy dedup_clauses_strong
    if "." in text and not re.search(r"\.\s*$", text):
        return text

    trailing_dot = text.endswith(".")
    body = text[:-1].strip() if trailing_dot else text

    # Tách theo dấu chấm phẩy trước, trong mỗi đoạn tách theo dấu phẩy
    semi_parts = [sp.strip() for sp in body.split(";") if sp.strip()]
    seen_global: Set[str] = set()
    cleaned_semi_parts: List[str] = []
    changed = False

    for sp in semi_parts:
        # Không tách nếu dấu phẩy nằm trong ngoặc đơn
        items: List[str] = []
        buf: List[str] = []
        depth = 0
        for ch in sp:
            if ch in "([":
                depth += 1
            elif ch in ")]" and depth > 0:
                depth -= 1
            if ch == "," and depth == 0:
                items.append("".join(buf).strip())
                buf = []
            else:
                buf.append(ch)
        if buf:
            items.append("".join(buf).strip())

        kept_items: List[str] = []
        for it in items:
            if not it:
                changed = True
                continue
            nk = norm_key(it)
            if nk and nk in seen_global:
                changed = True
                continue
            if nk:
                seen_global.add(nk)
            kept_items.append(it)

        if kept_items:
            cleaned_semi_parts.append(", ".join(kept_items))

    if not changed:
        return text
    out = "; ".join(cleaned_semi_parts)
    if trailing_dot and out and not out.endswith("."):
        out += "."
    return out


def join_wrapped_lines(lines: List[str]) -> str:
    """
    Nối các dòng bọc của cùng một trường thành đoạn văn liền mạch,
    khử dòng lặp liên tiếp, gạch nối ngắt từ Latin và trùng lặp mệnh đề.
    """
    if not lines:
        return ""
    merged = ""
    prev_norm = ""
    for raw_line in lines:
        line = clean_glued_and_punct(raw_line)
        if not line:
            continue
        line_nk = norm_key(line)
        if prev_norm and line_nk == prev_norm:
            continue
        prev_norm = line_nk

        if not merged:
            merged = line
            continue

        if re.search(r"[A-Za-z]-$", merged) and re.match(r"^[a-z]", line):
            merged = merged[:-1] + line
        elif re.match(r"^[-•*+]\s+", line) and not merged.endswith((".", "!", "?", ";", ":")):
            merged = merged + "; " + line
        else:
            merged = merged + " " + line

    merged = collapse_repeated_caps_and_phrases(merged)
    return dedup_clauses_strong(merged)


# ==============================================================================
# TẦNG 3: TRÍCH XUẤT XML DOCX, CHUYỂN ĐỔI & KHỬ TRÙNG HÌNH ẢNH
# ==============================================================================

def posix_norm_path(p: str) -> str:
    """Chuẩn hóa đường dẫn POSIX kiểu word/../word/media/x.png -> word/media/x.png."""
    parts: List[str] = []
    for token in p.split("/"):
        if token in ("", "."):
            continue
        if token == "..":
            if parts:
                parts.pop()
        else:
            parts.append(token)
    return "/".join(parts)


def classify_text_color(color_val: Optional[str]) -> str:
    """
    Phân loại màu chữ:
    - 'green': xanh lá đặc trưng (thơ)
    - 'blue': xanh dương đặc trưng
    - 'other': đen/đỏ/mặc định/khác
    """
    if not color_val:
        return "other"
    hex_str = color_val.strip().lstrip("#").upper()
    if hex_str in {"AUTO", "WINDOWTEXT", ""}:
        return "other"
    if len(hex_str) != 6 or not re.fullmatch(r"[0-9A-F]{6}", hex_str):
        return "other"
    r = int(hex_str[0:2], 16)
    g = int(hex_str[2:4], 16)
    b = int(hex_str[4:6], 16)

    if (g - r >= 25) and (g - b >= 15) and g >= 85:
        return "green"
    if (b - r >= 30) and b >= 95:
        return "blue"
    return "other"


def _is_italic_from_pr(pr_elem: Optional[ET.Element]) -> Optional[bool]:
    """Đọc trạng thái nghiêng <w:i> trong pPr/rPr."""
    if pr_elem is None:
        return None
    i_elem = pr_elem.find(f"{{{W_NS}}}i")
    if i_elem is None:
        return None
    val = (i_elem.attrib.get(f"{{{W_NS}}}val") or "true").strip().lower()
    return val not in {"0", "false", "off"}


def _color_from_pr(pr_elem: Optional[ET.Element]) -> Optional[str]:
    """Đọc mã màu <w:color> trong pPr/rPr."""
    if pr_elem is None:
        return None
    c_elem = pr_elem.find(f"{{{W_NS}}}color")
    if c_elem is None:
        return None
    return c_elem.attrib.get(f"{{{W_NS}}}val")


def _extract_images_from_run_node(
    node: ET.Element,
    part_rels: Dict[str, str],
    zf: zipfile.ZipFile,
    namelist_set: Set[str],
    out_images: List[Tuple[str, bytes, str]],
    seen_media_targets: Set[str],
    part_type: str,
) -> None:
    """
    Trích xuất ảnh từ <w:drawing>, <w:pict>, <w:object> hoặc <mc:AlternateContent>,
    ưu tiên <mc:Choice> để tránh lấy trùng ảnh fallback.
    """
    for child in node:
        tag = child.tag
        if tag == f"{{{MC_NS}}}AlternateContent":
            choice = child.find(f"{{{MC_NS}}}Choice")
            if choice is not None:
                _extract_images_from_run_node(
                    choice, part_rels, zf, namelist_set, out_images, seen_media_targets, part_type
                )
            else:
                fb = child.find(f"{{{MC_NS}}}Fallback")
                if fb is not None:
                    _extract_images_from_run_node(
                        fb, part_rels, zf, namelist_set, out_images, seen_media_targets, part_type
                    )
        elif tag == f"{{{W_NS}}}drawing":
            for blip in child.findall(f".//{{{A_NS}}}blip"):
                embed_id = blip.attrib.get(f"{{{R_NS}}}embed", "") or blip.attrib.get(f"{{{R_NS}}}link", "")
                target = part_rels.get(embed_id, "")
                if target and target in namelist_set and Path(target).suffix.lower() in IMAGE_EXTENSIONS:
                    out_images.append((target, zf.read(target), part_type))
                    seen_media_targets.add(target)
        elif tag in (f"{{{W_NS}}}pict", f"{{{W_NS}}}object"):
            for im_data in child.findall(f".//{{{V_NS}}}imagedata"):
                rel_id = (
                    im_data.attrib.get(f"{{{R_NS}}}id", "")
                    or im_data.attrib.get(f"{{{O_NS}}}relid", "")
                )
                target = part_rels.get(rel_id, "")
                if target and target in namelist_set and Path(target).suffix.lower() in IMAGE_EXTENSIONS:
                    out_images.append((target, zf.read(target), part_type))
                    seen_media_targets.add(target)


def _iter_txbx_contents_respecting_mc(elem: ET.Element) -> List[ET.Element]:
    """
    Tìm <w:txbxContent> bên trong một paragraph nhưng tôn trọng <mc:AlternateContent>,
    tránh đọc trùng văn bản từ cả <mc:Choice> và <mc:Fallback>.
    """
    found: List[ET.Element] = []
    for child in elem:
        tag = child.tag
        if tag == f"{{{MC_NS}}}AlternateContent":
            choice = child.find(f"{{{MC_NS}}}Choice")
            if choice is not None:
                found.extend(_iter_txbx_contents_respecting_mc(choice))
            else:
                fb = child.find(f"{{{MC_NS}}}Fallback")
                if fb is not None:
                    found.extend(_iter_txbx_contents_respecting_mc(fb))
        elif tag == f"{{{W_NS}}}txbxContent":
            found.append(child)
        else:
            found.extend(_iter_txbx_contents_respecting_mc(child))
    return found


def _iter_paragraphs_in_order(
    elem: ET.Element,
    visited_p: Set[int],
) -> List[ET.Element]:
    """
    Duyệt cây XML theo thứ tự tài liệu qua đoạn văn <w:p>, bảng <w:tbl>/<w:tc>,
    khối <w:sdt>, <w:ins>, <mc:AlternateContent>, và hộp văn bản <w:txbxContent>.
    """
    result: List[ET.Element] = []
    for child in elem:
        tag = child.tag
        if tag == f"{{{MC_NS}}}AlternateContent":
            choice = child.find(f"{{{MC_NS}}}Choice")
            if choice is not None:
                result.extend(_iter_paragraphs_in_order(choice, visited_p))
            else:
                fb = child.find(f"{{{MC_NS}}}Fallback")
                if fb is not None:
                    result.extend(_iter_paragraphs_in_order(fb, visited_p))
        elif tag == f"{{{W_NS}}}p":
            pid = id(child)
            if pid not in visited_p:
                visited_p.add(pid)
                result.append(child)
            for txbx in _iter_txbx_contents_respecting_mc(child):
                result.extend(_iter_paragraphs_in_order(txbx, visited_p))
        else:
            result.extend(_iter_paragraphs_in_order(child, visited_p))
    return result


def _collect_runs_in_paragraph(node: ET.Element) -> List[ET.Element]:
    """Thu thập <w:r> trực tiếp hoặc qua hyperlink/sdt/ins bên trong <w:p> (không chui vào txbxContent)."""
    runs: List[ET.Element] = []
    for child in node:
        tag = child.tag
        if tag == f"{{{W_NS}}}txbxContent":
            continue
        if tag == f"{{{MC_NS}}}AlternateContent":
            choice = child.find(f"{{{MC_NS}}}Choice")
            if choice is not None:
                runs.extend(_collect_runs_in_paragraph(choice))
            else:
                fb = child.find(f"{{{MC_NS}}}Fallback")
                if fb is not None:
                    runs.extend(_collect_runs_in_paragraph(fb))
        elif tag == f"{{{W_NS}}}r":
            runs.append(child)
        elif tag in {
            f"{{{W_NS}}}hyperlink",
            f"{{{W_NS}}}ins",
            f"{{{W_NS}}}sdt",
            f"{{{W_NS}}}sdtContent",
            f"{{{W_NS}}}smartTag",
        }:
            runs.extend(_collect_runs_in_paragraph(child))
    return runs


def extract_docx_blocks_and_images(
    docx_path: Path,
) -> Tuple[List[Dict[str, Any]], List[Tuple[str, bytes, str]]]:
    """
    Đọc trực tiếp XML trong gói .docx (document*.xml, header*.xml, footer*.xml)
    để thu thập các dòng văn bản (kèm màu sắc, in nghiêng, loại phần XML)
    và danh sách ảnh nhúng kèm nguồn phần XML.
    """
    blocks: List[Dict[str, Any]] = []
    embedded_images: List[Tuple[str, bytes, str]] = []
    seen_media_targets: Set[str] = set()

    with zipfile.ZipFile(docx_path, "r") as zf:
        namelist_set = set(zf.namelist())
        xml_parts = [
            name
            for name in namelist_set
            if name.startswith("word/")
            and name.endswith(".xml")
            and (
                re.match(r"^word/document\d*\.xml$", name)
                or re.match(r"^word/header\d*\.xml$", name)
                or re.match(r"^word/footer\d*\.xml$", name)
            )
        ]
        xml_parts.sort(
            key=lambda n: (
                0 if n.startswith("word/document") else (1 if "header" in n else 2),
                n,
            )
        )

        rels_map: Dict[str, Dict[str, str]] = {}
        for part in xml_parts:
            part_path = Path(part)
            part_dir = part_path.parent.as_posix()
            rels_path = f"{part_dir}/_rels/{part_path.name}.rels"
            mapping: Dict[str, str] = {}
            if rels_path in namelist_set:
                try:
                    rels_root = ET.fromstring(zf.read(rels_path))
                    for rel in rels_root:
                        rid = rel.attrib.get("Id", "")
                        target = rel.attrib.get("Target", "")
                        if rid and target:
                            if target.startswith("/"):
                                resolved = posix_norm_path(target.lstrip("/"))
                            else:
                                resolved = posix_norm_path(f"{part_dir}/{target}")
                            mapping[rid] = resolved
                except ET.ParseError:
                    pass
            rels_map[part] = mapping

        for part in xml_parts:
            try:
                root = ET.fromstring(zf.read(part))
            except ET.ParseError:
                continue

            part_type = (
                "document"
                if Path(part).name.startswith("document")
                else ("header" if "header" in Path(part).name else "footer")
            )
            part_rels = rels_map.get(part, {})
            visited_p: Set[int] = set()

            for p_elem in _iter_paragraphs_in_order(root, visited_p):
                p_pr = p_elem.find(f"{{{W_NS}}}pPr")
                p_rpr = p_pr.find(f"{{{W_NS}}}rPr") if p_pr is not None else None
                p_color = _color_from_pr(p_pr) or _color_from_pr(p_rpr)
                p_italic = _is_italic_from_pr(p_rpr) or False

                current_line_parts: List[str] = []
                line_color_votes: Dict[str, int] = {"green": 0, "blue": 0, "other": 0}
                line_italic_chars = 0
                line_total_chars = 0
                lines_meta: List[Tuple[str, str, bool]] = []

                def flush_line() -> None:
                    nonlocal current_line_parts, line_color_votes, line_italic_chars, line_total_chars
                    line_txt = "".join(current_line_parts).strip()
                    if line_txt:
                        if line_color_votes["green"] > 0 and line_color_votes["green"] >= line_color_votes["blue"]:
                            dom_color = "green"
                        elif line_color_votes["blue"] > 0:
                            dom_color = "blue"
                        else:
                            dom_color = "other"
                        dom_italic = line_total_chars > 0 and (line_italic_chars * 2 >= line_total_chars)
                        lines_meta.append((line_txt, dom_color, dom_italic))
                    current_line_parts = []
                    line_color_votes = {"green": 0, "blue": 0, "other": 0}
                    line_italic_chars = 0
                    line_total_chars = 0

                for r_elem in _collect_runs_in_paragraph(p_elem):
                    r_pr = r_elem.find(f"{{{W_NS}}}rPr")
                    r_color = _color_from_pr(r_pr) or p_color
                    r_color_kind = classify_text_color(r_color)
                    r_italic_opt = _is_italic_from_pr(r_pr)
                    r_italic = p_italic if r_italic_opt is None else r_italic_opt

                    _extract_images_from_run_node(
                        r_elem, part_rels, zf, namelist_set, embedded_images, seen_media_targets, part_type
                    )

                    for r_child in r_elem:
                        r_tag = r_child.tag
                        if r_tag == f"{{{W_NS}}}t":
                            txt = r_child.text or ""
                            if txt:
                                current_line_parts.append(txt)
                                n_chars = len(txt.strip())
                                if n_chars > 0:
                                    line_color_votes[r_color_kind] += n_chars
                                    line_total_chars += n_chars
                                    if r_italic:
                                        line_italic_chars += n_chars
                        elif r_tag == f"{{{W_NS}}}tab":
                            current_line_parts.append(" ")
                        elif r_tag in (f"{{{W_NS}}}br", f"{{{W_NS}}}cr"):
                            flush_line()

                flush_line()
                for l_txt, l_col, l_ital in lines_meta:
                    blocks.append(
                        {
                            "text": l_txt,
                            "color_kind": l_col,
                            "italic": l_ital,
                            "part_type": part_type,
                        }
                    )

        # Thu thập ảnh còn lại trong word/media/ chưa được trỏ qua drawing/pict/object
        for z_name in sorted(namelist_set):
            if z_name.startswith("word/media/") and z_name not in seen_media_targets:
                if Path(z_name).suffix.lower() in IMAGE_EXTENSIONS:
                    embedded_images.append((z_name, zf.read(z_name), "media"))

    return blocks, embedded_images


def convert_metafile_to_png(raw_bytes: bytes, ext: str) -> Optional[bytes]:
    """
    Chuyển đổi ảnh WMF/EMF sang PNG:
    1. Thử Pillow.
    2. Thử PowerShell System.Drawing trên Windows (dùng EncodedCommand UTF-16LE và Bitmap fallback).
    3. Thử LibreOffice / soffice nếu có.
    """
    if not raw_bytes:
        return None

    tmp_dir = DATA_DIR / ".tmp_meta"
    tmp_dir.mkdir(parents=True, exist_ok=True)
    digest = hashlib.md5(raw_bytes).hexdigest()
    in_file = tmp_dir / f"in_{digest}{ext}"
    out_file = tmp_dir / f"out_{digest}.png"
    in_file.write_bytes(raw_bytes)

    try:
        if Image is not None:
            try:
                with Image.open(io.BytesIO(raw_bytes)) as im:
                    buf = io.BytesIO()
                    im.convert("RGBA").save(buf, format="PNG")
                    return buf.getvalue()
            except Exception:
                pass

        if sys.platform.startswith("win"):
            in_escaped = str(in_file).replace("'", "''")
            out_escaped = str(out_file).replace("'", "''")
            ps_script = (
                "Add-Type -AssemblyName System.Drawing; "
                f"$img = [System.Drawing.Image]::FromFile('{in_escaped}'); "
                "try { "
                f"  $img.Save('{out_escaped}', [System.Drawing.Imaging.ImageFormat]::Png) "
                "} catch { "
                "  $w = [Math]::Max(1, $img.Width); $h = [Math]::Max(1, $img.Height); "
                "  $bmp = New-Object System.Drawing.Bitmap($w, $h); "
                "  $g = [System.Drawing.Graphics]::FromImage($bmp); "
                "  $g.Clear([System.Drawing.Color]::White); "
                "  $g.DrawImage($img, 0, 0, $w, $h); "
                f"  $bmp.Save('{out_escaped}', [System.Drawing.Imaging.ImageFormat]::Png); "
                "  $g.Dispose(); $bmp.Dispose() "
                "} finally { $img.Dispose() }"
            )
            encoded = base64.b64encode(ps_script.encode("utf-16le")).decode("ascii")
            try:
                res = subprocess.run(
                    ["powershell", "-NoProfile", "-EncodedCommand", encoded],
                    capture_output=True,
                    timeout=20,
                )
                if res.returncode == 0 and out_file.exists() and out_file.stat().st_size > 0:
                    return out_file.read_bytes()
            except Exception:
                pass

        soffice_bin = shutil.which("soffice") or shutil.which("libreoffice")
        if soffice_bin:
            try:
                res = subprocess.run(
                    [
                        soffice_bin,
                        "--headless",
                        "--convert-to",
                        "png",
                        "--outdir",
                        str(tmp_dir),
                        str(in_file),
                    ],
                    capture_output=True,
                    timeout=20,
                )
                expected_lo = tmp_dir / f"{in_file.stem}.png"
                if res.returncode == 0 and expected_lo.exists() and expected_lo.stat().st_size > 0:
                    return expected_lo.read_bytes()
            except Exception:
                pass

        return None
    finally:
        for f in (in_file, out_file, tmp_dir / f"{in_file.stem}.png"):
            if f.exists():
                try:
                    f.unlink()
                except OSError:
                    pass
        try:
            if tmp_dir.exists() and not any(tmp_dir.iterdir()):
                tmp_dir.rmdir()
        except OSError:
            pass


def normalize_image_candidate(
    raw_bytes: bytes, orig_name: str, part_type: str
) -> Optional[Dict[str, Any]]:
    """
    Chuẩn hóa ứng viên ảnh, chuyển WMF/EMF sang PNG, tự động resize cạnh dài tối đa 1200px
    và nén chuẩn web (~100-180KB/ảnh) để tránh nặng repo GitHub.
    """
    ext = Path(orig_name).suffix.lower()
    out_bytes: Optional[bytes] = None
    out_ext = ""

    if ext in METAFILE_EXTENSIONS:
        out_bytes = convert_metafile_to_png(raw_bytes, ext)
        out_ext = ".png"
    elif ext in RASTER_EXTENSIONS:
        out_bytes = raw_bytes
        out_ext = ".jpg" if ext in {".jpg", ".jpeg", ".jfif"} else (".png" if ext != ".webp" else ".webp")

    if not out_bytes or not out_ext:
        return None

    width, height = 0, 0
    pixel_sig = ""
    if Image is not None:
        try:
            with Image.open(io.BytesIO(out_bytes)) as im:
                im = ImageOps.exif_transpose(im)
                width, height = im.size
                if width < 12 or height < 12:
                    return None

                max_side = 1200
                if max(width, height) > max_side:
                    resample = getattr(Image, "Resampling", Image).LANCZOS
                    im.thumbnail((max_side, max_side), resample)
                    width, height = im.size

                has_alpha = im.mode in ("RGBA", "LA") and im.getchannel("A").getextrema()[0] < 255
                buf = io.BytesIO()
                if has_alpha:
                    im.save(buf, format="PNG", optimize=True)
                    compressed = buf.getvalue()
                    if len(compressed) < len(out_bytes) or out_ext != ".png":
                        out_bytes = compressed
                        out_ext = ".png"
                else:
                    im.convert("RGB").save(
                        buf, format="JPEG", quality=82, optimize=True, progressive=True
                    )
                    compressed = buf.getvalue()
                    if len(compressed) < len(out_bytes) or out_ext not in {".jpg", ".webp"}:
                        out_bytes = compressed
                        out_ext = ".jpg"

                thumb = im.convert("RGB").resize((24, 24))
                pixel_sig = f"{width}x{height}:" + hashlib.md5(thumb.tobytes()).hexdigest()
        except Exception:
            if ext in METAFILE_EXTENSIONS:
                return None

    byte_hash = hashlib.sha256(out_bytes).hexdigest()
    return {
        "bytes": out_bytes,
        "ext": out_ext,
        "byte_hash": byte_hash,
        "pixel_sig": pixel_sig or byte_hash,
        "width": width,
        "height": height,
        "is_metafile": ext in METAFILE_EXTENSIONS,
        "part_type": part_type,
    }

def is_decorative_or_repeated_logo(
    item: Dict[str, Any],
    global_doc_freq: Dict[str, int],
    total_sources: int,
) -> bool:
    """
    Phát hiện ảnh biểu tượng/logo trang trí lặp lại (như logo chữ Thọ lặp qua nhiều file
    hoặc ảnh chỉ xuất hiện trong header/footer).
    Không bao giờ xóa ảnh hợp lệ chỉ vì xuất hiện 2 lần trong cùng 1 tài liệu (chỉ khử trùng về 1 bản).
    """
    if item["part_type"] in {"header", "footer"}:
        return True

    w = item["width"]
    h = item["height"]
    key = item["pixel_sig"]
    ratio = max(w, h) / max(1, min(w, h)) if w > 0 and h > 0 else 1.0
    global_cnt = global_doc_freq.get(key, 0)

    if total_sources >= 3 and global_cnt >= 3:
        if w > 0 and max(w, h) <= 220 and ratio <= 1.35:
            return True
    if total_sources >= 5 and global_cnt >= 5:
        if w > 0 and max(w, h) <= 320:
            return True

    return False


def finalize_and_save_images(
    drafts: List[Dict[str, Any]],
) -> None:
    """
    Pha 2: chuẩn hóa toàn bộ ảnh, tính tần suất lặp trên toàn bộ tập dữ liệu,
    khử trùng lặp (ưu tiên ảnh ngoài -> raster nhúng -> metafile chuyển đổi) và ghi đĩa.
    """
    total_sources = len(drafts)
    global_doc_freq: Dict[str, int] = {}

    for d in drafts:
        raw_candidates: List[Tuple[str, bytes, str]] = d["raw_images"]
        sorted_cands = sorted(
            raw_candidates,
            key=lambda it: (
                0 if it[2] == "external" else 1,
                1 if Path(it[0]).suffix.lower() in METAFILE_EXTENSIONS else 0,
            ),
        )
        norm_list: List[Dict[str, Any]] = []
        seen_in_this_doc_for_global: Set[str] = set()
        doc_or_ext_hashes: Set[str] = set()

        for orig_name, raw_bytes, part_type in sorted_cands:
            norm_item = normalize_image_candidate(raw_bytes, orig_name, part_type)
            if not norm_item:
                continue
            norm_list.append(norm_item)
            sig = norm_item["pixel_sig"]
            if part_type in {"document", "external", "media"}:
                doc_or_ext_hashes.add(sig)
            if sig not in seen_in_this_doc_for_global:
                seen_in_this_doc_for_global.add(sig)
                global_doc_freq[sig] = global_doc_freq.get(sig, 0) + 1

        d["norm_images"] = norm_list
        d["doc_or_ext_hashes"] = doc_or_ext_hashes

    for d in drafts:
        slug = d["record"]["id"]
        out_dir = IMAGES_DIR / slug
        if out_dir.exists():
            shutil.rmtree(out_dir)

        seen_byte_hashes: Set[str] = set()
        seen_pixel_sigs: Set[str] = set()
        saved_paths: List[str] = []

        for item in d["norm_images"]:
            b_hash = item["byte_hash"]
            p_sig = item["pixel_sig"]
            if b_hash in seen_byte_hashes or p_sig in seen_pixel_sigs:
                continue

            effective_item = dict(item)
            if item["part_type"] in {"header", "footer"} and p_sig in d["doc_or_ext_hashes"]:
                effective_item["part_type"] = "document"

            if is_decorative_or_repeated_logo(effective_item, global_doc_freq, total_sources):
                seen_byte_hashes.add(b_hash)
                seen_pixel_sigs.add(p_sig)
                continue

            seen_byte_hashes.add(b_hash)
            seen_pixel_sigs.add(p_sig)
            out_dir.mkdir(parents=True, exist_ok=True)
            idx = len(saved_paths) + 1
            file_name = f"img_{idx}{item['ext']}"
            (out_dir / file_name).write_bytes(item["bytes"])
            saved_paths.append(f"data/images/{slug}/{file_name}")

        d["record"]["hinh_anh"] = saved_paths


# ==============================================================================
# TẦNG 4: BÓC TÁCH CẤU TRÚC TÀI LIỆU & BỔ SUNG METADATA SINH CẢNH / CANH TÁC
# ==============================================================================

def sanitize_scientific_name(raw_val: str) -> str:
    """
    Làm sạch tên khoa học: chỉ giữ phần danh pháp khoa học, loại bỏ phần phân loại
    (Họ/Lớp/Ngành/Chi/Phân họ) hoặc phần tên tiếng Việt đuôi sau nếu bị dính.
    """
    if not raw_val:
        return ""
    s = clean_glued_and_punct(raw_val)
    s = re.split(
        r"\s*(?:;|\b(?:họ|lớp|ngành|chi|phân\s*họ)\s*[:：])\s*",
        s,
        maxsplit=1,
        flags=re.IGNORECASE,
    )[0]
    s = re.sub(
        r"\s*[-–]\s*(?:cây|dây|hoa|lá|quả|rễ)\s+[a-zà-ỹ].*$",
        "",
        s,
        flags=re.IGNORECASE,
    )
    s = collapse_repeated_caps_and_phrases(s)
    return s.strip(" ,;:-")


def extract_taxonomy_from_sci_field(raw_val: str) -> Dict[str, str]:
    """Trích xuất họ/lớp/ngành nếu bị viết gộp trong mục tên khoa học."""
    res: Dict[str, str] = {}
    if not raw_val:
        return res
    for field_name, pat in [
        ("ho", re.compile(r"\bhọ(?:\s+thực\s*vật)?\s*[:：]\s*([^;]+)", re.IGNORECASE)),
        ("lop", re.compile(r"\blớp(?:\s+thực\s*vật)?\s*[:：]\s*([^;]+)", re.IGNORECASE)),
        ("nganh", re.compile(r"\bngành(?:\s+thực\s*vật)?\s*[:：]\s*([^;]+)", re.IGNORECASE)),
    ]:
        m = pat.search(raw_val)
        if m:
            res[field_name] = clean_glued_and_punct(m.group(1)).strip(" ,;:-")
    return res


def extract_bo_phan_loc(bo_phan_dung: str) -> List[str]:
    """
    Trích xuất danh sách các bộ phận dùng chuẩn hóa để phục vụ lọc dropdown.
    Khớp cụm dài trước và che vùng đã khớp để không tách dư thừa từ con.
    """
    if not bo_phan_dung:
        return []
    nk_work = " " + norm_key(bo_phan_dung) + " "
    found: List[str] = []
    seen: Set[str] = set()

    sorted_parts = sorted(PART_CANONICAL_MAP, key=lambda item: len(item[0]), reverse=True)
    for token_key, canonical in sorted_parts:
        token_norm = norm_key(token_key)
        if not token_norm:
            continue
        pat = re.compile(rf"(?<![a-z0-9]){re.escape(token_norm)}(?![a-z0-9])")
        if pat.search(nk_work):
            if canonical not in seen:
                seen.add(canonical)
                found.append(canonical)
            nk_work = pat.sub(" ", nk_work)

    return found


def split_embedded_bao_che(fields: Dict[str, str]) -> None:
    """
    Nếu mục bào chế bị viết gộp vào cuối các trường như lieu_luong, chu_tri, cong_nang, luu_y,
    tách riêng sang trường bao_che mà vẫn bảo toàn nội dung gốc.
    """
    if fields.get("bao_che"):
        return
    for src_key in ("lieu_luong", "chu_tri", "cong_nang", "luu_y"):
        val = fields.get(src_key, "")
        if not val:
            continue
        m = BAO_CHE_EMBEDDED_RE.search(val)
        if m:
            bc_part = clean_glued_and_punct(m.group(1)).strip(" ,;:-")
            main_part = val[: m.start()].strip(" ,;:-")
            if bc_part:
                fields["bao_che"] = bc_part
                fields[src_key] = main_part
                break


def _lookup_species_reference(name: str) -> Optional[Dict[str, str]]:
    """Tra cứu thông tin chuẩn (tên có dấu, sinh cảnh, canh tác) từ tên loài."""
    nk = norm_key(name)
    if not nk:
        return None
    nk = SPECIES_ALIAS_NORM.get(nk, nk)
    return SPECIES_METADATA_BY_NORM.get(nk)


def infer_ten_chinh(
    fields: Dict[str, str],
    source_label: str,
    first_poem_line: Optional[str],
) -> str:
    """
    Xác định tên tiếng Việt chính của loài:
    ưu tiên ứng viên có dấu tiếng Việt chuẩn, hoặc phục hồi dấu chuẩn nếu tên nguồn/tài liệu chưa có dấu.
    """
    raw_candidates: List[str] = []
    if fields.get("ten_chinh"):
        raw_candidates.append(fields["ten_chinh"])
    if source_label:
        raw_candidates.append(source_label)
    if first_poem_line and source_label:
        src_nk = norm_key(source_label)
        poem_nk = norm_key(first_poem_line)
        if src_nk and len(src_nk) >= 4 and poem_nk.startswith(src_nk):
            word_count = len(source_label.split())
            prefix = " ".join(first_poem_line.split()[:word_count])
            if prefix:
                raw_candidates.append(prefix)

    cleaned_cands = [
        collapse_repeated_caps_and_phrases(c)
        for c in raw_candidates
        if collapse_repeated_caps_and_phrases(c)
    ]

    for cand in cleaned_cands:
        if has_vi_diacritics(cand):
            return title_case_vi(cand)

    # Nếu các ứng viên đều chưa có dấu tiếng Việt, đối chiếu bảng tên chuẩn để đặt dấu đúng
    for cand in cleaned_cands:
        ref = _lookup_species_reference(cand)
        if ref and ref.get("ten_chinh"):
            return ref["ten_chinh"]

    if cleaned_cands:
        return title_case_vi(cleaned_cands[0])

    return "Cây Thuốc"


# ==============================================================================
# TẦNG 5: BỘ LỌC THƠ ĐỘC LẬP
# ==============================================================================

def _is_field_continuation_line(
    line: str,
    current_field: Optional[str],
    raw_field_lines: Dict[str, List[str]],
    color_kind: str,
    is_italic: bool,
    in_poem_section: bool,
) -> bool:
    """
    Xác định dòng hiện tại có phải dòng nối tiếp hợp lệ của trường dữ liệu đang mở hay không,
    tránh lấy nhầm phần tiếp theo có màu xanh dương vào bài thơ.
    """
    if in_poem_section:
        return False
    if current_field is None:
        return False

    cleaned = line.strip()
    if cleaned.startswith(("(", "[")):
        return True

    prev_lines = raw_field_lines.get(current_field, [])
    prev_text = prev_lines[-1].strip() if prev_lines else ""

    if prev_text.endswith((",", ";", ":", "-", "(")):
        return True

    if color_kind == "blue" and not is_italic:
        return True

    if current_field == "ten_khoa_hoc" and re.search(r"\([A-Z][a-z.]+\)", cleaned):
        return True

    if current_field in {"bo_phan_dung", "tvqk", "cong_nang", "chu_tri", "lieu_luong", "bao_che", "luu_y"}:
        if color_kind != "green" and not is_italic:
            return True

    return False


def is_valid_poem_line(
    line: str,
    color_kind: str,
    is_italic: bool,
    in_poem_section: bool,
    fields: Dict[str, str],
) -> bool:
    """
    Bộ lọc thơ độc lập:
    - Chấp nhận dòng thuộc vùng BÀI THƠ hoặc có màu thơ đặc trưng (xanh lá, hoặc xanh dương in nghiêng)
      và vượt qua toàn bộ bộ lọc loại trừ văn xuôi chuyên môn / dấu ngoặc / câu quá dài / trùng trường cấu trúc.
    """
    if not in_poem_section and color_kind != "green" and not (color_kind == "blue" and is_italic):
        return False

    cleaned = clean_glued_and_punct(line)
    if not cleaned or len(cleaned) < 6:
        return False

    if any(ch in cleaned for ch in ("(", ")", "[", "]")):
        return False

    word_count = len(cleaned.split())
    if len(cleaned) > 105 or word_count > 18:
        return False

    prohibited_patterns = [
        r"^(?:tên\s*(?:việt\s*nam|khác|khoa\s*học)|bộ\s*phận\s*(?:dùng|sử\s*dụng)|họ|lớp|ngành|tvqk|tính\s*vị|công\s*năng|công\s*dụng|chủ\s*trị|liều\s*lượng|cách\s*dùng|bào\s*chế|lưu\s*ý)\s*[:：]",
        r"\b(?:mg|mcg|gam|gr|ml|kg|sắc\s*uống|ngày\s*dùng|kiêng\s*kỵ|phụ\s*nữ\s*có\s*thai|quy\s*kinh\s*vào|chủ\s*trị\s*các\s*chứng|theo\s*y\s*học\s*dân\s*gian|bài\s*thuốc\s*dân\s*gian|hỗ\s*trợ\s*điều\s*trị|viêm\s*phế\s*quản|tiêu\s*chảy|điều\s*kinh|sốt\s*rét)\b",
        r"\bvào\s+(?:thận|can|tâm|tỳ|phế|vị|đởm|bàng\s*quang|đại\s*tràng|tiểu\s*tràng|tam\s*tiêu)\b",
    ]
    for pat in prohibited_patterns:
        if re.search(pat, cleaned, re.IGNORECASE):
            return False

    if ";" in cleaned:
        return False

    line_nk = norm_key(cleaned)
    if not line_nk:
        return False

    for f_key in (
        "ten_chinh",
        "ten_khac",
        "ten_khoa_hoc",
        "bo_phan_dung",
        "ho",
        "lop",
        "nganh",
        "cong_nang",
        "chu_tri",
        "lieu_luong",
        "bao_che",
        "luu_y",
    ):
        f_val = fields.get(f_key, "")
        if f_val and len(f_val) >= 8:
            f_nk = norm_key(f_val)
            if line_nk == f_nk or (len(line_nk) >= 14 and line_nk in f_nk):
                return False

    return True


def parse_single_source_draft(
    source_path: Path,
    is_folder_source: bool,
) -> Dict[str, Any]:
    """
    Pha 1: bóc tách cấu trúc văn bản và thu thập ứng viên ảnh thô cho một nguồn
    (.docx đơn lẻ hoặc thư mục con).
    """
    if is_folder_source:
        docx_files = sorted(
            [p for p in source_path.glob("*.docx") if not p.name.startswith("~$")]
        )
        if not docx_files:
            raise ValueError(f"Không tìm thấy file .docx hợp lệ trong thư mục {source_path}")
        docx_file = docx_files[0]
        source_label = source_path.name
    else:
        docx_file = source_path
        source_label = source_path.stem

    blocks, embedded_images = extract_docx_blocks_and_images(docx_file)

    doc_blocks = [b for b in blocks if b.get("part_type") == "document"]
    if not doc_blocks:
        doc_blocks = [
            b
            for b in blocks
            if not RUNNING_PAGE_NO_RE.match((b.get("text") or "").strip())
        ]

    raw_field_lines: Dict[str, List[str]] = {k: [] for k in FIELD_KEYS}
    candidate_poem_items: List[Tuple[str, str, bool, bool]] = []
    current_field: Optional[str] = None
    in_poem_section = False

    for blk in doc_blocks:
        raw_text = (blk.get("text") or "").strip()
        color_kind = str(blk.get("color_kind") or "other")
        is_italic = bool(blk.get("italic"))
        if not raw_text:
            continue

        cleaned_line = clean_glued_and_punct(raw_text)
        if not cleaned_line or RUNNING_PAGE_NO_RE.match(cleaned_line):
            continue

        poem_hdr_match = POEM_HEADER_RE.match(cleaned_line)
        if poem_hdr_match:
            in_poem_section = True
            current_field = None
            rest_poem = (poem_hdr_match.group(1) or "").strip()
            if rest_poem:
                candidate_poem_items.append((rest_poem, color_kind, is_italic, True))
            continue

        inline_parts = split_inline_labels(cleaned_line)
        for seg_label, seg_val in inline_parts:
            if seg_label == "bai_tho":
                in_poem_section = True
                current_field = None
                if seg_val:
                    candidate_poem_items.append((seg_val, color_kind, is_italic, True))
                continue

            if seg_label in FIELD_KEYS:
                current_field = seg_label
                in_poem_section = False
                if seg_val:
                    raw_field_lines[seg_label].append(seg_val)
                continue

            if not seg_val:
                continue

            is_poem_styled = (color_kind == "green") or (color_kind == "blue" and is_italic)
            if in_poem_section:
                candidate_poem_items.append((seg_val, color_kind, is_italic, True))
            elif is_poem_styled and not _is_field_continuation_line(
                seg_val, current_field, raw_field_lines, color_kind, is_italic, in_poem_section
            ):
                candidate_poem_items.append((seg_val, color_kind, is_italic, False))
            elif current_field is not None:
                raw_field_lines[current_field].append(seg_val)
            else:
                if not raw_field_lines["ten_chinh"] and len(seg_val) <= 80:
                    raw_field_lines["ten_chinh"].append(seg_val)

    merged_fields: Dict[str, str] = {
        k: join_wrapped_lines(raw_field_lines[k]) for k in FIELD_KEYS
    }

    split_embedded_bao_che(merged_fields)

    raw_sci = merged_fields.get("ten_khoa_hoc", "")
    if raw_sci:
        tax_extra = extract_taxonomy_from_sci_field(raw_sci)
        for t_key, t_val in tax_extra.items():
            if not merged_fields.get(t_key):
                merged_fields[t_key] = t_val
        merged_fields["ten_khoa_hoc"] = sanitize_scientific_name(raw_sci)

    for list_key in ("ten_khac", "bo_phan_dung", "tvqk"):
        if merged_fields.get(list_key):
            merged_fields[list_key] = dedup_comma_list_items(
                dedup_clauses_strong(merged_fields[list_key])
            )

    for cap_key in ("ho", "lop", "nganh"):
        if merged_fields.get(cap_key):
            merged_fields[cap_key] = dedup_clauses_strong(merged_fields[cap_key])

    poem_lines: List[str] = []
    seen_poem_norms: Set[str] = set()
    if not is_folder_source:
        valid_candidates: List[Tuple[str, bool]] = []
        for p_line, p_col, p_ital, p_sec in candidate_poem_items:
            if is_valid_poem_line(p_line, p_col, p_ital, p_sec, merged_fields):
                p_clean = dedup_clauses_strong(p_line)
                p_nk = norm_key(p_clean)
                if p_clean and p_nk and p_nk not in seen_poem_norms:
                    seen_poem_norms.add(p_nk)
                    valid_candidates.append((p_clean, p_sec))

        has_explicit_section = any(sec for _, sec in valid_candidates)
        if has_explicit_section or len(valid_candidates) >= 2:
            poem_lines = [txt for txt, _ in valid_candidates]

    first_poem = poem_lines[0] if poem_lines else None
    ten_chinh = infer_ten_chinh(merged_fields, source_label, first_poem)
    species_slug = slugify(ten_chinh, fallback=slugify(source_label))

    ref_meta = _lookup_species_reference(ten_chinh) or _lookup_species_reference(source_label)
    sinh_canh = ref_meta["sinh_canh"] if ref_meta else ""
    dieu_kien_canh_tac = ref_meta["dieu_kien_canh_tac"] if ref_meta else ""

    raw_img_candidates: List[Tuple[str, bytes, str]] = []
    if is_folder_source:
        for ext_file in sorted(source_path.rglob("*")):
            if (
                ext_file.is_file()
                and not ext_file.name.startswith("~$")
                and not ext_file.name.startswith(".")
                and ext_file.suffix.lower() in IMAGE_EXTENSIONS
            ):
                raw_img_candidates.append((ext_file.name, ext_file.read_bytes(), "external"))
    for emb_name, emb_bytes, emb_part in embedded_images:
        raw_img_candidates.append((emb_name, emb_bytes, emb_part))

    bo_phan_loc = extract_bo_phan_loc(merged_fields.get("bo_phan_dung", ""))

    record: Dict[str, Any] = {
        "id": species_slug,
        "nguon_thu_muc": bool(is_folder_source),
        "ten_chinh": ten_chinh,
        "ten_khac": merged_fields.get("ten_khac", ""),
        "ten_khoa_hoc": merged_fields.get("ten_khoa_hoc", ""),
        "bo_phan_dung": merged_fields.get("bo_phan_dung", ""),
        "bo_phan_loc": bo_phan_loc,
        "ho": merged_fields.get("ho", ""),
        "lop": merged_fields.get("lop", ""),
        "nganh": merged_fields.get("nganh", ""),
        "sinh_canh": sinh_canh,
        "dieu_kien_canh_tac": dieu_kien_canh_tac,
        "tvqk": merged_fields.get("tvqk", ""),
        "cong_nang": merged_fields.get("cong_nang", ""),
        "chu_tri": merged_fields.get("chu_tri", ""),
        "lieu_luong": merged_fields.get("lieu_luong", ""),
        "bao_che": merged_fields.get("bao_che", ""),
        "luu_y": merged_fields.get("luu_y", ""),
        "bai_tho": poem_lines,
        "hinh_anh": [],
    }
    return {"record": record, "raw_images": raw_img_candidates}


def apply_overrides(
    records: List[Dict[str, Any]], overrides_path: Path
) -> List[Dict[str, Any]]:
    """
    Áp dụng file ghi đè thủ công data/overrides.json (khớp theo id hoặc norm_key(ten_chinh))
    và làm sạch/chuẩn hóa lại dữ liệu sau khi ghi đè.
    """
    if not overrides_path.exists():
        return records

    try:
        raw_data = json.loads(overrides_path.read_text(encoding="utf-8"))
    except Exception:
        return records

    if not isinstance(raw_data, dict):
        return records

    by_id: Dict[str, Dict[str, Any]] = {}
    by_norm: Dict[str, Dict[str, Any]] = {}

    for k, v in raw_data.items():
        if not isinstance(v, dict):
            continue
        by_id[str(k).strip()] = v
        by_norm[norm_key(str(k))] = v
        if v.get("id"):
            by_id[str(v["id"]).strip()] = v
        if v.get("ten_chinh"):
            by_norm[norm_key(str(v["ten_chinh"]))] = v

    for rec in records:
        rec_id = rec.get("id", "")
        rec_nk = norm_key(rec.get("ten_chinh", ""))
        ov = by_id.get(rec_id) or by_norm.get(rec_nk)
        if not ov:
            continue

        for field_name, field_val in ov.items():
            if field_name in ("id", "nguon_thu_muc") or field_val is None:
                continue

            if field_name == "bai_tho" and isinstance(field_val, list):
                cleaned_poems = [
                    dedup_clauses_strong(str(x))
                    for x in field_val
                    if str(x).strip()
                ]
                rec["bai_tho"] = [p for p in cleaned_poems if p]
            elif field_name == "hinh_anh" and isinstance(field_val, list):
                rec["hinh_anh"] = [str(x).strip() for x in field_val if str(x).strip()]
            elif field_name == "bo_phan_loc" and isinstance(field_val, list):
                rec["bo_phan_loc"] = [str(x).strip() for x in field_val if str(x).strip()]
            elif isinstance(field_val, str) and field_val.strip():
                cleaned_str = dedup_clauses_strong(field_val.strip())
                if field_name == "ten_chinh":
                    rec["ten_chinh"] = title_case_vi(cleaned_str)
                    rec["id"] = slugify(rec["ten_chinh"], fallback=rec.get("id", "cay-thuoc"))
                elif field_name == "ten_khoa_hoc":
                    rec["ten_khoa_hoc"] = sanitize_scientific_name(cleaned_str)
                elif field_name in ("ten_khac", "bo_phan_dung", "tvqk"):
                    rec[field_name] = dedup_comma_list_items(cleaned_str)
                else:
                    rec[field_name] = cleaned_str

        if rec.get("nguon_thu_muc"):
            rec["bai_tho"] = []

        extracted_parts = extract_bo_phan_loc(rec.get("bo_phan_dung", ""))
        if extracted_parts:
            rec["bo_phan_loc"] = extracted_parts

    return records


def _ensure_unique_slugs(drafts: List[Dict[str, Any]]) -> None:
    """Đảm bảo không xảy ra xung đột thư mục ảnh khi có tên loài tạo cùng slug."""
    used: Dict[str, int] = {}
    for d in drafts:
        base_slug = d["record"]["id"]
        if base_slug not in used:
            used[base_slug] = 1
        else:
            used[base_slug] += 1
            d["record"]["id"] = f"{base_slug}-{used[base_slug]}"


def scan_and_build_plants() -> List[Dict[str, Any]]:
    """Quét raw_docs/, xử lý toàn bộ nguồn theo 2 pha và xuất data/plants.json."""
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    IMAGES_DIR.mkdir(parents=True, exist_ok=True)

    if not RAW_DOCS_DIR.exists():
        RAW_DOCS_DIR.mkdir(parents=True, exist_ok=True)

    drafts: List[Dict[str, Any]] = []

    for item in sorted(RAW_DOCS_DIR.iterdir(), key=lambda p: p.name.lower()):
        if item.is_file() and item.suffix.lower() == ".docx" and not item.name.startswith("~$"):
            try:
                drafts.append(parse_single_source_draft(item, is_folder_source=False))
            except Exception as exc:
                print(f"[WARN] Bỏ qua file {item.name}: {exc}", file=sys.stderr)

    for item in sorted(RAW_DOCS_DIR.iterdir(), key=lambda p: p.name.lower()):
        if item.is_dir() and not item.name.startswith("."):
            try:
                drafts.append(parse_single_source_draft(item, is_folder_source=True))
            except Exception as exc:
                print(f"[WARN] Bỏ qua thư mục {item.name}: {exc}", file=sys.stderr)

    _ensure_unique_slugs(drafts)
    finalize_and_save_images(drafts)

    records = [d["record"] for d in drafts]
    records = apply_overrides(records, OVERRIDES_PATH)
    records.sort(key=lambda r: strip_diacritics(r.get("ten_chinh", "")).lower())

    OUTPUT_JSON_PATH.write_text(
        json.dumps(records, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    return records


if __name__ == "__main__":
    built = scan_and_build_plants()
    print(f"Đã xuất {len(built)} loài thực vật vào {OUTPUT_JSON_PATH}")