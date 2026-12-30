"""Bộ điều phối kiểm tra văn bản: tự động nhận diện NĐ 30/2020/NĐ-CP hoặc HD 05-HD/VPTW (2026)."""

from __future__ import annotations

import io
import os
import re
from typing import Tuple, Union

from .check_common import norm_ws, normalize_hoa_variant
from .check_hd05 import run_hd05_checks
from .check_nd30 import run_nd30_checks
from .docx_parser import ParsedDocument, parse_docx, parse_plain_text
from .models import CheckResult, Regulation


def detect_regulation(doc: ParsedDocument) -> Tuple[str, str]:
    """Tự động nhận diện văn bản áp dụng Nghị định 30/2020/NĐ-CP hay Hướng dẫn 05-HD/VPTW (2026)."""
    head_text = "\n".join(norm_ws(p.text) for p in doc.paragraphs[:35] if p.text.strip())
    head_up = normalize_hoa_variant(head_text).upper()

    # 1. Dấu hiệu mạnh nhất: Tiêu đề / Quốc hiệu
    if "ĐẢNG CỘNG SẢN VIỆT NAM" in head_up:
        return "hd05", "Phát hiện tiêu đề 'ĐẢNG CỘNG SẢN VIỆT NAM' ở đầu văn bản."
    if "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM" in head_up:
        return "nd30", "Phát hiện Quốc hiệu 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM' ở đầu văn bản."

    # 2. Dấu hiệu phụ: dạng Số/ký hiệu & quyền hạn ký
    full_up = normalize_hoa_variant(doc.raw_text).upper()
    party_score = 0
    admin_score = 0
    if re.search(r"SỐ\s+\d+\-[A-ZĐ]+/[A-ZĐ]+", head_up):
        party_score += 2
    if re.search(r"SỐ:\s*\d+/[A-ZĐ]+\-[A-ZĐ]+", head_up):
        admin_score += 2
    if re.search(r"\b(T/M|K/T|T/L)\b", full_up):
        party_score += 1
    if re.search(r"\b(TM\.|KT\.|TL\.|TUQ\.)\b", full_up):
        admin_score += 1
    if "ĐẢNG UỶ" in head_up or "ĐẢNG ỦY" in head_up or "TỈNH UỶ" in head_up or "CHI BỘ" in head_up:
        party_score += 2
    if "ĐỘC LẬP" in head_up and "HẠNH PHÚC" in head_up:
        admin_score += 2

    if party_score > admin_score:
        return "hd05", "Nhận diện theo cấu trúc số/ký hiệu và đặc trưng văn bản Đảng."
    return "nd30", "Mặc định áp dụng Nghị định 30/2020/NĐ-CP (không thấy tiêu đề Đảng)."


def _run_parsed(doc: ParsedDocument, mode: str = "auto", report_type: str = "auto") -> CheckResult:
    m = (mode or "auto").strip().lower()
    if m == Regulation.AUTO.value:
        reg, reason = detect_regulation(doc)
        auto = True
    elif m in (Regulation.HD05.value, "05", "dang"):
        reg, reason, auto = "hd05", "Người dùng chọn thủ công.", False
    else:
        reg, reason, auto = "nd30", "Người dùng chọn thủ công.", False

    if reg == "hd05":
        return run_hd05_checks(doc, detected_auto=auto, detection_reason=reason, report_type=report_type)
    return run_nd30_checks(doc, detected_auto=auto, detection_reason=reason, report_type=report_type)


def check_docx(
    source: Union[str, bytes, io.BytesIO],
    filename: str = "document.docx",
    mode: str = "auto",
    report_type: str = "auto",
) -> CheckResult:
    doc = parse_docx(source, filename=filename)
    return _run_parsed(doc, mode=mode, report_type=report_type)


def check_text(
    text: str,
    filename: str = "van_ban_dan_truc_tiep.txt",
    mode: str = "auto",
    report_type: str = "auto",
) -> CheckResult:
    doc = parse_plain_text(text, filename=filename)
    return _run_parsed(doc, mode=mode, report_type=report_type)


def check_file(filepath: str, mode: str = "auto", report_type: str = "auto") -> CheckResult:
    filename = os.path.basename(filepath)
    ext = os.path.splitext(filepath)[1].lower()
    if ext == ".docx":
        return check_docx(filepath, filename=filename, mode=mode, report_type=report_type)
    if ext in (".txt", ".md"):
        with open(filepath, "r", encoding="utf-8", errors="replace") as f:
            return check_text(f.read(), filename=filename, mode=mode, report_type=report_type)
    raise ValueError(f"Định dạng '{ext}' chưa được hỗ trợ trực tiếp. Vui lòng dùng file .docx hoặc .txt (hoặc dán nội dung văn bản).")
