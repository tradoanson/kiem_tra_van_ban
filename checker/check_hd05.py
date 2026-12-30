"""Bộ quy tắc kiểm tra theo Hướng dẫn số 05-HD/VPTW ngày 27/5/2026 của Văn phòng Trung ương Đảng
(thực hiện Quy định số 399-QĐ/TW ngày 09/01/2026, thay thế Hướng dẫn 36-HD/VPTW ngày 04/3/2018).
"""

from __future__ import annotations

import re
from typing import Dict, List, Optional, Tuple

from .check_common import (
    check_capitalization_rules,
    check_font_and_color,
    check_typography_and_punctuation,
    fmt_mm,
    fmt_pt,
    get_bottom_region,
    get_top_region,
    norm_ws,
    normalize_hoa_variant,
)
from .docx_parser import ParagraphInfo, ParsedDocument
from .models import CheckResult, DocumentMetadata, Finding, ManualChecklistItem, Severity
from .report_types import detect_report_type, run_report_specific_checks
from .rules_data import (
    A4_SIZE_MM,
    A5_SIZE_MM,
    ACADEMIC_TITLES_PATTERN,
    HD05_DOC_TYPES,
    HD05_DOC_TYPE_TITLES,
    HD05_MANUAL_CHECKLIST,
    HD05_MARGINS_BACK_MM,
    HD05_MARGINS_MM,
    MARGIN_TOLERANCE_MM,
    SIZE_TOLERANCE_MM,
)


def _near(val: Optional[float], target: float, tol: float = 0.3) -> bool:
    return val is not None and abs(val - target) <= tol


def _in_range(val: Optional[float], lo: float, hi: float, tol: float = 0.3) -> bool:
    return val is not None and (lo - tol) <= val <= (hi + tol)


def _check_page_setup(doc: ParsedDocument) -> List[Finding]:
    findings: List[Finding] = []
    if doc.source_type != "docx" or not doc.sections:
        return findings

    for sec in doc.sections:
        loc = f"Section {sec.index}"
        w, h = sec.width_mm, sec.height_mm
        is_a4_p = w and h and abs(w - A4_SIZE_MM[0]) <= SIZE_TOLERANCE_MM and abs(h - A4_SIZE_MM[1]) <= SIZE_TOLERANCE_MM
        is_a4_l = w and h and abs(w - A4_SIZE_MM[1]) <= SIZE_TOLERANCE_MM and abs(h - A4_SIZE_MM[0]) <= SIZE_TOLERANCE_MM
        is_a5 = w and h and (
            (abs(w - A5_SIZE_MM[0]) <= SIZE_TOLERANCE_MM and abs(h - A5_SIZE_MM[1]) <= SIZE_TOLERANCE_MM)
            or (abs(w - A5_SIZE_MM[1]) <= SIZE_TOLERANCE_MM and abs(h - A5_SIZE_MM[0]) <= SIZE_TOLERANCE_MM)
        )

        if is_a4_p:
            findings.append(Finding(
                code="HD05-PAGE-SIZE",
                category="Khổ giấy & Định lề",
                severity=Severity.PASS,
                title=f"Khổ giấy đúng chuẩn A4 dọc ({loc})",
                message=f"Kích thước trang: {fmt_mm(w)} × {fmt_mm(h)}.",
                regulation_ref="HD 05-HD/VPTW, II.IV.3 & 4.1",
                expected="A4 (210 mm × 297 mm) chiều dọc",
                actual=f"{fmt_mm(w)} × {fmt_mm(h)}",
                location=loc,
            ))
        elif is_a4_l:
            findings.append(Finding(
                code="HD05-PAGE-ORIENT",
                category="Khổ giấy & Định lề",
                severity=Severity.INFO,
                title=f"Trang A4 xoay ngang ({loc})",
                message="Chiều ngang chỉ áp dụng khi nội dung văn bản có bảng, biểu.",
                regulation_ref="HD 05-HD/VPTW, II.IV.4.3",
                expected="A4 dọc (hoặc ngang nếu có bảng, biểu)",
                actual=f"{fmt_mm(w)} × {fmt_mm(h)} (ngang)",
                location=loc,
            ))
        elif is_a5:
            findings.append(Finding(
                code="HD05-PAGE-SIZE",
                category="Khổ giấy & Định lề",
                severity=Severity.INFO,
                title=f"Khổ giấy A5 ({loc})",
                message="Khổ A5 (148 × 210 mm) chỉ dùng cho các loại văn bản, giấy tờ hành chính.",
                regulation_ref="HD 05-HD/VPTW, II.IV.3",
                expected="A4 (210×297 mm) hoặc A5 (148×210 mm cho giấy tờ HC)",
                actual=f"{fmt_mm(w)} × {fmt_mm(h)}",
                location=loc,
            ))
        else:
            findings.append(Finding(
                code="HD05-PAGE-SIZE",
                category="Khổ giấy & Định lề",
                severity=Severity.ERROR,
                title=f"Khổ giấy không đúng chuẩn A4/A5 ({loc})",
                message=f"Kích thước hiện tại {fmt_mm(w)} × {fmt_mm(h)}.",
                regulation_ref="HD 05-HD/VPTW, II.IV.3",
                expected="A4 (210 mm × 297 mm)",
                actual=f"{fmt_mm(w)} × {fmt_mm(h)}",
                location=loc,
                suggestion="Chuyển khổ giấy về A4 (210 mm × 297 mm).",
            ))

        # Định lề cố định theo HD 05-HD/VPTW: Trên 20, Dưới 20, Trái 30, Phải 15 (mm)
        bad_margins = []
        for key, label, actual in (
            ("top", "Lề trên", sec.margin_top_mm),
            ("bottom", "Lề dưới", sec.margin_bottom_mm),
            ("left", "Lề trái", sec.margin_left_mm),
            ("right", "Lề phải", sec.margin_right_mm),
        ):
            target = HD05_MARGINS_MM[key]
            if not _near(actual, target, tol=MARGIN_TOLERANCE_MM):
                bad_margins.append(f"{label}: {fmt_mm(actual)} (chuẩn {int(target)} mm)")

        if bad_margins:
            findings.append(Finding(
                code="HD05-MARGINS",
                category="Khổ giấy & Định lề",
                severity=Severity.ERROR,
                title=f"Định lề trang chưa đúng HD 05-HD/VPTW ({loc})",
                message="Sai số lề: " + "; ".join(bad_margins) + ". (Lưu ý: HD 05 quy định cố định, khác dải rộng của NĐ 30).",
                regulation_ref="HD 05-HD/VPTW, II.IV.4.1",
                expected="Trên 20 mm; Dưới 20 mm; Trái 30 mm; Phải 15 mm",
                actual=f"Trên {fmt_mm(sec.margin_top_mm)}, Dưới {fmt_mm(sec.margin_bottom_mm)}, Trái {fmt_mm(sec.margin_left_mm)}, Phải {fmt_mm(sec.margin_right_mm)}",
                location=loc,
                suggestion="Vào Layout → Margins → Custom Margins đặt chính xác Top 2 cm, Bottom 2 cm, Left 3 cm, Right 1.5 cm.",
            ))
        else:
            mirror_note = " (đã bật Mirror Margins cho in 2 mặt)" if doc.mirror_margins else ""
            findings.append(Finding(
                code="HD05-MARGINS",
                category="Khổ giấy & Định lề",
                severity=Severity.PASS,
                title=f"Định lề trang đạt chuẩn HD 05-HD/VPTW ({loc}){mirror_note}",
                message="Trên 20 mm; Dưới 20 mm; Trái 30 mm; Phải 15 mm.",
                regulation_ref="HD 05-HD/VPTW, II.IV.4.1 & 4.2",
                expected="Trên 20 mm; Dưới 20 mm; Trái 30 mm; Phải 15 mm",
                actual=f"Trên {fmt_mm(sec.margin_top_mm)}, Dưới {fmt_mm(sec.margin_bottom_mm)}, Trái {fmt_mm(sec.margin_left_mm)}, Phải {fmt_mm(sec.margin_right_mm)}",
                location=loc,
            ))

    return findings


def _check_page_numbers(doc: ParsedDocument) -> List[Finding]:
    findings: List[Finding] = []
    if doc.source_type != "docx" or not doc.sections:
        return findings

    header_has_page = any(h.has_page_field for h in doc.headers)
    footer_has_page = any(f.has_page_field for f in doc.footers)
    sec = doc.sections[0]
    pages_hint = doc.page_count_hint

    if footer_has_page and not header_has_page:
        findings.append(Finding(
            code="HD05-PAGE-NUM-POS",
            category="Số trang",
            severity=Severity.ERROR,
            title="Số trang đang đặt ở lề dưới (Footer) thay vì cách mép trên 10 mm",
            message="HD 05-HD/VPTW quy định số trang ở điểm giữa, cách mép TRÊN trang văn bản 10 mm.",
            regulation_ref="HD 05-HD/VPTW, II.IV.5.1",
            expected="Giữa lề trên, cách mép trên 10 mm, cỡ 14 pt đứng, ẩn trang 1",
            actual="Đang đặt ở Footer",
            location="Footer",
            suggestion="Chuyển số trang lên Header và đặt khoảng cách Header from Top = 1 cm (10 mm).",
        ))
        return findings

    if not header_has_page:
        if pages_hint == 1:
            findings.append(Finding(
                code="HD05-PAGE-NUM",
                category="Số trang",
                severity=Severity.PASS,
                title="Văn bản 01 trang (không hiển thị số trang)",
                message="Không hiển thị số trang đối với trang thứ nhất.",
                regulation_ref="HD 05-HD/VPTW, II.IV.5.1",
                expected="Ẩn số trang trang 1",
                actual="1 trang",
            ))
        else:
            findings.append(Finding(
                code="HD05-PAGE-NUM-MISSING",
                category="Số trang",
                severity=Severity.WARNING if pages_hint is None else Severity.ERROR,
                title="Chưa phát hiện số trang ở lề trên (Header)",
                message="Không thấy trường PAGE trong Header. Nếu văn bản có từ 02 trang trở lên cần đánh số trang.",
                regulation_ref="HD 05-HD/VPTW, II.IV.5.1",
                expected="Số Ả-rập, cỡ 14 pt, đứng, giữa, cách mép trên 10 mm, ẩn trang 1",
                actual="Không có số trang",
                location="Header",
                suggestion="Chèn số trang vào Header, căn giữa, đặt Header from Top = 1 cm, tích 'Different First Page'.",
            ))
        return findings

    page_headers = [h for h in doc.headers if h.has_page_field and h.ref_type != "first"]
    if page_headers:
        h_info = page_headers[0]
        p_page = next((p for p in h_info.paragraphs if p.has_page_field), h_info.paragraphs[0] if h_info.paragraphs else None)
        issues = []
        if not sec.title_pg:
            issues.append("chưa tích 'Different First Page' (phải ẩn số trang thứ nhất)")
        if sec.header_dist_mm is not None and not _near(sec.header_dist_mm, 10.0, tol=2.0):
            issues.append(f"khoảng cách Header cách mép trên {fmt_mm(sec.header_dist_mm)} (chuẩn 10 mm)")
        if p_page:
            if p_page.font_size_pt and not _near(p_page.font_size_pt, 14.0, tol=0.3):
                issues.append(f"cỡ chữ số trang {fmt_pt(p_page.font_size_pt)} (chuẩn 14 pt)")
            if p_page.italic or p_page.bold:
                issues.append("số trang phải kiểu chữ đứng")
            if p_page.alignment not in ("center", None):
                issues.append(f"căn lề '{p_page.alignment}' (chuẩn canh giữa)")

        if issues:
            findings.append(Finding(
                code="HD05-PAGE-NUM",
                category="Số trang",
                severity=Severity.ERROR if not sec.title_pg else Severity.WARNING,
                title="Định dạng số trang chưa hoàn toàn đúng HD 05-HD/VPTW",
                message="; ".join(issues) + ".",
                regulation_ref="HD 05-HD/VPTW, II.IV.5.1 & PL 2",
                expected="14 pt, đứng, giữa, cách mép trên 10 mm, ẩn trang 1",
                actual="; ".join(issues),
                location="Header",
            ))
        else:
            findings.append(Finding(
                code="HD05-PAGE-NUM",
                category="Số trang",
                severity=Severity.PASS,
                title="Số trang đúng quy định HD 05-HD/VPTW",
                message="Cỡ 14 pt, đứng, canh giữa, cách mép trên ~10 mm, ẩn trang thứ nhất.",
                regulation_ref="HD 05-HD/VPTW, II.IV.5.1 & PL 2",
                expected="14 pt, đứng, giữa, cách mép trên 10 mm, ẩn trang 1",
                actual="Đạt",
                location="Header",
            ))

    return findings


def find_organ_block(doc: ParsedDocument):
    """Recognize the issuer block in a table or above the number in plain layout."""
    top = doc.paragraphs[:30]
    for table in doc.tables[:2]:
        for row in table.rows[:2]:
            if len(row) >= 2 and any("ĐẢNG CỘNG SẢN VIỆT NAM" in norm_ws(p.text).upper()
                                     for cell in row[1:] for p in cell):
                row_index = table.rows.index(row)
                top = [p for header_row in table.rows[row_index:row_index + 5]
                       if len(header_row) >= 2 for p in header_row[0]]
                break
        else:
            continue
        break
    names = []
    star = None
    for p in top:
        text = norm_ws(p.text)
        if not text or text.upper() == "ĐẢNG CỘNG SẢN VIỆT NAM":
            continue
        if text in ("*", "∗", "★"):
            star = p
            continue
        if re.match(r"^Số\b", text, re.IGNORECASE):
            return names, star, p
        if star is None and (names or re.match(
            r"^(ĐẢNG\s+(?:BỘ|ỦY|UỶ|ĐOÀN)|CHI\s+BỘ|BAN\b|VĂN\s+PHÒNG|(?:TỈNH|THÀNH|QUÂN)\s+(?:ỦY|UỶ)|(?:ỦY|UỶ)\s+BAN|ĐẠI\s+HỘI)",
            text, re.IGNORECASE,
        )):
            if re.match(r"^(?:[^,]+,\s*)?ngày\s+\d", text, re.IGNORECASE):
                continue
            names.append(p)
    return (names, star, None) if star is not None else ([], None, None)


def _check_header_elements(doc: ParsedDocument, extracted: Dict[str, object]) -> List[Finding]:
    findings: List[Finding] = []
    top = get_top_region(doc, max_items=25)

    # --- 1. Tiêu đề "ĐẢNG CỘNG SẢN VIỆT NAM" ---
    td_p = next((p for p in top if "ĐẢNG CỘNG SẢN VIỆT NAM" in norm_ws(p.text).upper()), None)
    if not td_p:
        findings.append(Finding(
            code="HD05-TIEU-DE",
            category="Tiêu đề & Tên cơ quan",
            severity=Severity.ERROR,
            title="Thiếu tiêu đề 'ĐẢNG CỘNG SẢN VIỆT NAM'",
            message="Không tìm thấy tiêu đề bắt buộc 'ĐẢNG CỘNG SẢN VIỆT NAM' ở góc phải dòng đầu trang đầu.",
            regulation_ref="HD 05-HD/VPTW, II.I.1 & PL 2",
            expected="ĐẢNG CỘNG SẢN VIỆT NAM (IN HOA, cỡ 15 pt, đứng, đậm, gạch liền)",
            actual="Không tìm thấy",
            suggestion="Bổ sung tiêu đề 'ĐẢNG CỘNG SẢN VIỆT NAM' ở ô số 1 (góc phải trang đầu).",
        ))
    else:
        raw_td = norm_ws(td_p.text)
        extracted["tieu_de"] = raw_td
        issues = []
        if raw_td != raw_td.upper():
            issues.append("phải viết IN HOA toàn bộ")
        if doc.source_type == "docx":
            if td_p.font_size_pt and not _near(td_p.font_size_pt, 15.0, tol=0.3):
                issues.append(f"cỡ chữ {fmt_pt(td_p.font_size_pt)} (chuẩn HD 05 là đúng 15 pt)")
            if not td_p.bold:
                issues.append("chưa in đậm")
            if td_p.italic:
                issues.append("không được in nghiêng")
            if not (td_p.underline or td_p.has_bottom_border or td_p.has_shape_line):
                issues.append("lưu ý: kiểm tra đường kẻ ngang nét liền dài bằng độ dài tiêu đề bên dưới")
        if issues:
            only_line_note = len(issues) == 1 and issues[0].startswith("lưu ý:")
            findings.append(Finding(
                code="HD05-TIEU-DE",
                category="Tiêu đề & Tên cơ quan",
                severity=Severity.INFO if only_line_note else Severity.ERROR,
                title="Tiêu đề Đảng có điểm cần kiểm tra" if only_line_note else "Tiêu đề Đảng chưa đúng kỹ thuật trình bày",
                message="; ".join(issues) + ".",
                regulation_ref="HD 05-HD/VPTW, II.I.1 & PL 2",
                expected="IN HOA, 15 pt, đứng, đậm, đường kẻ ngang nét liền bằng độ dài tiêu đề",
                actual=f"{raw_td} ({fmt_pt(td_p.font_size_pt)})",
                location=td_p.location_label,
            ))
        else:
            findings.append(Finding(
                code="HD05-TIEU-DE",
                category="Tiêu đề & Tên cơ quan",
                severity=Severity.PASS,
                title="Tiêu đề 'ĐẢNG CỘNG SẢN VIỆT NAM' đúng quy định",
                message=f"Đúng chữ, cỡ {fmt_pt(td_p.font_size_pt) if doc.source_type == 'docx' else 'text'}, đứng, đậm, có gạch liền.",
                regulation_ref="HD 05-HD/VPTW, II.I.1 & PL 2",
                expected="IN HOA, 15 pt, đứng, đậm",
                actual=raw_td,
                location=td_p.location_label,
            ))

    # --- 2. Tên cơ quan ban hành & dấu sao (*) ---
    organ_ps, star_p, _ = find_organ_block(doc)

    if not organ_ps:
        findings.append(Finding(
            code="HD05-ORGAN",
            category="Tiêu đề & Tên cơ quan",
            severity=Severity.ERROR,
            title="Chưa xác định được tên cơ quan ban hành văn bản",
            message="Không tìm thấy tên cấp uỷ / tổ chức / cơ quan đảng ban hành ở ô số 2.",
            regulation_ref="HD 05-HD/VPTW, II.I.2 & PL 2",
            expected="Cấp trên (14 pt, đứng) + CQ ban hành (14 pt, đứng, đậm) + dấu *",
            actual="Không tìm thấy",
        ))
    else:
        organ_text = " / ".join(norm_ws(p.text) for p in organ_ps)
        extracted["co_quan_ban_hanh"] = organ_text
        issues = []
        issuer_p = organ_ps[-1]
        for op in organ_ps:
            if norm_ws(op.text) != norm_ws(op.text).upper():
                issues.append(f"'{norm_ws(op.text)}' phải in hoa")
            if doc.source_type == "docx" and op.font_size_pt and not _near(op.font_size_pt, 14.0, tol=0.3):
                issues.append(f"'{norm_ws(op.text)[:30]}' cỡ {fmt_pt(op.font_size_pt)} (chuẩn HD 05 là 14 pt)")
            if doc.source_type == "docx" and op.italic:
                issues.append(f"'{norm_ws(op.text)}' phải dùng chữ đứng")
        if doc.source_type == "docx":
            if not issuer_p.bold:
                issues.append(f"tên cơ quan ban hành '{norm_ws(issuer_p.text)[:40]}' phải in ĐẬM")
            if len(organ_ps) >= 2 and organ_ps[0].bold:
                issues.append(f"tên cơ quan cấp trên '{norm_ws(organ_ps[0].text)[:40]}' nên kiểu ĐỨNG (không đậm)")
        if star_p is None:
            issues.append("thiếu dấu sao (*) ngăn cách tên cơ quan ban hành với Số và ký hiệu (không dùng đường kẻ ngang như NĐ 30)")
        if issues:
            findings.append(Finding(
                code="HD05-ORGAN",
                category="Tiêu đề & Tên cơ quan",
                severity=Severity.ERROR,
                title="Tên cơ quan ban hành chưa đúng quy định HD 05-HD/VPTW",
                message="; ".join(issues) + ".",
                regulation_ref="HD 05-HD/VPTW, II.I.2.2 & PL 2",
                expected="IN HOA, 14 pt (CQ cấp trên đứng, CQ ban hành đậm), có dấu (*) phía dưới",
                actual=organ_text[:100],
                location=issuer_p.location_label,
                suggestion="Đặt cỡ 14 pt và chèn dấu sao (*) canh giữa bên dưới tên cơ quan ban hành.",
            ))
        else:
            findings.append(Finding(
                code="HD05-ORGAN",
                category="Tiêu đề & Tên cơ quan",
                severity=Severity.PASS,
                title="Tên cơ quan ban hành và dấu (*) đúng quy định",
                message=f"'{organ_text[:100]}' đúng cỡ 14 pt và có dấu sao (*) phân cách.",
                regulation_ref="HD 05-HD/VPTW, II.I.2.2 & PL 2",
                expected="IN HOA, 14 pt, có dấu (*)",
                actual=organ_text[:100],
                location=issuer_p.location_label,
            ))

    # --- 3. Số và ký hiệu văn bản (Số 127-QĐ/TW — KHÔNG dấu ':', '-' sau số, '/' trước CQ) ---
    so_p = next((p for p in top if re.match(r"^Số\s*[:\-]?\s*(\d+|\.{2,}|…+)\s*[\-/]", norm_ws(p.text))), None)
    if not so_p:
        so_p = next((p for p in top if re.match(r"^Số\b", norm_ws(p.text))), None)

    if not so_p:
        findings.append(Finding(
            code="HD05-SO-KY-HIEU",
            category="Số, ký hiệu văn bản",
            severity=Severity.ERROR,
            title="Không tìm thấy dòng Số và ký hiệu văn bản",
            message="Không tìm thấy thành phần 'Số XX-LOẠI/CQ' dưới dấu sao (*) ở ô số 3.",
            regulation_ref="HD 05-HD/VPTW, II.I.3 & PL 2",
            expected="Số 127-QĐ/TW (cỡ 14 pt, đứng, KHÔNG dấu ':')",
            actual="Không tìm thấy",
        ))
    else:
        raw_so = norm_ws(so_p.text)
        extracted["so_ky_hieu"] = raw_so
        issues = []
        if re.match(r"^Số\s*:", raw_so):
            issues.append("văn bản Đảng KHÔNG có dấu hai chấm (:) sau từ 'Số' (dấu ':' là quy định của NĐ 30)")
        if raw_so.upper().startswith("SỐ") and not raw_so.startswith("Số"):
            issues.append("từ 'Số' phải in thường (chỉ viết hoa chữ S)")

        m_full = re.match(r"^Số\s*:?\s*(\d+)\s*([\-/])\s*([A-Za-zÀ-ỹ]+)\s*([\-/])\s*([^\s]+)$", raw_so)
        m_draft = re.match(r"^Số\s*:?\s*([\.…]*)\s*([\-/])\s*([A-Za-zÀ-ỹ]+)\s*([\-/])\s*(.+)$", raw_so)
        if m_full:
            num_s, sep1, type_abbr, sep2, org_abbr = m_full.groups()
            if int(num_s) < 10 and len(num_s) < 2:
                issues.append(f"số '{num_s}' nhỏ hơn 10 phải thêm số 0 phía trước ('0{num_s}')")
            if sep1 != "-":
                issues.append("giữa số và ký hiệu tên loại phải là dấu gạch nối (-) — dấu '/' là của NĐ 30")
            if sep2 != "/":
                issues.append("giữa chữ viết tắt tên loại và tên cơ quan phải là dấu gạch chéo (/)")
            if type_abbr == "QyĐ":
                issues.append("theo HD 05-HD/VPTW, Quy định viết tắt là 'QĐ' (không dùng 'QyĐ' của NĐ 30)")
        elif m_draft:
            extracted["is_draft_number"] = True
            if m_draft.group(2) != "-":
                issues.append("giữa số và ký hiệu tên loại phải là dấu gạch nối (-)")
            if m_draft.group(4) != "/":
                issues.append("giữa chữ viết tắt tên loại và tên cơ quan phải là dấu gạch chéo (/)")
        else:
            issues.append("chưa đúng mẫu 'Số XX-LOẠI/CQ' (VD: Số 127-QĐ/TW, Số 05-HD/VPTW)")

        if doc.source_type == "docx":
            if so_p.font_size_pt and not _near(so_p.font_size_pt, 14.0, tol=0.3):
                issues.append(f"cỡ chữ {fmt_pt(so_p.font_size_pt)} (chuẩn HD 05 là đúng 14 pt)")
            if so_p.bold or so_p.italic:
                issues.append("số và ký hiệu phải kiểu chữ đứng (không đậm/nghiêng)")

        if issues:
            findings.append(Finding(
                code="HD05-SO-KY-HIEU",
                category="Số, ký hiệu văn bản",
                severity=Severity.ERROR,
                title="Số và ký hiệu văn bản chưa đúng HD 05-HD/VPTW",
                message="; ".join(issues) + ".",
                regulation_ref="HD 05-HD/VPTW, II.I.3.1.2, 3.2.2 & PL 2",
                expected="Số 05-HD/VPTW (14 pt, đứng, không dấu ':', '-' sau số, '/' trước tên CQ)",
                actual=raw_so,
                location=so_p.location_label,
                suggestion="Chỉnh lại đúng cấu trúc: 'Số 05-HD/VPTW' (không dấu ':', số < 10 thêm 0, cỡ 14 pt đứng).",
            ))
        else:
            findings.append(Finding(
                code="HD05-SO-KY-HIEU",
                category="Số, ký hiệu văn bản",
                severity=Severity.PASS,
                title="Số và ký hiệu văn bản đúng HD 05-HD/VPTW",
                message=f"'{raw_so}' đúng quy cách.",
                regulation_ref="HD 05-HD/VPTW, II.I.3 & PL 2",
                expected="Số XX-LOẠI/CQ (14 pt, đứng)",
                actual=raw_so,
                location=so_p.location_label,
            ))

    # --- 4. Địa danh và ngày, tháng, năm (ngày < 10 và tháng < 3 thêm số 0, cỡ 14 nghiêng) ---
    date_rx = re.compile(r"^(.+?)(,?)\s+ngày\s*(\d{1,2}|\.{2,}|…+)?\s+tháng\s*(\d{1,2}|\.{2,}|…+)?\s+năm\s*(\d{4}|\.{2,}|…+)?\.?$", re.IGNORECASE)
    date_p = None
    date_m = None
    for p in top:
        m = date_rx.match(norm_ws(p.text))
        if m:
            date_p, date_m = p, m
            break

    if not date_p or not date_m:
        findings.append(Finding(
            code="HD05-DATE-PLACE",
            category="Địa danh & Thời gian",
            severity=Severity.ERROR,
            title="Không tìm thấy địa danh và ngày, tháng, năm ban hành",
            message="Không phát hiện dòng 'Địa danh, ngày ... tháng ... năm ...' dưới tiêu đề.",
            regulation_ref="HD 05-HD/VPTW, II.I.4 & PL 2",
            expected="Hà Nội, ngày 03 tháng 02 năm 2026 (14 pt, nghiêng)",
            actual="Không tìm thấy",
        ))
    else:
        place, comma, day_s, month_s, _ = date_m.groups()
        day_s = day_s or ""
        month_s = month_s or ""
        raw_dt = norm_ws(date_p.text)
        extracted["dia_danh_ngay"] = raw_dt
        issues = []
        if comma != ",":
            issues.append("thiếu dấu phẩy (,) giữa địa danh và ngày")
        if place and place[0].islower():
            issues.append(f"chữ cái đầu địa danh '{place}' phải viết hoa")
        if day_s.isdigit():
            dv = int(day_s)
            if dv < 1 or dv > 31:
                issues.append(f"ngày '{day_s}' không hợp lệ")
            elif dv < 10 and len(day_s) < 2:
                issues.append(f"ngày '{day_s}' dưới 10 phải thêm số 0 ('0{day_s}')")
        if month_s.isdigit():
            mv = int(month_s)
            if mv < 1 or mv > 12:
                issues.append(f"tháng '{month_s}' không hợp lệ")
            elif mv < 3 and len(month_s) < 2:
                issues.append(f"tháng '{month_s}' dưới 3 phải thêm số 0 ('0{month_s}')")
        if raw_dt.endswith("."):
            issues.append("không đặt dấu chấm (.) ở cuối dòng ngày tháng")
        if doc.source_type == "docx":
            if date_p.font_size_pt and not _near(date_p.font_size_pt, 14.0, tol=0.3):
                issues.append(f"cỡ chữ {fmt_pt(date_p.font_size_pt)} (chuẩn HD 05 là 14 pt)")
            if not date_p.italic:
                issues.append("phải kiểu chữ NGHIÊNG")
            if date_p.bold:
                issues.append("không được in đậm")
        if issues:
            findings.append(Finding(
                code="HD05-DATE-PLACE",
                category="Địa danh & Thời gian",
                severity=Severity.ERROR,
                title="Địa danh, ngày tháng chưa đúng HD 05-HD/VPTW",
                message="; ".join(issues) + ".",
                regulation_ref="HD 05-HD/VPTW, II.I.4.2 & PL 2",
                expected="Địa danh, ngày 03 tháng 02 năm 2026 (14 pt, nghiêng)",
                actual=raw_dt,
                location=date_p.location_label,
            ))
        else:
            findings.append(Finding(
                code="HD05-DATE-PLACE",
                category="Địa danh & Thời gian",
                severity=Severity.PASS,
                title="Địa danh và ngày, tháng, năm đúng quy định",
                message=f"'{raw_dt}' đúng quy cách HD 05-HD/VPTW.",
                regulation_ref="HD 05-HD/VPTW, II.I.4 & PL 2",
                expected="14 pt, nghiêng, thêm 0 ngày < 10 và tháng < 3",
                actual=raw_dt,
                location=date_p.location_label,
            ))

    return findings


def _check_doc_type_and_subject(doc: ParsedDocument, extracted: Dict[str, object]) -> Tuple[List[Finding], str]:
    findings: List[Finding] = []
    doc_kind = "Không xác định"
    so_txt = str(extracted.get("so_ky_hieu", ""))

    # Nếu Số/ký hiệu chứa -CV/ thì nhận diện là Công văn
    is_cv = bool(re.search(r"[-/]CV/", so_txt))
    type_p: Optional[ParagraphInfo] = None
    for p in doc.body_paragraphs[:15]:
        t = norm_ws(p.text)
        if not t:
            continue
        tu = normalize_hoa_variant(t).upper()
        for title in HD05_DOC_TYPE_TITLES:
            if tu == normalize_hoa_variant(title).upper():
                type_p = p
                doc_kind = title[0] + title[1:].lower()
                break
        if type_p:
            break

    if type_p:
        raw_tp = norm_ws(type_p.text)
        extracted["ten_loai"] = raw_tp
        issues = []
        if doc.source_type == "docx":
            if type_p.font_size_pt and not _in_range(type_p.font_size_pt, 15.0, 16.0, tol=0.3):
                issues.append(f"cỡ chữ {fmt_pt(type_p.font_size_pt)} (chuẩn HD 05 là 15–16 pt)")
            if not type_p.bold:
                issues.append("chưa in đậm")
            if type_p.italic:
                issues.append("không được in nghiêng")
            if type_p.alignment and type_p.alignment != "center":
                issues.append("phải canh giữa")
        if issues:
            findings.append(Finding(
                code="HD05-DOC-TYPE",
                category="Tên loại & Trích yếu",
                severity=Severity.ERROR,
                title="Thể loại văn bản chưa đúng kỹ thuật HD 05-HD/VPTW",
                message="; ".join(issues) + ".",
                regulation_ref="HD 05-HD/VPTW, II.I.5 & PL 2",
                expected="IN HOA, cỡ 15–16 pt, đứng, đậm, canh giữa",
                actual=raw_tp,
                location=type_p.location_label,
            ))
        else:
            findings.append(Finding(
                code="HD05-DOC-TYPE",
                category="Tên loại & Trích yếu",
                severity=Severity.PASS,
                title=f"Thể loại văn bản '{raw_tp}' đúng quy định",
                message="Đúng kiểu chữ và cỡ chữ 15–16 pt đứng đậm.",
                regulation_ref="HD 05-HD/VPTW, II.I.5 & PL 2",
                expected="IN HOA, 15–16 pt, đứng, đậm, canh giữa",
                actual=raw_tp,
                location=type_p.location_label,
            ))

        # Trích yếu & 05 dấu gạch nối (-----) bên dưới
        b_idx = next((i for i, bp in enumerate(doc.body_paragraphs) if bp is type_p), -1)
        subj_p = None
        if b_idx >= 0:
            for bp in doc.body_paragraphs[b_idx + 1:b_idx + 4]:
                bt = norm_ws(bp.text)
                if bt and not re.fullmatch(r"[\-–—_*\.=\s]+", bt):
                    subj_p = bp
                    break
        if subj_p:
            raw_subj = norm_ws(subj_p.text)
            extracted["trich_yeu"] = raw_subj
            s_issues = []
            if doc.source_type == "docx":
                if subj_p.font_size_pt and not _in_range(subj_p.font_size_pt, 14.0, 15.0, tol=0.3):
                    s_issues.append(f"cỡ chữ trích yếu {fmt_pt(subj_p.font_size_pt)} (chuẩn HD 05 là 14–15 pt)")
                if not subj_p.bold:
                    s_issues.append("trích yếu chưa in đậm")
                if subj_p.italic:
                    s_issues.append("trích yếu không được in nghiêng")
            # Kiểm tra có 05 dấu gạch nối "-----" dưới trích yếu
            s_idx = next((i for i, bp in enumerate(doc.body_paragraphs) if bp is subj_p), -1)
            found_5_dashes = False
            if s_idx >= 0:
                for nxt in doc.body_paragraphs[s_idx + 1:s_idx + 3]:
                    nt = norm_ws(nxt.text)
                    if nt == "-----":
                        found_5_dashes = True
                        break
                    if re.fullmatch(r"\-+", nt) and len(nt) != 5:
                        s_issues.append(f"có {len(nt)} dấu gạch nối dưới trích yếu (HD 05 quy định đúng 05 dấu '-----')")
                        found_5_dashes = True
                        break
                    if nt:
                        break
            if not found_5_dashes:
                s_issues.append("thiếu dòng 05 dấu gạch nối (-----) ngăn cách trích yếu với nội dung")

            if s_issues:
                findings.append(Finding(
                    code="HD05-SUBJECT",
                    category="Tên loại & Trích yếu",
                    severity=Severity.WARNING if len(s_issues) == 1 and "05 dấu gạch nối" in s_issues[0] else Severity.ERROR,
                    title="Trích yếu nội dung chưa đúng HD 05-HD/VPTW",
                    message="; ".join(s_issues) + ".",
                    regulation_ref="HD 05-HD/VPTW, II.I.5.2.1 & PL 2",
                    expected="In thường, 14–15 pt, đứng, đậm, phía dưới có 05 dấu gạch nối (-----)",
                    actual=raw_subj[:80],
                    location=subj_p.location_label,
                ))
            else:
                findings.append(Finding(
                    code="HD05-SUBJECT",
                    category="Tên loại & Trích yếu",
                    severity=Severity.PASS,
                    title="Trích yếu nội dung và dòng '-----' đúng quy định",
                    message=f"'{raw_subj[:80]}' đúng cỡ chữ và có 05 dấu gạch nối bên dưới.",
                    regulation_ref="HD 05-HD/VPTW, II.I.5.2.1 & PL 2",
                    expected="14–15 pt, đứng, đậm, có '-----'",
                    actual=raw_subj[:80],
                    location=subj_p.location_label,
                ))
    elif is_cv:
        doc_kind = "Công văn"
        cv_subj = next((p for p in get_top_region(doc, 30) if re.match(r"^(về việc|v/v)\b", norm_ws(p.text), re.IGNORECASE)), None)
        if cv_subj:
            raw_cv = norm_ws(cv_subj.text)
            extracted["trich_yeu"] = raw_cv
            issues = []
            if raw_cv.startswith("V/v"):
                issues.append("HD 05-HD/VPTW trình bày trích yếu công văn là 'về việc ...' (chữ thường, nghiêng), không dùng 'V/v' như NĐ 30")
            if doc.source_type == "docx":
                if cv_subj.font_size_pt and not _near(cv_subj.font_size_pt, 12.0, tol=0.3):
                    issues.append(f"cỡ chữ {fmt_pt(cv_subj.font_size_pt)} (chuẩn Công văn HD 05 là 12 pt)")
                if not cv_subj.italic:
                    issues.append("phải kiểu chữ NGHIÊNG")
                if cv_subj.bold:
                    issues.append("không được in đậm")
            if issues:
                findings.append(Finding(
                    code="HD05-CV-SUBJECT",
                    category="Tên loại & Trích yếu",
                    severity=Severity.ERROR,
                    title="Trích yếu Công văn chưa đúng HD 05-HD/VPTW",
                    message="; ".join(issues) + ".",
                    regulation_ref="HD 05-HD/VPTW, II.I.5.2.3 & PL 2",
                    expected="'về việc ...', in thường, 12 pt, nghiêng",
                    actual=raw_cv[:80],
                    location=cv_subj.location_label,
                ))
            else:
                findings.append(Finding(
                    code="HD05-CV-SUBJECT",
                    category="Tên loại & Trích yếu",
                    severity=Severity.PASS,
                    title="Trích yếu Công văn đúng HD 05-HD/VPTW",
                    message=f"'{raw_cv[:80]}' đúng cỡ 12 pt, nghiêng.",
                    regulation_ref="HD 05-HD/VPTW, II.I.5.2.3 & PL 2",
                    expected="'về việc ...', 12 pt, nghiêng",
                    actual=raw_cv[:80],
                    location=cv_subj.location_label,
                ))

    return findings, doc_kind


def _check_body_and_legal_basis(doc: ParsedDocument, extracted: Optional[Dict[str, object]] = None) -> List[Finding]:
    findings: List[Finding] = []
    if not doc.body_paragraphs:
        return findings

    subj_text = norm_ws(str((extracted or {}).get("trich_yeu", "")))
    type_text = norm_ws(str((extracted or {}).get("ten_loai", "")))

    # 1. Căn cứ ban hành (HD 05 6.2.3: mỗi căn cứ bắt đầu bằng 1 dấu gạch ngang '-', cuối ';', căn cứ cuối '.')
    basis_ps = [
        p for p in doc.body_paragraphs
        if re.match(r"^[\-–—]?\s*(Căn\s+cứ|Thực\s+hiện|Theo\s+đề\s+nghị)\b", norm_ws(p.text), re.IGNORECASE)
        and len(norm_ws(p.text)) > 20
    ]
    if basis_ps:
        issues = []
        for i, bp in enumerate(basis_ps):
            bt = norm_ws(bp.text)
            if not bt.startswith("-"):
                issues.append(f"{bp.location_label}: thiếu dấu gạch ngang (-) đầu dòng căn cứ")
            if i < len(basis_ps) - 1 and not bt.endswith(";"):
                issues.append(f"{bp.location_label}: thiếu dấu chấm phẩy (;) cuối căn cứ")
            elif i == len(basis_ps) - 1 and not bt.endswith("."):
                issues.append(f"{bp.location_label}: căn cứ cuối cùng phải có dấu chấm (.)")
        if issues:
            findings.append(Finding(
                code="HD05-LEGAL-BASIS",
                category="Nội dung văn bản",
                severity=Severity.WARNING,
                title="Phần căn cứ ban hành chưa đúng quy tắc HD 05-HD/VPTW",
                message="; ".join(issues[:5]) + ".",
                regulation_ref="HD 05-HD/VPTW, II.I.6.2.3",
                expected="Mỗi căn cứ bắt đầu bằng '-', cuối ';', căn cứ cuối '.'",
                actual=f"{len(issues)} lỗi trong {len(basis_ps)} căn cứ",
                location=basis_ps[0].location_label,
                suggestion="Thêm dấu '-' trước mỗi căn cứ (nếu là dòng riêng), đặt ';' cuối dòng và '.' ở căn cứ cuối.",
            ))
        else:
            findings.append(Finding(
                code="HD05-LEGAL-BASIS",
                category="Nội dung văn bản",
                severity=Severity.PASS,
                title="Phần căn cứ ban hành đúng HD 05-HD/VPTW",
                message=f"Cả {len(basis_ps)} căn cứ đều có dấu '-' đầu dòng và dấu câu kết thúc chuẩn.",
                regulation_ref="HD 05-HD/VPTW, II.I.6.2.3",
                expected="'-' đầu dòng, ';' giữa, '.' cuối",
                actual=f"{len(basis_ps)} căn cứ đạt",
            ))

    # 2. Định dạng nội dung: 14-15 pt, justify, lùi 10mm, spacing >= 6pt, Line spacing Exactly 18-22pt
    content_ps = [
        p for p in doc.body_paragraphs
        if len(norm_ws(p.text)) >= 60
        and norm_ws(p.text) != norm_ws(p.text).upper()
        and norm_ws(p.text) not in (subj_text, type_text)
        and not (p.bold and p.alignment == "center")
        and not re.match(r"^(Kính\s+gửi|Kính\s+trình|Nơi\s+nhận)", norm_ws(p.text), re.IGNORECASE)
    ]
    if doc.source_type == "docx" and content_ps:
        bad_size = [p for p in content_ps if p.font_size_pt and not _in_range(p.font_size_pt, 14.0, 15.0, tol=0.3)]
        bad_align = [p for p in content_ps if p.alignment != "both"]
        bad_indent = [
            p for p in content_ps
            if (p.first_line_indent_mm is None and not re.match(r"^(\d+\.|[a-zđ]\)|\-)\s", norm_ws(p.text)))
            or (p.first_line_indent_mm is not None and not (8.0 <= p.first_line_indent_mm <= 13.5))
        ]
        bad_line = []
        for p in content_ps:
            if p.line_spacing_rule == "exact" and p.line_spacing_val is not None:
                if not (17.5 <= p.line_spacing_val <= 22.5):
                    bad_line.append((p.location_label, f"Exactly {p.line_spacing_val:.1f} pt"))
            elif p.line_spacing_rule == "auto" or p.line_spacing_rule is None:
                bad_line.append((p.location_label, f"Auto/Single ({p.line_spacing_val or 1.0}) — chuẩn Exactly 18–22 pt"))
            elif p.line_spacing_rule == "atLeast" and p.line_spacing_val is not None:
                if not (17.5 <= p.line_spacing_val <= 22.5):
                    bad_line.append((p.location_label, f"At least {p.line_spacing_val:.1f} pt"))
        bad_sp = [p for p in content_ps if max(p.space_before_pt or 0, p.space_after_pt or 0) < 5.5 and ((p.space_before_pt or 0) + (p.space_after_pt or 0)) < 5.5]

        if bad_size:
            findings.append(Finding(
                code="HD05-BODY-SIZE",
                category="Nội dung văn bản",
                severity=Severity.ERROR,
                title="Cỡ chữ nội dung chưa đúng chuẩn HD 05-HD/VPTW (14–15 pt)",
                message=f"Có {len(bad_size)}/{len(content_ps)} đoạn sai cỡ chữ (VD: {bad_size[0].location_label} là {fmt_pt(bad_size[0].font_size_pt)}).",
                regulation_ref="HD 05-HD/VPTW, PL 2, Mục 6",
                expected="14–15 pt",
                actual=fmt_pt(bad_size[0].font_size_pt),
                location=bad_size[0].location_label,
                suggestion="Chỉnh cỡ chữ nội dung văn bản Đảng về 14 pt hoặc 15 pt.",
            ))
        else:
            findings.append(Finding(
                code="HD05-BODY-SIZE",
                category="Nội dung văn bản",
                severity=Severity.PASS,
                title="Cỡ chữ nội dung đạt chuẩn HD 05-HD/VPTW (14–15 pt)",
                message=f"Tất cả {len(content_ps)} đoạn nội dung đều dùng cỡ 14–15 pt.",
                regulation_ref="HD 05-HD/VPTW, PL 2, Mục 6",
                expected="14–15 pt",
                actual="Đạt",
            ))

        if bad_align:
            findings.append(Finding(
                code="HD05-BODY-ALIGN",
                category="Nội dung văn bản",
                severity=Severity.ERROR,
                title="Nội dung chưa dàn đều hai lề (Justify)",
                message=f"Có {len(bad_align)}/{len(content_ps)} đoạn chưa dàn đều hai lề.",
                regulation_ref="HD 05-HD/VPTW, II.I.6.2.2",
                expected="Canh đều hai lề (Justify)",
                actual=f"{len(bad_align)} đoạn sai",
                location=bad_align[0].location_label,
            ))
        else:
            findings.append(Finding(
                code="HD05-BODY-ALIGN",
                category="Nội dung văn bản",
                severity=Severity.PASS,
                title="Nội dung dàn đều hai lề đúng quy định",
                message="Tất cả đoạn nội dung đều Justify.",
                regulation_ref="HD 05-HD/VPTW, II.I.6.2.2",
                expected="Justify",
                actual="Justify",
            ))

        if bad_indent:
            findings.append(Finding(
                code="HD05-BODY-INDENT",
                category="Nội dung văn bản",
                severity=Severity.WARNING,
                title="Lùi đầu dòng nội dung chưa sát 10 mm",
                message=f"Có {len(bad_indent)}/{len(content_ps)} đoạn lùi đầu dòng khác ~10 mm (VD: {bad_indent[0].location_label} là {fmt_mm(bad_indent[0].first_line_indent_mm)}).",
                regulation_ref="HD 05-HD/VPTW, II.I.6.2.2",
                expected="Khoảng 10 mm (1 cm)",
                actual=fmt_mm(bad_indent[0].first_line_indent_mm),
                location=bad_indent[0].location_label,
            ))
        else:
            findings.append(Finding(
                code="HD05-BODY-INDENT",
                category="Nội dung văn bản",
                severity=Severity.PASS,
                title="Lùi đầu dòng nội dung đạt chuẩn (~10 mm)",
                message="Các đoạn nội dung đều lùi đầu dòng khoảng 10 mm.",
                regulation_ref="HD 05-HD/VPTW, II.I.6.2.2",
                expected="~10 mm",
                actual="Đạt",
            ))

        if bad_line:
            findings.append(Finding(
                code="HD05-BODY-LINESPACING",
                category="Nội dung văn bản",
                severity=Severity.WARNING,
                title="Giãn dòng chưa đặt Exactly từ 18 pt đến 22 pt",
                message=f"Có {len(bad_line)}/{len(content_ps)} đoạn chưa đạt (VD: {bad_line[0][0]} là {bad_line[0][1]}).",
                regulation_ref="HD 05-HD/VPTW, II.I.6.2.2",
                expected="Exactly từ 18 pt đến 22 pt",
                actual=bad_line[0][1],
                location=bad_line[0][0],
                suggestion="Vào Paragraph → Line spacing → chọn Exactly và nhập 18–22 pt.",
            ))
        else:
            findings.append(Finding(
                code="HD05-BODY-LINESPACING",
                category="Nội dung văn bản",
                severity=Severity.PASS,
                title="Giãn dòng Exactly 18–22 pt đúng quy định",
                message="Các đoạn nội dung đạt chuẩn giãn dòng HD 05-HD/VPTW.",
                regulation_ref="HD 05-HD/VPTW, II.I.6.2.2",
                expected="Exactly 18–22 pt",
                actual="Đạt",
            ))

        if bad_sp:
            findings.append(Finding(
                code="HD05-BODY-PARASPACING",
                category="Nội dung văn bản",
                severity=Severity.WARNING,
                title="Khoảng cách giữa các đoạn nhỏ hơn 6 pt",
                message=f"Có {len(bad_sp)}/{len(content_ps)} đoạn có Spacing < 6 pt.",
                regulation_ref="HD 05-HD/VPTW, II.I.6.2.2",
                expected="Spacing tối thiểu 6 pt",
                actual=f"{len(bad_sp)} đoạn < 6 pt",
                location=bad_sp[0].location_label,
            ))
        else:
            findings.append(Finding(
                code="HD05-BODY-PARASPACING",
                category="Nội dung văn bản",
                severity=Severity.PASS,
                title="Khoảng cách đoạn đạt chuẩn (>= 6 pt)",
                message="Tất cả đoạn nội dung có khoảng cách tối thiểu 6 pt.",
                regulation_ref="HD 05-HD/VPTW, II.I.6.2.2",
                expected=">= 6 pt",
                actual="Đạt",
            ))

    # 3. Kết thúc nội dung có dấu chấm (.) hoặc (./.)
    last_p = None
    for p in reversed(doc.body_paragraphs):
        t = norm_ws(p.text)
        if not t or re.fullmatch(r"[\-–—_*\.=\s]+", t):
            continue
        if re.match(r"^(Nơi nhận|Lưu|T/M|K/T|T/L|Q\.)", t, re.IGNORECASE):
            continue
        if len(t) >= 20:
            last_p = p
            break
    if last_p:
        lt = norm_ws(last_p.text)
        if lt.endswith(".") or lt.endswith("./."):
            findings.append(Finding(
                code="HD05-ENDING",
                category="Nội dung văn bản",
                severity=Severity.PASS,
                title="Kết thúc nội dung văn bản có dấu chấm",
                message=f"Câu cuối kết thúc bằng '{lt[-3:]}'.",
                regulation_ref="HD 05-HD/VPTW, II.I.6.2.2",
                expected="Kết thúc bằng dấu chấm (.)",
                actual=lt[-3:],
                location=last_p.location_label,
            ))
        else:
            findings.append(Finding(
                code="HD05-ENDING",
                category="Nội dung văn bản",
                severity=Severity.WARNING,
                title="Kết thúc nội dung văn bản thiếu dấu chấm (.)",
                message=f"Đoạn cuối kết thúc bằng '{lt[-15:]}'.",
                regulation_ref="HD 05-HD/VPTW, II.I.6.2.2",
                expected="Kết thúc bằng dấu chấm (.)",
                actual=lt[-10:],
                location=last_p.location_label,
            ))

    return findings


def _check_recipient_and_signer(doc: ParsedDocument, doc_kind: str, extracted: Dict[str, object]) -> List[Finding]:
    findings: List[Finding] = []
    bottom = get_bottom_region(doc, max_items=40)

    # --- 1. Kính gửi (Công văn) / Kính trình (Tờ trình) ---
    kg_p = next((p for p in doc.paragraphs[:50] if re.match(r"^(Kính\s+gửi|Kính\s+trình)\b", norm_ws(p.text), re.IGNORECASE)), None)
    if kg_p:
        raw_kg = norm_ws(kg_p.text)
        issues = []
        if doc_kind == "Tờ trình" and raw_kg.lower().startswith("kính gửi"):
            issues.append("đối với thể loại Tờ trình, HD 05-HD/VPTW dùng 'Kính trình:' (không dùng 'Kính gửi:')")
        if ":" not in raw_kg:
            issues.append("thiếu dấu hai chấm (:) sau 'Kính gửi'/'Kính trình'")
        if doc.source_type == "docx":
            if kg_p.font_size_pt and not _near(kg_p.font_size_pt, 14.0, tol=0.3):
                issues.append(f"cỡ chữ từ 'Kính gửi/Kính trình' là {fmt_pt(kg_p.font_size_pt)} (chuẩn 14 pt)")
            # Kiểm tra run đầu ("Kính gửi:"/"Kính trình:") có nghiêng không
            first_run_italic = bool(kg_p.runs and kg_p.runs[0].italic)
            if not (kg_p.italic or first_run_italic):
                issues.append("từ 'Kính gửi:'/'Kính trình:' phải kiểu chữ NGHIÊNG (theo PL 2)")
        if issues:
            findings.append(Finding(
                code="HD05-KINH-GUI",
                category="Nơi nhận & Người ký",
                severity=Severity.WARNING,
                title="Phần 'Kính gửi:' / 'Kính trình:' chưa đúng HD 05-HD/VPTW",
                message="; ".join(issues) + ".",
                regulation_ref="HD 05-HD/VPTW, II.I.9.2.3–9.2.5 & PL 2",
                expected="14 pt, nghiêng (Tờ trình dùng 'Kính trình:')",
                actual=raw_kg[:80],
                location=kg_p.location_label,
            ))
        else:
            findings.append(Finding(
                code="HD05-KINH-GUI",
                category="Nơi nhận & Người ký",
                severity=Severity.PASS,
                title="Phần 'Kính gửi:' / 'Kính trình:' đúng quy định",
                message="Đúng cú pháp, cỡ 14 pt nghiêng.",
                regulation_ref="HD 05-HD/VPTW, II.I.9.2 & PL 2",
                expected="14 pt, nghiêng",
                actual=raw_kg[:80],
                location=kg_p.location_label,
            ))

    # --- 2. Nơi nhận (14 pt, đứng, có gạch chân; danh sách 12 pt, đứng) ---
    nn_p = next((p for p in bottom if re.match(r"^Nơi\s+nhận\s*:?", norm_ws(p.text), re.IGNORECASE)), None)
    if not nn_p:
        findings.append(Finding(
            code="HD05-NOI-NHAN",
            category="Nơi nhận & Người ký",
            severity=Severity.ERROR,
            title="Thiếu thành phần 'Nơi nhận:'",
            message="Không tìm thấy mục 'Nơi nhận:' ở góc trái phía dưới nội dung.",
            regulation_ref="HD 05-HD/VPTW, II.I.9 & PL 2",
            expected="'Nơi nhận:' (14 pt, đứng, gạch chân) + danh sách (12 pt, đứng)",
            actual="Không tìm thấy",
        ))
    else:
        raw_nn = norm_ws(nn_p.text)
        issues = []
        if not raw_nn.startswith("Nơi nhận:"):
            issues.append("cần viết đúng 'Nơi nhận:' có dấu hai chấm")
        if doc.source_type == "docx":
            if nn_p.font_size_pt and not _near(nn_p.font_size_pt, 14.0, tol=0.3):
                issues.append(f"cỡ chữ 'Nơi nhận:' là {fmt_pt(nn_p.font_size_pt)} (chuẩn HD 05 là 14 pt, không phải 12 pt như NĐ 30)")
            if nn_p.italic:
                issues.append("'Nơi nhận:' trong HD 05 là kiểu ĐỨNG (không nghiêng như NĐ 30)")
            if not (nn_p.underline or nn_p.has_bottom_border):
                issues.append("'Nơi nhận:' cần có gạch chân (đường kẻ nét liền dưới cụm từ)")
        if nn_p.in_table and nn_p.table_index is not None:
            tbl = doc.tables[nn_p.table_index - 1]
            cell_ps = tbl.rows[(nn_p.row_index or 1) - 1][(nn_p.col_index or 1) - 1]
            started = False
            nn_list = []
            for cp in cell_ps:
                if cp is nn_p:
                    started = True
                    continue
                if started and norm_ws(cp.text):
                    nn_list.append(cp)
            if nn_list:
                if doc.source_type == "docx":
                    wrong_sz = [x for x in nn_list if x.font_size_pt and not _near(x.font_size_pt, 12.0, tol=0.3)]
                    if wrong_sz:
                        issues.append(f"danh sách nơi nhận cỡ {fmt_pt(wrong_sz[0].font_size_pt)} (chuẩn HD 05 là 12 pt, không phải 11 pt)")
                if not norm_ws(nn_list[-1].text).endswith("."):
                    issues.append("dòng lưu cuối cùng phải kết thúc bằng dấu chấm (.)")
                if kg_p and not any("như trên" in norm_ws(x.text).lower() for x in nn_list):
                    issues.append("công văn/tờ trình có Kính gửi/Kính trình thì dòng đầu Nơi nhận cần có 'Như trên'")

        if issues:
            findings.append(Finding(
                code="HD05-NOI-NHAN",
                category="Nơi nhận & Người ký",
                severity=Severity.ERROR,
                title="Mục 'Nơi nhận:' chưa đúng HD 05-HD/VPTW",
                message="; ".join(issues) + ".",
                regulation_ref="HD 05-HD/VPTW, II.I.9.2 & PL 2",
                expected="'Nơi nhận:' 14 pt đứng gạch chân; danh sách 12 pt đứng",
                actual=raw_nn,
                location=nn_p.location_label,
            ))
        else:
            findings.append(Finding(
                code="HD05-NOI-NHAN",
                category="Nơi nhận & Người ký",
                severity=Severity.PASS,
                title="Mục 'Nơi nhận:' đúng HD 05-HD/VPTW",
                message="Đúng định dạng 14 pt đứng gạch chân, danh sách 12 pt đứng.",
                regulation_ref="HD 05-HD/VPTW, II.I.9.2 & PL 2",
                expected="'Nơi nhận:' 14 pt đứng gạch chân; danh sách 12 pt đứng",
                actual=raw_nn,
                location=nn_p.location_label,
            ))

    # --- 3. Quyền hạn ký (T/M, K/T, T/L, Q.) — cảnh báo nếu nhầm TM./KT./TL. của NĐ 30 ---
    signer_ps: List[ParagraphInfo] = []
    if nn_p and nn_p.in_table and nn_p.table_index is not None:
        tbl = doc.tables[nn_p.table_index - 1]
        r_idx = (nn_p.row_index or 1) - 1
        if tbl.num_cols >= 2 and r_idx < len(tbl.rows):
            signer_ps = [p for p in tbl.rows[r_idx][-1] if norm_ws(p.text)]
    else:
        signer_ps = bottom

    nd30_mix_rx = re.compile(r"^(TM|KT|TL|TUQ)\.\s+")
    hd05_auth_rx = re.compile(r"^(T/M|K/T|T/L|Q\.)\s+(.+)$")
    for p in signer_ps:
        t = norm_ws(p.text)
        if nd30_mix_rx.match(t) and t == t.upper():
            findings.append(Finding(
                code="HD05-SIGNER-AUTH-MIX",
                category="Nơi nhận & Người ký",
                severity=Severity.ERROR,
                title="Dùng sai ký hiệu quyền hạn ký (nhầm với NĐ 30/2020)",
                message=f"Phát hiện '{t}' dùng dấu chấm (TM., KT., TL., TUQ.). Văn bản Đảng theo HD 05-HD/VPTW phải dùng dấu gạch chéo: T/M, K/T, T/L (riêng quyền cấp trưởng dùng Q.).",
                regulation_ref="HD 05-HD/VPTW, II.I.7.1.1",
                expected="T/M, K/T, T/L, Q.",
                actual=t,
                location=p.location_label,
                suggestion="Đổi 'TM.' → 'T/M', 'KT.' → 'K/T', 'TL.' → 'T/L'.",
            ))
            break
        if hd05_auth_rx.match(t):
            extracted["quyen_han_ky"] = t
            if doc.source_type == "docx":
                issues = []
                if p.font_size_pt and not _near(p.font_size_pt, 14.0, tol=0.3):
                    issues.append(f"cỡ chữ {fmt_pt(p.font_size_pt)} (chuẩn HD 05 là 14 pt)")
                if not p.bold:
                    issues.append("quyền hạn ký phải in ĐẬM")
                if issues:
                    findings.append(Finding(
                        code="HD05-SIGNER-AUTH",
                        category="Nơi nhận & Người ký",
                        severity=Severity.ERROR,
                        title="Quyền hạn ký chưa đúng kỹ thuật HD 05-HD/VPTW",
                        message="; ".join(issues) + ".",
                        regulation_ref="HD 05-HD/VPTW, PL 2, Mục 7",
                        expected="IN HOA, 14 pt, đứng, đậm",
                        actual=t,
                        location=p.location_label,
                    ))
                else:
                    findings.append(Finding(
                        code="HD05-SIGNER-AUTH",
                        category="Nơi nhận & Người ký",
                        severity=Severity.PASS,
                        title="Quyền hạn ký đúng HD 05-HD/VPTW",
                        message=f"'{t}' đúng ký hiệu, cỡ 14 pt, đứng, đậm.",
                        regulation_ref="HD 05-HD/VPTW, II.I.7.1.1 & PL 2",
                        expected="T/M, K/T, T/L, Q. (14 pt, đứng, đậm)",
                        actual=t,
                        location=p.location_label,
                    ))
            break

    # Chức vụ người ký (PL 2 trang 33: IN HOA, 14 pt, đứng — KHÔNG đậm)
    if signer_ps:
        auth_idx = next((i for i, p in enumerate(signer_ps) if hd05_auth_rx.match(norm_ws(p.text))), -1)
        if auth_idx >= 0 and auth_idx + 1 < len(signer_ps):
            pos_p = signer_ps[auth_idx + 1]
            pt = norm_ws(pos_p.text)
            if pt == pt.upper() and len(pt) >= 3 and doc.source_type == "docx":
                if pos_p.bold:
                    findings.append(Finding(
                        code="HD05-SIGNER-POS-BOLD",
                        category="Nơi nhận & Người ký",
                        severity=Severity.WARNING,
                        title="Chức vụ người ký đang in đậm (PL 2 HD 05 ghi kiểu đứng, không đậm)",
                        message=f"'{pt}' đang in đậm. Theo bảng mẫu Phụ lục 2 HD 05-HD/VPTW, dòng quyền hạn in đậm, dòng chức vụ kiểu đứng (không đậm).",
                        regulation_ref="HD 05-HD/VPTW, PL 2, Mục 7 (trang 33)",
                        expected="IN HOA, 14 pt, đứng (không đậm)",
                        actual=f"{pt} (đang đậm)",
                        location=pos_p.location_label,
                    ))

        # Học hàm/học vị trước họ tên
        acad_rx = re.compile(ACADEMIC_TITLES_PATTERN)
        for sp in signer_ps[-4:]:
            st = norm_ws(sp.text)
            if acad_rx.search(st) and st != st.upper():
                findings.append(Finding(
                    code="HD05-SIGNER-TITLE",
                    category="Nơi nhận & Người ký",
                    severity=Severity.ERROR,
                    title="Không được ghi học hàm, học vị, quân hàm trước họ tên người ký",
                    message=f"Phát hiện '{st}'. HD 05-HD/VPTW quy định không ghi học hàm, học vị, quân hàm, danh hiệu trước họ tên người ký.",
                    regulation_ref="HD 05-HD/VPTW, II.I.7.1.3",
                    expected="Họ và tên đầy đủ (14 pt, đứng, đậm)",
                    actual=st,
                    location=sp.location_label,
                ))

        # Họ tên người ký
        name_p = next((p for p in reversed(signer_ps) if norm_ws(p.text) and norm_ws(p.text) != norm_ws(p.text).upper() and len(norm_ws(p.text).split()) in (2, 3, 4, 5)), None)
        if name_p:
            nt = norm_ws(name_p.text)
            extracted["nguoi_ky"] = nt
            if doc.source_type == "docx":
                n_issues = []
                if name_p.font_size_pt and not _near(name_p.font_size_pt, 14.0, tol=0.3):
                    n_issues.append(f"cỡ chữ {fmt_pt(name_p.font_size_pt)} (chuẩn 14 pt)")
                if not name_p.bold:
                    n_issues.append("chưa in đậm")
                if name_p.italic:
                    n_issues.append("không được in nghiêng")
                if n_issues:
                    findings.append(Finding(
                        code="HD05-SIGNER-NAME",
                        category="Nơi nhận & Người ký",
                        severity=Severity.WARNING,
                        title="Họ tên người ký chưa đúng định dạng HD 05-HD/VPTW",
                        message=f"'{nt}': " + "; ".join(n_issues) + ".",
                        regulation_ref="HD 05-HD/VPTW, PL 2, Mục 7",
                        expected="In thường, 14 pt, đứng, đậm",
                        actual=nt,
                        location=name_p.location_label,
                    ))
                else:
                    findings.append(Finding(
                        code="HD05-SIGNER-NAME",
                        category="Nơi nhận & Người ký",
                        severity=Severity.PASS,
                        title="Họ tên người ký đúng quy định",
                        message=f"'{nt}' đúng cỡ 14 pt, đứng, đậm.",
                        regulation_ref="HD 05-HD/VPTW, PL 2, Mục 7",
                        expected="In thường, 14 pt, đứng, đậm",
                        actual=nt,
                        location=name_p.location_label,
                    ))

    return findings


def _check_appendix_and_images(doc: ParsedDocument) -> List[Finding]:
    findings: List[Finding] = []
    # HD 05: Phụ lục đánh số bằng chữ số Ả-rập (Phụ lục 1, Phụ lục 2...)
    roman_apps = [p for p in doc.paragraphs if re.match(r"^Phụ\s+lục\s+[IVXLCDM]+\b", norm_ws(p.text))]
    if roman_apps:
        findings.append(Finding(
            code="HD05-APPENDIX-NUM",
            category="Thành phần bổ sung",
            severity=Severity.WARNING,
            title="Phụ lục đang đánh số La Mã thay vì chữ số Ả-rập",
            message=f"Phát hiện '{norm_ws(roman_apps[0].text)[:40]}'. Theo HD 05-HD/VPTW, văn bản Đảng có từ 02 phụ lục trở lên đánh số bằng chữ số Ả-rập (Phụ lục 1, Phụ lục 2...).",
            regulation_ref="HD 05-HD/VPTW, II.II.1.1",
            expected="Phụ lục 1, Phụ lục 2... (số Ả-rập)",
            actual=norm_ws(roman_apps[0].text)[:40],
            location=roman_apps[0].location_label,
        ))
    return findings


def run_hd05_checks(
    doc: ParsedDocument,
    detected_auto: bool = False,
    detection_reason: str = "",
    report_type: str = "auto",
) -> CheckResult:
    extracted: Dict[str, object] = {}
    findings: List[Finding] = []

    findings.extend(_check_page_setup(doc))
    findings.extend(_check_page_numbers(doc))
    findings.extend(check_font_and_color(doc, "HD05", "HD 05-HD/VPTW, II.IV.1"))
    findings.extend(_check_header_elements(doc, extracted))

    type_findings, doc_kind = _check_doc_type_and_subject(doc, extracted)
    findings.extend(type_findings)

    rep_det = detect_report_type(
        doc, "hd05", doc_kind=doc_kind,
        so_ky_hieu=str(extracted.get("so_ky_hieu", "")),
        trich_yeu=str(extracted.get("trich_yeu", "")),
        requested_type=report_type,
    )
    if rep_det.is_report:
        extracted["loai_bao_cao"] = rep_det.report_type_label
        if rep_det.period_hint:
            extracted["ky_bao_cao"] = rep_det.period_hint
        if doc_kind == "Không xác định" and rep_det.report_type == "bc_chinh_tri":
            doc_kind = "Báo cáo chính trị"
        findings.extend(run_report_specific_checks(doc, "hd05", rep_det, extracted))

    findings.extend(_check_body_and_legal_basis(doc, extracted))
    findings.extend(_check_recipient_and_signer(doc, doc_kind, extracted))
    findings.extend(_check_appendix_and_images(doc))
    findings.extend(check_capitalization_rules(doc, "HD05", "HD 05-HD/VPTW, II.I.6.1 & NĐ 30 PL II"))
    findings.extend(check_typography_and_punctuation(doc, "HD05"))

    meta = DocumentMetadata(
        filename=doc.filename,
        source_type=doc.source_type,
        regulation="hd05",
        regulation_name="Hướng dẫn số 05-HD/VPTW ngày 27/5/2026 (Văn bản của Đảng)",
        detected_automatically=detected_auto,
        detection_reason=detection_reason,
        doc_kind=doc_kind,
        report_type=rep_det.report_type if rep_det.is_report else "",
        report_type_label=rep_det.report_type_label if rep_det.is_report else "",
        page_count_hint=doc.page_count_hint,
        paragraph_count=len([p for p in doc.paragraphs if norm_ws(p.text)]),
        table_count=len(doc.tables),
        section_count=len(doc.sections),
        image_count=len(doc.images),
        extracted_fields=extracted,
    )
    checklist = [ManualChecklistItem(**item) for item in HD05_MANUAL_CHECKLIST]
    res = CheckResult(metadata=meta, findings=findings, manual_checklist=checklist)
    res.compute_summary()
    return res
