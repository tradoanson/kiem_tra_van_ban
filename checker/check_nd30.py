"""Bộ quy tắc kiểm tra theo Nghị định số 30/2020/NĐ-CP ngày 05/3/2020 của Chính phủ."""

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
    ACADEMIC_TITLES_PATTERN,
    MARGIN_TOLERANCE_MM,
    ND30_ABBR_SET,
    ND30_ABBR_TO_TYPE,
    ND30_AUTHORITY_PREFIXES,
    ND30_DOC_TYPES,
    ND30_DOC_TYPE_TITLES,
    ND30_MANUAL_CHECKLIST,
    ND30_MARGINS_MM,
    SIZE_TOLERANCE_MM,
)


def _check_range(val: Optional[float], lo: float, hi: float, tol: float = 0.2) -> bool:
    if val is None:
        return False
    return (lo - tol) <= val <= (hi + tol)


def _check_page_setup(doc: ParsedDocument) -> List[Finding]:
    findings: List[Finding] = []
    if doc.source_type != "docx" or not doc.sections:
        return findings

    for sec in doc.sections:
        loc = f"Section {sec.index}"
        # 1. Khổ giấy A4 (210 x 297 mm)
        w, h = sec.width_mm, sec.height_mm
        is_portrait_a4 = w and h and abs(w - A4_SIZE_MM[0]) <= SIZE_TOLERANCE_MM and abs(h - A4_SIZE_MM[1]) <= SIZE_TOLERANCE_MM
        is_landscape_a4 = w and h and abs(w - A4_SIZE_MM[1]) <= SIZE_TOLERANCE_MM and abs(h - A4_SIZE_MM[0]) <= SIZE_TOLERANCE_MM

        if is_portrait_a4:
            findings.append(Finding(
                code="ND30-PAGE-SIZE",
                category="Khổ giấy & Định lề",
                severity=Severity.PASS,
                title=f"Khổ giấy đúng chuẩn A4 dọc ({loc})",
                message=f"Kích thước trang: {fmt_mm(w)} × {fmt_mm(h)} (chiều dọc).",
                regulation_ref="NĐ 30/2020, PL I, I.1 & I.2",
                expected="210 mm × 297 mm (A4)",
                actual=f"{fmt_mm(w)} × {fmt_mm(h)}",
                location=loc,
            ))
        elif is_landscape_a4:
            findings.append(Finding(
                code="ND30-PAGE-ORIENT",
                category="Khổ giấy & Định lề",
                severity=Severity.INFO,
                title=f"Trang A4 xoay ngang ({loc})",
                message="Khổ A4 trình bày chiều ngang chỉ áp dụng khi có bảng, biểu không tách thành phụ lục riêng.",
                regulation_ref="NĐ 30/2020, PL I, I.2",
                expected="A4 dọc (xoay ngang nếu có bảng biểu lớn)",
                actual=f"{fmt_mm(w)} × {fmt_mm(h)} (ngang)",
                location=loc,
            ))
        else:
            findings.append(Finding(
                code="ND30-PAGE-SIZE",
                category="Khổ giấy & Định lề",
                severity=Severity.ERROR,
                title=f"Khổ giấy không đúng chuẩn A4 ({loc})",
                message=f"Kích thước hiện tại là {fmt_mm(w)} × {fmt_mm(h)}, khác khổ A4 (210 × 297 mm).",
                regulation_ref="NĐ 30/2020, PL I, I.1",
                expected="210 mm × 297 mm (A4)",
                actual=f"{fmt_mm(w)} × {fmt_mm(h)}",
                location=loc,
                suggestion="Vào Layout → Size → chọn A4 (210 mm × 297 mm).",
            ))

        # 2. Định lề trang: Trên/Dưới 20-25mm, Trái 30-35mm, Phải 15-20mm
        margin_checks = [
            ("top", "Lề trên", sec.margin_top_mm),
            ("bottom", "Lề dưới", sec.margin_bottom_mm),
            ("left", "Lề trái", sec.margin_left_mm),
            ("right", "Lề phải", sec.margin_right_mm),
        ]
        bad_margins = []
        ok_parts = []
        for key, label, val in margin_checks:
            lo, hi = ND30_MARGINS_MM[key]
            if _check_range(val, lo, hi, tol=MARGIN_TOLERANCE_MM):
                ok_parts.append(f"{label}: {fmt_mm(val)}")
            else:
                bad_margins.append(f"{label}: {fmt_mm(val)} (chuẩn {int(lo)}–{int(hi)} mm)")

        if bad_margins:
            findings.append(Finding(
                code="ND30-MARGINS",
                category="Khổ giấy & Định lề",
                severity=Severity.ERROR,
                title=f"Định lề trang chưa đúng quy định ({loc})",
                message="Các lề sai: " + "; ".join(bad_margins) + ".",
                regulation_ref="NĐ 30/2020, PL I, I.3",
                expected="Trên/Dưới 20–25 mm; Trái 30–35 mm; Phải 15–20 mm",
                actual=f"Trên {fmt_mm(sec.margin_top_mm)}, Dưới {fmt_mm(sec.margin_bottom_mm)}, Trái {fmt_mm(sec.margin_left_mm)}, Phải {fmt_mm(sec.margin_right_mm)}",
                location=loc,
                suggestion="Vào Layout → Margins → Custom Margins và chỉnh lại đúng khoảng quy định.",
            ))
        else:
            findings.append(Finding(
                code="ND30-MARGINS",
                category="Khổ giấy & Định lề",
                severity=Severity.PASS,
                title=f"Định lề trang đạt chuẩn ({loc})",
                message="; ".join(ok_parts) + ".",
                regulation_ref="NĐ 30/2020, PL I, I.3",
                expected="Trên/Dưới 20–25 mm; Trái 30–35 mm; Phải 15–20 mm",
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
    first_sec = doc.sections[0]
    pages_hint = doc.page_count_hint

    if footer_has_page and not header_has_page:
        findings.append(Finding(
            code="ND30-PAGE-NUM-POS",
            category="Số trang",
            severity=Severity.ERROR,
            title="Số trang đang đặt ở lề dưới (Footer) thay vì lề trên (Header)",
            message="Nghị định 30/2020 quy định số trang đặt canh giữa theo chiều ngang trong phần lề TRÊN của văn bản.",
            regulation_ref="NĐ 30/2020, PL I, I.7",
            expected="Canh giữa lề trên (Header), không hiển thị trang 1",
            actual="Đang đặt ở Footer",
            location="Footer",
            suggestion="Xóa số trang ở Footer và chèn lại ở Header (Top of Page → Plain Number 2, căn giữa).",
        ))
        return findings

    if not header_has_page:
        if pages_hint is None or pages_hint > 1:
            findings.append(Finding(
                code="ND30-PAGE-NUM-MISSING",
                category="Số trang",
                severity=Severity.WARNING if pages_hint is None else Severity.ERROR,
                title="Chưa phát hiện đánh số trang ở phần lề trên (Header)",
                message="Không tìm thấy trường số trang (PAGE) trong Header. Nếu văn bản có từ 02 trang trở lên bắt buộc phải đánh số trang.",
                regulation_ref="NĐ 30/2020, PL I, I.7",
                expected="Đánh số trang từ 1, cỡ 13–14, đứng, giữa lề trên, ẩn trang 1",
                actual="Không có số trang ở Header",
                location="Header",
                suggestion="Vào Insert → Page Number → Top of Page (giữa) và tích 'Different First Page'.",
            ))
        else:
            findings.append(Finding(
                code="ND30-PAGE-NUM-SINGLE",
                category="Số trang",
                severity=Severity.PASS,
                title="Văn bản 01 trang (không hiển thị số trang)",
                message="Theo metadata file có 1 trang; quy định không hiển thị số trang ở trang thứ nhất.",
                regulation_ref="NĐ 30/2020, PL I, I.7",
                expected="Không hiển thị số trang thứ nhất",
                actual="1 trang, không hiển thị",
            ))
        return findings

    # Header có PAGE field -> kiểm tra chi tiết (ẩn trang 1, cỡ 13-14, đứng, canh giữa)
    page_headers = [h for h in doc.headers if h.has_page_field and h.ref_type != "first"]
    if page_headers:
        h_info = page_headers[0]
        p_page = next((p for p in h_info.paragraphs if p.has_page_field), h_info.paragraphs[0] if h_info.paragraphs else None)
        issues = []
        if not first_sec.title_pg:
            issues.append("chưa bật 'Different First Page' nên trang 1 có thể bị hiển thị số trang")
        if p_page:
            if p_page.font_size_pt is not None and not _check_range(p_page.font_size_pt, 13.0, 14.0, tol=0.2):
                issues.append(f"cỡ chữ số trang là {fmt_pt(p_page.font_size_pt)} (chuẩn 13–14 pt)")
            if p_page.italic or p_page.bold:
                issues.append("số trang phải kiểu chữ đứng (không đậm/nghiêng)")
            if p_page.alignment not in ("center", None):
                issues.append(f"căn lề '{p_page.alignment}' (chuẩn canh giữa)")

        if issues:
            findings.append(Finding(
                code="ND30-PAGE-NUM-FORMAT",
                category="Số trang",
                severity=Severity.ERROR if not first_sec.title_pg else Severity.WARNING,
                title="Định dạng số trang chưa hoàn toàn đúng chuẩn",
                message="Phát hiện: " + "; ".join(issues) + ".",
                regulation_ref="NĐ 30/2020, PL I, I.7 & V",
                expected="Cỡ 13–14 pt, đứng, canh giữa lề trên, ẩn trang 1",
                actual="; ".join(issues),
                location="Header",
                suggestion="Chỉnh số trang: Times New Roman, 13–14 pt, kiểu đứng, căn giữa, tích 'Different First Page'.",
            ))
        else:
            findings.append(Finding(
                code="ND30-PAGE-NUM",
                category="Số trang",
                severity=Severity.PASS,
                title="Đánh số trang đúng quy định",
                message="Số trang đặt canh giữa lề trên, kiểu đứng, cỡ 13–14 pt, đã ẩn trang thứ nhất.",
                regulation_ref="NĐ 30/2020, PL I, I.7",
                expected="Giữa lề trên, cỡ 13–14 pt, đứng, ẩn trang 1",
                actual="Đạt",
                location="Header",
            ))

    return findings


def _check_header_elements(doc: ParsedDocument, extracted: Dict[str, object]) -> Tuple[List[Finding], Dict[str, Optional[float]]]:
    """Kiểm tra Quốc hiệu, Tiêu ngữ, Tên CQ ban hành, Số ký hiệu, Địa danh & ngày tháng."""
    findings: List[Finding] = []
    sizes: Dict[str, Optional[float]] = {"quoc_hieu": None, "tieu_ngu": None, "dia_danh": None}
    top = get_top_region(doc, max_items=25)

    # --- 1. Quốc hiệu ---
    qh_p: Optional[ParagraphInfo] = None
    for p in top:
        t_norm = normalize_hoa_variant(norm_ws(p.text)).upper()
        if "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM" in t_norm:
            qh_p = p
            break

    if not qh_p:
        findings.append(Finding(
            code="ND30-QUOC-HIEU",
            category="Quốc hiệu & Tiêu ngữ",
            severity=Severity.ERROR,
            title="Thiếu hoặc sai chính tả Quốc hiệu",
            message="Không tìm thấy dòng 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM' ở phần đầu văn bản.",
            regulation_ref="NĐ 30/2020, PL I, II.1.a",
            expected="CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM (in hoa, 12–13 pt, đứng, đậm)",
            actual="Không tìm thấy",
            suggestion="Bổ sung Quốc hiệu ở góc trên bên phải trang đầu (ô số 1).",
        ))
    else:
        raw_qh = norm_ws(qh_p.text)
        extracted["quoc_hieu"] = raw_qh
        sizes["quoc_hieu"] = qh_p.font_size_pt
        issues = []
        if raw_qh != raw_qh.upper():
            issues.append("phải viết IN HOA toàn bộ")
        if doc.source_type == "docx":
            if qh_p.font_size_pt and not _check_range(qh_p.font_size_pt, 12.0, 13.0, tol=0.2):
                issues.append(f"cỡ chữ {fmt_pt(qh_p.font_size_pt)} (chuẩn 12–13 pt)")
            if not qh_p.bold:
                issues.append("chưa in đậm")
            if qh_p.italic:
                issues.append("không được in nghiêng")
            if qh_p.alignment and qh_p.alignment != "center":
                issues.append(f"nên canh giữa (hiện '{qh_p.alignment}')")
        if issues:
            findings.append(Finding(
                code="ND30-QUOC-HIEU",
                category="Quốc hiệu & Tiêu ngữ",
                severity=Severity.ERROR,
                title="Quốc hiệu chưa đúng kỹ thuật trình bày",
                message="; ".join(issues) + ".",
                regulation_ref="NĐ 30/2020, PL I, II.1.a & V",
                expected="IN HOA, cỡ 12–13 pt, đứng, đậm, canh giữa",
                actual=f"{fmt_pt(qh_p.font_size_pt)}, {'đậm' if qh_p.bold else 'không đậm'}, {'nghiêng' if qh_p.italic else 'đứng'}",
                location=qh_p.location_label,
                excerpt=raw_qh,
            ))
        else:
            findings.append(Finding(
                code="ND30-QUOC-HIEU",
                category="Quốc hiệu & Tiêu ngữ",
                severity=Severity.PASS,
                title="Quốc hiệu đúng quy định",
                message=f"'{raw_qh}' đúng định dạng ({fmt_pt(qh_p.font_size_pt) if doc.source_type == 'docx' else 'text'}).",
                regulation_ref="NĐ 30/2020, PL I, II.1.a & V",
                expected="IN HOA, 12–13 pt, đứng, đậm",
                actual=raw_qh,
                location=qh_p.location_label,
            ))

    # --- 2. Tiêu ngữ ---
    tn_p: Optional[ParagraphInfo] = None
    for p in top:
        if re.search(r"Độc\s+lập\s*[\-–—]\s*Tự\s+do\s*[\-–—]\s*Hạnh\s+phúc", norm_ws(p.text), re.IGNORECASE):
            tn_p = p
            break

    if not tn_p:
        findings.append(Finding(
            code="ND30-TIEU-NGU",
            category="Quốc hiệu & Tiêu ngữ",
            severity=Severity.ERROR,
            title="Thiếu hoặc sai chính tả Tiêu ngữ",
            message="Không tìm thấy 'Độc lập - Tự do - Hạnh phúc' ở phần đầu văn bản.",
            regulation_ref="NĐ 30/2020, PL I, II.1.b",
            expected="Độc lập - Tự do - Hạnh phúc",
            actual="Không tìm thấy",
            suggestion="Ghi đúng: 'Độc lập - Tự do - Hạnh phúc' (cỡ 13–14 pt, đứng, đậm, dưới Quốc hiệu, có gạch liền bên dưới).",
        ))
    else:
        raw_tn = norm_ws(tn_p.text)
        extracted["tieu_ngu"] = raw_tn
        sizes["tieu_ngu"] = tn_p.font_size_pt
        issues = []
        if raw_tn != "Độc lập - Tự do - Hạnh phúc":
            if "–" in raw_tn or "—" in raw_tn:
                issues.append("dùng dấu gạch ngang dài (–/—) thay vì gạch nối (-)")
            elif not re.search(r"Độc lập - Tự do - Hạnh phúc", raw_tn):
                issues.append(f"cách viết/khoảng cách chưa chuẩn (chuẩn: 'Độc lập - Tự do - Hạnh phúc')")
        if doc.source_type == "docx":
            if tn_p.font_size_pt and not _check_range(tn_p.font_size_pt, 13.0, 14.0, tol=0.2):
                issues.append(f"cỡ chữ {fmt_pt(tn_p.font_size_pt)} (chuẩn 13–14 pt)")
            if not tn_p.bold:
                issues.append("chưa in đậm")
            if tn_p.italic:
                issues.append("không được in nghiêng")
            if tn_p.alignment and tn_p.alignment != "center":
                issues.append(f"cần canh giữa dưới Quốc hiệu")
        if issues:
            findings.append(Finding(
                code="ND30-TIEU-NGU",
                category="Quốc hiệu & Tiêu ngữ",
                severity=Severity.ERROR,
                title="Tiêu ngữ chưa đúng thể thức/kỹ thuật trình bày",
                message="; ".join(issues) + ".",
                regulation_ref="NĐ 30/2020, PL I, II.1.b & V",
                expected="Độc lập - Tự do - Hạnh phúc (13–14 pt, đứng, đậm, canh giữa, gạch liền)",
                actual=raw_tn,
                location=tn_p.location_label,
                suggestion="Sửa đúng chính tả, dấu gạch nối (-) có cách chữ hai bên, cỡ 13–14 pt đứng đậm.",
            ))
        else:
            findings.append(Finding(
                code="ND30-TIEU-NGU",
                category="Quốc hiệu & Tiêu ngữ",
                severity=Severity.PASS,
                title="Tiêu ngữ đúng quy định",
                message=f"'{raw_tn}' đúng quy cách.",
                regulation_ref="NĐ 30/2020, PL I, II.1.b & V",
                expected="Độc lập - Tự do - Hạnh phúc (13–14 pt, đứng, đậm)",
                actual=raw_tn,
                location=tn_p.location_label,
            ))

    # --- 3. Tên cơ quan, tổ chức ban hành ---
    organ_candidates: List[ParagraphInfo] = []
    if doc.tables and doc.tables[0].num_cols >= 2:
        # Cột 1 của bảng đầu tiên (dòng 1)
        for p in doc.tables[0].rows[0][0]:
            t = norm_ws(p.text)
            if not t or re.fullmatch(r"[\-–—_*\.=\s]+", t):
                continue
            if re.match(r"^Số\s*:?", t, re.IGNORECASE) or re.match(r"^V/v\b", t, re.IGNORECASE):
                break
            organ_candidates.append(p)
    else:
        for p in top:
            t = norm_ws(p.text)
            if p is qh_p or p is tn_p:
                continue
            if re.match(r"^Số\s*:?", t, re.IGNORECASE):
                break
            if t == t.upper() and len(t) >= 4 and "CỘNG H" not in t and "ĐẢNG CỘNG SẢN" not in t:
                organ_candidates.append(p)
                if len(organ_candidates) >= 3:
                    break

    if not organ_candidates:
        findings.append(Finding(
            code="ND30-ORGAN",
            category="Tên cơ quan ban hành",
            severity=Severity.ERROR,
            title="Chưa xác định được tên cơ quan, tổ chức ban hành",
            message="Không tìm thấy tên cơ quan ban hành ở ô số 2 (góc trên bên trái trang đầu).",
            regulation_ref="NĐ 30/2020, PL I, II.2",
            expected="Tên CQ chủ quản (nếu có, 12–13 pt, đứng) + Tên CQ ban hành (12–13 pt, đứng, đậm)",
            actual="Không tìm thấy",
            suggestion="Bổ sung tên cơ quan ban hành văn bản ở góc trên bên trái trang đầu.",
        ))
    else:
        # Giả định dòng cuối trong nhóm tên CQ (hoặc dòng đậm) là tên CQ ban hành
        organ_text = " / ".join(norm_ws(p.text) for p in organ_candidates)
        extracted["co_quan_ban_hanh"] = organ_text
        issues = []
        issuer_p = organ_candidates[-1]
        for op in organ_candidates:
            ot = norm_ws(op.text)
            if ot != ot.upper():
                issues.append(f"'{ot[:40]}' phải viết IN HOA")
            if doc.source_type == "docx" and op.font_size_pt and not _check_range(op.font_size_pt, 12.0, 13.0, tol=0.2):
                issues.append(f"'{ot[:30]}' cỡ {fmt_pt(op.font_size_pt)} (chuẩn 12–13 pt)")
        if doc.source_type == "docx":
            if not issuer_p.bold:
                issues.append(f"tên cơ quan ban hành '{norm_ws(issuer_p.text)[:40]}' phải in ĐẬM")
            if len(organ_candidates) >= 2 and organ_candidates[0].bold and not re.search(r"(BỘ|UBND|CHÍNH PHỦ|HĐND|SỞ|TỈNH|THÀNH PHỐ)", norm_ws(organ_candidates[0].text)):
                pass
            if len(organ_candidates) >= 2 and organ_candidates[0].bold:
                issues.append(f"tên CQ chủ quản '{norm_ws(organ_candidates[0].text)[:40]}' nên kiểu ĐỨNG (không đậm)")
            # Kiểm tra tránh nhầm dấu * của văn bản Đảng
            if any(norm_ws(p.text) == "*" for p in (doc.tables[0].rows[0][0] if doc.tables and doc.tables[0].num_cols >= 2 else top)):
                issues.append("có dấu sao (*) dưới tên cơ quan — đây là quy định văn bản Đảng (HD 05), NĐ 30 dùng đường kẻ ngang nét liền dài 1/3–1/2")

        if issues:
            findings.append(Finding(
                code="ND30-ORGAN",
                category="Tên cơ quan ban hành",
                severity=Severity.WARNING if all("không đậm" in i for i in issues) else Severity.ERROR,
                title="Tên cơ quan ban hành chưa đúng hoàn toàn kỹ thuật trình bày",
                message="; ".join(issues) + ".",
                regulation_ref="NĐ 30/2020, PL I, II.2 & V",
                expected="CQ chủ quản: IN HOA, 12–13 pt, đứng; CQ ban hành: IN HOA, 12–13 pt, đứng, đậm, gạch liền 1/3–1/2",
                actual=organ_text[:100],
                location=issuer_p.location_label,
            ))
        else:
            findings.append(Finding(
                code="ND30-ORGAN",
                category="Tên cơ quan ban hành",
                severity=Severity.PASS,
                title="Tên cơ quan ban hành đúng quy định",
                message=f"'{organ_text[:100]}' đúng kiểu chữ và cỡ chữ.",
                regulation_ref="NĐ 30/2020, PL I, II.2 & V",
                expected="IN HOA, 12–13 pt (CQ ban hành đậm)",
                actual=organ_text[:100],
                location=issuer_p.location_label,
            ))

    # --- 4. Số, ký hiệu văn bản ---
    so_p: Optional[ParagraphInfo] = None
    for p in top:
        t = norm_ws(p.text)
        if re.match(r"^Số\s*[:\-]?\s*(\d*|\.{2,}|…+)\s*[/\-]", t):
            so_p = p
            break
    if not so_p:
        for p in top:
            if re.match(r"^Số\s*:", norm_ws(p.text)):
                so_p = p
                break

    if not so_p:
        findings.append(Finding(
            code="ND30-SO-KY-HIEU",
            category="Số, ký hiệu văn bản",
            severity=Severity.ERROR,
            title="Không tìm thấy dòng Số, ký hiệu văn bản",
            message="Không phát hiện thành phần 'Số: .../...' ở phần đầu văn bản.",
            regulation_ref="NĐ 30/2020, PL I, II.3",
            expected="Số: XX/LOẠI-CQ (hoặc Số: XX/CQ-ĐV đối với Công văn)",
            actual="Không tìm thấy",
            suggestion="Bổ sung dòng số, ký hiệu văn bản canh giữa dưới tên cơ quan ban hành (ô số 3).",
        ))
    else:
        raw_so = norm_ws(so_p.text)
        extracted["so_ky_hieu"] = raw_so
        issues = []
        # Kiểm tra từ "Số:" có dấu hai chấm
        if not raw_so.startswith("Số:"):
            if re.match(r"^Số\s+\d", raw_so):
                issues.append("thiếu dấu hai chấm (:) ngay sau từ 'Số' (dạng không dấu ':' là của văn bản Đảng HD 05)")
            elif re.match(r"^Số\s+:", raw_so):
                issues.append("có khoảng trắng trước dấu hai chấm (:)")
            elif raw_so.upper().startswith("SỐ"):
                issues.append("từ 'Số' phải viết in thường (chỉ viết hoa chữ S)")

        # Kiểm tra số và ký hiệu (chỉ khi đã điền số thực, không phải dự thảo bỏ trống "Số:   /...")
        m_full = re.match(r"^Số\s*:?\s*(\d+)\s*([/\-])\s*([^\s]+(?:\s+[^\s]+)?)$", raw_so)
        m_draft = re.match(r"^Số\s*:?\s*([\.…]*)\s*([/\-])\s*(.+)$", raw_so)
        if m_full:
            num_str, sep, code_part = m_full.group(1), m_full.group(2), m_full.group(3)
            if int(num_str) < 10 and len(num_str) < 2:
                issues.append(f"số '{num_str}' nhỏ hơn 10 phải ghi thêm số 0 phía trước ('0{num_str}')")
            if sep != "/":
                issues.append("giữa số và ký hiệu phải dùng dấu gạch chéo (/) — dấu '-' là quy định của văn bản Đảng (HD 05)")
            if " " in code_part:
                issues.append("không được có khoảng trắng giữa các nhóm chữ viết tắt trong ký hiệu")
            # Kiểm tra khoảng trắng trước/sau dấu /
            if re.search(r"\d\s+/|/\s+[A-ZĐ]", raw_so):
                issues.append("không đặt khoảng trắng quanh dấu gạch chéo (/)")
            # Kiểm tra chữ viết tắt loại văn bản nếu có dấu '-' trong code_part
            if "-" in code_part:
                first_abbr = code_part.split("-", 1)[0].strip()
                # Công văn có thể là UBND-VP nên chỉ cảnh báo nếu gần giống tên loại bị viết sai case (vd QYĐ, CTR, TTR, TRS)
                low_map = {a.lower(): a for a in ND30_ABBR_SET}
                if first_abbr.lower() in low_map and first_abbr != low_map[first_abbr.lower()]:
                    correct = low_map[first_abbr.lower()]
                    issues.append(f"chữ viết tắt '{first_abbr}' nên viết đúng theo Phụ lục III là '{correct}' ({ND30_ABBR_TO_TYPE.get(correct, '')})")
                elif first_abbr == "QĐ" and any(normalize_hoa_variant(norm_ws(x.text)).upper() == "QUY ĐỊNH" for x in doc.body_paragraphs[:15]):
                    issues.append("tên loại 'Quy định' theo NĐ 30/2020 (PL III) viết tắt là 'QyĐ' (không phải 'QĐ')")
                elif first_abbr == "CV":
                    issues.append("Công văn hành chính theo NĐ 30/2020 KHÔNG ghi chữ viết tắt 'CV' (dạng 'XX/CV-...' là của văn bản Đảng)")
        elif m_draft:
            sep = m_draft.group(2)
            if sep != "/":
                issues.append("giữa số và ký hiệu phải dùng dấu gạch chéo (/)")
            extracted["is_draft_number"] = True
        else:
            if "/" not in raw_so:
                issues.append("chưa đúng cấu trúc 'Số: XX/KÝ-HIỆU'")

        if doc.source_type == "docx":
            if so_p.font_size_pt and abs(so_p.font_size_pt - 13.0) > 0.3:
                issues.append(f"cỡ chữ {fmt_pt(so_p.font_size_pt)} (NĐ 30 quy định đúng 13 pt)")
            if so_p.bold or so_p.italic:
                issues.append("số, ký hiệu phải kiểu chữ đứng (không đậm, không nghiêng)")

        if issues:
            has_err = any(
                k in "; ".join(issues)
                for k in ("thiếu dấu hai chấm", "số 0 phía trước", "dấu gạch chéo", "không ghi chữ viết tắt 'CV'", "cỡ chữ", "QyĐ")
            )
            findings.append(Finding(
                code="ND30-SO-KY-HIEU",
                category="Số, ký hiệu văn bản",
                severity=Severity.ERROR if has_err else Severity.WARNING,
                title="Số, ký hiệu văn bản chưa đúng quy định",
                message="; ".join(issues) + ".",
                regulation_ref="NĐ 30/2020, PL I, II.3 & PL III",
                expected="Số: 05/QĐ-BNV (cỡ 13 pt, đứng, có ':', số < 10 thêm 0, dấu '/')",
                actual=raw_so,
                location=so_p.location_label,
                suggestion="Chỉnh lại đúng mẫu: 'Số: XX/LOẠI-CQ' (hoặc 'Số: XX/CQ-ĐV' đối với Công văn), cỡ chữ 13 pt đứng.",
            ))
        else:
            msg_note = " (dự thảo chưa điền số)" if extracted.get("is_draft_number") else ""
            findings.append(Finding(
                code="ND30-SO-KY-HIEU",
                category="Số, ký hiệu văn bản",
                severity=Severity.PASS,
                title="Số, ký hiệu văn bản đúng quy định" + msg_note,
                message=f"'{raw_so}' đúng cấu trúc và kiểu chữ.",
                regulation_ref="NĐ 30/2020, PL I, II.3 & PL III",
                expected="Số: XX/KÝ-HIỆU (13 pt, đứng)",
                actual=raw_so,
                location=so_p.location_label,
            ))

    # --- 5. Địa danh và ngày tháng năm ban hành ---
    date_rx = re.compile(r"^(.+?)(,?)\s+ngày\s*(\d{1,2}|\.{2,}|…+)?\s+tháng\s*(\d{1,2}|\.{2,}|…+)?\s+năm\s*(\d{4}|\.{2,}|…+)?\.?$", re.IGNORECASE)
    date_p: Optional[ParagraphInfo] = None
    date_match = None
    for p in top:
        t = norm_ws(p.text)
        m = date_rx.match(t)
        if m:
            date_p = p
            date_match = m
            break

    if not date_p or not date_match:
        findings.append(Finding(
            code="ND30-DATE-PLACE",
            category="Địa danh & Thời gian",
            severity=Severity.ERROR,
            title="Không tìm thấy địa danh và ngày, tháng, năm ban hành",
            message="Không phát hiện dòng dạng 'Địa danh, ngày ... tháng ... năm ...' ở phần đầu văn bản.",
            regulation_ref="NĐ 30/2020, PL I, II.4",
            expected="Hà Nội, ngày 05 tháng 3 năm 2020 (13–14 pt, nghiêng)",
            actual="Không tìm thấy",
            suggestion="Bổ sung địa danh và ngày tháng năm ở ô số 4 (ngang dòng Số, ký hiệu; canh giữa dưới Tiêu ngữ).",
        ))
    else:
        place, comma, day_s, month_s, year_s = date_match.groups()
        day_s = day_s or ""
        month_s = month_s or ""
        year_s = year_s or ""
        raw_dt = norm_ws(date_p.text)
        is_draft_date = (not day_s.isdigit()) or (not month_s.isdigit()) or (not year_s.isdigit())
        extracted["dia_danh_ngay"] = raw_dt
        sizes["dia_danh"] = date_p.font_size_pt
        issues = []
        if comma != ",":
            issues.append("thiếu dấu phẩy (,) ngay sau địa danh")
        if place and place[0].islower():
            issues.append(f"chữ cái đầu của địa danh '{place}' phải viết hoa")
        if day_s.isdigit():
            d_val = int(day_s)
            if d_val < 1 or d_val > 31:
                issues.append(f"ngày '{day_s}' không hợp lệ")
            elif d_val < 10 and len(day_s) < 2:
                issues.append(f"ngày '{day_s}' nhỏ hơn 10 phải ghi thêm số 0 ('0{day_s}')")
        if month_s.isdigit():
            m_val = int(month_s)
            if m_val < 1 or m_val > 12:
                issues.append(f"tháng '{month_s}' không hợp lệ")
            elif m_val in (1, 2) and len(month_s) < 2:
                issues.append(f"tháng '{month_s}' (tháng 1, 2) phải ghi thêm số 0 ('0{month_s}')")
            elif m_val >= 3 and len(month_s) == 2 and month_s.startswith("0"):
                issues.append(f"lưu ý nhẹ: NĐ 30/2020 chỉ bắt buộc thêm số 0 cho tháng 1, 2 (tháng {m_val} nên ghi '{m_val}' thay vì '{month_s}')")
        if raw_dt.endswith("."):
            issues.append("không đặt dấu chấm (.) ở cuối dòng địa danh và ngày tháng năm")

        if doc.source_type == "docx":
            if date_p.font_size_pt and not _check_range(date_p.font_size_pt, 13.0, 14.0, tol=0.2):
                issues.append(f"cỡ chữ {fmt_pt(date_p.font_size_pt)} (chuẩn 13–14 pt)")
            if not date_p.italic:
                issues.append("phải dùng kiểu chữ NGHIÊNG")
            if date_p.bold:
                issues.append("không được in đậm")

        if issues:
            only_soft = all(i.startswith("lưu ý nhẹ") for i in issues)
            findings.append(Finding(
                code="ND30-DATE-PLACE",
                category="Địa danh & Thời gian",
                severity=Severity.INFO if only_soft else Severity.ERROR,
                title="Địa danh, ngày tháng có điểm lưu ý" if only_soft else "Địa danh, ngày tháng chưa đúng quy định",
                message="; ".join(issues) + ".",
                regulation_ref="NĐ 30/2020, PL I, II.4.b, c & V",
                expected="Địa danh, ngày 05 tháng 3 năm 2020 (13–14 pt, nghiêng, có phẩy)",
                actual=raw_dt,
                location=date_p.location_label,
                suggestion="Ghi đầy đủ 'ngày, tháng, năm'; thêm '0' trước ngày < 10 và tháng 1, 2; cỡ 13–14 pt nghiêng.",
            ))
        else:
            draft_note = " (dự thảo để trống ngày)" if is_draft_date else ""
            findings.append(Finding(
                code="ND30-DATE-PLACE",
                category="Địa danh & Thời gian",
                severity=Severity.PASS,
                title="Địa danh và ngày, tháng, năm đúng quy định" + draft_note,
                message=f"'{raw_dt}' đúng quy cách.",
                regulation_ref="NĐ 30/2020, PL I, II.4 & V",
                expected="Địa danh, ngày ... tháng ... năm ... (13–14 pt, nghiêng)",
                actual=raw_dt,
                location=date_p.location_label,
            ))

    # --- 6. Tính đồng nhất cỡ chữ (chú thích 1 trang 32 PDF) ---
    if doc.source_type == "docx" and sizes["quoc_hieu"] and sizes["tieu_ngu"] and sizes["dia_danh"]:
        qh_s, tn_s, dd_s = round(sizes["quoc_hieu"]), round(sizes["tieu_ngu"]), round(sizes["dia_danh"])
        valid_combos = {(12, 13, 13), (13, 14, 14)}
        if (qh_s, tn_s, dd_s) in valid_combos:
            findings.append(Finding(
                code="ND30-SIZE-SYNC",
                category="Quốc hiệu & Tiêu ngữ",
                severity=Severity.PASS,
                title="Cỡ chữ tiêu đề đầu trang đồng bộ",
                message=f"Bộ cỡ chữ Quốc hiệu ({qh_s}) / Tiêu ngữ ({tn_s}) / Địa danh-ngày ({dd_s}) thống nhất đúng quy định.",
                regulation_ref="NĐ 30/2020, PL I, Mục V (Chú thích 1)",
                expected="Bộ (12, 13, 13) hoặc (13, 14, 14)",
                actual=f"({qh_s}, {tn_s}, {dd_s})",
            ))
        else:
            findings.append(Finding(
                code="ND30-SIZE-SYNC",
                category="Quốc hiệu & Tiêu ngữ",
                severity=Severity.WARNING,
                title="Cỡ chữ Quốc hiệu / Tiêu ngữ / Địa danh chưa đồng bộ",
                message=f"Hiện tại: Quốc hiệu {qh_s} pt, Tiêu ngữ {tn_s} pt, Địa danh-ngày {dd_s} pt.",
                regulation_ref="NĐ 30/2020, PL I, Mục V (Chú thích 1)",
                expected="Thống nhất bộ (12, 13, 13) hoặc (13, 14, 14)",
                actual=f"({qh_s}, {tn_s}, {dd_s})",
                suggestion="Tăng/giảm đồng bộ: nếu Quốc hiệu 12 pt thì Tiêu ngữ và Địa danh 13 pt; nếu Quốc hiệu 13 pt thì 14 pt.",
            ))

    return findings, sizes


def _check_doc_type_and_subject(doc: ParsedDocument, extracted: Dict[str, object]) -> Tuple[List[Finding], str]:
    """Kiểm tra Tên loại văn bản và Trích yếu nội dung (hoặc V/v cho Công văn)."""
    findings: List[Finding] = []
    doc_kind = "Không xác định"

    # Kiểm tra Công văn trước (có "V/v" ở đầu)
    top = get_top_region(doc, max_items=30)
    vv_p = next((p for p in top if re.match(r"^V\s*/\s*v\b", norm_ws(p.text), re.IGNORECASE)), None)
    # Kiểm tra tên loại văn bản ở 12 đoạn body đầu
    type_p: Optional[ParagraphInfo] = None
    for p in doc.body_paragraphs[:15]:
        t = norm_ws(p.text)
        if not t:
            continue
        t_up = normalize_hoa_variant(t).upper()
        for title in ND30_DOC_TYPE_TITLES:
            if t_up == normalize_hoa_variant(title).upper():
                type_p = p
                doc_kind = title[0] + title[1:].lower()
                break
        if type_p:
            break

    if type_p is None and vv_p is None and extracted.get("so_ky_hieu"):
        for index, number in enumerate(top):
            if norm_ws(number.text) != extracted["so_ky_hieu"]:
                continue
            location = (number.table_index, number.row_index, number.col_index)
            following = next((p for p in top[index + 1:] if norm_ws(p.text)), None)
            if following and (following.table_index, following.row_index, following.col_index) == location:
                if re.match(r"^Về\s+việc\s+\S", norm_ws(following.text), re.IGNORECASE):
                    vv_p = following
            break

    if type_p:
        raw_tp = norm_ws(type_p.text)
        extracted["ten_loai"] = raw_tp
        issues = []
        if raw_tp != raw_tp.upper():
            issues.append("tên loại phải viết IN HOA")
        if doc.source_type == "docx":
            if type_p.font_size_pt and not _check_range(type_p.font_size_pt, 13.0, 14.0, tol=0.2):
                issues.append(f"cỡ chữ {fmt_pt(type_p.font_size_pt)} (chuẩn 13–14 pt)")
            if not type_p.bold:
                issues.append("chưa in đậm")
            if type_p.italic:
                issues.append("không được in nghiêng")
            if type_p.alignment and type_p.alignment != "center":
                issues.append("phải canh giữa")
        if issues:
            findings.append(Finding(
                code="ND30-DOC-TYPE",
                category="Tên loại & Trích yếu",
                severity=Severity.ERROR,
                title="Tên loại văn bản chưa đúng kỹ thuật trình bày",
                message="; ".join(issues) + ".",
                regulation_ref="NĐ 30/2020, PL I, II.5.b & V",
                expected="IN HOA, cỡ 13–14 pt, đứng, đậm, canh giữa",
                actual=raw_tp,
                location=type_p.location_label,
            ))
        else:
            findings.append(Finding(
                code="ND30-DOC-TYPE",
                category="Tên loại & Trích yếu",
                severity=Severity.PASS,
                title=f"Tên loại văn bản '{raw_tp}' đúng quy định",
                message="Đúng vị trí, in hoa, đứng đậm, canh giữa.",
                regulation_ref="NĐ 30/2020, PL I, II.5.b & V",
                expected="IN HOA, 13–14 pt, đứng, đậm, canh giữa",
                actual=raw_tp,
                location=type_p.location_label,
            ))

        # Kiểm tra dòng trích yếu ngay dưới tên loại
        body_idx = next((i for i, bp in enumerate(doc.body_paragraphs) if bp is type_p), -1)
        subj_p = None
        if body_idx >= 0:
            for bp in doc.body_paragraphs[body_idx + 1:body_idx + 4]:
                bt = norm_ws(bp.text)
                if bt and not re.fullmatch(r"[\-–—_*\.=\s]+", bt):
                    subj_p = bp
                    break
        if subj_p:
            raw_subj = norm_ws(subj_p.text)
            extracted["trich_yeu"] = raw_subj
            s_issues = []
            if re.fullmatch(r"[\-–—]{3,}", raw_subj):
                pass
            else:
                if doc.source_type == "docx":
                    if subj_p.font_size_pt and not _check_range(subj_p.font_size_pt, 13.0, 14.0, tol=0.2):
                        s_issues.append(f"cỡ chữ {fmt_pt(subj_p.font_size_pt)} (chuẩn 13–14 pt)")
                    if not subj_p.bold:
                        s_issues.append("chưa in đậm")
                    if subj_p.italic:
                        s_issues.append("không được in nghiêng")
                    if subj_p.alignment and subj_p.alignment != "center":
                        s_issues.append("phải canh giữa dưới tên loại")
                # Phát hiện nhầm 5 dấu gạch nối của văn bản Đảng
                next_idx = next((i for i, bp in enumerate(doc.body_paragraphs) if bp is subj_p), -1)
                if next_idx >= 0 and next_idx + 1 < len(doc.body_paragraphs):
                    nxt_t = norm_ws(doc.body_paragraphs[next_idx + 1].text)
                    if re.fullmatch(r"\-{4,6}", nxt_t):
                        s_issues.append("phía dưới đang dùng '-----' (quy định của văn bản Đảng HD 05); NĐ 30 dùng đường kẻ ngang nét liền dài 1/3–1/2")
            if s_issues:
                findings.append(Finding(
                    code="ND30-SUBJECT",
                    category="Tên loại & Trích yếu",
                    severity=Severity.WARNING if len(s_issues) == 1 and "-----" in s_issues[0] else Severity.ERROR,
                    title="Trích yếu nội dung chưa đúng kỹ thuật trình bày",
                    message="; ".join(s_issues) + ".",
                    regulation_ref="NĐ 30/2020, PL I, II.5.b & V",
                    expected="In thường, cỡ 13–14 pt, đứng, đậm, canh giữa, gạch liền 1/3–1/2 bên dưới",
                    actual=raw_subj[:80],
                    location=subj_p.location_label,
                ))
            else:
                findings.append(Finding(
                    code="ND30-SUBJECT",
                    category="Tên loại & Trích yếu",
                    severity=Severity.PASS,
                    title="Trích yếu nội dung đúng quy định",
                    message=f"'{raw_subj[:80]}' đúng định dạng.",
                    regulation_ref="NĐ 30/2020, PL I, II.5.b & V",
                    expected="In thường, 13–14 pt, đứng, đậm, canh giữa",
                    actual=raw_subj[:80],
                    location=subj_p.location_label,
                ))

        # Kiểm tra khớp chữ viết tắt trên Số, ký hiệu với Tên loại
        so_txt = str(extracted.get("so_ky_hieu", ""))
        m_code = re.search(r"/([A-Za-zÀ-ỹ]+)\-", so_txt)
        if m_code and not extracted.get("is_draft_number"):
            abbr_in_so = m_code.group(1)
            expected_abbr = None
            for k, v in ND30_DOC_TYPES.items():
                if normalize_hoa_variant(k).upper() == normalize_hoa_variant(raw_tp).upper():
                    expected_abbr = v
                    break
            if expected_abbr and abbr_in_so != expected_abbr:
                findings.append(Finding(
                    code="ND30-TYPE-ABBR-MISMATCH",
                    category="Số, ký hiệu văn bản",
                    severity=Severity.ERROR,
                    title="Chữ viết tắt tên loại trong Số/ký hiệu không khớp với Tên loại văn bản",
                    message=f"Tên loại là '{raw_tp}' (chữ viết tắt chuẩn: '{expected_abbr}'), nhưng Số/ký hiệu ghi '{abbr_in_so}'.",
                    regulation_ref="NĐ 30/2020, PL III, Mục I",
                    expected=expected_abbr,
                    actual=abbr_in_so,
                    suggestion=f"Sửa chữ viết tắt trong dòng Số/ký hiệu thành '{expected_abbr}'.",
                ))
    elif vv_p:
        doc_kind = "Công văn"
        raw_vv = norm_ws(vv_p.text)
        extracted["trich_yeu"] = raw_vv
        issues = []
        if not re.match(r"^V/v\s+\S", raw_vv):
            issues.append("trích yếu công văn hành chính phải bắt đầu bằng 'V/v '")
        if doc.source_type == "docx":
            if vv_p.font_size_pt and not _check_range(vv_p.font_size_pt, 12.0, 13.0, tol=0.2):
                issues.append(f"cỡ chữ {fmt_pt(vv_p.font_size_pt)} (chuẩn Công văn: 12–13 pt)")
            if vv_p.italic:
                issues.append("trích yếu Công văn NĐ 30 phải kiểu ĐỨNG (không nghiêng — kiểu nghiêng là của HD 05)")
            if vv_p.bold:
                issues.append("không được in đậm")
            if vv_p.alignment and vv_p.alignment != "center":
                issues.append("phải căn giữa dưới số, ký hiệu văn bản")
        if issues:
            findings.append(Finding(
                code="ND30-CV-SUBJECT",
                category="Tên loại & Trích yếu",
                severity=Severity.ERROR,
                title="Trích yếu Công văn (V/v) chưa đúng quy định",
                message="; ".join(issues) + ".",
                regulation_ref="NĐ 30/2020, PL I, II.5.b & V",
                expected="'V/v ...', cỡ 12–13 pt, đứng, canh giữa dưới Số/ký hiệu",
                actual=raw_vv[:80],
                location=vv_p.location_label,
            ))
        else:
            findings.append(Finding(
                code="ND30-CV-SUBJECT",
                category="Tên loại & Trích yếu",
                severity=Severity.PASS,
                title="Trích yếu Công văn (V/v) đúng quy định",
                message=f"'{raw_vv[:80]}' đúng định dạng.",
                regulation_ref="NĐ 30/2020, PL I, II.5.b & V",
                expected="'V/v ...', cỡ 12–13 pt, đứng",
                actual=raw_vv[:80],
                location=vv_p.location_label,
            ))
    else:
        findings.append(Finding(
            code="ND30-DOC-TYPE",
            category="Tên loại & Trích yếu",
            severity=Severity.WARNING,
            title="Chưa nhận diện được Tên loại văn bản hoặc dòng 'V/v'",
            message="Không tìm thấy tên loại chuẩn trong Điều 7 NĐ 30/2020 hoặc trích yếu 'V/v' của Công văn.",
            regulation_ref="NĐ 30/2020, Điều 7 & PL I, II.5",
            expected="1 trong 29 loại văn bản hành chính hoặc Công văn (V/v)",
            actual="Không xác định",
            suggestion="Nếu là Công văn, bổ sung 'V/v ...' dưới Số, ký hiệu. Nếu là VB có tên loại, ghi IN HOA ở ô 5a.",
        ))

    return findings, doc_kind


def _check_body_and_legal_basis(doc: ParsedDocument, extracted: Optional[Dict[str, object]] = None) -> List[Finding]:
    findings: List[Finding] = []
    if not doc.body_paragraphs:
        return findings

    subj_text = norm_ws(str((extracted or {}).get("trich_yeu", "")))
    type_text = norm_ws(str((extracted or {}).get("ten_loai", "")))

    # Tìm các đoạn căn cứ ban hành ("Căn cứ ...", "Theo đề nghị của ...")
    basis_paras = [
        p for p in doc.body_paragraphs
        if re.match(r"^(Căn\s+cứ|Theo\s+đề\s+nghị)\b", norm_ws(p.text), re.IGNORECASE)
        and len(norm_ws(p.text)) > 15
    ]
    if basis_paras:
        issues = []
        for i, bp in enumerate(basis_paras):
            bt = norm_ws(bp.text)
            is_last = (i == len(basis_paras) - 1)
            if not is_last and not bt.endswith(";"):
                issues.append(f"{bp.location_label}: thiếu dấu chấm phẩy (;) cuối căn cứ")
            elif is_last and not (bt.endswith(".") or bt.endswith(";")):
                issues.append(f"{bp.location_label}: căn cứ cuối cùng nên kết thúc bằng dấu chấm (.)")
            if doc.source_type == "docx":
                if not bp.italic:
                    issues.append(f"{bp.location_label}: phần căn cứ phải in NGHIÊNG")
                if bp.font_size_pt and not _check_range(bp.font_size_pt, 13.0, 14.0, tol=0.2):
                    issues.append(f"{bp.location_label}: cỡ {fmt_pt(bp.font_size_pt)} (chuẩn 13–14 pt)")
        if issues:
            findings.append(Finding(
                code="ND30-LEGAL-BASIS",
                category="Nội dung văn bản",
                severity=Severity.WARNING if len(issues) <= 2 else Severity.ERROR,
                title="Phần căn cứ ban hành chưa đúng thể thức",
                message="; ".join(issues[:5]) + ".",
                regulation_ref="NĐ 30/2020, PL I, II.6.a",
                expected="In thường, nghiêng, 13–14 pt; mỗi căn cứ ';', căn cứ cuối '.'",
                actual=f"{len(issues)} lỗi trong {len(basis_paras)} dòng căn cứ",
                location=basis_paras[0].location_label,
                suggestion="In nghiêng toàn bộ phần căn cứ, đặt ';' sau mỗi căn cứ và '.' ở dòng căn cứ cuối.",
            ))
        else:
            findings.append(Finding(
                code="ND30-LEGAL-BASIS",
                category="Nội dung văn bản",
                severity=Severity.PASS,
                title="Phần căn cứ ban hành đúng quy định",
                message=f"Cả {len(basis_paras)} dòng căn cứ đều in nghiêng, cỡ 13–14 pt và đúng dấu kết thúc.",
                regulation_ref="NĐ 30/2020, PL I, II.6.a",
                expected="Nghiêng, 13–14 pt, ';' và '.' cuối",
                actual=f"{len(basis_paras)} căn cứ đạt",
            ))

    # Kiểm tra các đoạn nội dung chính (dài >= 60 ký tự, không phải căn cứ/kính gửi/tiêu đề)
    content_paras = []
    for p in doc.body_paragraphs:
        t = norm_ws(p.text)
        if len(t) < 60:
            continue
        if re.match(r"^(Căn\s+cứ|Theo\s+đề\s+nghị|Kính\s+gửi|Nơi\s+nhận)", t, re.IGNORECASE):
            continue
        if t == t.upper():
            continue
        if (subj_text and t == subj_text) or (type_text and t == type_text):
            continue
        if p.bold and p.alignment == "center":
            continue
        content_paras.append(p)

    if doc.source_type == "docx" and content_paras:
        bad_size = []
        bad_align = []
        bad_indent = []
        bad_line_sp = []
        bad_para_sp = []

        for p in content_paras:
            if p.font_size_pt is not None and not _check_range(p.font_size_pt, 13.0, 14.0, tol=0.2):
                bad_size.append((p.location_label, fmt_pt(p.font_size_pt)))
            if p.alignment not in ("both",):
                bad_align.append((p.location_label, p.alignment or "left"))
            if p.first_line_indent_mm is not None:
                if not (8.5 <= p.first_line_indent_mm <= 14.5):
                    bad_indent.append((p.location_label, fmt_mm(p.first_line_indent_mm)))
            elif not re.match(r"^(\d+\.|[a-zđ]\)|\-|•|\+)\s", norm_ws(p.text)):
                bad_indent.append((p.location_label, "0 mm"))
            if p.line_spacing_rule == "auto" and p.line_spacing_val is not None:
                if not (0.98 <= p.line_spacing_val <= 1.55):
                    bad_line_sp.append((p.location_label, f"{p.line_spacing_val:.2f} lines"))
            elif p.line_spacing_rule == "exact" and p.line_spacing_val is not None:
                # Chấp nhận nếu tương đương ~1.0-1.5x font (13-22pt)
                if not (13.0 <= p.line_spacing_val <= 22.0):
                    bad_line_sp.append((p.location_label, f"Exactly {p.line_spacing_val:.1f} pt"))
            sb = p.space_before_pt or 0.0
            sa = p.space_after_pt or 0.0
            if max(sb, sa) < 5.5 and (sb + sa) < 5.5:
                bad_para_sp.append(p.location_label)

        if bad_size:
            findings.append(Finding(
                code="ND30-BODY-SIZE",
                category="Nội dung văn bản",
                severity=Severity.ERROR,
                title="Cỡ chữ nội dung chưa đúng khoảng 13–14 pt",
                message=f"Có {len(bad_size)}/{len(content_paras)} đoạn nội dung sai cỡ chữ (VD: {bad_size[0][0]} là {bad_size[0][1]}).",
                regulation_ref="NĐ 30/2020, PL I, II.6.e & V",
                expected="13–14 pt",
                actual=bad_size[0][1],
                location=bad_size[0][0],
                suggestion="Chỉnh cỡ chữ nội dung văn bản về 13 pt hoặc 14 pt thống nhất.",
            ))
        else:
            findings.append(Finding(
                code="ND30-BODY-SIZE",
                category="Nội dung văn bản",
                severity=Severity.PASS,
                title="Cỡ chữ nội dung đúng quy định (13–14 pt)",
                message=f"Tất cả {len(content_paras)} đoạn nội dung chính đều đạt cỡ chữ 13–14 pt.",
                regulation_ref="NĐ 30/2020, PL I, II.6.e & V",
                expected="13–14 pt",
                actual="Đạt",
            ))

        if bad_align:
            findings.append(Finding(
                code="ND30-BODY-ALIGN",
                category="Nội dung văn bản",
                severity=Severity.ERROR,
                title="Nội dung chưa canh đều hai lề (Justify)",
                message=f"Có {len(bad_align)}/{len(content_paras)} đoạn chưa canh đều hai lề (VD: {bad_align[0][0]} đang '{bad_align[0][1]}').",
                regulation_ref="NĐ 30/2020, PL I, II.6.e",
                expected="Canh đều hai lề (Justify)",
                actual=f"{len(bad_align)} đoạn sai",
                location=bad_align[0][0],
                suggestion="Chọn các đoạn nội dung và bấm Ctrl+J (Justify).",
            ))
        else:
            findings.append(Finding(
                code="ND30-BODY-ALIGN",
                category="Nội dung văn bản",
                severity=Severity.PASS,
                title="Nội dung canh đều hai lề đúng chuẩn",
                message=f"Tất cả {len(content_paras)} đoạn nội dung đều canh đều hai lề (Justify).",
                regulation_ref="NĐ 30/2020, PL I, II.6.e",
                expected="Justify",
                actual="Justify",
            ))

        if bad_indent:
            findings.append(Finding(
                code="ND30-BODY-INDENT",
                category="Nội dung văn bản",
                severity=Severity.WARNING,
                title="Thụt đầu dòng đoạn nội dung chưa chuẩn 1 cm hoặc 1,27 cm",
                message=f"Có {len(bad_indent)}/{len(content_paras)} đoạn lùi đầu dòng ngoài khoảng chuẩn (VD: {bad_indent[0][0]} là {bad_indent[0][1]}).",
                regulation_ref="NĐ 30/2020, PL I, II.6.e",
                expected="10 mm (1 cm) hoặc 12,7 mm (0,5 inch)",
                actual=bad_indent[0][1],
                location=bad_indent[0][0],
                suggestion="Vào Paragraph → Special: First line → đặt 1 cm hoặc 1,27 cm.",
            ))
        else:
            findings.append(Finding(
                code="ND30-BODY-INDENT",
                category="Nội dung văn bản",
                severity=Severity.PASS,
                title="Thụt đầu dòng nội dung đạt chuẩn",
                message="Các đoạn nội dung đều thụt đầu dòng trong khoảng chuẩn 1–1,27 cm.",
                regulation_ref="NĐ 30/2020, PL I, II.6.e",
                expected="1 cm hoặc 1,27 cm",
                actual="Đạt",
            ))

        if bad_line_sp:
            findings.append(Finding(
                code="ND30-BODY-LINESPACING",
                category="Nội dung văn bản",
                severity=Severity.WARNING,
                title="Khoảng cách dòng vượt ngoài khoảng quy định (1.0 – 1.5 lines)",
                message=f"Có {len(bad_line_sp)} đoạn sai giãn dòng (VD: {bad_line_sp[0][0]} là {bad_line_sp[0][1]}).",
                regulation_ref="NĐ 30/2020, PL I, II.6.e",
                expected="Tối thiểu dòng đơn (1.0), tối đa 1.5 lines",
                actual=bad_line_sp[0][1],
                location=bad_line_sp[0][0],
                suggestion="Vào Paragraph → Line spacing → chọn Single / Multiple (1.15–1.3) / 1.5 lines.",
            ))
        else:
            findings.append(Finding(
                code="ND30-BODY-LINESPACING",
                category="Nội dung văn bản",
                severity=Severity.PASS,
                title="Giãn dòng nội dung đạt chuẩn",
                message="Khoảng cách dòng nằm trong giới hạn từ dòng đơn đến 1,5 lines.",
                regulation_ref="NĐ 30/2020, PL I, II.6.e",
                expected="1.0 – 1.5 lines",
                actual="Đạt",
            ))

        if bad_para_sp:
            findings.append(Finding(
                code="ND30-BODY-PARASPACING",
                category="Nội dung văn bản",
                severity=Severity.WARNING,
                title="Khoảng cách giữa các đoạn nhỏ hơn tối thiểu 6 pt",
                message=f"Có {len(bad_para_sp)}/{len(content_paras)} đoạn có Spacing Before/After dưới 6 pt.",
                regulation_ref="NĐ 30/2020, PL I, II.6.e",
                expected="Spacing tối thiểu 6 pt",
                actual=f"{len(bad_para_sp)} đoạn < 6 pt",
                location=bad_para_sp[0],
                suggestion="Vào Paragraph → Spacing → đặt Before hoặc After tối thiểu 6 pt.",
            ))
        else:
            findings.append(Finding(
                code="ND30-BODY-PARASPACING",
                category="Nội dung văn bản",
                severity=Severity.PASS,
                title="Khoảng cách giữa các đoạn đạt chuẩn (>= 6 pt)",
                message="Các đoạn nội dung đều có khoảng cách tối thiểu 6 pt.",
                regulation_ref="NĐ 30/2020, PL I, II.6.e",
                expected=">= 6 pt",
                actual="Đạt",
            ))

    # Kiểm tra kết thúc nội dung văn bản (dấu ./. hoặc .)
    last_body = None
    for p in reversed(doc.body_paragraphs):
        t = norm_ws(p.text)
        if not t or re.fullmatch(r"[\-–—_*\.=\s]+", t):
            continue
        if re.match(r"^(Nơi nhận|Lưu\s*:|TM\.|KT\.|TL\.|TUQ\.|Q\.|CHỦ TỊCH|GIÁM ĐỐC|BỘ TRƯỞNG|THỦ TRƯỞNG|CHÁNH VĂN PHÒNG)", t, re.IGNORECASE):
            continue
        if len(t) >= 20:
            last_body = p
            break
    if last_body:
        lt = norm_ws(last_body.text)
        if lt.endswith("./.") or lt.endswith("."):
            findings.append(Finding(
                code="ND30-ENDING",
                category="Nội dung văn bản",
                severity=Severity.PASS,
                title="Kết thúc nội dung văn bản có dấu chấm/chấm xuyệt",
                message=f"Câu cuối kết thúc bằng '{lt[-3:]}'.",
                regulation_ref="NĐ 30/2020, PL III (các mẫu trình bày)",
                expected="Kết thúc bằng './.' (hoặc '.')",
                actual=lt[-3:],
                location=last_body.location_label,
            ))
        else:
            findings.append(Finding(
                code="ND30-ENDING",
                category="Nội dung văn bản",
                severity=Severity.WARNING,
                title="Kết thúc nội dung văn bản chưa có dấu './.' hoặc '.'",
                message=f"Đoạn cuối nội dung kết thúc bằng '{lt[-15:]}'.",
                regulation_ref="NĐ 30/2020, PL III (các mẫu trình bày)",
                expected="Kết thúc bằng './.'",
                actual=lt[-10:],
                location=last_body.location_label,
                suggestion="Thêm dấu './.' ngay sau câu kết thúc cuối cùng của văn bản.",
            ))

    return findings


def _check_recipient_and_signer(doc: ParsedDocument, doc_kind: str, extracted: Dict[str, object]) -> List[Finding]:
    findings: List[Finding] = []
    bottom = get_bottom_region(doc, max_items=40)

    # --- 1. Kính gửi (cho Công văn, Tờ trình, Báo cáo gửi cấp trên) ---
    kg_p = next((p for p in doc.paragraphs[:50] if re.match(r"^Kính\s+gửi\b", norm_ws(p.text), re.IGNORECASE)), None)
    if kg_p:
        raw_kg = norm_ws(kg_p.text)
        extracted["kinh_gui"] = raw_kg[:100]
        issues = []
        if "Kính gửi:" not in raw_kg:
            issues.append("thiếu dấu hai chấm (:) ngay sau 'Kính gửi'")
        if doc.source_type == "docx":
            if kg_p.font_size_pt and not _check_range(kg_p.font_size_pt, 13.0, 14.0, tol=0.2):
                issues.append(f"cỡ chữ {fmt_pt(kg_p.font_size_pt)} (chuẩn 13–14 pt)")
            if kg_p.italic:
                issues.append("từ 'Kính gửi:' trong NĐ 30 phải kiểu ĐỨNG (không nghiêng — kiểu nghiêng là của HD 05)")
        if issues:
            findings.append(Finding(
                code="ND30-KINH-GUI",
                category="Nơi nhận & Người ký",
                severity=Severity.WARNING,
                title="Phần 'Kính gửi:' chưa đúng kỹ thuật trình bày",
                message="; ".join(issues) + ".",
                regulation_ref="NĐ 30/2020, PL I, II.9.d & V",
                expected="'Kính gửi:' cỡ 13–14 pt, đứng",
                actual=raw_kg[:80],
                location=kg_p.location_label,
            ))
        else:
            findings.append(Finding(
                code="ND30-KINH-GUI",
                category="Nơi nhận & Người ký",
                severity=Severity.PASS,
                title="Phần 'Kính gửi:' đúng quy định",
                message="Đúng cú pháp, kiểu chữ và cỡ chữ.",
                regulation_ref="NĐ 30/2020, PL I, II.9.d & V",
                expected="'Kính gửi:' 13–14 pt, đứng",
                actual=raw_kg[:80],
                location=kg_p.location_label,
            ))
    elif doc_kind == "Công văn":
        findings.append(Finding(
            code="ND30-KINH-GUI",
            category="Nơi nhận & Người ký",
            severity=Severity.ERROR,
            title="Công văn thiếu phần 'Kính gửi:'",
            message="Công văn bắt buộc phải có phần 'Kính gửi:' nêu cơ quan/đơn vị trực tiếp giải quyết.",
            regulation_ref="NĐ 30/2020, PL I, II.9.b",
            expected="Có 'Kính gửi:' (ô số 9a)",
            actual="Không tìm thấy",
            suggestion="Bổ sung phần 'Kính gửi: ...' phía trên nội dung Công văn.",
        ))

    # --- 2. Nơi nhận ---
    nn_p = next((p for p in bottom if re.match(r"^Nơi\s+nhận\s*:?", norm_ws(p.text), re.IGNORECASE)), None)
    if not nn_p:
        findings.append(Finding(
            code="ND30-NOI-NHAN",
            category="Nơi nhận & Người ký",
            severity=Severity.ERROR,
            title="Thiếu thành phần thể thức 'Nơi nhận:'",
            message="Không tìm thấy mục 'Nơi nhận:' ở phần cuối văn bản (ô số 9b).",
            regulation_ref="NĐ 30/2020, Điều 8.2.i & PL I, II.9",
            expected="Nơi nhận: (12 pt, nghiêng, đậm) + danh sách (11 pt, đứng) + Lưu: VT, ...",
            actual="Không tìm thấy",
            suggestion="Bổ sung 'Nơi nhận:' ở góc trái phía cuối văn bản, ngang hàng quyền hạn/chức vụ người ký.",
        ))
    else:
        raw_nn = norm_ws(nn_p.text)
        issues = []
        if not raw_nn.startswith("Nơi nhận:"):
            issues.append("cần viết đúng 'Nơi nhận:' (có dấu hai chấm sát chữ)")
        if doc.source_type == "docx":
            if nn_p.font_size_pt and abs(nn_p.font_size_pt - 12.0) > 0.3:
                issues.append(f"cỡ chữ 'Nơi nhận:' là {fmt_pt(nn_p.font_size_pt)} (chuẩn đúng 12 pt)")
            if not (nn_p.italic and nn_p.bold):
                issues.append("chữ 'Nơi nhận:' phải in NGHIÊNG, ĐẬM (không đứng gạch chân như HD 05)")
            if nn_p.underline:
                issues.append("không gạch chân chữ 'Nơi nhận:' (gạch chân là của văn bản Đảng HD 05)")

        # Lấy danh sách nơi nhận ngay sau nn_p (trong cùng ô bảng hoặc các đoạn tiếp theo)
        nn_list: List[ParagraphInfo] = []
        if nn_p.in_table and nn_p.table_index is not None:
            tbl = doc.tables[nn_p.table_index - 1]
            cell_ps = tbl.rows[(nn_p.row_index or 1) - 1][(nn_p.col_index or 1) - 1]
            started = False
            for cp in cell_ps:
                if cp is nn_p:
                    started = True
                    continue
                if started and norm_ws(cp.text):
                    nn_list.append(cp)
        else:
            idx_nn = next((i for i, p in enumerate(doc.paragraphs) if p is nn_p), -1)
            if idx_nn >= 0:
                for cp in doc.paragraphs[idx_nn + 1:idx_nn + 20]:
                    ct = norm_ws(cp.text)
                    if not ct:
                        continue
                    if ct.startswith("-") or ct.startswith("•") or re.match(r"^Lưu\s*:", ct, re.IGNORECASE):
                        nn_list.append(cp)
                    else:
                        break

        if nn_list:
            # Kiểm tra dòng Lưu: VT, ...
            luu_p = next((x for x in nn_list if "Lưu:" in norm_ws(x.text) or "Lưu " in norm_ws(x.text)), None)
            if not luu_p:
                issues.append("thiếu dòng cuối '- Lưu: VT, ...'")
            else:
                lt = norm_ws(luu_p.text)
                if "VT" not in lt:
                    issues.append("dòng Lưu nên ghi 'VT' (VD: '- Lưu: VT, TCCB.')")
                if not lt.endswith("."):
                    issues.append("dòng Lưu cuối cùng phải kết thúc bằng dấu chấm (.)")
            # Kiểm tra dấu chấm phẩy trên các dòng trước dòng Lưu
            for x in nn_list[:-1]:
                xt = norm_ws(x.text)
                if xt.startswith("-") and not xt.endswith(";"):
                    issues.append(f"dòng '{xt[:35]}' thiếu dấu chấm phẩy (;) ở cuối")
                    break
            # Nếu có Kính gửi mà thiếu "Như trên"
            if kg_p and not any("như trên" in norm_ws(x.text).lower() for x in nn_list):
                issues.append("văn bản có 'Kính gửi:' thì dòng đầu 'Nơi nhận:' cần ghi '- Như trên;'")
            # Cỡ chữ danh sách nơi nhận (11 pt)
            if doc.source_type == "docx":
                wrong_sz = [x for x in nn_list if x.font_size_pt and abs(x.font_size_pt - 11.0) > 0.3]
                if wrong_sz:
                    issues.append(f"danh sách nơi nhận cỡ {fmt_pt(wrong_sz[0].font_size_pt)} (chuẩn đúng 11 pt)")

        if issues:
            has_err = any(k in "; ".join(issues) for k in ("NGHIÊNG, ĐẬM", "đúng 12 pt", "đúng 11 pt", "thiếu dòng cuối"))
            findings.append(Finding(
                code="ND30-NOI-NHAN",
                category="Nơi nhận & Người ký",
                severity=Severity.ERROR if has_err else Severity.WARNING,
                title="Mục 'Nơi nhận:' chưa đúng quy định",
                message="; ".join(issues) + ".",
                regulation_ref="NĐ 30/2020, PL I, II.9.d & V",
                expected="'Nơi nhận:' (12 pt, nghiêng, đậm); danh sách (11 pt, đứng, cuối dòng ';', dòng cuối '- Lưu: VT, ...')",
                actual=raw_nn,
                location=nn_p.location_label,
            ))
        else:
            findings.append(Finding(
                code="ND30-NOI-NHAN",
                category="Nơi nhận & Người ký",
                severity=Severity.PASS,
                title="Mục 'Nơi nhận:' đúng quy định",
                message="Đúng định dạng 'Nơi nhận:', cỡ chữ, dấu câu và dòng lưu VT.",
                regulation_ref="NĐ 30/2020, PL I, II.9.d & V",
                expected="'Nơi nhận:' 12 pt nghiêng đậm; danh sách 11 pt đứng",
                actual=raw_nn,
                location=nn_p.location_label,
            ))

    # --- 3. Quyền hạn, chức vụ & họ tên người ký ---
    party_auth_rx = re.compile(r"\b(T/M|K/T|T/L)\b")
    nd30_auth_rx = re.compile(r"^(TM\.|Q\.|KT\.|TL\.|TUQ\.)\s+(.+)$")
    signer_cell_paras: List[ParagraphInfo] = []
    if nn_p and nn_p.in_table and nn_p.table_index is not None:
        tbl = doc.tables[nn_p.table_index - 1]
        r_idx = (nn_p.row_index or 1) - 1
        if tbl.num_cols >= 2 and r_idx < len(tbl.rows):
            signer_cell_paras = [p for p in tbl.rows[r_idx][-1] if norm_ws(p.text)]
    else:
        signer_cell_paras = bottom

    auth_p = None
    for p in signer_cell_paras:
        t = norm_ws(p.text)
        if party_auth_rx.search(t) and t == t.upper():
            findings.append(Finding(
                code="ND30-SIGNER-AUTH-MIX",
                category="Nơi nhận & Người ký",
                severity=Severity.ERROR,
                title="Dùng sai ký hiệu quyền hạn ký (nhầm với văn bản Đảng)",
                message=f"Phát hiện '{t}' dùng dấu gạch chéo (T/M, K/T, T/L) — đây là quy định của HD 05 (Đảng).",
                regulation_ref="NĐ 30/2020, PL I, II.7.b",
                expected="TM., Q., KT., TL., TUQ. (có dấu chấm, không gạch chéo)",
                actual=t,
                location=p.location_label,
                suggestion="Đổi 'T/M' → 'TM.', 'K/T' → 'KT.', 'T/L' → 'TL.'.",
            ))
            auth_p = p
            break
        if nd30_auth_rx.match(t):
            auth_p = p
            extracted["quyen_han_ky"] = t
            if doc.source_type == "docx":
                s_issues = []
                if t != t.upper():
                    s_issues.append("phải viết IN HOA")
                if p.font_size_pt and not _check_range(p.font_size_pt, 13.0, 14.0, tol=0.2):
                    s_issues.append(f"cỡ chữ {fmt_pt(p.font_size_pt)} (chuẩn 13–14 pt)")
                if not p.bold:
                    s_issues.append("chưa in đậm")
                if s_issues:
                    findings.append(Finding(
                        code="ND30-SIGNER-AUTH",
                        category="Nơi nhận & Người ký",
                        severity=Severity.ERROR,
                        title="Quyền hạn, chức vụ người ký chưa đúng kỹ thuật",
                        message="; ".join(s_issues) + ".",
                        regulation_ref="NĐ 30/2020, PL I, II.7.đ & V",
                        expected="IN HOA, cỡ 13–14 pt, đứng, đậm",
                        actual=t,
                        location=p.location_label,
                    ))
                else:
                    findings.append(Finding(
                        code="ND30-SIGNER-AUTH",
                        category="Nơi nhận & Người ký",
                        severity=Severity.PASS,
                        title="Quyền hạn ký đúng quy định",
                        message=f"'{t}' đúng định dạng.",
                        regulation_ref="NĐ 30/2020, PL I, II.7.b, đ & V",
                        expected="TM./Q./KT./TL./TUQ., IN HOA, 13–14 pt, đứng, đậm",
                        actual=t,
                        location=p.location_label,
                    ))
            break

    # Kiểm tra học hàm/học vị trước họ tên người ký
    if signer_cell_paras:
        acad_rx = re.compile(ACADEMIC_TITLES_PATTERN)
        for sp in signer_cell_paras[-4:]:
            st = norm_ws(sp.text)
            if acad_rx.search(st) and st != st.upper():
                findings.append(Finding(
                    code="ND30-SIGNER-TITLE",
                    category="Nơi nhận & Người ký",
                    severity=Severity.WARNING,
                    title="Ghi học hàm, học vị hoặc quân hàm trước họ tên người ký",
                    message=f"Phát hiện '{st}' — NĐ 30/2020 quy định không ghi học hàm, học vị, danh hiệu trước họ tên (trừ đơn vị vũ trang, giáo dục, y tế, khoa học theo quy định ngành).",
                    regulation_ref="NĐ 30/2020, PL I, II.7.c",
                    expected="Chỉ ghi Họ và tên (đứng, đậm, 13–14 pt)",
                    actual=st,
                    location=sp.location_label,
                    suggestion="Loại bỏ học hàm, học vị nếu không thuộc diện quy định riêng của ngành.",
                ))

        # Kiểm tra họ tên người ký (dòng cuối có chữ thường + hoa)
        name_p = next((p for p in reversed(signer_cell_paras) if norm_ws(p.text) and norm_ws(p.text) != norm_ws(p.text).upper() and len(norm_ws(p.text).split()) in (2, 3, 4, 5)), None)
        if name_p:
            nt = norm_ws(name_p.text)
            extracted["nguoi_ky"] = nt
            if doc.source_type == "docx":
                n_issues = []
                if name_p.font_size_pt and not _check_range(name_p.font_size_pt, 13.0, 14.0, tol=0.2):
                    n_issues.append(f"cỡ chữ {fmt_pt(name_p.font_size_pt)} (chuẩn 13–14 pt)")
                if not name_p.bold:
                    n_issues.append("chưa in đậm")
                if name_p.italic:
                    n_issues.append("không được in nghiêng")
                if n_issues:
                    findings.append(Finding(
                        code="ND30-SIGNER-NAME",
                        category="Nơi nhận & Người ký",
                        severity=Severity.WARNING,
                        title="Họ tên người ký chưa đúng định dạng",
                        message=f"'{nt}': " + "; ".join(n_issues) + ".",
                        regulation_ref="NĐ 30/2020, PL I, II.7.đ & V",
                        expected="In thường, cỡ 13–14 pt, đứng, đậm",
                        actual=nt,
                        location=name_p.location_label,
                    ))
                else:
                    findings.append(Finding(
                        code="ND30-SIGNER-NAME",
                        category="Nơi nhận & Người ký",
                        severity=Severity.PASS,
                        title="Họ tên người ký đúng định dạng",
                        message=f"'{nt}' đúng cỡ chữ và kiểu chữ đứng, đậm.",
                        regulation_ref="NĐ 30/2020, PL I, II.7.đ & V",
                        expected="In thường, 13–14 pt, đứng, đậm",
                        actual=nt,
                        location=name_p.location_label,
                    ))

    return findings


def _check_appendix_and_images(doc: ParsedDocument) -> List[Finding]:
    findings: List[Finding] = []
    # Kiểm tra đánh số phụ lục bằng số La Mã (NĐ 30) thay vì số Ả-rập
    app_ps = [p for p in doc.paragraphs if re.match(r"^Phụ\s+lục\s+(\d+)\b", norm_ws(p.text), re.IGNORECASE)]
    if app_ps:
        findings.append(Finding(
            code="ND30-APPENDIX-NUM",
            category="Thành phần bổ sung",
            severity=Severity.WARNING,
            title="Phụ lục đánh số Ả-rập thay vì số La Mã",
            message=f"Phát hiện '{norm_ws(app_ps[0].text)[:40]}'. NĐ 30/2020 quy định văn bản có từ 02 phụ lục trở lên đánh số bằng chữ số La Mã (Phụ lục I, Phụ lục II...).",
            regulation_ref="NĐ 30/2020, PL I, III.1.a",
            expected="Phụ lục I, Phụ lục II... (số La Mã, cỡ 14 pt, đứng, đậm)",
            actual=norm_ws(app_ps[0].text)[:40],
            location=app_ps[0].location_label,
            suggestion="Chuyển số thứ tự Phụ lục sang số La Mã (I, II, III...).",
        ))

    # Kiểm tra định dạng ảnh nhúng (chữ ký số / dấu điện tử khuyến nghị .png)
    if doc.images:
        non_png = [img["name"] for img in doc.images if img["ext"] not in ("png",)]
        if non_png:
            findings.append(Finding(
                code="ND30-IMAGE-FORMAT",
                category="Thành phần bổ sung",
                severity=Severity.INFO,
                title="Có hình ảnh nhúng không phải định dạng .png",
                message=f"Các ảnh không phải .png: {', '.join(str(x) for x in non_png[:5])}. Lưu ý: ảnh chữ ký số cá nhân và dấu cơ quan bắt buộc là .png nền trong suốt.",
                regulation_ref="NĐ 30/2020, PL I, II.7.d & II.8.a",
                expected=".png nền trong suốt (đối với chữ ký số/con dấu)",
                actual=", ".join(str(x) for x in non_png[:5]),
            ))

    return findings


def run_nd30_checks(
    doc: ParsedDocument,
    detected_auto: bool = False,
    detection_reason: str = "",
    report_type: str = "auto",
) -> CheckResult:
    extracted: Dict[str, object] = {}
    findings: List[Finding] = []

    findings.extend(_check_page_setup(doc))
    findings.extend(_check_page_numbers(doc))
    findings.extend(check_font_and_color(doc, "ND30", "NĐ 30/2020, PL I, I.4"))

    header_findings, _ = _check_header_elements(doc, extracted)
    findings.extend(header_findings)

    type_findings, doc_kind = _check_doc_type_and_subject(doc, extracted)
    findings.extend(type_findings)

    rep_det = detect_report_type(
        doc, "nd30", doc_kind=doc_kind,
        so_ky_hieu=str(extracted.get("so_ky_hieu", "")),
        trich_yeu=str(extracted.get("trich_yeu", "")),
        requested_type=report_type,
    )
    if rep_det.is_report:
        extracted["loai_bao_cao"] = rep_det.report_type_label
        if rep_det.period_hint:
            extracted["ky_bao_cao"] = rep_det.period_hint
        findings.extend(run_report_specific_checks(doc, "nd30", rep_det, extracted))

    findings.extend(_check_body_and_legal_basis(doc, extracted))
    findings.extend(_check_recipient_and_signer(doc, doc_kind, extracted))
    findings.extend(_check_appendix_and_images(doc))
    findings.extend(check_capitalization_rules(doc, "ND30", "NĐ 30/2020, PL II"))
    findings.extend(check_typography_and_punctuation(doc, "ND30"))

    meta = DocumentMetadata(
        filename=doc.filename,
        source_type=doc.source_type,
        regulation="nd30",
        regulation_name="Nghị định số 30/2020/NĐ-CP (Văn bản hành chính nhà nước)",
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
    checklist = [ManualChecklistItem(**item) for item in ND30_MANUAL_CHECKLIST]
    res = CheckResult(metadata=meta, findings=findings, manual_checklist=checklist)
    res.compute_summary()
    return res
