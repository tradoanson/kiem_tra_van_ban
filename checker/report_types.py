"""Nhận diện và quy tắc kiểm tra chuyên biệt theo từng loại Báo cáo
theo Nghị định số 30/2020/NĐ-CP và Hướng dẫn số 05-HD/VPTW (27/5/2026).
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple

from .check_common import fmt_pt, norm_ws, normalize_hoa_variant
from .docx_parser import ParagraphInfo, ParsedDocument
from .models import Finding, Severity

# Danh mục loại báo cáo hỗ trợ
REPORT_TYPE_LABELS: Dict[str, str] = {
    "auto": "Tự động nhận diện loại báo cáo",
    "bc_dinh_ky": "Báo cáo định kỳ (tháng/quý/6 tháng/năm)",
    "bc_so_ket_tong_ket": "Báo cáo sơ kết / tổng kết",
    "bc_chuyen_de": "Báo cáo chuyên đề / đột xuất",
    "bc_gui_cap_tren": "Báo cáo gửi cấp trên",
    "bc_chinh_tri": "Báo cáo chính trị (trình Đại hội Đảng)",
    "bc_kiem_diem_dai_hoi": "Báo cáo kiểm điểm / nhân sự (trình Đại hội Đảng)",
    "bc_chung": "Báo cáo hành chính / Báo cáo chung",
}

# Khung đề mục cốt lõi khuyến nghị cho từng loại báo cáo
REPORT_REQUIRED_SECTIONS: Dict[str, List[Tuple[str, str]]] = {
    "bc_dinh_ky": [
        ("Kết quả / Tình hình thực hiện", r"(kết\s+quả|tình\s+hình\s+thực\s+hiện|thực\s+hiện\s+nhiệm\s+vụ|công\s+tác\s+đã\s+thực\s+hiện)"),
        ("Khó khăn / Hạn chế / Tồn tại", r"(khó\s+khăn|vướng\s+mắc|hạn\s+chế|tồn\s+tại|bất\s+cập)"),
        ("Phương hướng / Nhiệm vụ kỳ tới", r"(phương\s+hướng|nhiệm\s+vụ\s+(?:trọng\s+tâm|thời\s+gian\s+tới|kỳ\s+tới|tháng\s+tới|quý\s+tới|năm\s+\d{4})|giải\s+pháp|kế\s+hoạch\s+triển\s+khai)"),
    ],
    "bc_so_ket_tong_ket": [
        ("Công tác lãnh đạo, chỉ đạo / Triển khai", r"(công\s+tác\s+(?:lãnh\s+đạo|chỉ\s+đạo|triển\s+khai|quán\s+triệt|tổ\s+chức\s+thực\s+hiện)|đặc\s+điểm\s+tình\s+hình)"),
        ("Kết quả đạt được", r"(kết\s+quả\s+(?:đạt\s+được|thực\s+hiện|triển\s+khai)|tình\s+hình,\s*kết\s+quả)"),
        ("Tồn tại, hạn chế / Nguyên nhân", r"(tồn\s+tại|hạn\s+chế|khó\s+khăn|vướng\s+mắc|nguyên\s+nhân)"),
        ("Phương hướng, nhiệm vụ / Giải pháp", r"(phương\s+hướng|nhiệm\s+vụ|giải\s+pháp|bài\s+học\s+kinh\s+nghiệm)"),
        ("Kiến nghị / Đề xuất", r"(kiến\s+nghị|đề\s+xuất)"),
    ],
    "bc_chuyen_de": [
        ("Tình hình / Nội dung / Kết quả", r"(tình\s+hình|nội\s+dung|kết\s+quả|thực\s+trạng|bối\s+cảnh)"),
        ("Đánh giá / Nhận xét / Hạn chế", r"(đánh\s+giá|nhận\s+xét|hạn\s+chế|khó\s+khăn|tồn\s+tại|vướng\s+mắc)"),
        ("Kiến nghị / Đề xuất / Giải pháp", r"(kiến\s+nghị|đề\s+xuất|giải\s+pháp|nhiệm\s+vụ)"),
    ],
    "bc_chinh_tri": [
        ("Đánh giá kết quả nhiệm kỳ", r"(đánh\s+giá|kết\s+quả|tình\s+hình\s+thực\s+hiện\s+nghị\s+quyết)"),
        ("Hạn chế, khuyết điểm / Bài học kinh nghiệm", r"(hạn\s+chế|khuyết\s+điểm|nguyên\s+nhân|bài\s+học\s+kinh\s+nghiệm)"),
        ("Mục tiêu, phương hướng, nhiệm vụ nhiệm kỳ tới", r"(phương\s+hướng|mục\s+tiêu|nhiệm\s+vụ|giải\s+pháp\s+(?:nhiệm\s+kỳ|chủ\s+yếu))"),
    ],
    "bc_kiem_diem_dai_hoi": [
        ("Ưu điểm / Kết quả lãnh đạo", r"(ưu\s+điểm|kết\s+quả\s+lãnh\s+đạo|mặt\s+làm\s+được)"),
        ("Hạn chế, khuyết điểm & nguyên nhân", r"(hạn\s+chế|khuyết\s+điểm|nguyên\s+nhân)"),
        ("Phương hướng khắc phục / Giải pháp", r"(phương\s+hướng|khắc\s+phục|bài\s+học|giải\s+pháp)"),
    ],
}

# Các mẫu trích xuất cấu trúc đề mục báo cáo
RE_PHAN = re.compile(r"^Phần\s+(?:[IVXLCDM]+|thứ\s+(?:nhất|hai|ba|tư|năm|sáu|bảy|tám|chín|mười))\b", re.IGNORECASE)
RE_ROMAN_HEADING = re.compile(r"^([IVXLCDM]+)\.\s+(.+)$")
RE_NUMBER_HEADING = re.compile(r"^(\d+)\.\s+(.+)$")


@dataclass
class ReportDetection:
    is_report: bool = False
    report_type: str = "bc_chung"
    report_type_label: str = ""
    is_upward_report: bool = False       # Báo cáo gửi cấp trên
    is_congress_report: bool = False     # Báo cáo trình Đại hội Đảng
    period_hint: str = ""                # Kỳ báo cáo (VD: "năm 2026", "quý III/2026", "sơ kết 02 năm")
    reason: str = ""
    selected_manually: bool = False
    detected_sections: List[str] = field(default_factory=list)


def is_short_numbered_heading(text: str) -> bool:
    """Nhận diện tiêu đề khoản/mục con kiểu '1. Công tác lãnh đạo, chỉ đạo' (khác đoạn nội dung dài)."""
    t = norm_ws(text)
    m = RE_NUMBER_HEADING.match(t)
    if not m:
        return False
    title_part = m.group(2).strip()
    if len(title_part) < 4 or len(title_part) > 95:
        return False
    if title_part.endswith((".", ";", ":", "!", "?")):
        return False
    if len(title_part.split()) > 18:
        return False
    # Tránh nhầm các mục có nội dung dạng "1. Tổng số biên chế: 20 người"
    if re.search(r":\s*\S", title_part):
        return False
    return True


def is_roman_section_heading(text: str) -> bool:
    """Nhận diện mục lớn kiểu 'I. TÌNH HÌNH THỰC HIỆN' hoặc 'II. Kết quả đạt được'."""
    t = norm_ws(text)
    m = RE_ROMAN_HEADING.match(t)
    if not m:
        return False
    title_part = m.group(2).strip()
    if len(title_part) < 3 or len(title_part) > 130:
        return False
    if title_part.endswith((";", ".")):
        return False
    return True


def detect_report_type(
    doc: ParsedDocument,
    reg: str,
    doc_kind: str = "",
    so_ky_hieu: str = "",
    trich_yeu: str = "",
    requested_type: str = "auto",
) -> ReportDetection:
    """Nhận diện văn bản có phải Báo cáo không và thuộc loại Báo cáo nào."""
    req = (requested_type or "auto").strip().lower()
    head_text = "\n".join(norm_ws(p.text) for p in doc.paragraphs[:30] if p.text.strip())
    head_up = normalize_hoa_variant(head_text).upper()
    full_text = norm_ws(doc.raw_text)
    full_low = full_text.lower()

    # 1. Xác định có phải Báo cáo không
    is_rep = (
        doc_kind.strip().lower() == "báo cáo"
        or (not doc_kind.strip() and bool(re.search(r"[/\-]BC[/\-]", so_ky_hieu.upper())))
        or (reg == "hd05" and "BÁO CÁO CỦA BAN CHẤP HÀNH" in head_up and "ĐẠI HỘI" in head_up)
        or (req in REPORT_TYPE_LABELS and req != "auto")
    )

    if not is_rep:
        return ReportDetection(is_report=False)

    # 2. Nhận diện báo cáo gửi cấp trên
    has_kinh_gui = bool(re.search(r"^\s*Kính\s+(?:gửi|trình)\s*:?", head_text, re.IGNORECASE | re.MULTILINE))
    upward_hint = bool(re.search(r"(hạn\s+nộp|kính\s+báo\s+cáo|báo\s+cáo\s+(?:bộ|ubnd\s+(?:tỉnh|thành\s+phố)|chính\s+phủ|ban\s+chỉ\s+đạo|tỉnh\s+uỷ|tỉnh\s+ủy|thành\s+uỷ|thành\s+ủy|trung\s+ương))", full_low))
    is_upward = has_kinh_gui or upward_hint or req == "bc_gui_cap_tren"

    # 3. Trích xuất kỳ báo cáo nếu có
    period_hint = ""
    scope_txt = f"{trich_yeu} {head_text[:400]}".lower()
    m_period = re.search(
        r"((?:sơ\s+kết|tổng\s+kết)\s+(?:\d+\s+(?:năm|tháng)|năm\s+\d{4})|"
        r"(?:6|9)\s+tháng\s+(?:đầu|cuối)\s+năm\s*\d{4}|"
        r"quý\s+(?:[IV]+|\d+)\s*(?:năm\s*)?\d{4}|"
        r"tháng\s+\d{1,2}\s*(?:/|năm\s*)\d{4}|"
        r"năm\s+\d{4})",
        scope_txt,
        re.IGNORECASE,
    )
    if m_period:
        period_hint = norm_ws(m_period.group(1))

    # 4. Nếu người dùng chọn tay loại báo cáo
    if req in REPORT_TYPE_LABELS and req != "auto":
        is_cong = req in ("bc_chinh_tri", "bc_kiem_diem_dai_hoi")
        return ReportDetection(
            is_report=True,
            report_type=req,
            report_type_label=REPORT_TYPE_LABELS[req],
            is_upward_report=is_upward,
            is_congress_report=is_cong,
            period_hint=period_hint,
            reason="Người dùng chọn thủ công loại báo cáo.",
            selected_manually=True,
        )

    # 5. Tự động phân loại
    check_zone = f"{trich_yeu} {head_text[:600]}".lower()
    if reg == "hd05" and ("báo cáo chính trị" in check_zone or ("trình đại hội" in check_zone and "báo cáo của ban chấp hành" in check_zone)):
        return ReportDetection(
            is_report=True,
            report_type="bc_chinh_tri",
            report_type_label=REPORT_TYPE_LABELS["bc_chinh_tri"],
            is_upward_report=False,
            is_congress_report=True,
            period_hint=period_hint,
            reason="Phát hiện từ khóa Báo cáo chính trị / báo cáo trình Đại hội Đảng.",
        )

    if reg == "hd05" and ("kiểm điểm của ban chấp hành" in check_zone or "công tác nhân sự ban chấp hành" in check_zone):
        return ReportDetection(
            is_report=True,
            report_type="bc_kiem_diem_dai_hoi",
            report_type_label=REPORT_TYPE_LABELS["bc_kiem_diem_dai_hoi"],
            is_upward_report=False,
            is_congress_report=True,
            period_hint=period_hint,
            reason="Phát hiện Báo cáo kiểm điểm / nhân sự của cấp uỷ khoá đương nhiệm trình Đại hội.",
        )

    if re.search(r"\b(sơ\s+kết|tổng\s+kết)\b", check_zone):
        return ReportDetection(
            is_report=True,
            report_type="bc_so_ket_tong_ket",
            report_type_label=REPORT_TYPE_LABELS["bc_so_ket_tong_ket"],
            is_upward_report=is_upward,
            period_hint=period_hint,
            reason="Phát hiện từ khóa 'sơ kết' / 'tổng kết' trong tiêu đề/trích yếu báo cáo.",
        )

    if re.search(r"\b(chuyên\s+đề|đột\s+xuất|kiểm\s+tra|rà\s+soát|giám\s+sát|khảo\s+sát|xác\s+minh|thẩm\s+định)\b", check_zone):
        return ReportDetection(
            is_report=True,
            report_type="bc_chuyen_de",
            report_type_label=REPORT_TYPE_LABELS["bc_chuyen_de"],
            is_upward_report=is_upward,
            period_hint=period_hint,
            reason="Phát hiện từ khóa báo cáo chuyên đề/đột xuất/kiểm tra/rà soát.",
        )

    if re.search(r"\b(tháng\s+\d+|quý\s+(?:[iv]+|\d+)|6\s+tháng|9\s+tháng|đầu\s+năm|cuối\s+năm|năm\s+20\d{2}|định\s+kỳ)\b", check_zone):
        return ReportDetection(
            is_report=True,
            report_type="bc_dinh_ky",
            report_type_label=REPORT_TYPE_LABELS["bc_dinh_ky"],
            is_upward_report=is_upward,
            period_hint=period_hint,
            reason="Phát hiện kỳ báo cáo định kỳ (tháng/quý/6 tháng/năm) trong trích yếu.",
        )

    if is_upward:
        return ReportDetection(
            is_report=True,
            report_type="bc_gui_cap_tren",
            report_type_label=REPORT_TYPE_LABELS["bc_gui_cap_tren"],
            is_upward_report=True,
            period_hint=period_hint,
            reason="Phát hiện dấu hiệu báo cáo gửi cơ quan cấp trên.",
        )

    return ReportDetection(
        is_report=True,
        report_type="bc_chung",
        report_type_label=REPORT_TYPE_LABELS["bc_chung"],
        is_upward_report=False,
        period_hint=period_hint,
        reason="Nhận diện theo tên loại 'BÁO CÁO' / ký hiệu 'BC'.",
    )


def run_report_specific_checks(
    doc: ParsedDocument,
    reg: str,
    detection: ReportDetection,
    extracted: Dict[str, object],
) -> List[Finding]:
    """Kiểm tra các quy tắc thể thức & cấu trúc chuyên biệt theo loại Báo cáo."""
    if not detection.is_report:
        return []

    findings: List[Finding] = []
    ref_base = "HD 05-HD/VPTW" if reg == "hd05" else "NĐ 30/2020"
    min_sz, max_sz = (14.0, 15.0) if reg == "hd05" else (13.0, 14.0)

    # 1. Ghi nhận loại báo cáo đã nhận diện
    extra = []
    if detection.is_upward_report:
        extra.append("Báo cáo gửi cấp trên")
    if detection.period_hint:
        extra.append(f"Kỳ báo cáo: {detection.period_hint}")
    findings.append(Finding(
        code=f"{reg.upper()}-REPORT-TYPE",
        category="Quy định riêng Báo cáo",
        severity=Severity.INFO,
        title=f"Nhận diện loại báo cáo: {detection.report_type_label}",
        message=detection.reason + (f" ({'; '.join(extra)})." if extra else "."),
        regulation_ref=f"{ref_base} (phân loại Báo cáo)",
        expected="Áp dụng quy tắc tương ứng với loại báo cáo",
        actual=detection.report_type_label,
    ))

    # 2. Kiểm tra chữ viết tắt 'BC' trong Số, ký hiệu (bỏ qua dự thảo bỏ trống số & loại trừ nhầm với CV/TB/QĐ)
    so_txt = str(extracted.get("so_ky_hieu", ""))
    if so_txt and not detection.is_congress_report:
        if reg == "nd30":
            m_so = re.search(r"/([A-Za-zÀ-ỹ]+)\-", so_txt)
            if m_so and m_so.group(1) != "BC":
                findings.append(Finding(
                    code="ND30-REPORT-ABBR",
                    category="Quy định riêng Báo cáo",
                    severity=Severity.ERROR,
                    title="Chữ viết tắt Số/ký hiệu chưa dùng 'BC' cho Báo cáo",
                    message=f"Văn bản là Báo cáo nhưng Số/ký hiệu đang ghi '{m_so.group(1)}' thay vì 'BC'.",
                    regulation_ref="NĐ 30/2020, PL III, Mục I (STT 14)",
                    expected="BC (VD: Số: 12/BC-UBND)",
                    actual=so_txt,
                    suggestion="Đổi chữ viết tắt tên loại trong Số/ký hiệu thành 'BC'.",
                ))
        else:
            m_so = re.search(r"[-/]([A-Za-zÀ-ỹ]+)/", so_txt)
            if m_so and m_so.group(1) != "BC":
                findings.append(Finding(
                    code="HD05-REPORT-ABBR",
                    category="Quy định riêng Báo cáo",
                    severity=Severity.ERROR,
                    title="Chữ viết tắt Số/ký hiệu chưa dùng 'BC' cho Báo cáo",
                    message=f"Văn bản là Báo cáo nhưng Số/ký hiệu đang ghi '{m_so.group(1)}' thay vì 'BC'.",
                    regulation_ref="HD 05-HD/VPTW, II.I.3.1.2.a",
                    expected="BC (VD: Số 12-BC/ĐU)",
                    actual=so_txt,
                    suggestion="Đổi chữ viết tắt tên loại trong Số/ký hiệu thành 'BC'.",
                ))

    # 3. Báo cáo gửi cấp trên: bắt buộc có Kính gửi + "- Như trên;" trong Nơi nhận
    if detection.is_upward_report:
        has_kg = any(re.match(r"^Kính\s+(?:gửi|trình)\b", norm_ws(p.text), re.IGNORECASE) for p in doc.paragraphs[:50])
        has_nhu_tren = any("như trên" in norm_ws(p.text).lower() for p in doc.paragraphs[-40:])
        if not has_kg:
            findings.append(Finding(
                code=f"{reg.upper()}-REPORT-KINH-GUI",
                category="Quy định riêng Báo cáo",
                severity=Severity.ERROR,
                title="Báo cáo gửi cấp trên thiếu phần 'Kính gửi:'",
                message="Theo quy định, Báo cáo của cơ quan, tổ chức cấp dưới gửi cấp trên phải có phần 'Kính gửi:' nêu rõ cơ quan nhận báo cáo.",
                regulation_ref="NĐ 30/2020, PL I, II.9.b" if reg == "nd30" else "HD 05-HD/VPTW, II.I.9.2",
                expected="Có 'Kính gửi:' và dòng đầu Nơi nhận ghi '- Như trên;'",
                actual="Thiếu 'Kính gửi:'",
                suggestion="Bổ sung phần 'Kính gửi: [Tên cơ quan cấp trên].' phía trên nội dung báo cáo.",
            ))
        elif not has_nhu_tren:
            findings.append(Finding(
                code=f"{reg.upper()}-REPORT-NHU-TREN",
                category="Quy định riêng Báo cáo",
                severity=Severity.WARNING,
                title="Báo cáo gửi cấp trên thiếu '- Như trên;' ở đầu mục Nơi nhận",
                message="Khi báo cáo có phần 'Kính gửi:', dòng đầu tiên của mục 'Nơi nhận:' phải ghi '- Như trên;'.",
                regulation_ref="NĐ 30/2020, PL I, II.9.b" if reg == "nd30" else "HD 05-HD/VPTW, II.I.9.2",
                expected="- Như trên; ở dòng đầu phần Nơi nhận",
                actual="Không tìm thấy 'Như trên'",
                suggestion="Bổ sung '- Như trên;' vào dòng đầu tiên dưới 'Nơi nhận:'.",
            ))
        else:
            findings.append(Finding(
                code=f"{reg.upper()}-REPORT-UPWARD",
                category="Quy định riêng Báo cáo",
                severity=Severity.PASS,
                title="Báo cáo gửi cấp trên có đủ 'Kính gửi:' và 'Như trên'",
                message="Đạt yêu cầu thể thức nơi nhận đối với báo cáo gửi cấp trên.",
                regulation_ref="NĐ 30/2020, PL I, II.9.b" if reg == "nd30" else "HD 05-HD/VPTW, II.I.9.2",
                expected="Có 'Kính gửi:' và '- Như trên;'",
                actual="Đạt",
            ))

    # 4. Quy định đặc thù Báo cáo trình Đại hội Đảng (HD 05, II.I.7.1.b.(v))
    if reg == "hd05" and detection.is_congress_report:
        signer_zone = "\n".join(norm_ws(p.text).upper() for p in doc.paragraphs[-25:])
        if "PHÓ BÍ THƯ" in signer_zone:
            findings.append(Finding(
                code="HD05-REPORT-CONGRESS-SIGNER",
                category="Quy định riêng Báo cáo",
                severity=Severity.ERROR,
                title="Báo cáo trình Đại hội Đảng phải do BÍ THƯ cấp uỷ ký",
                message="Phát hiện chức vụ 'PHÓ BÍ THƯ'. Theo HD 05-HD/VPTW (II.I.7.1.b.(v)), báo cáo chính trị, báo cáo kiểm điểm BCH và báo cáo công tác nhân sự do cấp uỷ khoá đương nhiệm trình đại hội phải do BÍ THƯ cấp uỷ ký.",
                regulation_ref="HD 05-HD/VPTW, II.I.7.1.b.(v) (trang 18)",
                expected="BÍ THƯ",
                actual="PHÓ BÍ THƯ",
                suggestion="Đổi người ký thành BÍ THƯ cấp uỷ (hoặc xác nhận lại nếu không phải báo cáo trình Đại hội).",
            ))
        elif "BÍ THƯ" in signer_zone:
            findings.append(Finding(
                code="HD05-REPORT-CONGRESS-SIGNER",
                category="Quy định riêng Báo cáo",
                severity=Severity.PASS,
                title="Đúng thẩm quyền ký Báo cáo trình Đại hội (BÍ THƯ)",
                message="Chức vụ người ký là BÍ THƯ cấp uỷ đúng quy định.",
                regulation_ref="HD 05-HD/VPTW, II.I.7.1.b.(v)",
                expected="BÍ THƯ",
                actual="BÍ THƯ",
            ))

    # 5. Kiểm tra định dạng đề mục cấu trúc Báo cáo (Phần I, Mục I., 1. Tiêu đề)
    phan_issues: List[str] = []
    roman_issues: List[str] = []
    num_heading_issues: List[str] = []
    found_headings: List[str] = []

    for p in doc.body_paragraphs:
        t = norm_ws(p.text)
        if not t:
            continue
        # Bỏ qua trích yếu / tên loại / căn cứ
        if RE_PHAN.match(t):
            found_headings.append(t)
            if doc.source_type == "docx":
                if not p.bold:
                    phan_issues.append(f"{p.location_label}: '{t[:30]}' chưa in đậm")
                if p.alignment != "center":
                    phan_issues.append(f"{p.location_label}: '{t[:30]}' phải canh giữa")
                if p.font_size_pt and not (min_sz - 0.3 <= p.font_size_pt <= max_sz + 0.3):
                    phan_issues.append(f"{p.location_label}: cỡ {fmt_pt(p.font_size_pt)} (chuẩn {int(min_sz)}–{int(max_sz)} pt)")
        elif is_roman_section_heading(t):
            found_headings.append(t)
            m = RE_ROMAN_HEADING.match(t)
            if m and m.group(2) != m.group(2).upper():
                roman_issues.append(f"{p.location_label}: tiêu đề mục lớn '{t[:40]}' nên viết IN HOA")
            if doc.source_type == "docx":
                if not p.bold:
                    roman_issues.append(f"{p.location_label}: mục lớn '{t[:35]}' chưa in đậm")
                if p.font_size_pt and not (min_sz - 0.3 <= p.font_size_pt <= max_sz + 0.3):
                    roman_issues.append(f"{p.location_label}: cỡ {fmt_pt(p.font_size_pt)} (chuẩn {int(min_sz)}–{int(max_sz)} pt)")
        elif is_short_numbered_heading(t):
            found_headings.append(t)
            if doc.source_type == "docx":
                if not p.bold:
                    num_heading_issues.append(f"{p.location_label}: tiêu đề khoản '{t[:35]}' nên in đậm")
                if p.font_size_pt and not (min_sz - 0.3 <= p.font_size_pt <= max_sz + 0.3):
                    num_heading_issues.append(f"{p.location_label}: cỡ {fmt_pt(p.font_size_pt)} (chuẩn {int(min_sz)}–{int(max_sz)} pt)")

    detection.detected_sections = found_headings

    if phan_issues:
        findings.append(Finding(
            code=f"{reg.upper()}-REPORT-PHAN-STYLE",
            category="Quy định riêng Báo cáo",
            severity=Severity.WARNING,
            title="Đề mục 'Phần I, Phần II...' chưa đúng định dạng",
            message="; ".join(phan_issues[:5]) + ".",
            regulation_ref="NĐ 30/2020, PL I, II.6.đ & V (6b)" if reg == "nd30" else "HD 05-HD/VPTW, II.I.6.2.4.a & PL 2",
            expected=f"Đứng, đậm, canh giữa, cỡ {int(min_sz)}–{int(max_sz)} pt",
            actual=f"{len(phan_issues)} điểm cần sửa",
            suggestion="Chỉnh 'Phần I', 'Phần II'... in đậm, canh giữa, đúng cỡ chữ và tiêu đề dòng dưới IN HOA.",
        ))

    if roman_issues:
        findings.append(Finding(
            code=f"{reg.upper()}-REPORT-ROMAN-STYLE",
            category="Quy định riêng Báo cáo",
            severity=Severity.WARNING,
            title="Tiêu đề mục lớn (I., II., III....) chưa đúng định dạng Báo cáo",
            message="; ".join(roman_issues[:5]) + ".",
            regulation_ref="NĐ 30/2020, PL I, Mục V (6b, trang 33)" if reg == "nd30" else "HD 05-HD/VPTW, PL 2, Mục 6",
            expected=f"IN HOA, đứng, đậm, cỡ {int(min_sz)}–{int(max_sz)} pt",
            actual=f"{len(roman_issues)} điểm cần sửa",
            suggestion="Chuyển các tiêu đề mục lớn La Mã sang IN HOA, in đậm, đúng cỡ chữ.",
        ))

    if num_heading_issues:
        findings.append(Finding(
            code=f"{reg.upper()}-REPORT-SUBHEADING-STYLE",
            category="Quy định riêng Báo cáo",
            severity=Severity.WARNING,
            title="Tiêu đề khoản/mục con (1., 2., 3....) chưa in đậm hoặc sai cỡ",
            message="; ".join(num_heading_issues[:5]) + ".",
            regulation_ref="NĐ 30/2020, PL I, Mục V (6b, trang 33)" if reg == "nd30" else "HD 05-HD/VPTW, PL 2, Mục 6",
            expected=f"In thường, đứng, đậm (trường hợp khoản có tiêu đề), cỡ {int(min_sz)}–{int(max_sz)} pt",
            actual=f"{len(num_heading_issues)} điểm cần sửa",
            suggestion="In đậm và chỉnh đúng cỡ chữ cho các dòng tiêu đề mục con ngắn (1., 2., 3....).",
        ))

    if found_headings and not (phan_issues or roman_issues or num_heading_issues):
        findings.append(Finding(
            code=f"{reg.upper()}-REPORT-STRUCTURE-STYLE",
            category="Quy định riêng Báo cáo",
            severity=Severity.PASS,
            title="Định dạng đề mục cấu trúc Báo cáo đúng quy định",
            message=f"Tất cả {len(found_headings)} đề mục (Phần / mục La Mã / tiêu đề khoản) đều đúng kiểu chữ, in đậm và cỡ chữ.",
            regulation_ref="NĐ 30/2020, PL I, Mục V (6b)" if reg == "nd30" else "HD 05-HD/VPTW, II.I.6.2.4",
            expected=f"Cỡ {int(min_sz)}–{int(max_sz)} pt, đúng kiểu đậm/IN HOA",
            actual=f"{len(found_headings)} đề mục đạt",
        ))

    # 6. Kiểm tra tính đầy đủ các phần nội dung cốt lõi theo loại báo cáo
    req_parts = REPORT_REQUIRED_SECTIONS.get(detection.report_type)
    if req_parts:
        search_corpus = " \n ".join(found_headings + [norm_ws(p.text) for p in doc.body_paragraphs if len(norm_ws(p.text)) < 140]).lower()
        missing_parts = [label for label, pat in req_parts if not re.search(pat, search_corpus, re.IGNORECASE)]
        present_parts = [label for label, pat in req_parts if re.search(pat, search_corpus, re.IGNORECASE)]
        if missing_parts:
            findings.append(Finding(
                code=f"{reg.upper()}-REPORT-MISSING-SECTIONS",
                category="Quy định riêng Báo cáo",
                severity=Severity.INFO,
                title=f"Gợi ý bổ sung phần nội dung cho {detection.report_type_label}",
                message=f"Chưa thấy rõ các phần: {', '.join(missing_parts)}. (Đã thấy: {', '.join(present_parts) if present_parts else 'chưa xác định'}).",
                regulation_ref=f"{ref_base} (cấu trúc nội dung Báo cáo)",
                expected=", ".join(lbl for lbl, _ in req_parts),
                actual=f"Thiếu {len(missing_parts)}/{len(req_parts)} phần khuyến nghị",
                suggestion="Cân nhắc bổ sung mục còn thiếu để báo cáo đầy đủ, logic hơn (bỏ qua nếu không áp dụng thực tế).",
            ))
        else:
            findings.append(Finding(
                code=f"{reg.upper()}-REPORT-SECTIONS-COMPLETE",
                category="Quy định riêng Báo cáo",
                severity=Severity.PASS,
                title=f"Bố cục nội dung đầy đủ theo loại {detection.report_type_label}",
                message=f"Đã có đủ {len(present_parts)}/{len(req_parts)} phần cốt lõi: {', '.join(present_parts)}.",
                regulation_ref=f"{ref_base} (cấu trúc nội dung Báo cáo)",
                expected=", ".join(lbl for lbl, _ in req_parts),
                actual="Đủ cấu trúc",
            ))

    return findings
