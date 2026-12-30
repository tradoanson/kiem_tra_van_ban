"""Các hàm tiện ích và quy tắc kiểm tra dùng chung (font, Unicode, dấu câu, khoảng trắng, viết hoa PL II)."""

from __future__ import annotations

import re
import unicodedata
from typing import List, Optional, Tuple

from .docx_parser import ParagraphInfo, ParsedDocument
from .models import Finding, Severity
from .rules_data import LEGACY_FONT_PREFIXES


def norm_ws(text: str) -> str:
    return re.sub(r"\s+", " ", (text or "").replace("\u00a0", " ")).strip()


def is_black_color(color: Optional[str]) -> bool:
    if color is None:
        return True
    c = color.upper().strip("#")
    return c in ("AUTO", "000000", "000", "010101", "111111", "0D0D0D")


def is_times_new_roman(font_name: Optional[str]) -> bool:
    if not font_name:
        return False
    return font_name.strip().lower().replace(" ", "") in ("timesnewroman", "timesnewromanpsmt")


def is_legacy_font(font_name: Optional[str]) -> bool:
    if not font_name:
        return False
    fl = font_name.strip().lower()
    return any(fl.startswith(p) for p in LEGACY_FONT_PREFIXES)


def normalize_hoa_variant(text: str) -> str:
    """Chuẩn hóa cách bỏ dấu thanh cũ/mới (HOÀ/HÒA, UỶ/ỦY, QUÝ/QÚY...) để so khớp."""
    s = unicodedata.normalize("NFC", text)
    replacements = [
        ("HOÀ", "HÒA"), ("Hoà", "Hòa"), ("hoà", "hòa"),
        ("OẢ", "ỎA"), ("oả", "ỏa"),
        ("OÃ", "ÕA"), ("oã", "õa"),
        ("OÁ", "ÓA"), ("oá", "óa"),
        ("OẠ", "ỌA"), ("oạ", "ọa"),
        ("UỶ", "ỦY"), ("Uỷ", "Ủy"), ("uỷ", "ủy"),
        ("UỲ", "ÙY"), ("uỳ", "ùy"),
        ("UÝ", "ÚY"), ("uý", "úy"),
        ("UỸ", "ŨY"), ("uỹ", "ũy"),
        ("UỴ", "ỤY"), ("uỵ", "ụy"),
    ]
    for a, b in replacements:
        s = s.replace(a, b)
    return s


def fmt_mm(val: Optional[float]) -> str:
    if val is None:
        return "không rõ"
    return f"{val:.1f} mm"


def fmt_pt(val: Optional[float]) -> str:
    if val is None:
        return "không rõ"
    if abs(val - round(val)) < 0.05:
        return f"{int(round(val))} pt"
    return f"{val:.1f} pt"


def find_paragraphs_matching(doc: ParsedDocument, pattern: str, flags: int = re.IGNORECASE) -> List[ParagraphInfo]:
    rx = re.compile(pattern, flags)
    return [p for p in doc.paragraphs if p.text.strip() and rx.search(norm_ws(p.text))]


def get_top_region(doc: ParsedDocument, max_items: int = 25) -> List[ParagraphInfo]:
    """Lấy các đoạn ở phần đầu văn bản (gồm bảng đầu tiên nếu có)."""
    out: List[ParagraphInfo] = []
    if doc.tables:
        # Ưu tiên bảng 1 (bảng tiêu đề)
        for row in doc.tables[0].rows:
            for cell in row:
                for p in cell:
                    if p.text.strip():
                        out.append(p)
    for p in doc.body_paragraphs[:max_items]:
        if p.text.strip() and p not in out:
            out.append(p)
    return out


def get_bottom_region(doc: ParsedDocument, max_items: int = 35) -> List[ParagraphInfo]:
    """Lấy các đoạn ở phần cuối văn bản (nơi nhận, chức vụ, họ tên người ký)."""
    non_empty = [p for p in doc.paragraphs if p.text.strip()]
    return non_empty[-max_items:] if non_empty else []


def extract_body_content_paragraphs(doc: ParsedDocument, start_idx: int = 0, end_idx: Optional[int] = None) -> List[ParagraphInfo]:
    """Lấy các đoạn nội dung chính (ngoài bảng, bỏ qua các dòng trống/phân cách/tiêu đề ngắn ở cuối)."""
    out: List[ParagraphInfo] = []
    for p in doc.body_paragraphs:
        if p.index < start_idx:
            continue
        if end_idx is not None and p.index >= end_idx:
            continue
        t = norm_ws(p.text)
        if not t:
            continue
        if re.fullmatch(r"[\-–—_*\.=\s]+", t):
            continue
        if re.match(r"^(Nơi nhận|Kính gửi|Kính trình)\s*:?", t, re.IGNORECASE):
            continue
        out.append(p)
    return out


def check_font_and_color(doc: ParsedDocument, reg_code: str, reg_ref_font: str) -> List[Finding]:
    """Kiểm tra phông chữ Times New Roman, mã Unicode, font cũ VNI/TCVN3 và màu chữ đen."""
    findings: List[Finding] = []
    if doc.source_type != "docx":
        return findings

    non_empty = [p for p in doc.paragraphs if norm_ws(p.text) and not re.fullmatch(r"[\-–—_*\.=\s]+", norm_ws(p.text))]
    if not non_empty:
        return findings

    non_tnr_paras: List[Tuple[str, str, str]] = []
    legacy_font_paras: List[Tuple[str, str, str]] = []
    non_black_paras: List[Tuple[str, str, str]] = []
    nfd_paras: List[str] = []

    for p in non_empty:
        fonts_used = p.all_fonts or ([p.font_name] if p.font_name else [])
        bad_fonts = [f for f in fonts_used if not is_times_new_roman(f)]
        leg_fonts = [f for f in fonts_used if is_legacy_font(f)]
        if leg_fonts:
            legacy_font_paras.append((p.location_label, ", ".join(sorted(set(leg_fonts))), norm_ws(p.text)[:60]))
        elif bad_fonts:
            non_tnr_paras.append((p.location_label, ", ".join(sorted(set(bad_fonts))), norm_ws(p.text)[:60]))

        # Kiểm tra màu chữ (bỏ qua hyperlinks màu xanh nếu có thể, nhưng cảnh báo chung)
        bad_colors = [c for c in p.all_colors if not is_black_color(c)]
        if bad_colors:
            # Bỏ qua màu đỏ của dấu/khẩn nếu có từ khóa khẩn
            t_up = norm_ws(p.text).upper()
            if not any(k in t_up for k in ("KHẨN", "HOẢ TỐC", "HỎA TỐC", "MẬT")):
                non_black_paras.append((p.location_label, ", ".join(sorted(set(bad_colors))), norm_ws(p.text)[:60]))

        # Kiểm tra Unicode tổ hợp (NFD) thay vì dựng sẵn (NFC - TCVN 6909:2001)
        if p.text != unicodedata.normalize("NFC", p.text):
            # Loại bỏ các tổ hợp dấu không phải tiếng Việt thông thường? Tiếng Việt chuẩn dùng NFC
            if any(unicodedata.combining(ch) for ch in p.text):
                nfd_paras.append(p.location_label)

    # 1. Font cũ VNI/TCVN3
    if legacy_font_paras:
        examples = "; ".join(f"{loc} ({f})" for loc, f, _ in legacy_font_paras[:5])
        findings.append(Finding(
            code=f"{reg_code}-FONT-LEGACY",
            category="Phông chữ & Mã ký tự",
            severity=Severity.ERROR,
            title="Phát hiện phông chữ cũ không chuẩn Unicode (VNI/TCVN3)",
            message=f"Có {len(legacy_font_paras)} đoạn sử dụng bảng mã cũ ({examples}).",
            regulation_ref=reg_ref_font,
            expected="Times New Roman (Unicode TCVN 6909:2001)",
            actual=", ".join(sorted({f for _, f, _ in legacy_font_paras})),
            location=legacy_font_paras[0][0],
            suggestion="Chuyển đổi toàn bộ văn bản sang bảng mã Unicode dựng sẵn (Times New Roman).",
            excerpt=legacy_font_paras[0][2],
        ))

    # 2. Phông Times New Roman
    if non_tnr_paras:
        bad_font_names = sorted({f for _, f, _ in non_tnr_paras})
        examples = "; ".join(f"{loc} ({f})" for loc, f, _ in non_tnr_paras[:5])
        findings.append(Finding(
            code=f"{reg_code}-FONT-FAMILY",
            category="Phông chữ & Mã ký tự",
            severity=Severity.ERROR,
            title="Sử dụng phông chữ khác Times New Roman",
            message=f"Có {len(non_tnr_paras)} đoạn không dùng Times New Roman ({examples}{'...' if len(non_tnr_paras) > 5 else ''}).",
            regulation_ref=reg_ref_font,
            expected="Times New Roman",
            actual=", ".join(bad_font_names[:6]),
            location=non_tnr_paras[0][0],
            suggestion="Chọn toàn bộ văn bản (Ctrl+A) và đổi phông chữ về Times New Roman (cập nhật cả style Normal).",
            excerpt=non_tnr_paras[0][2],
        ))
    elif not legacy_font_paras:
        findings.append(Finding(
            code=f"{reg_code}-FONT-FAMILY",
            category="Phông chữ & Mã ký tự",
            severity=Severity.PASS,
            title="Phông chữ đúng chuẩn Times New Roman",
            message=f"Tất cả {len(non_empty)} đoạn văn bản đều sử dụng phông chữ Times New Roman.",
            regulation_ref=reg_ref_font,
            expected="Times New Roman",
            actual="Times New Roman",
        ))

    # 3. Màu chữ
    if non_black_paras:
        examples = "; ".join(f"{loc} (#{c})" for loc, c, _ in non_black_paras[:5])
        findings.append(Finding(
            code=f"{reg_code}-FONT-COLOR",
            category="Phông chữ & Mã ký tự",
            severity=Severity.WARNING,
            title="Có văn bản dùng màu khác màu đen",
            message=f"Phát hiện {len(non_black_paras)} đoạn có màu chữ không phải màu đen ({examples}).",
            regulation_ref=reg_ref_font,
            expected="Màu đen (#000000 hoặc Automatic)",
            actual=", ".join(sorted({f'#{c}' for _, c, _ in non_black_paras})[:5]),
            location=non_black_paras[0][0],
            suggestion="Đổi màu chữ nội dung về Automatic/Black (trừ dấu mức độ khẩn, mật, chữ ký số).",
            excerpt=non_black_paras[0][2],
        ))
    else:
        findings.append(Finding(
            code=f"{reg_code}-FONT-COLOR",
            category="Phông chữ & Mã ký tự",
            severity=Severity.PASS,
            title="Màu chữ đúng quy định (màu đen)",
            message="Không phát hiện chữ màu bất thường trong nội dung văn bản.",
            regulation_ref=reg_ref_font,
            expected="Màu đen",
            actual="Màu đen / Automatic",
        ))

    # 4. Unicode NFC
    if nfd_paras:
        findings.append(Finding(
            code=f"{reg_code}-UNICODE-NFC",
            category="Phông chữ & Mã ký tự",
            severity=Severity.WARNING,
            title="Phát hiện ký tự tiếng Việt dạng tổ hợp (NFD)",
            message=f"Có {len(nfd_paras)} đoạn chứa ký tự dấu tổ hợp (NFD) thay vì Unicode dựng sẵn (NFC - TCVN 6909:2001): {', '.join(nfd_paras[:5])}.",
            regulation_ref=reg_ref_font,
            expected="Unicode dựng sẵn (NFC / TCVN 6909:2001)",
            actual="Unicode tổ hợp (NFD)",
            location=nfd_paras[0],
            suggestion="Chuẩn hóa chuỗi sang Unicode dựng sẵn (NFC) để tránh lỗi tìm kiếm và hiển thị.",
        ))
    else:
        findings.append(Finding(
            code=f"{reg_code}-UNICODE-NFC",
            category="Phông chữ & Mã ký tự",
            severity=Severity.PASS,
            title="Bảng mã Unicode chuẩn dựng sẵn (NFC)",
            message="Không phát hiện ký tự tổ hợp NFD gây lỗi chính tả/hiển thị.",
            regulation_ref=reg_ref_font,
            expected="NFC (TCVN 6909:2001)",
            actual="NFC",
        ))

    return findings


def check_typography_and_punctuation(doc: ParsedDocument, reg_code: str) -> List[Finding]:
    """Kiểm tra lỗi khoảng trắng thừa, đặt dấu câu sai, dấu ngoặc không cân xứng."""
    findings: List[Finding] = []
    double_space_hits: List[Tuple[str, str]] = []
    space_before_punct_hits: List[Tuple[str, str]] = []
    missing_space_after_punct_hits: List[Tuple[str, str]] = []

    for p in doc.paragraphs:
        t = p.text.replace("\u00a0", " ")
        if not t.strip():
            continue
        # Bỏ qua dòng mẫu điền chấm hoặc đường kẻ
        if re.fullmatch(r"[\-–—_*\.=\s]+", t.strip()):
            continue
        if "..." in t or "…" in t:
            # Vẫn kiểm tra double space ở các dòng thường
            pass

        # 1. Hai khoảng trắng liên tiếp (bỏ qua khoảng trắng đầu dòng hoặc ô trống dự thảo Số / ngày tháng năm)
        stripped = t.strip()
        is_draft_placeholder_line = bool(
            re.match(r"^Số\s*:?\s+[/\-]", stripped)
            or re.search(r"ngày\s{2,}tháng|tháng\s{2,}năm", stripped, re.IGNORECASE)
        )
        if not is_draft_placeholder_line and re.search(r"[^\s\t]  +[^\s\t]", stripped):
            # Loại trừ trường hợp dòng chữ ký/căn giữa cách rộng bằng dấu cách trên plain text
            if not (doc.source_type == "text" and re.search(r"   +", stripped)):
                match = re.search(r" {2,}", stripped)
                if match:
                    snippet = stripped[max(0, match.start() - 20):match.end() + 20]
                    snippet = re.sub(r" {2,}", lambda m: f" [{len(m.group())} dấu cách] ", snippet)
                    double_space_hits.append((p.location_label, snippet))

        # 2. Khoảng trắng trước dấu , ; : ! ? (bỏ qua ./.)
        # Loại trừ dấu : trong "Số :" đã có rule riêng
        if re.search(r"[A-Za-zÀ-ỹ0-9]\s+[,;!?]", stripped):
            space_before_punct_hits.append((p.location_label, stripped[:80]))
        elif re.search(r"[A-Za-zÀ-ỹ0-9]\s+\.(?![\.\d])", stripped):
            if " . " not in stripped and not re.search(r"\.{2,}", stripped):
                space_before_punct_hits.append((p.location_label, stripped[:80]))

        # 3. Thiếu khoảng trắng sau dấu phẩy/chấm phẩy (tránh số thập phân, URL, email, mã số)
        if re.search(r"[,;][A-Za-zÀ-ỹ]", stripped):
            missing_space_after_punct_hits.append((p.location_label, stripped[:80]))

    if double_space_hits:
        locs = " | ".join(f"{loc}: {snippet}" for loc, snippet in double_space_hits[:5])
        findings.append(Finding(
            code=f"{reg_code}-TYPO-DOUBLE-SPACE",
            category="Chính tả & Dấu câu",
            severity=Severity.WARNING,
            title="Có khoảng trắng thừa (từ 2 dấu cách trở lên)",
            message=f"Phát hiện {len(double_space_hits)} vị trí có nhiều khoảng trắng liên tiếp ({locs}{'...' if len(double_space_hits) > 5 else ''}).",
            regulation_ref="Kỹ thuật trình bày văn bản",
            expected="Chỉ 01 khoảng trắng giữa các từ",
            actual=f"{len(double_space_hits)} đoạn có lỗi",
            location=double_space_hits[0][0],
            suggestion="Kiểm tra cụm được nêu tại từng vị trí. Nếu là khoảng trống để điền hoặc để bố trí nội dung, giữ nguyên.",
            excerpt=double_space_hits[0][1],
        ))

    if space_before_punct_hits:
        locs = ", ".join(loc for loc, _ in space_before_punct_hits[:5])
        findings.append(Finding(
            code=f"{reg_code}-TYPO-SPACE-BEFORE-PUNCT",
            category="Chính tả & Dấu câu",
            severity=Severity.WARNING,
            title="Có khoảng trắng đứng trước dấu câu (, ; . ! ?)",
            message=f"Phát hiện {len(space_before_punct_hits)} vị trí đặt dấu cách trước dấu câu ({locs}).",
            regulation_ref="Chính tả tiếng Việt & Kỹ thuật trình bày",
            expected="Dấu câu viết sát sau từ đứng trước",
            actual=f"{len(space_before_punct_hits)} vị trí",
            location=space_before_punct_hits[0][0],
            suggestion="Xóa khoảng trắng thừa trước dấu phẩy, chấm phẩy, dấu chấm.",
            excerpt=space_before_punct_hits[0][1],
        ))

    if missing_space_after_punct_hits:
        locs = ", ".join(loc for loc, _ in missing_space_after_punct_hits[:5])
        findings.append(Finding(
            code=f"{reg_code}-TYPO-SPACE-AFTER-PUNCT",
            category="Chính tả & Dấu câu",
            severity=Severity.WARNING,
            title="Thiếu khoảng trắng sau dấu phẩy hoặc chấm phẩy",
            message=f"Phát hiện {len(missing_space_after_punct_hits)} vị trí dính chữ sau dấu câu ({locs}).",
            regulation_ref="Chính tả tiếng Việt & Kỹ thuật trình bày",
            expected="Có 01 khoảng trắng sau dấu phẩy/chấm phẩy",
            actual=f"{len(missing_space_after_punct_hits)} vị trí",
            location=missing_space_after_punct_hits[0][0],
            suggestion="Thêm 01 khoảng trắng sau dấu phẩy/chấm phẩy.",
            excerpt=missing_space_after_punct_hits[0][1],
        ))

    if not double_space_hits and not space_before_punct_hits and not missing_space_after_punct_hits:
        findings.append(Finding(
            code=f"{reg_code}-TYPO-CLEAN",
            category="Chính tả & Dấu câu",
            severity=Severity.PASS,
            title="Không phát hiện lỗi khoảng trắng/dấu câu phổ biến",
            message="Không có lỗi 2 dấu cách liên tiếp, cách trước dấu câu hay dính chữ sau dấu câu.",
            regulation_ref="Chính tả tiếng Việt & Kỹ thuật trình bày",
            expected="Đặt dấu câu và khoảng trắng chuẩn",
            actual="Đạt",
        ))

    return findings


def check_capitalization_rules(doc: ParsedDocument, reg_code: str, reg_ref: str) -> List[Finding]:
    """Kiểm tra một số quy tắc viết hoa tiêu biểu theo Phụ lục II NĐ 30/2020/NĐ-CP."""
    findings: List[Finding] = []
    cite_issues: List[Tuple[str, str]] = []
    special_noun_issues: List[Tuple[str, str]] = []
    weekday_month_issues: List[Tuple[str, str]] = []

    for p in doc.paragraphs:
        t = norm_ws(p.text)
        if not t or len(t) < 4:
            continue

        # 1. Viện dẫn điểm, khoản, Điều, Mục, Tiểu mục, Chương, Phần
        # Theo PL II Mục V.7: "điểm a khoản 2 Điều 103 Mục 5 Chương XII Phần I"
        # Lỗi: viết hoa "Điểm a", "Khoản 2" giữa câu hoặc viết thường "điều 103" khi viện dẫn số cụ thể
        m_cap_khoan = re.search(r"(?<=[a-zà-ỹ0-9,;]\s)(Điểm\s+[a-zđ]|Khoản\s+\d+)", t)
        if m_cap_khoan:
            cite_issues.append((p.location_label, f"'{m_cap_khoan.group(1)}' nên viết thường ({m_cap_khoan.group(1)[0].lower()}{m_cap_khoan.group(1)[1:]})"))

        m_low_dieu = re.search(r"(?:khoản\s+\d+|điểm\s+[a-zđ]|theo|tại|quy định tại|căn cứ)\s+(điều\s+\d+|mục\s+\d+|chương\s+[IVX\d]+)", t)
        if m_low_dieu:
            word = m_low_dieu.group(1)
            cite_issues.append((p.location_label, f"'{word}' nên viết hoa chữ cái đầu ({word[0].upper()}{word[1:]})"))

        # 2. Trường hợp đặc biệt: Thủ đô Hà Nội, Thành phố Hồ Chí Minh (không áp dụng trong tên CQ in hoa toàn bộ)
        if t != t.upper():
            if re.search(r"\bthủ đô Hà Nội\b", t):
                special_noun_issues.append((p.location_label, "'thủ đô Hà Nội' → 'Thủ đô Hà Nội'"))
            if re.search(r"\bthành phố Hồ Chí Minh\b", t) or re.search(r"\bTP\.?\s*hồ chí minh\b", t, re.IGNORECASE):
                if "thành phố Hồ Chí Minh" in t:
                    special_noun_issues.append((p.location_label, "'thành phố Hồ Chí Minh' → 'Thành phố Hồ Chí Minh'"))
            # "nhà nước" khi chỉ thực thể Nhà nước (loại trừ "quản lý nhà nước", "cơ quan nhà nước", "doanh nghiệp nhà nước", "bí mật nhà nước", "ngân sách nhà nước")
            for m_nn in re.finditer(r"(?<!quản lý\s)(?<!cơ quan\s)(?<!doanh nghiệp\s)(?<!bí mật\s)(?<!ngân sách\s)(?<!công chức\s)(?<!viên chức\s)(?<!tài sản\s)(?<!pháp luật\s)(?<!bảo vệ\s)\bnhà nước\b", t):
                # Chỉ cảnh báo nhẹ nếu rõ ràng đứng riêng
                ctx = t[max(0, m_nn.start() - 12):min(len(t), m_nn.end() + 12)]
                if any(k in ctx for k in ("của nhà nước", "và nhà nước", "đảng, nhà nước", "Đảng, nhà nước", "nhà nước ban hành", "nhà nước quy định")):
                    special_noun_issues.append((p.location_label, "'nhà nước' → 'Nhà nước'"))
                    break
            if re.search(r"\b(?:của|vì|cho|và|với)\s+nhân dân\b", t):
                special_noun_issues.append((p.location_label, "'nhân dân' → 'Nhân dân'"))

        # 3. Tên thứ/tháng bằng chữ: "thứ hai", "tháng tám"... (không viết bằng số)
        if t != t.upper():
            m_wk = re.search(r"\b(thứ\s+(?:hai|ba|tư|năm|sáu|bảy))\b", t)
            if m_wk and not re.search(r"\blần thứ\b|\bkỳ thứ\b|\bđại hội.*thứ\b|\bcấp thứ\b|\bphần thứ\b|\bchương thứ\b|\bmục thứ\b|\bđiều thứ\b|\bnhiệm kỳ thứ\b|\bngày thứ\b|\bngười thứ\b|\bnăm thứ\b|\btháng thứ\b|\bđợt thứ\b|\bnhóm thứ\b|\bbước thứ\b|\byếu tố thứ\b|\btiêu chí thứ\b|\bưu tiên thứ\b|\bkhu vực thứ\b|\btuyến thứ\b|\blớp thứ\b|\btầng thứ\b|\bbậc thứ\b", t, re.IGNORECASE):
                weekday_month_issues.append((p.location_label, f"'{m_wk.group(1)}' nếu là thứ trong tuần cần viết hoa chữ cái đầu (VD: thứ Hai)"))

    if cite_issues:
        details = "; ".join(f"{loc}: {msg}" for loc, msg in cite_issues[:5])
        findings.append(Finding(
            code=f"{reg_code}-CAP-CITATION",
            category="Quy tắc viết hoa",
            severity=Severity.WARNING,
            title="Lỗi viết hoa khi viện dẫn phần, chương, mục, điều, khoản, điểm",
            message=f"Phát hiện {len(cite_issues)} chỗ chưa đúng quy tắc ({details}).",
            regulation_ref=reg_ref,
            expected="Viết hoa: Phần, Chương, Mục, Tiểu mục, Điều; viết thường: khoản, điểm",
            actual=f"{len(cite_issues)} vị trí cần xem lại",
            location=cite_issues[0][0],
            suggestion="Sửa theo mẫu: 'điểm a khoản 2 Điều 103 Mục 5 Chương XII Phần I'.",
        ))

    if special_noun_issues:
        details = "; ".join(f"{loc}: {msg}" for loc, msg in special_noun_issues[:6])
        findings.append(Finding(
            code=f"{reg_code}-CAP-SPECIAL",
            category="Quy tắc viết hoa",
            severity=Severity.WARNING,
            title="Lỗi viết hoa danh từ trường hợp đặc biệt",
            message=f"Phát hiện {len(special_noun_issues)} trường hợp cần kiểm tra ({details}).",
            regulation_ref=reg_ref,
            expected="Nhân dân, Nhà nước, Thủ đô Hà Nội, Thành phố Hồ Chí Minh",
            actual=f"{len(special_noun_issues)} vị trí",
            location=special_noun_issues[0][0],
            suggestion="Rà soát và viết hoa đúng các danh từ đặc biệt theo Phụ lục II NĐ 30/2020/NĐ-CP.",
        ))

    if weekday_month_issues:
        details = "; ".join(f"{loc}: {msg}" for loc, msg in weekday_month_issues[:4])
        findings.append(Finding(
            code=f"{reg_code}-CAP-WEEKDAY",
            category="Quy tắc viết hoa",
            severity=Severity.INFO,
            title="Gợi ý kiểm tra viết hoa thứ trong tuần",
            message=f"Phát hiện {len(weekday_month_issues)} chỗ có thể là thứ trong tuần ({details}).",
            regulation_ref=reg_ref,
            expected="thứ Hai, thứ Ba, thứ Tư, thứ Năm, thứ Sáu, thứ Bảy",
            actual=f"{len(weekday_month_issues)} vị trí",
            location=weekday_month_issues[0][0],
            suggestion="Nếu chỉ ngày trong tuần (không phải số thứ tự), viết hoa chữ cái đầu âm tiết chỉ ngày.",
        ))

    if not cite_issues and not special_noun_issues and not weekday_month_issues:
        findings.append(Finding(
            code=f"{reg_code}-CAP-CLEAN",
            category="Quy tắc viết hoa",
            severity=Severity.PASS,
            title="Đạt các quy tắc viết hoa cơ bản (viện dẫn & danh từ đặc biệt)",
            message="Không phát hiện lỗi viết hoa viện dẫn Điều/khoản/điểm hoặc danh từ đặc biệt.",
            regulation_ref=reg_ref,
            expected="Tuân thủ Phụ lục II NĐ 30/2020/NĐ-CP",
            actual="Đạt",
        ))

    return findings
