"""Tự động chỉnh sửa văn bản (.docx và văn bản dán trực tiếp) theo đúng quy định
Nghị định 30/2020/NĐ-CP và Hướng dẫn 05-HD/VPTW (27/5/2026),
đồng thời ghi nhận đầy đủ TRACK CHANGES gốc của Microsoft Word:
  - <w:trackRevisions/> trong word/settings.xml
  - <w:del> / <w:ins> cho mọi chỉnh sửa nội dung văn bản (chính tả, viết hoa, số/ký hiệu, ngày tháng, quyền hạn ký, dấu câu...)
  - <w:rPrChange> cho mọi chỉnh sửa định dạng ký tự (phông chữ, cỡ chữ, đậm, nghiêng, gạch chân, màu chữ)
  - <w:pPrChange> cho mọi chỉnh sửa định dạng đoạn (canh lề, thụt đầu dòng, giãn đoạn, giãn dòng)
  - <w:sectPrChange> cho mọi chỉnh sửa khổ giấy, định lề trang, ẩn số trang trang đầu
"""

from __future__ import annotations

import copy
import difflib
import io
import re
import unicodedata
import zipfile
from dataclasses import asdict, dataclass, field
from datetime import datetime, timezone
from typing import Any, Dict, List, Optional, Set, Tuple, Union

from lxml import etree

from .check_common import (
    is_black_color,
    is_times_new_roman,
    norm_ws,
    normalize_hoa_variant,
)
from .engine import check_docx, check_text, detect_regulation
from .docx_parser import is_page_instruction, parse_docx, parse_plain_text
from .check_hd05 import find_organ_block
from .drafting import LOCAL_PARTY_PARENT, LOCAL_PARTY_ISSUER, LOCAL_PARTY_PARENT_LAYOUT
from .report_types import (
    RE_PHAN,
    RE_ROMAN_HEADING,
    detect_report_type,
    is_roman_section_heading,
    is_short_numbered_heading,
)
from .rules_data import (
    A4_SIZE_MM,
    ACADEMIC_TITLES_PATTERN,
    HD05_DOC_TYPE_TITLES,
    HD05_MARGINS_MM,
    ND30_ABBR_SET,
    ND30_DOC_TYPES,
    ND30_DOC_TYPE_TITLES,
    ND30_MARGINS_MM,
    SIZE_TOLERANCE_MM,
)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
W = f"{{{W_NS}}}"
R = f"{{{R_NS}}}"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

AUTHOR = "KiemTraVanBan"

TWIPS_PER_MM = 1440.0 / 25.4
TWIPS_PER_PT = 20.0

ALL_FIX_GROUPS = {
    "page",       # Khổ giấy, định lề, số trang Header
    "font",       # Phông Times New Roman, màu đen, Unicode NFC
    "header",     # Quốc hiệu/Tiêu ngữ/Tiêu đề Đảng, CQ ban hành, Số/KH, Ngày tháng
    "body",       # Tên loại, Trích yếu, Căn cứ, Cỡ chữ/Justify/Lùi dòng/Giãn dòng/Giãn đoạn
    "report",     # Quy định & cấu trúc đề mục riêng theo loại Báo cáo (BC, Phần/Mục I./1., Kính gửi, Bí thư ký...)
    "recipient",  # Kính gửi/Kính trình, Nơi nhận, Người ký, Quyền hạn ký
    "language",   # Viết hoa PL II, chính tả, dấu câu, khoảng trắng thừa, Phụ lục
}

# Thứ tự thẻ con chuẩn trong OOXML CT_RPr (để Microsoft Word không báo lỗi schema)
_RPR_ORDER = [
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps",
    "strike", "dstrike", "outline", "shadow", "emboss", "imprint",
    "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing",
    "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect",
    "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang",
    "eastAsianLayout", "specVanish", "oMath", "rPrChange",
]
_RPR_POS = {name: i for i, name in enumerate(_RPR_ORDER)}

# Thứ tự thẻ con chuẩn trong OOXML CT_PPr
_PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
    "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd",
    "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct",
    "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
    "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents",
    "suppressOverlap", "jc", "textDirection", "textAlignment",
    "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr",
    "sectPr", "pPrChange",
]
_PPR_POS = {name: i for i, name in enumerate(_PPR_ORDER)}

# Thứ tự thẻ con chuẩn trong OOXML CT_SectPr
_SECTPR_ORDER = [
    "headerReference", "footerReference", "footnotePr", "endnotePr",
    "type", "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType",
    "pgNumType", "cols", "formProt", "vAlign", "noEndnote", "titlePg",
    "textDirection", "bidi", "rtlGutter", "docGrid", "printerSettings",
    "sectPrChange",
]
_SECTPR_POS = {name: i for i, name in enumerate(_SECTPR_ORDER)}


def _local_tag(el: etree._Element) -> str:
    t = el.tag
    return t.split("}", 1)[1] if "}" in t else t


def _insert_ordered(parent: etree._Element, child: etree._Element, pos_map: Dict[str, int]) -> None:
    c_pos = pos_map.get(_local_tag(child), 999)
    for idx, existing in enumerate(parent):
        e_pos = pos_map.get(_local_tag(existing), 999)
        if e_pos > c_pos:
            parent.insert(idx, child)
            return
    parent.append(child)


def _set_unique_child(parent: etree._Element, tag_local: str, attrs: Dict[str, str], pos_map: Dict[str, int]) -> etree._Element:
    el = parent.find(f"{W}{tag_local}")
    if el is None:
        el = etree.Element(f"{W}{tag_local}")
        _insert_ordered(parent, el, pos_map)
    for k, v in attrs.items():
        el.set(f"{W}{k}", v)
    return el


def _remove_child(parent: etree._Element, tag_local: str) -> None:
    for el in list(parent.findall(f"{W}{tag_local}")):
        parent.remove(el)


def _mm_to_twips(mm: float) -> int:
    return int(round(mm * TWIPS_PER_MM))


def _twips_to_mm(val: Optional[str]) -> Optional[float]:
    if val is None:
        return None
    try:
        return round(int(val) / TWIPS_PER_MM, 2)
    except ValueError:
        return None


def _pt_to_twips(pt: float) -> int:
    return int(round(pt * TWIPS_PER_PT))


def _pt_to_halfpt(pt: float) -> int:
    return int(round(pt * 2))


def _roman_to_int(s: str) -> Optional[int]:
    vals = {"I": 1, "V": 5, "X": 10, "L": 50, "C": 100, "D": 500, "M": 1000}
    total = 0
    prev = 0
    for ch in reversed(s.upper()):
        if ch not in vals:
            return None
        v = vals[ch]
        if v < prev:
            total -= v
        else:
            total += v
            prev = v
    return total if total > 0 else None


def _int_to_roman(n: int) -> str:
    pairs = [(100, "C"), (90, "XC"), (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")]
    out = []
    for v, sym in pairs:
        while n >= v:
            out.append(sym)
            n -= v
    return "".join(out) or str(n)


@dataclass
class ChangeRecord:
    id: int
    group: str
    kind: str         # "text" | "format" | "page" | "header" | "insert"
    category: str
    location: str
    description: str
    before: str
    after: str
    regulation_ref: str

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


@dataclass
class DiffPreviewItem:
    location: str
    category: str
    segments: List[Dict[str, str]]  # [{"op": "equal"|"del"|"ins", "text": "..."}]

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


@dataclass
class FixResult:
    filename: str
    fixed_filename: str
    regulation: str
    regulation_name: str
    total_changes: int
    changes: List[ChangeRecord] = field(default_factory=list)
    diff_preview: List[DiffPreviewItem] = field(default_factory=list)
    before_summary: Dict[str, Any] = field(default_factory=dict)
    after_summary: Dict[str, Any] = field(default_factory=dict)
    after_result: Dict[str, Any] = field(default_factory=dict)
    report_type: str = ""
    report_type_label: str = ""
    fixed_bytes: Optional[bytes] = None
    fixed_text: Optional[str] = None

    def to_dict(self) -> Dict[str, Any]:
        return {
            "filename": self.filename,
            "fixed_filename": self.fixed_filename,
            "regulation": self.regulation,
            "regulation_name": self.regulation_name,
            "report_type": self.report_type,
            "report_type_label": self.report_type_label,
            "total_changes": self.total_changes,
            "changes": [c.to_dict() for c in self.changes],
            "diff_preview": [d.to_dict() for d in self.diff_preview],
            "before_summary": self.before_summary,
            "after_summary": self.after_summary,
            "after_result": self.after_result,
            "fixed_text": self.fixed_text,
        }


class _RevCounter:
    def __init__(self, start: int = 100):
        self.val = start
        self.date = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

    def next_id(self) -> str:
        self.val += 1
        return str(self.val)


def _compute_diff_segments(old: str, new: str) -> List[Dict[str, str]]:
    """Tính diff theo từng từ/token cho hiển thị trực quan đẹp (gần giống MS Word)."""
    tok_rx = re.compile(r"\s+|[^\s]+")
    a = tok_rx.findall(old)
    b = tok_rx.findall(new)
    sm = difflib.SequenceMatcher(None, a, b, autojunk=False)
    segs: List[Dict[str, str]] = []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            segs.append({"op": "equal", "text": "".join(a[i1:i2])})
        elif tag == "delete":
            segs.append({"op": "del", "text": "".join(a[i1:i2])})
        elif tag == "insert":
            segs.append({"op": "ins", "text": "".join(b[j1:j2])})
        elif tag == "replace":
            # Nếu 1 từ thay bằng 1 từ gần giống (vd: đổi hoa/thường), tách ở mức ký tự nếu ngắn
            s_old = "".join(a[i1:i2])
            s_new = "".join(b[j1:j2])
            segs.append({"op": "del", "text": s_old})
            segs.append({"op": "ins", "text": s_new})
    return segs


def _get_p_text_no_del(p_el: etree._Element) -> str:
    """Lấy text hiện tại của đoạn <w:p> (tính cả <w:ins>, bỏ qua <w:del>)."""
    parts: List[str] = []

    def _collect_run(r_el: etree._Element) -> None:
        for ch in r_el:
            tag = ch.tag
            if tag == f"{W}t" and ch.text:
                parts.append(ch.text)
            elif tag == f"{W}tab":
                parts.append("\t")
            elif tag == f"{W}br":
                parts.append("\n")
            elif tag == f"{W}noBreakHyphen":
                parts.append("-")

    for child in p_el:
        if child.tag == f"{W}r":
            _collect_run(child)
        elif child.tag in (f"{W}ins", f"{W}hyperlink", f"{W}fldSimple"):
            for sub in child.findall(f"{W}r"):
                _collect_run(sub)
    return "".join(parts)


def _get_base_rpr(p_el: etree._Element) -> Optional[etree._Element]:
    """Lấy mẫu <w:rPr> đầu tiên (để giữ nguyên định dạng khi chèn <w:del>/<w:ins>)."""
    for r_el in p_el.findall(f"{W}r"):
        rpr = r_el.find(f"{W}rPr")
        if rpr is not None:
            cp = copy.deepcopy(rpr)
            _remove_child(cp, "rPrChange")
            return cp
    for ins in p_el.findall(f"{W}ins"):
        for r_el in ins.findall(f"{W}r"):
            rpr = r_el.find(f"{W}rPr")
            if rpr is not None:
                cp = copy.deepcopy(rpr)
                _remove_child(cp, "rPrChange")
                return cp
    return None


def _replace_p_text_tracked(
    p_el: etree._Element,
    old_text: str,
    new_text: str,
    rev: _RevCounter,
) -> List[Dict[str, str]]:
    """Thay thế nội dung chữ của <w:p> bằng các node <w:del>/<w:ins> chuẩn MS Word."""
    segs = _compute_diff_segments(old_text, new_text)
    base_rpr = _get_base_rpr(p_el)

    # Giữ lại pPr, loại bỏ các run text cũ
    ppr = p_el.find(f"{W}pPr")
    for ch in list(p_el):
        if ch is not ppr:
            p_el.remove(ch)

    def _make_run(text: str, is_del: bool = False) -> etree._Element:
        r_el = etree.Element(f"{W}r")
        if base_rpr is not None:
            r_el.append(copy.deepcopy(base_rpr))
        t_tag = f"{W}delText" if is_del else f"{W}t"
        for index, line in enumerate(text.split("\n")):
            if index:
                etree.SubElement(r_el, f"{W}br")
            if line:
                t_el = etree.SubElement(r_el, t_tag)
                t_el.set(XML_SPACE, "preserve")
                t_el.text = line
        return r_el

    for seg in segs:
        op, txt = seg["op"], seg["text"]
        if not txt:
            continue
        if op == "equal":
            p_el.append(_make_run(txt, is_del=False))
        elif op == "del":
            d_el = etree.Element(f"{W}del")
            d_el.set(f"{W}id", rev.next_id())
            d_el.set(f"{W}author", AUTHOR)
            d_el.set(f"{W}date", rev.date)
            d_el.append(_make_run(txt, is_del=True))
            p_el.append(d_el)
        elif op == "ins":
            i_el = etree.Element(f"{W}ins")
            i_el.set(f"{W}id", rev.next_id())
            i_el.set(f"{W}author", AUTHOR)
            i_el.set(f"{W}date", rev.date)
            i_el.append(_make_run(txt, is_del=False))
            p_el.append(i_el)

    return segs


def _ensure_ppr(p_el: etree._Element) -> etree._Element:
    ppr = p_el.find(f"{W}pPr")
    if ppr is None:
        ppr = etree.Element(f"{W}pPr")
        p_el.insert(0, ppr)
    return ppr


def _ensure_rpr(r_el: etree._Element) -> etree._Element:
    rpr = r_el.find(f"{W}rPr")
    if rpr is None:
        rpr = etree.Element(f"{W}rPr")
        r_el.insert(0, rpr)
    return rpr


def _snapshot_without_changes(el: etree._Element) -> etree._Element:
    cp = copy.deepcopy(el)
    for tag in ("rPrChange", "pPrChange", "sectPrChange", "headerReference", "footerReference", "rPr"):
        if _local_tag(el) == "sectPr" and tag in ("headerReference", "footerReference", "sectPrChange"):
            _remove_child(cp, tag)
        elif _local_tag(el) == "pPr" and tag in ("pPrChange", "rPr"):
            if tag == "pPrChange":
                _remove_child(cp, tag)
        elif _local_tag(el) == "rPr" and tag == "rPrChange":
            _remove_child(cp, tag)
    return cp


def _add_rpr_change(rpr: etree._Element, old_snapshot: etree._Element, rev: _RevCounter) -> None:
    if rpr.find(f"{W}rPrChange") is not None:
        # Đã có rPrChange rồi -> giữ snapshot gốc ban đầu ở cuối cùng!
        existing = rpr.find(f"{W}rPrChange")
        rpr.remove(existing)
        rpr.append(existing)
        return
    chg = etree.Element(f"{W}rPrChange")
    chg.set(f"{W}id", rev.next_id())
    chg.set(f"{W}author", AUTHOR)
    chg.set(f"{W}date", rev.date)
    chg.append(old_snapshot)
    rpr.append(chg)


def _add_ppr_change(ppr: etree._Element, old_snapshot: etree._Element, rev: _RevCounter) -> None:
    if ppr.find(f"{W}pPrChange") is not None:
        existing = ppr.find(f"{W}pPrChange")
        ppr.remove(existing)
        ppr.append(existing)
        return
    chg = etree.Element(f"{W}pPrChange")
    chg.set(f"{W}id", rev.next_id())
    chg.set(f"{W}author", AUTHOR)
    chg.set(f"{W}date", rev.date)
    chg.append(old_snapshot)
    ppr.append(chg)


def _add_sectpr_change(sect_pr: etree._Element, old_snapshot: etree._Element, rev: _RevCounter) -> None:
    if sect_pr.find(f"{W}sectPrChange") is not None:
        existing = sect_pr.find(f"{W}sectPrChange")
        sect_pr.remove(existing)
        sect_pr.append(existing)
        return
    chg = etree.Element(f"{W}sectPrChange")
    chg.set(f"{W}id", rev.next_id())
    chg.set(f"{W}author", AUTHOR)
    chg.set(f"{W}date", rev.date)
    chg.append(old_snapshot)
    sect_pr.append(chg)


def _iter_active_runs(p_el: etree._Element) -> List[etree._Element]:
    runs: List[etree._Element] = []
    for ch in p_el:
        if ch.tag == f"{W}r":
            runs.append(ch)
        elif ch.tag in (f"{W}ins", f"{W}hyperlink", f"{W}fldSimple"):
            runs.extend(ch.findall(f"{W}r"))
    return runs


def _apply_run_format_tracked(
    p_el: etree._Element,
    rev: _RevCounter,
    font_name: Optional[str] = None,
    size_pt: Optional[float] = None,
    bold: Optional[bool] = None,
    italic: Optional[bool] = None,
    underline: Optional[bool] = None,
    color: Optional[str] = None,
    force_off: bool = False,
) -> bool:
    """Cập nhật định dạng các run trong <w:p> (kèm <w:rPrChange>)."""
    changed = False
    for r_el in _iter_active_runs(p_el):
        rpr = _ensure_rpr(r_el)
        old_snap = _snapshot_without_changes(rpr)
        r_changed = False

        if font_name is not None:
            rf = rpr.find(f"{W}rFonts")
            cur = rf.get(f"{W}ascii") if rf is not None else None
            if (cur or "").strip().lower() != font_name.lower():
                _set_unique_child(rpr, "rFonts", {
                    "ascii": font_name,
                    "hAnsi": font_name,
                    "cs": font_name,
                    "eastAsia": font_name,
                }, _RPR_POS)
                r_changed = True

        if size_pt is not None:
            hp = str(_pt_to_halfpt(size_pt))
            sz = rpr.find(f"{W}sz")
            if sz is None or sz.get(f"{W}val") != hp:
                _set_unique_child(rpr, "sz", {"val": hp}, _RPR_POS)
                _set_unique_child(rpr, "szCs", {"val": hp}, _RPR_POS)
                r_changed = True

        if bold is not None:
            b_el = rpr.find(f"{W}b")
            cur_b = (b_el is not None and (b_el.get(f"{W}val") or "1").lower() not in ("0", "false", "off"))
            if cur_b != bold or (force_off and not bold and b_el is None):
                if bold:
                    _remove_child(rpr, "b")
                    _insert_ordered(rpr, etree.Element(f"{W}b"), _RPR_POS)
                    _remove_child(rpr, "bCs")
                    _insert_ordered(rpr, etree.Element(f"{W}bCs"), _RPR_POS)
                else:
                    _set_unique_child(rpr, "b", {"val": "0"}, _RPR_POS)
                    _set_unique_child(rpr, "bCs", {"val": "0"}, _RPR_POS)
                r_changed = True

        if italic is not None:
            i_el = rpr.find(f"{W}i")
            cur_i = (i_el is not None and (i_el.get(f"{W}val") or "1").lower() not in ("0", "false", "off"))
            if cur_i != italic or (force_off and not italic and i_el is None):
                if italic:
                    _remove_child(rpr, "i")
                    _insert_ordered(rpr, etree.Element(f"{W}i"), _RPR_POS)
                    _remove_child(rpr, "iCs")
                    _insert_ordered(rpr, etree.Element(f"{W}iCs"), _RPR_POS)
                else:
                    _set_unique_child(rpr, "i", {"val": "0"}, _RPR_POS)
                    _set_unique_child(rpr, "iCs", {"val": "0"}, _RPR_POS)
                r_changed = True

        if underline is not None:
            u_el = rpr.find(f"{W}u")
            cur_u = (u_el is not None and (u_el.get(f"{W}val") or "single").lower() not in ("none", "0", "false"))
            if cur_u != underline:
                if underline:
                    _set_unique_child(rpr, "u", {"val": "single"}, _RPR_POS)
                else:
                    _set_unique_child(rpr, "u", {"val": "none"}, _RPR_POS)
                r_changed = True

        if color is not None:
            c_el = rpr.find(f"{W}color")
            cur_c = (c_el.get(f"{W}val") if c_el is not None else "000000").upper()
            if cur_c != color.upper() and not (color.upper() == "000000" and cur_c == "AUTO"):
                _set_unique_child(rpr, "color", {"val": color.upper()}, _RPR_POS)
                r_changed = True

        if r_changed:
            _add_rpr_change(rpr, old_snap, rev)
            changed = True

    return changed


def _apply_para_format_tracked(
    p_el: etree._Element,
    rev: _RevCounter,
    align: Optional[str] = None,
    first_line_mm: Optional[float] = None,
    space_after_pt_min: Optional[float] = None,
    line_rule: Optional[str] = None,
    line_val: Optional[float] = None,
) -> List[str]:
    """Cập nhật định dạng đoạn văn (<w:pPr>) kèm <w:pPrChange>."""
    ppr = _ensure_ppr(p_el)
    old_snap = _snapshot_without_changes(ppr)
    notes: List[str] = []

    if align is not None:
        jc = ppr.find(f"{W}jc")
        cur_jc = (jc.get(f"{W}val") if jc is not None else "left").lower()
        if cur_jc == "justify":
            cur_jc = "both"
        if cur_jc != align:
            _set_unique_child(ppr, "jc", {"val": align}, _PPR_POS)
            notes.append(f"căn lề: {cur_jc} → {align}")

    if first_line_mm is not None:
        ind = ppr.find(f"{W}ind")
        cur_fl = _twips_to_mm(ind.get(f"{W}firstLine")) if ind is not None else None
        if cur_fl is None or abs(cur_fl - first_line_mm) > 2.0:
            if ind is None:
                ind = etree.Element(f"{W}ind")
                _insert_ordered(ppr, ind, _PPR_POS)
            if f"{W}hanging" in ind.attrib:
                del ind.attrib[f"{W}hanging"]
            ind.set(f"{W}firstLine", str(_mm_to_twips(first_line_mm)))
            notes.append(f"lùi đầu dòng: {cur_fl or 0:.1f} → {first_line_mm:.1f} mm")

    if space_after_pt_min is not None or (line_rule is not None and line_val is not None):
        sp = ppr.find(f"{W}spacing")
        cur_before = int(sp.get(f"{W}before")) / TWIPS_PER_PT if sp is not None and sp.get(f"{W}before") else 0.0
        cur_after = int(sp.get(f"{W}after")) / TWIPS_PER_PT if sp is not None and sp.get(f"{W}after") else 0.0
        cur_lrule = sp.get(f"{W}lineRule", "auto") if sp is not None else "auto"
        cur_lraw = int(sp.get(f"{W}line")) if sp is not None and sp.get(f"{W}line") else None

        if space_after_pt_min is not None and max(cur_before, cur_after) < space_after_pt_min - 0.5 and (cur_before + cur_after) < space_after_pt_min - 0.5:
            if sp is None:
                sp = etree.Element(f"{W}spacing")
                _insert_ordered(ppr, sp, _PPR_POS)
            sp.set(f"{W}after", str(_pt_to_twips(space_after_pt_min)))
            notes.append(f"giãn đoạn After: {cur_after:.1f} → {space_after_pt_min:.1f} pt")

        if line_rule is not None and line_val is not None:
            need_line = False
            if line_rule == "exact":
                target_tw = _pt_to_twips(line_val)
                if cur_lrule != "exact" or cur_lraw is None or cur_lraw < _pt_to_twips(17.5) or cur_lraw > _pt_to_twips(22.5):
                    need_line = True
            elif line_rule == "auto":
                target_tw = int(round(line_val * 240))
                if cur_lrule == "auto" and cur_lraw is not None and (cur_lraw < 235 or cur_lraw > 372):
                    need_line = True
                elif cur_lrule == "exact" and cur_lraw is not None and (cur_lraw < _pt_to_twips(13.0) or cur_lraw > _pt_to_twips(22.0)):
                    need_line = True
            else:
                target_tw = _pt_to_twips(line_val)
            if need_line:
                if sp is None:
                    sp = etree.Element(f"{W}spacing")
                    _insert_ordered(ppr, sp, _PPR_POS)
                sp.set(f"{W}line", str(target_tw))
                sp.set(f"{W}lineRule", line_rule)
                if line_rule == "exact":
                    notes.append(f"giãn dòng → Exactly {line_val:.0f} pt")
                else:
                    notes.append(f"giãn dòng → {line_val:.2f} lines")

    if notes:
        _add_ppr_change(ppr, old_snap, rev)
    return notes


def _fix_text_common(text: str, is_draft_placeholder: bool = False) -> Tuple[str, List[str]]:
    """Sửa lỗi Unicode NFC, khoảng trắng thừa, dấu câu và viết hoa PL II (an toàn, ít false-positive)."""
    notes: List[str] = []
    cur = text

    # 1. Chuẩn hóa Unicode NFC
    nfc = unicodedata.normalize("NFC", cur)
    if nfc != cur:
        cur = nfc
        notes.append("chuẩn hóa Unicode dựng sẵn (NFC)")

    # 2. Hai khoảng trắng thừa (tránh phá dòng Số:   / và ngày   tháng   năm)
    if not is_draft_placeholder:
        # Giữ nguyên khoảng trắng đầu dòng (nếu người dùng thụt bằng phím space hiếm)
        lead_len = len(cur) - len(cur.lstrip(" "))
        lead = cur[:lead_len]
        body = cur[lead_len:]
        new_body = re.sub(r" {2,}", " ", body)
        if new_body != body:
            cur = lead + new_body
            notes.append("xóa khoảng trắng thừa")

    # 3. Khoảng trắng trước dấu , ; ! ? (không đụng dấu .)
    new_cur = re.sub(r"([A-Za-zÀ-ỹ0-9])\s+([,;!?])", r"\1\2", cur)
    if new_cur != cur:
        cur = new_cur
        notes.append("xóa khoảng trắng trước dấu câu")

    # 4. Khoảng trắng trước dấu . đơn lẻ (không đụng ... hay ./.)
    new_cur = re.sub(r"([A-Za-zÀ-ỹ0-9])\s+\.(?![\.\d/])", r"\1.", cur)
    if new_cur != cur:
        cur = new_cur
        notes.append("xóa khoảng trắng trước dấu chấm")

    # 5. Thiếu khoảng trắng sau dấu , ;
    new_cur = re.sub(r"([,;])([A-Za-zÀ-ỹ])", r"\1 \2", cur)
    if new_cur != cur:
        cur = new_cur
        notes.append("thêm khoảng trắng sau dấu phẩy/chấm phẩy")

    # 6. Viết hoa viện dẫn (PL II Mục V.7)
    new_cur = re.sub(
        r"(?<=[a-zà-ỹ0-9,;]\s)(Điểm|Khoản)(\s+(?:[a-zđ]|\d+))\b",
        lambda m: m.group(1).lower() + m.group(2),
        cur,
    )
    new_cur = re.sub(
        r"((?:khoản\s+\d+|điểm\s+[a-zđ]|theo|tại|quy định tại|căn cứ)\s+)(điều|mục|chương)(\s+(?:\d+|[IVX]+))\b",
        lambda m: m.group(1) + m.group(2).capitalize() + m.group(3),
        new_cur,
    )
    if new_cur != cur:
        cur = new_cur
        notes.append("sửa viết hoa viện dẫn Điều/Mục/Chương/khoản/điểm")

    # 7. Danh từ trường hợp đặc biệt (PL II) — chỉ khi đoạn không phải IN HOA toàn bộ
    if cur.strip() != cur.strip().upper():
        specials = [
            (r"\bthủ đô Hà Nội\b", "Thủ đô Hà Nội"),
            (r"\bthành phố Hồ Chí Minh\b", "Thành phố Hồ Chí Minh"),
            (r"\b(của|vì|cho|và|với)\s+nhân dân\b", lambda m: f"{m.group(1)} Nhân dân"),
            (r"\b(của|và)\s+nhà nước\b", lambda m: f"{m.group(1)} Nhà nước"),
            (r"\b(Đảng,\s+)nhà nước\b", r"\1Nhà nước"),
        ]
        s_changed = False
        for pat, rep in specials:
            nxt = re.sub(pat, rep, cur)
            if nxt != cur:
                cur = nxt
                s_changed = True
        if s_changed:
            notes.append("viết hoa danh từ đặc biệt (PL II)")

    return cur, notes


def _is_document_number_line(text: str) -> bool:
    return bool(re.match(r"^Số(?:\s*:|\s+(?:\d|[.\u2026]|[/\-]))", text, re.IGNORECASE))


def _fix_date_text(raw: str, reg: str) -> Tuple[str, Optional[str]]:
    date_rx = re.compile(r"^(.+?)(,?)\s+ngày\s*(\d{1,2}|\.{2,}|…+)?\s+tháng\s*(\d{1,2}|\.{2,}|…+)?\s+năm\s*(\d{4}|\.{2,}|…+)?(\.?)$", re.IGNORECASE)
    m = date_rx.match(norm_ws(raw))
    if not m:
        return raw, None
    place, _, day_s, month_s, year_s, _ = m.groups()
    place = place.strip()
    if place and place[0].islower():
        place = place[0].upper() + place[1:]
    day_s = day_s or ""
    month_s = month_s or ""
    year_s = year_s or ""

    if day_s.isdigit():
        dv = int(day_s)
        if 1 <= dv < 10 and len(day_s) < 2:
            day_s = f"0{dv}"
    if month_s.isdigit():
        mv = int(month_s)
        if reg == "hd05":
            if 1 <= mv < 3 and len(month_s) < 2:
                month_s = f"0{mv}"
        else:
            if mv in (1, 2) and len(month_s) < 2:
                month_s = f"0{mv}"
            elif mv >= 3 and len(month_s) == 2 and month_s.startswith("0"):
                month_s = str(mv)

    # Giữ nguyên khoảng trống nếu là dự thảo
    if not day_s:
        day_part = "     "
    else:
        day_part = f" {day_s} "
    if not month_s:
        month_part = "     "
    else:
        month_part = f" {month_s} "
    if not year_s:
        year_part = "     "
    else:
        year_part = f" {year_s}"

    new_s = f"{place}, ngày{day_part}tháng{month_part}năm{year_part}"
    if norm_ws(new_s) != norm_ws(raw) or (raw.strip().endswith(".") and not new_s.endswith(".")):
        return new_s, "chuẩn hóa địa danh và ngày, tháng, năm ban hành"
    return raw, None


def _ensure_header_page_num(
    zf_map: Dict[str, bytes],
    doc_root: etree._Element,
    reg: str,
    rev: _RevCounter,
    changes: List[ChangeRecord],
) -> None:
    """Chèn số trang giữa lề trên (Header) và bật 'Different First Page' nếu chưa có."""
    sect_prs = list(doc_root.findall(f".//{W}sectPr"))
    if not sect_prs:
        return
    first_sect = sect_prs[0]

    # Kiểm tra đã có headerReference chứa PAGE field chưa
    rels_bytes = zf_map.get("word/_rels/document.xml.rels")
    if not rels_bytes:
        return
    rels_root = etree.fromstring(rels_bytes)
    rid_to_target: Dict[str, str] = {}
    max_rid = 1
    for rel in rels_root:
        rid = rel.get("Id") or ""
        tgt = rel.get("Target") or ""
        if rid.startswith("rId") and rid[3:].isdigit():
            max_rid = max(max_rid, int(rid[3:]))
        if rid and tgt:
            rid_to_target[rid] = tgt.lstrip("/") if tgt.startswith("/") else (tgt if tgt.startswith("word/") else f"word/{tgt}")

    target_sz_pt = 14 if reg == "hd05" else 13
    has_page_hdr = False
    for href in first_sect.findall(f"{W}headerReference"):
        if (href.get(f"{W}type") or "default") == "first":
            continue
        part = rid_to_target.get(href.get(f"{R}id") or "")
        if part and part in zf_map:
            h_root = etree.fromstring(zf_map[part])
            page_paragraphs = [
                p for p in h_root.iter(f"{W}p")
                if any(is_page_instruction(field.text) for field in p.iter(f"{W}instrText"))
                or any(is_page_instruction(field.get(f"{W}instr")) for field in p.iter(f"{W}fldSimple"))
            ]
            if page_paragraphs:
                has_page_hdr = True
                h_changed = False
                for p_el in page_paragraphs:
                    if _apply_run_format_tracked(p_el, rev, font_name="Times New Roman",
                                                 size_pt=target_sz_pt, bold=False, italic=False):
                        h_changed = True
                    if _apply_para_format_tracked(p_el, rev, align="center"):
                        h_changed = True
                if h_changed:
                    zf_map[part] = etree.tostring(h_root, xml_declaration=True, encoding="UTF-8", standalone=True)
                    changes.append(ChangeRecord(
                        id=len(changes) + 1, group="page", kind="header", category="Số trang",
                        location="Header", description=f"Chuẩn hóa số trang ở Header (Times New Roman, {target_sz_pt} pt, đứng, canh giữa).",
                        before="Định dạng số trang chưa chuẩn", after=f"{target_sz_pt} pt, đứng, giữa lề trên",
                        regulation_ref="HD 05-HD/VPTW, II.IV.5.1" if reg == "hd05" else "NĐ 30/2020, PL I, I.7",
                    ))
                break

    if not has_page_hdr:
        # Tạo mới header mặc định chứa trường PAGE và header trang đầu trống
        def_name = "header_ktvb_default.xml"
        first_name = "header_ktvb_first.xml"
        hp = _pt_to_halfpt(target_sz_pt)
        hdr_def_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<w:hdr xmlns:w="{W_NS}">'
            '<w:p><w:pPr><w:jc w:val="center"/></w:pPr>'
            f'<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>'
            f'<w:sz w:val="{hp}"/><w:szCs w:val="{hp}"/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r>'
            f'<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>'
            f'<w:sz w:val="{hp}"/><w:szCs w:val="{hp}"/></w:rPr><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
            f'<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>'
            f'<w:sz w:val="{hp}"/><w:szCs w:val="{hp}"/></w:rPr><w:fldChar w:fldCharType="end"/></w:r>'
            '</w:p></w:hdr>'
        ).encode("utf-8")
        hdr_first_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<w:hdr xmlns:w="{W_NS}"><w:p/></w:hdr>'
        ).encode("utf-8")
        zf_map[f"word/{def_name}"] = hdr_def_xml
        zf_map[f"word/{first_name}"] = hdr_first_xml

        # Cập nhật rels
        rid_def = f"rId{max_rid + 1}"
        rid_first = f"rId{max_rid + 2}"
        r_def = etree.SubElement(rels_root, f"{{{REL_NS}}}Relationship")
        r_def.set("Id", rid_def)
        r_def.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header")
        r_def.set("Target", def_name)
        r_first = etree.SubElement(rels_root, f"{{{REL_NS}}}Relationship")
        r_first.set("Id", rid_first)
        r_first.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header")
        r_first.set("Target", first_name)
        zf_map["word/_rels/document.xml.rels"] = etree.tostring(rels_root, xml_declaration=True, encoding="UTF-8", standalone=True)

        # Cập nhật [Content_Types].xml
        ct_bytes = zf_map.get("[Content_Types].xml")
        if ct_bytes:
            ct_root = etree.fromstring(ct_bytes)
            for part_p in (f"/word/{def_name}", f"/word/{first_name}"):
                if not any(el.get("PartName") == part_p for el in ct_root.findall(f"{{{CT_NS}}}Override")):
                    ov = etree.SubElement(ct_root, f"{{{CT_NS}}}Override")
                    ov.set("PartName", part_p)
                    ov.set("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml")
            zf_map["[Content_Types].xml"] = etree.tostring(ct_root, xml_declaration=True, encoding="UTF-8", standalone=True)

        # Gỡ headerReference cũ nếu trùng type
        for href in list(first_sect.findall(f"{W}headerReference")):
            if (href.get(f"{W}type") or "default") in ("default", "first"):
                first_sect.remove(href)
        hr_def = etree.Element(f"{W}headerReference")
        hr_def.set(f"{W}type", "default")
        hr_def.set(f"{R}id", rid_def)
        hr_first = etree.Element(f"{W}headerReference")
        hr_first.set(f"{W}type", "first")
        hr_first.set(f"{R}id", rid_first)
        _insert_ordered(first_sect, hr_def, _SECTPR_POS)
        _insert_ordered(first_sect, hr_first, _SECTPR_POS)

        changes.append(ChangeRecord(
            id=len(changes) + 1, group="page", kind="header", category="Số trang",
            location="Header",
            description=f"Đã thêm số trang canh giữa lề trên (Times New Roman {target_sz_pt} pt, đứng) và ẩn số trang ở trang thứ nhất.",
            before="Chưa có số trang ở Header",
            after=f"PAGE field {target_sz_pt} pt, giữa lề trên, Different First Page",
            regulation_ref="HD 05-HD/VPTW, II.IV.5.1" if reg == "hd05" else "NĐ 30/2020, PL I, I.7",
        ))

    # Luôn đảm bảo bật titlePg (ẩn số trang trang đầu)
    for idx, sp in enumerate(sect_prs, start=1):
        if sp.find(f"{W}titlePg") is None:
            old_snap = _snapshot_without_changes(sp)
            _insert_ordered(sp, etree.Element(f"{W}titlePg"), _SECTPR_POS)
            _add_sectpr_change(sp, old_snap, rev)
            changes.append(ChangeRecord(
                id=len(changes) + 1, group="page", kind="page", category="Số trang",
                location=f"Section {idx}",
                description="Bật chế độ 'Different First Page' để ẩn số trang tại trang thứ nhất.",
                before="Hiển thị số trang cả trang 1", after="Ẩn số trang trang 1 (titlePg)",
                regulation_ref="HD 05-HD/VPTW, II.IV.5.1" if reg == "hd05" else "NĐ 30/2020, PL I, I.7",
            ))


def _enable_track_revisions_settings(zf_map: Dict[str, bytes]) -> None:
    s_bytes = zf_map.get("word/settings.xml")
    if s_bytes:
        s_root = etree.fromstring(s_bytes)
        if s_root.find(f"{W}trackRevisions") is None:
            s_root.insert(0, etree.Element(f"{W}trackRevisions"))
        zf_map["word/settings.xml"] = etree.tostring(s_root, xml_declaration=True, encoding="UTF-8", standalone=True)
    else:
        xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<w:settings xmlns:w="{W_NS}"><w:trackRevisions/></w:settings>'
        ).encode("utf-8")
        zf_map["word/settings.xml"] = xml


def _build_new_paragraph(text: str, size_pt: float, bold: bool = False, italic: bool = False, align: str = "center", rev: Optional[_RevCounter] = None) -> etree._Element:
    p = etree.Element(f"{W}p")
    ppr = etree.SubElement(p, f"{W}pPr")
    jc = etree.SubElement(ppr, f"{W}jc")
    jc.set(f"{W}val", align)
    sp = etree.SubElement(ppr, f"{W}spacing")
    sp.set(f"{W}before", "0")
    sp.set(f"{W}after", "40")

    r = etree.Element(f"{W}r")
    rpr = etree.SubElement(r, f"{W}rPr")
    rf = etree.SubElement(rpr, f"{W}rFonts")
    rf.set(f"{W}ascii", "Times New Roman")
    rf.set(f"{W}hAnsi", "Times New Roman")
    rf.set(f"{W}cs", "Times New Roman")
    if bold:
        etree.SubElement(rpr, f"{W}b")
    if italic:
        etree.SubElement(rpr, f"{W}i")
    hp = str(_pt_to_halfpt(size_pt))
    sz = etree.SubElement(rpr, f"{W}sz")
    sz.set(f"{W}val", hp)
    szcs = etree.SubElement(rpr, f"{W}szCs")
    szcs.set(f"{W}val", hp)
    t = etree.SubElement(r, f"{W}t")
    t.set(XML_SPACE, "preserve")
    t.text = text

    if rev is not None:
        ins = etree.SubElement(p, f"{W}ins")
        ins.set(f"{W}id", rev.next_id())
        ins.set(f"{W}author", AUTHOR)
        ins.set(f"{W}date", rev.date)
        ins.append(r)
    else:
        p.append(r)
    return p


def _iter_doc_paragraphs_with_loc(body: etree._Element) -> List[Tuple[etree._Element, str, bool, Optional[etree._Element], Optional[int], Optional[int]]]:
    """Trả về danh sách (p_el, location_label, in_table, tbl_el, row_idx, col_idx)."""
    items: List[Tuple[etree._Element, str, bool, Optional[etree._Element], Optional[int], Optional[int]]] = []
    p_idx = 0
    t_idx = 0
    for child in body:
        if child.tag == f"{W}p":
            p_idx += 1
            items.append((child, f"Đoạn {p_idx}", False, None, None, None))
        elif child.tag == f"{W}tbl":
            t_idx += 1
            for r_idx, tr in enumerate(child.findall(f"{W}tr"), start=1):
                for c_idx, tc in enumerate(tr.findall(f"{W}tc"), start=1):
                    for cp in tc.findall(f"{W}p"):
                        p_idx += 1
                        items.append((cp, f"Bảng {t_idx} (Dòng {r_idx}, Cột {c_idx})", True, child, r_idx, c_idx))
    return items


def fix_docx(
    source: Union[str, bytes, io.BytesIO],
    filename: str = "document.docx",
    mode: str = "auto",
    groups: Optional[List[str]] = None,
    report_type: str = "auto",
) -> FixResult:
    """Chỉnh sửa tự động tập tin .docx và nhúng Track Changes gốc của Word."""
    if isinstance(source, bytes):
        raw_bytes = source
    elif isinstance(source, io.BytesIO):
        source.seek(0)
        raw_bytes = source.read()
    else:
        with open(source, "rb") as f:
            raw_bytes = f.read()

    active_groups: Set[str] = set(groups) if groups else set(ALL_FIX_GROUPS)

    # Phân tích trước khi sửa
    before_check = check_docx(raw_bytes, filename=filename, mode=mode, report_type=report_type)
    reg = before_check.metadata.regulation
    reg_name = before_check.metadata.regulation_name
    reg_ref_main = "HD 05-HD/VPTW" if reg == "hd05" else "NĐ 30/2020"
    parsed_before = parse_docx(raw_bytes, filename=filename)
    rep_det = detect_report_type(
        parsed_before, reg,
        doc_kind=before_check.metadata.doc_kind,
        so_ky_hieu=str(before_check.metadata.extracted_fields.get("so_ky_hieu", "")),
        trich_yeu=str(before_check.metadata.extracted_fields.get("trich_yeu", "")),
        requested_type=report_type,
    )

    # Đọc toàn bộ các file bên trong gói .docx
    zf_map: Dict[str, bytes] = {}
    with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zin:
        for info in zin.infolist():
            zf_map[info.filename] = zin.read(info.filename)

    doc_root = etree.fromstring(zf_map["word/document.xml"])
    body = doc_root.find(f"{W}body")
    if body is None:
        raise ValueError("Không tìm thấy <w:body> trong word/document.xml.")

    rev = _RevCounter(start=100)
    changes: List[ChangeRecord] = []
    diff_preview: List[DiffPreviewItem] = []

    def log_change(group: str, kind: str, category: str, location: str, description: str, before: str, after: str, ref: str) -> None:
        changes.append(ChangeRecord(
            id=len(changes) + 1, group=group, kind=kind, category=category,
            location=location, description=description, before=before, after=after,
            regulation_ref=ref,
        ))

    def edit_text(p_el: etree._Element, loc: str, category: str, group: str, new_text: str, desc: str, ref: str) -> bool:
        old_text = _get_p_text_no_del(p_el)
        if _is_document_number_line(norm_ws(old_text)):
            return False
        if old_text == new_text:
            return False
        segs = _replace_p_text_tracked(p_el, old_text, new_text, rev)
        diff_preview.append(DiffPreviewItem(location=loc, category=category, segments=segs))
        log_change(group, "text", category, loc, desc, old_text[:120], new_text[:120], ref)
        return True

    # 1. CẬP NHẬT STYLES.XML DOCDEFAULTS -> Times New Roman (nếu chọn nhóm font)
    if "font" in active_groups and "word/styles.xml" in zf_map:
        st_root = etree.fromstring(zf_map["word/styles.xml"])
        st_changed = False
        rpr_def = st_root.find(f"{W}docDefaults/{W}rPrDefault/{W}rPr")
        if rpr_def is not None:
            rf = rpr_def.find(f"{W}rFonts")
            if rf is None or (rf.get(f"{W}ascii") or "").lower() != "times new roman":
                _set_unique_child(rpr_def, "rFonts", {
                    "ascii": "Times New Roman", "hAnsi": "Times New Roman",
                    "cs": "Times New Roman", "eastAsia": "Times New Roman",
                }, _RPR_POS)
                st_changed = True
        if st_changed:
            zf_map["word/styles.xml"] = etree.tostring(st_root, xml_declaration=True, encoding="UTF-8", standalone=True)

    # 2. KHỔ GIẤY & ĐỊNH LỀ (sectPr + sectPrChange)
    if "page" in active_groups:
        for s_idx, sp in enumerate(doc_root.findall(f".//{W}sectPr"), start=1):
            loc = f"Section {s_idx}"
            old_snap = _snapshot_without_changes(sp)
            s_notes: List[str] = []

            pg_sz = sp.find(f"{W}pgSz")
            if pg_sz is not None:
                w_mm = _twips_to_mm(pg_sz.get(f"{W}w"))
                h_mm = _twips_to_mm(pg_sz.get(f"{W}h"))
                is_land = bool(w_mm and h_mm and w_mm > h_mm)
                tw_target = _mm_to_twips(A4_SIZE_MM[1] if is_land else A4_SIZE_MM[0])
                th_target = _mm_to_twips(A4_SIZE_MM[0] if is_land else A4_SIZE_MM[1])
                ok_a4 = w_mm and h_mm and (
                    (abs(w_mm - (A4_SIZE_MM[1] if is_land else A4_SIZE_MM[0])) <= SIZE_TOLERANCE_MM)
                    and (abs(h_mm - (A4_SIZE_MM[0] if is_land else A4_SIZE_MM[1])) <= SIZE_TOLERANCE_MM)
                )
                if not ok_a4:
                    pg_sz.set(f"{W}w", str(tw_target))
                    pg_sz.set(f"{W}h", str(th_target))
                    s_notes.append(f"khổ giấy {w_mm:.1f}×{h_mm:.1f} → A4 (210×297 mm)")

            pg_mar = sp.find(f"{W}pgMar")
            if pg_mar is not None:
                before_m = {k: _twips_to_mm(pg_mar.get(f"{W}{k}")) for k in ("top", "bottom", "left", "right")}
                if reg == "hd05":
                    for k, target_mm in HD05_MARGINS_MM.items():
                        cur = before_m[k]
                        if cur is None or abs(cur - target_mm) > 0.8:
                            pg_mar.set(f"{W}{k}", str(_mm_to_twips(target_mm)))
                            s_notes.append(f"lề {k}: {cur or 0:.1f} → {target_mm:.0f} mm")
                    hdr_d = _twips_to_mm(pg_mar.get(f"{W}header"))
                    if hdr_d is None or abs(hdr_d - 10.0) > 1.5:
                        pg_mar.set(f"{W}header", str(_mm_to_twips(10.0)))
                        s_notes.append(f"header cách mép trên: {hdr_d or 0:.1f} → 10 mm")
                else:
                    for k, (lo, hi) in ND30_MARGINS_MM.items():
                        cur = before_m[k]
                        if cur is None or cur < lo - 0.8:
                            pg_mar.set(f"{W}{k}", str(_mm_to_twips(lo)))
                            s_notes.append(f"lề {k}: {cur or 0:.1f} → {lo:.0f} mm")
                        elif cur > hi + 0.8:
                            pg_mar.set(f"{W}{k}", str(_mm_to_twips(hi)))
                            s_notes.append(f"lề {k}: {cur:.1f} → {hi:.0f} mm")

            if s_notes:
                _add_sectpr_change(sp, old_snap, rev)
                log_change(
                    "page", "page", "Khổ giấy & Định lề", loc,
                    "Điều chỉnh: " + "; ".join(s_notes) + ".",
                    "; ".join(s_notes),
                    "Đạt chuẩn A4 & định lề" if reg == "hd05" else "A4 & lề NĐ 30/2020",
                    "HD 05-HD/VPTW, II.IV.3–4" if reg == "hd05" else "NĐ 30/2020, PL I, I.1–3",
                )

        # Số trang Header
        _ensure_header_page_num(zf_map, doc_root, reg, rev, changes)

    # 3. THU THẬP ĐOẠN VĂN BẢN ĐỂ XỬ LÝ THEO VAI TRÒ
    all_paras = _iter_doc_paragraphs_with_loc(body)
    body_only = [item for item in all_paras if not item[2]]
    tables = list(body.findall(f"{W}tbl"))

    # Xác định cỡ đồng bộ NĐ 30 (12/13/13 hoặc 13/14/14)
    qh_target_pt = 12.0
    tn_target_pt = 13.0
    dd_target_pt = 13.0
    doc_type_text = ""
    subj_p_el = None
    type_p_el = None
    type_titles = HD05_DOC_TYPE_TITLES if reg == "hd05" else ND30_DOC_TYPE_TITLES

    for p_el, loc, in_tbl, tbl_el, r_idx, c_idx in body_only[:15]:
        t = norm_ws(_get_p_text_no_del(p_el))
        tu = normalize_hoa_variant(t).upper()
        if any(tu == normalize_hoa_variant(title).upper() for title in type_titles):
            type_p_el = p_el
            doc_type_text = t
            # Tìm trích yếu ngay sau
            b_idx = next((i for i, x in enumerate(body_only) if x[0] is p_el), -1)
            if b_idx >= 0:
                for nxt_el, *_ in body_only[b_idx + 1:b_idx + 4]:
                    nt = norm_ws(_get_p_text_no_del(nxt_el))
                    if nt and not re.fullmatch(r"[\-–—_*\.=\s]+", nt):
                        subj_p_el = nxt_el
                        break
            break

    # Xác định ô bảng đầu (tiêu đề) & cuối (nơi nhận / người ký)
    header_tbl = tables[0] if tables else None
    header_left_ps: List[etree._Element] = []
    header_right_ps: List[etree._Element] = []
    if header_tbl is not None:
        h_rows = header_tbl.findall(f"{W}tr")
        if h_rows:
            h_cells = h_rows[0].findall(f"{W}tc")
            if len(h_cells) >= 2:
                header_left_ps = h_cells[0].findall(f"{W}p")
                header_right_ps = h_cells[-1].findall(f"{W}p")

    # 4. SỬA PHÔNG & MÀU CHỮ TOÀN VĂN BẢN (trước khi chỉnh từng thành phần đặc thù)
    if "font" in active_groups:
        font_fixed_count = 0
        color_fixed_count = 0
        for p_el, loc, *_ in all_paras:
            txt = norm_ws(_get_p_text_no_del(p_el))
            if not txt:
                continue
            # Kiểm tra font hiện có
            bad_font = False
            bad_color = False
            is_urgent = any(k in txt.upper() for k in ("KHẨN", "HOẢ TỐC", "HỎA TỐC", "MẬT"))
            for r_el in _iter_active_runs(p_el):
                rpr = r_el.find(f"{W}rPr")
                rf = rpr.find(f"{W}rFonts") if rpr is not None else None
                f_name = rf.get(f"{W}ascii") if rf is not None else None
                if f_name and not is_times_new_roman(f_name):
                    bad_font = True
                elif f_name is None:
                    # Chỉ set nếu chưa có
                    bad_font = False
                c_el = rpr.find(f"{W}color") if rpr is not None else None
                c_val = c_el.get(f"{W}val") if c_el is not None else None
                if c_val and not is_black_color(c_val) and not is_urgent:
                    bad_color = True
            if bad_font:
                if _apply_run_format_tracked(p_el, rev, font_name="Times New Roman"):
                    font_fixed_count += 1
            if bad_color:
                if _apply_run_format_tracked(p_el, rev, color="000000"):
                    color_fixed_count += 1

        if font_fixed_count:
            log_change(
                "font", "format", "Phông chữ & Mã ký tự", f"{font_fixed_count} đoạn",
                f"Đã chuyển phông chữ về Times New Roman (kèm rPrChange) cho {font_fixed_count} đoạn.",
                "Phông khác Times New Roman", "Times New Roman", f"{reg_ref_main} (phông chữ)",
            )
        if color_fixed_count:
            log_change(
                "font", "format", "Phông chữ & Mã ký tự", f"{color_fixed_count} đoạn",
                f"Đã chuyển màu chữ về màu đen (#000000) cho {color_fixed_count} đoạn.",
                "Chữ màu khác đen", "Màu đen (#000000)", f"{reg_ref_main} (màu chữ)",
            )

    # 5. SỬA THÀNH PHẦN ĐẦU TRANG (Quốc hiệu/Tiêu ngữ/Tiêu đề Đảng, CQ, Số/KH, Ngày tháng)
    if "header" in active_groups:
        top_slice = all_paras[:25]
        # 5a. Quốc hiệu & Tiêu ngữ (NĐ 30) hoặc Tiêu đề Đảng (HD 05)
        if reg == "nd30":
            for p_el, loc, *_ in top_slice:
                t = norm_ws(_get_p_text_no_del(p_el))
                tu = normalize_hoa_variant(t).upper()
                if "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM" in tu:
                    if t != t.upper():
                        edit_text(p_el, loc, "Quốc hiệu & Tiêu ngữ", "header", t.upper(), "Viết IN HOA toàn bộ Quốc hiệu.", "NĐ 30/2020, PL I, II.1.a")
                    if _apply_run_format_tracked(p_el, rev, font_name="Times New Roman", size_pt=qh_target_pt, bold=True, italic=False):
                        log_change("header", "format", "Quốc hiệu & Tiêu ngữ", loc, f"Chuẩn hóa Quốc hiệu: {int(qh_target_pt)} pt, đứng, đậm.", t, f"TNR {int(qh_target_pt)} pt, đậm", "NĐ 30/2020, PL I, II.1.a & V")
                    if _apply_para_format_tracked(p_el, rev, align="center"):
                        log_change("header", "format", "Quốc hiệu & Tiêu ngữ", loc, "Canh giữa Quốc hiệu.", "Không canh giữa", "center", "NĐ 30/2020, PL I, II.1.a")
                elif re.search(r"Độc\s+lập\s*[\-–—]\s*Tự\s+do\s*[\-–—]\s*Hạnh\s+phúc", t, re.IGNORECASE):
                    if t != "Độc lập - Tự do - Hạnh phúc":
                        edit_text(p_el, loc, "Quốc hiệu & Tiêu ngữ", "header", "Độc lập - Tự do - Hạnh phúc", "Chuẩn hóa dấu gạch nối (-) và khoảng trắng Tiêu ngữ.", "NĐ 30/2020, PL I, II.1.b")
                    if _apply_run_format_tracked(p_el, rev, font_name="Times New Roman", size_pt=tn_target_pt, bold=True, italic=False):
                        log_change("header", "format", "Quốc hiệu & Tiêu ngữ", loc, f"Chuẩn hóa Tiêu ngữ: {int(tn_target_pt)} pt, đứng, đậm.", t, f"TNR {int(tn_target_pt)} pt, đậm", "NĐ 30/2020, PL I, II.1.b & V")
                    _apply_para_format_tracked(p_el, rev, align="center")
        else:
            for p_el, loc, *_ in top_slice:
                t = norm_ws(_get_p_text_no_del(p_el))
                if "ĐẢNG CỘNG SẢN VIỆT NAM" in t.upper():
                    if t != t.upper():
                        edit_text(p_el, loc, "Tiêu đề & Tên cơ quan", "header", t.upper(), "Viết IN HOA tiêu đề Đảng.", "HD 05-HD/VPTW, II.I.1")
                    if _apply_run_format_tracked(p_el, rev, font_name="Times New Roman", size_pt=15, bold=True, italic=False):
                        log_change("header", "format", "Tiêu đề & Tên cơ quan", loc, "Chuẩn hóa tiêu đề Đảng: 15 pt, đứng, đậm.", t, "TNR 15 pt, đứng, đậm", "HD 05-HD/VPTW, II.I.1 & PL 2")
                    _apply_para_format_tracked(p_el, rev, align="center")

        # 5b. Tên cơ quan ban hành
        organ_els: List[Tuple[etree._Element, str]] = []
        if reg == "hd05":
            names, star, number = find_organ_block(parsed_before)
            positions = {(loc, norm_ws(_get_p_text_no_del(p_el))): p_el for p_el, loc, *_ in top_slice}
            local_submission = (
                doc_type_text.upper() == "TỜ TRÌNH" and len(names) == 2 and number is not None
                and names[0].in_table and names[0].col_index == 1
                and all((p.table_index, p.col_index) == (names[0].table_index, names[0].col_index)
                        for p in (names[1], number))
                and norm_ws(names[0].text).upper() == LOCAL_PARTY_PARENT
                and normalize_hoa_variant(norm_ws(names[1].text)).upper()
                    == normalize_hoa_variant(LOCAL_PARTY_ISSUER).upper()
            )
            for idx, info in enumerate(names):
                text = norm_ws(info.text)
                loc = info.location_label
                node = positions.get((loc, text))
                if node is None:
                    continue
                issuer = idx == len(names) - 1
                if (local_submission and idx == 0 and "\n" not in info.text
                        and all(child.tag in {f"{W}pPr", f"{W}r"} for child in node)
                        and all(child.tag in {f"{W}rPr", f"{W}t"} for run in node.findall(f"{W}r") for child in run)):
                    edit_text(node, loc, "Bố cục Tờ trình", "header", LOCAL_PARTY_PARENT_LAYOUT,
                              "Áp dụng bố cục năm dòng: ngắt tên cấp trên trước chữ THUẬN.",
                              "HD 05-HD/VPTW, II.I.2.2.3")
                elif text != text.upper():
                    edit_text(node, loc, "Tên cơ quan", "header", text.upper(), "Viết in hoa tên cơ quan.",
                              "HD 05-HD/VPTW, Phụ lục 2")
                if _apply_run_format_tracked(node, rev, font_name="Times New Roman", size_pt=14,
                                             bold=issuer, italic=False, force_off=True):
                    log_change("header", "format", "Tên cơ quan", loc, "Chuẩn hóa kiểu chữ tên cơ quan.",
                               text, "14 pt, đứng, đậm" if issuer else "14 pt, đứng, không đậm",
                               "HD 05-HD/VPTW, Phụ lục 2")
                _apply_para_format_tracked(node, rev, align="center")
            if names and star is None and number is not None:
                node = positions.get((number.location_label, norm_ws(number.text)))
                if node is not None:
                    node.addprevious(_build_new_paragraph("*", size_pt=14, bold=False, align="center", rev=rev))
                    log_change("header", "insert", "Tên cơ quan", number.location_label,
                               "Chèn dấu sao giữa tên cơ quan và số, ký hiệu.", "", "*", "HD 05-HD/VPTW, II.I.2.2.1")
        elif header_left_ps:
            for cp in header_left_ps:
                ct = norm_ws(_get_p_text_no_del(cp))
                if not ct or ct in ("*", "∗", "★"):
                    continue
                if re.match(r"^Số\s*[:\-]?", ct, re.IGNORECASE):
                    break
                organ_els.append((cp, "Bảng 1 (Dòng 1, Cột 1)"))
            org_sz = 12
            for idx, (op, oloc) in enumerate(organ_els):
                ot = norm_ws(_get_p_text_no_del(op))
                if ot != ot.upper():
                    edit_text(op, oloc, "Tên cơ quan ban hành", "header", ot.upper(), "Viết IN HOA tên cơ quan.", f"{reg_ref_main} (tên CQ)")
                is_issuer = (idx == len(organ_els) - 1)
                if _apply_run_format_tracked(op, rev, font_name="Times New Roman", size_pt=org_sz, bold=is_issuer, italic=False):
                    log_change("header", "format", "Tên cơ quan ban hành", oloc, f"Chuẩn hóa tên CQ: {org_sz} pt, {'đậm' if is_issuer else 'đứng'}.", ot, f"TNR {org_sz} pt", f"{reg_ref_main} (tên CQ)")
                _apply_para_format_tracked(op, rev, align="center")
                log_change("header", "insert", "Tiêu đề & Tên cơ quan", "Bảng 1 (Dòng 1, Cột 1)", "Đã chèn dấu sao (*) ngăn cách tên cơ quan và Số, ký hiệu.", "Thiếu dấu *", "*", "HD 05-HD/VPTW, II.I.2.2")

        # 5c. Số, ký hiệu văn bản
        for p_el, loc, *_ in top_slice:
            t = norm_ws(_get_p_text_no_del(p_el))
            if re.match(r"^Số\s*[:\-]?\s*(\d*|\.{2,}|…+)\s*[/\-]", t) or re.match(r"^Số\s*:", t):
                target_so_sz = 14 if reg == "hd05" else 13
                if _apply_run_format_tracked(p_el, rev, font_name="Times New Roman", size_pt=target_so_sz, bold=False, italic=False):
                    log_change("header", "format", "Số, ký hiệu văn bản", loc, f"Chuẩn hóa Số, ký hiệu: {target_so_sz} pt, đứng.", t, f"TNR {target_so_sz} pt, đứng", f"{reg_ref_main} (số, ký hiệu)")
                _apply_para_format_tracked(p_el, rev, align="center")
                break

        # 5d. Địa danh & ngày tháng năm
        date_rx = re.compile(r"^(.+?)(,?)\s+ngày\s*(\d{1,2}|\.{2,}|…+)?\s+tháng\s*(\d{1,2}|\.{2,}|…+)?\s+năm\s*(\d{4}|\.{2,}|…+)?\.?$", re.IGNORECASE)
        for p_el, loc, *_ in top_slice:
            raw_t = _get_p_text_no_del(p_el)
            if date_rx.match(norm_ws(raw_t)):
                new_dt, note_dt = _fix_date_text(raw_t, reg)
                if note_dt:
                    edit_text(p_el, loc, "Địa danh & Thời gian", "header", new_dt, note_dt, f"{reg_ref_main} (địa danh & ngày tháng)")
                target_dd_sz = 14 if reg == "hd05" else dd_target_pt
                if _apply_run_format_tracked(p_el, rev, font_name="Times New Roman", size_pt=target_dd_sz, bold=False, italic=True):
                    log_change("header", "format", "Địa danh & Thời gian", loc, f"Chuẩn hóa địa danh/ngày tháng: {int(target_dd_sz)} pt, nghiêng.", norm_ws(raw_t), f"TNR {int(target_dd_sz)} pt, nghiêng", f"{reg_ref_main} (địa danh & ngày tháng)")
                _apply_para_format_tracked(p_el, rev, align="center")
                break

    # 6. SỬA TÊN LOẠI, TRÍCH YẾU, CĂN CỨ & NỘI DUNG VĂN BẢN
    if "body" in active_groups:
        # 6a. Tên loại
        if type_p_el is not None:
            t_loc = next((x[1] for x in body_only if x[0] is type_p_el), "Tên loại")
            t_sz = 15 if reg == "hd05" else 14
            if _apply_run_format_tracked(type_p_el, rev, font_name="Times New Roman", size_pt=t_sz, bold=True, italic=False):
                log_change("body", "format", "Tên loại & Trích yếu", t_loc, f"Chuẩn hóa Tên loại: {t_sz} pt, đứng, đậm.", doc_type_text, f"TNR {t_sz} pt, đậm", f"{reg_ref_main} (tên loại)")
            if _apply_para_format_tracked(type_p_el, rev, align="center"):
                log_change("body", "format", "Tên loại & Trích yếu", t_loc, "Canh giữa Tên loại văn bản.", "Không canh giữa", "center", f"{reg_ref_main} (tên loại)")

        # 6b. Trích yếu
        if subj_p_el is not None:
            s_loc = next((x[1] for x in body_only if x[0] is subj_p_el), "Trích yếu")
            s_sz = 14
            if _apply_run_format_tracked(subj_p_el, rev, font_name="Times New Roman", size_pt=s_sz, bold=True, italic=False):
                log_change("body", "format", "Tên loại & Trích yếu", s_loc, f"Chuẩn hóa Trích yếu: {s_sz} pt, đứng, đậm.", norm_ws(_get_p_text_no_del(subj_p_el))[:80], f"TNR {s_sz} pt, đậm", f"{reg_ref_main} (trích yếu)")
            if _apply_para_format_tracked(subj_p_el, rev, align="center"):
                log_change("body", "format", "Tên loại & Trích yếu", s_loc, "Canh giữa Trích yếu.", "Không canh giữa", "center", f"{reg_ref_main} (trích yếu)")
            # HD 05: chèn/sửa dòng 05 dấu gạch nối '-----'
            if reg == "hd05":
                nxt = subj_p_el.getnext()
                nxt_t = norm_ws(_get_p_text_no_del(nxt)) if (nxt is not None and nxt.tag == f"{W}p") else ""
                if nxt_t == "-----":
                    pass
                elif nxt is not None and nxt.tag == f"{W}p" and re.fullmatch(r"\-+", nxt_t):
                    edit_text(nxt, s_loc, "Tên loại & Trích yếu", "body", "-----", "Sửa đúng 05 dấu gạch nối (-----) dưới trích yếu.", "HD 05-HD/VPTW, II.I.5.2.1")
                else:
                    dash_p = _build_new_paragraph("-----", size_pt=14, bold=False, align="center", rev=rev)
                    subj_p_el.addnext(dash_p)
                    log_change("body", "insert", "Tên loại & Trích yếu", s_loc, "Chèn 05 dấu gạch nối (-----) ngăn cách trích yếu với nội dung.", "Thiếu '-----'", "-----", "HD 05-HD/VPTW, II.I.5.2.1")

        # 6c. Trích yếu Công văn (V/v hoặc về việc)
        for p_el, loc, *_ in all_paras[:30]:
            t = norm_ws(_get_p_text_no_del(p_el))
            if (reg == "nd30" and before_check.metadata.doc_kind == "Công văn"
                    and t == before_check.metadata.extracted_fields.get("trich_yeu")):
                subject = re.sub(r"^(?:V\s*/\s*v|Về\s+việc)\s*", "V/v ", t, flags=re.IGNORECASE)
                if subject != t:
                    edit_text(p_el, loc, "Trích yếu", "body", subject,
                              "Chuẩn hóa phần mở đầu thành 'V/v'.", "NĐ 30/2020, PL I, II.5.b")
                if _apply_run_format_tracked(p_el, rev, font_name="Times New Roman", size_pt=12, bold=False, italic=False):
                    log_change("body", "format", "Tên loại & Trích yếu", loc, "Chuẩn hóa trích yếu Công văn: 12 pt, đứng.", t[:80], "TNR 12 pt, đứng", "NĐ 30/2020, PL I, II.5.b")
                if _apply_para_format_tracked(p_el, rev, align="center"):
                    log_change("body", "format", "Trích yếu", loc, "Căn giữa trích yếu.",
                               "Chưa căn giữa", "Căn giữa", "NĐ 30/2020, PL I, II.5.b")
                break
            if reg == "hd05" and re.match(r"^(về việc|v/v)\b", t, re.IGNORECASE):
                if t.startswith("V/v"):
                    new_cv = re.sub(r"^V/v\s*", "về việc ", t)
                    edit_text(p_el, loc, "Tên loại & Trích yếu", "body", new_cv, "Đổi 'V/v' sang 'về việc' theo HD 05-HD/VPTW.", "HD 05-HD/VPTW, II.I.5.2.3")
                if _apply_run_format_tracked(p_el, rev, font_name="Times New Roman", size_pt=12, bold=False, italic=True):
                    log_change("body", "format", "Tên loại & Trích yếu", loc, "Chuẩn hóa trích yếu Công văn: 12 pt, nghiêng.", t[:80], "TNR 12 pt, nghiêng", "HD 05-HD/VPTW, II.I.5.2.3 & PL 2")
                break

        # 6d. Căn cứ ban hành
        basis_items = [
            (p_el, loc) for p_el, loc, *_ in body_only
            if re.match(r"^[\-–—]?\s*(Căn\s+cứ|Theo\s+đề\s+nghị|Thực\s+hiện)\b", norm_ws(_get_p_text_no_del(p_el)), re.IGNORECASE)
            and len(norm_ws(_get_p_text_no_del(p_el))) > 15
        ]
        for idx, (bp, bloc) in enumerate(basis_items):
            bt_raw = _get_p_text_no_del(bp)
            bt = norm_ws(bt_raw)
            is_last = (idx == len(basis_items) - 1)
            new_bt = bt
            notes_b = []
            if reg == "hd05" and not bt.startswith("-"):
                new_bt = "- " + new_bt
                notes_b.append("thêm '-' đầu dòng căn cứ")
            if not is_last and not new_bt.endswith(";"):
                new_bt = new_bt.rstrip(".") + ";"
                notes_b.append("thêm ';' cuối căn cứ")
            elif is_last and not new_bt.endswith("."):
                new_bt = new_bt.rstrip(";") + "."
                notes_b.append("kết thúc căn cứ cuối bằng '.'")
            if notes_b:
                edit_text(bp, bloc, "Nội dung văn bản", "body", new_bt, "; ".join(notes_b), f"{reg_ref_main} (căn cứ)")
            if reg == "nd30":
                if _apply_run_format_tracked(bp, rev, font_name="Times New Roman", size_pt=13, italic=True):
                    log_change("body", "format", "Nội dung văn bản", bloc, "In nghiêng căn cứ ban hành (13 pt).", bt[:60], "TNR 13 pt, nghiêng", "NĐ 30/2020, PL I, II.6.a")

        # 6e. Nội dung chính (cỡ chữ, justify, thụt đầu dòng, giãn đoạn, giãn dòng)
        content_align_cnt = 0
        content_size_cnt = 0
        content_indent_cnt = 0
        content_sp_cnt = 0
        content_line_cnt = 0
        subj_txt_norm = norm_ws(_get_p_text_no_del(subj_p_el)) if subj_p_el is not None else ""
        type_txt_norm = norm_ws(doc_type_text)

        for p_el, loc, *_ in body_only:
            if p_el is type_p_el or p_el is subj_p_el:
                continue
            t = norm_ws(_get_p_text_no_del(p_el))
            if len(t) < 60 or t == t.upper() or t in (subj_txt_norm, type_txt_norm):
                continue
            if re.match(r"^(Căn\s+cứ|Theo\s+đề\s+nghị|Kính\s+gửi|Kính\s+trình|Nơi\s+nhận)", t, re.IGNORECASE):
                continue

            ppr = p_el.find(f"{W}pPr")
            jc = ppr.find(f"{W}jc") if ppr is not None else None
            if jc is not None and (jc.get(f"{W}val") or "").lower() == "center":
                # Bỏ qua tiêu đề canh giữa
                continue

            target_body_sz = 14 if reg == "hd05" else None
            # Kiểm tra cỡ nội dung
            cur_szs = []
            for r_el in _iter_active_runs(p_el):
                rpr = r_el.find(f"{W}rPr")
                sz = rpr.find(f"{W}sz") if rpr is not None else None
                if sz is not None and sz.get(f"{W}val"):
                    cur_szs.append(int(sz.get(f"{W}val")) / 2.0)
            if reg == "nd30":
                if cur_szs and any(s < 12.8 or s > 14.2 for s in cur_szs):
                    target_body_sz = 13
            elif cur_szs and any(s < 13.7 or s > 15.3 for s in cur_szs):
                target_body_sz = 14

            if target_body_sz is not None:
                if _apply_run_format_tracked(p_el, rev, font_name="Times New Roman", size_pt=target_body_sz):
                    content_size_cnt += 1

            notes = _apply_para_format_tracked(
                p_el, rev,
                align="both",
                first_line_mm=10.0 if reg == "hd05" else 12.7,
                space_after_pt_min=6.0,
                line_rule="exact" if reg == "hd05" else "auto",
                line_val=20.0 if reg == "hd05" else 1.25,
            )
            for n in notes:
                if "căn lề" in n:
                    content_align_cnt += 1
                elif "lùi đầu dòng" in n:
                    content_indent_cnt += 1
                elif "giãn đoạn" in n:
                    content_sp_cnt += 1
                elif "giãn dòng" in n:
                    content_line_cnt += 1

        if content_size_cnt:
            log_change("body", "format", "Nội dung văn bản", f"{content_size_cnt} đoạn", f"Chuẩn hóa cỡ chữ nội dung về {'14 pt' if reg == 'hd05' else '13 pt'}.", "Sai cỡ chữ", "14 pt" if reg == "hd05" else "13–14 pt", f"{reg_ref_main} (nội dung)")
        if content_align_cnt:
            log_change("body", "format", "Nội dung văn bản", f"{content_align_cnt} đoạn", "Căn đều hai lề (Justify) cho các đoạn nội dung chính.", "left/right", "both (Justify)", f"{reg_ref_main} (căn lề)")
        if content_indent_cnt:
            log_change("body", "format", "Nội dung văn bản", f"{content_indent_cnt} đoạn", f"Chỉnh thụt đầu dòng về {'10 mm' if reg == 'hd05' else '12,7 mm'}.", "Sai thụt dòng", "10 mm" if reg == "hd05" else "12,7 mm", f"{reg_ref_main} (thụt dòng)")
        if content_sp_cnt:
            log_change("body", "format", "Nội dung văn bản", f"{content_sp_cnt} đoạn", "Tăng khoảng cách đoạn (Spacing After) lên tối thiểu 6 pt.", "< 6 pt", "6 pt", f"{reg_ref_main} (giãn đoạn)")
        if content_line_cnt:
            log_change("body", "format", "Nội dung văn bản", f"{content_line_cnt} đoạn", f"Chuẩn hóa giãn dòng về {'Exactly 20 pt' if reg == 'hd05' else '1.25 lines'}.", "Ngoài khoảng chuẩn", "Exactly 20 pt" if reg == "hd05" else "1.0–1.5 lines", f"{reg_ref_main} (giãn dòng)")

        # 6f. Dấu kết thúc nội dung (./. hoặc .)
        for p_el, loc, *_ in reversed(body_only):
            t = norm_ws(_get_p_text_no_del(p_el))
            if not t or re.fullmatch(r"[\-–—_*\.=\s]+", t):
                continue
            if re.match(r"^(Nơi nhận|Lưu|TM\.|KT\.|TL\.|TUQ\.|T/M|K/T|T/L|Q\.)", t, re.IGNORECASE):
                continue
            if len(t) >= 20:
                if not (t.endswith("./.") or t.endswith(".")):
                    end_mark = "./." if reg == "nd30" else "."
                    edit_text(p_el, loc, "Nội dung văn bản", "body", t + end_mark, f"Bổ sung dấu kết thúc văn bản '{end_mark}'.", f"{reg_ref_main} (kết thúc VB)")
                break

    # 7. SỬA NƠI NHẬN, KÍNH GỬI/KÍNH TRÌNH & NGƯỜI KÝ
    if "recipient" in active_groups:
        # 7a. Kính gửi / Kính trình
        kg_el = None
        for p_el, loc, *_ in all_paras[:50]:
            t = norm_ws(_get_p_text_no_del(p_el))
            if re.match(r"^(Kính\s+gửi|Kính\s+trình)\b", t, re.IGNORECASE):
                kg_el = p_el
                new_t = t
                if reg == "hd05" and doc_type_text.upper() == "TỜ TRÌNH" and t.lower().startswith("kính gửi"):
                    new_t = re.sub(r"^Kính\s+gửi(?:\s*:\s*trình\b)?\s*:?\s*",
                                   "Kính trình: ", new_t, flags=re.IGNORECASE)
                if ":" not in new_t:
                    new_t = re.sub(r"^(Kính\s+(?:gửi|trình))", r"\1:", new_t, flags=re.IGNORECASE)
                if new_t != t:
                    edit_text(p_el, loc, "Nơi nhận & Người ký", "recipient", new_t, "Chuẩn hóa cụm 'Kính gửi:'/'Kính trình:'.", f"{reg_ref_main} (Kính gửi)")
                if reg == "nd30":
                    if _apply_run_format_tracked(p_el, rev, font_name="Times New Roman", size_pt=13, italic=False):
                        log_change("recipient", "format", "Nơi nhận & Người ký", loc, "Chuẩn hóa 'Kính gửi:' (13 pt, đứng).", t[:60], "TNR 13 pt, đứng", "NĐ 30/2020, PL I, II.9.d")
                else:
                    if _apply_run_format_tracked(p_el, rev, font_name="Times New Roman", size_pt=14, italic=True):
                        log_change("recipient", "format", "Nơi nhận & Người ký", loc, "Chuẩn hóa 'Kính gửi:'/'Kính trình:' (14 pt, nghiêng).", t[:60], "TNR 14 pt, nghiêng", "HD 05-HD/VPTW, PL 2")
                break

        # 7b. Nơi nhận & danh sách
        bottom_slice = all_paras[-45:]
        nn_item = next(((p_el, loc, tbl_el, r_idx, c_idx) for p_el, loc, in_tbl, tbl_el, r_idx, c_idx in bottom_slice if re.match(r"^Nơi\s+nhận\s*:?", norm_ws(_get_p_text_no_del(p_el)), re.IGNORECASE)), None)
        if nn_item:
            nn_el, nn_loc, nn_tbl, nn_r, nn_c = nn_item
            nn_raw = norm_ws(_get_p_text_no_del(nn_el))
            if not nn_raw.startswith("Nơi nhận:"):
                edit_text(nn_el, nn_loc, "Nơi nhận & Người ký", "recipient", "Nơi nhận:", "Thêm dấu hai chấm (:) sau 'Nơi nhận'.", f"{reg_ref_main} (Nơi nhận)")
            if reg == "nd30":
                if _apply_run_format_tracked(nn_el, rev, font_name="Times New Roman", size_pt=12, bold=True, italic=True, underline=False):
                    log_change("recipient", "format", "Nơi nhận & Người ký", nn_loc, "Chuẩn hóa 'Nơi nhận:': 12 pt, nghiêng, đậm, không gạch chân.", nn_raw, "TNR 12 pt, nghiêng, đậm", "NĐ 30/2020, PL I, II.9.d & V")
            else:
                if _apply_run_format_tracked(nn_el, rev, font_name="Times New Roman", size_pt=14, bold=False, italic=False, underline=True):
                    log_change("recipient", "format", "Nơi nhận & Người ký", nn_loc, "Chuẩn hóa 'Nơi nhận:': 14 pt, đứng, gạch chân.", nn_raw, "TNR 14 pt, đứng, gạch chân", "HD 05-HD/VPTW, PL 2, Mục 9")

            # Danh sách nơi nhận trong cùng ô bảng
            if nn_tbl is not None and nn_r is not None and nn_c is not None:
                nn_row_el = nn_tbl.findall(f"{W}tr")[nn_r - 1]
                nn_cell_el = nn_row_el.findall(f"{W}tc")[nn_c - 1]
                nn_cell_ps = nn_cell_el.findall(f"{W}p")
                started = False
                nn_list_els: List[etree._Element] = []
                for cp in nn_cell_ps:
                    if cp is nn_el:
                        started = True
                        continue
                    if started and norm_ws(_get_p_text_no_del(cp)):
                        nn_list_els.append(cp)
                list_sz = 12 if reg == "hd05" else 11
                sz_fixed = 0
                for idx, lp in enumerate(nn_list_els):
                    lt = norm_ws(_get_p_text_no_del(lp))
                    if _apply_run_format_tracked(lp, rev, font_name="Times New Roman", size_pt=list_sz, bold=False, italic=False):
                        sz_fixed += 1
                    is_last = (idx == len(nn_list_els) - 1)
                    if not is_last and lt.startswith("-") and not lt.endswith(";"):
                        edit_text(lp, nn_loc, "Nơi nhận & Người ký", "recipient", lt.rstrip(".") + ";", "Thêm dấu chấm phẩy (;) cuối dòng nơi nhận.", f"{reg_ref_main} (Nơi nhận)")
                    elif is_last and "lưu" in lt.lower() and not lt.endswith("."):
                        edit_text(lp, nn_loc, "Nơi nhận & Người ký", "recipient", lt.rstrip(";") + ".", "Kết thúc dòng Lưu bằng dấu chấm (.).", f"{reg_ref_main} (Nơi nhận)")
                if sz_fixed:
                    log_change("recipient", "format", "Nơi nhận & Người ký", nn_loc, f"Chuẩn hóa cỡ chữ danh sách nơi nhận về {list_sz} pt đứng.", f"{sz_fixed} dòng", f"TNR {list_sz} pt, đứng", f"{reg_ref_main} (Nơi nhận)")
                # Thêm "- Lưu: VT." nếu thiếu hẳn
                if nn_list_els and not any("lưu" in norm_ws(_get_p_text_no_del(lp)).lower() for lp in nn_list_els):
                    luu_txt = "- Lưu Văn phòng." if reg == "hd05" else "- Lưu: VT."
                    nn_cell_el.append(_build_new_paragraph(luu_txt, size_pt=list_sz, align="left", rev=rev))
                    log_change("recipient", "insert", "Nơi nhận & Người ký", nn_loc, f"Đã bổ sung dòng '{luu_txt}'.", "Thiếu dòng Lưu", luu_txt, f"{reg_ref_main} (Nơi nhận)")
                if kg_el is not None and nn_list_els and not any("như trên" in norm_ws(_get_p_text_no_del(lp)).lower() for lp in nn_list_els):
                    nn_list_els[0].addprevious(_build_new_paragraph("- Như trên;", size_pt=list_sz, align="left", rev=rev))
                    log_change("recipient", "insert", "Nơi nhận & Người ký", nn_loc, "Đã bổ sung '- Như trên;' vào đầu danh sách Nơi nhận.", "Thiếu 'Như trên'", "- Như trên;", f"{reg_ref_main} (Nơi nhận)")

                # 7c. Ô người ký (cột cuối cùng dòng Nơi nhận)
                row_cells = nn_row_el.findall(f"{W}tc")
                if len(row_cells) >= 2:
                    signer_loc = f"Ô chữ ký (Dòng {nn_r}, Cột {len(row_cells)})"
                    signer_ps = [p for p in row_cells[-1].findall(f"{W}p") if norm_ws(_get_p_text_no_del(p))]
                    auth_found_idx = -1
                    for idx, sp in enumerate(signer_ps):
                        st = norm_ws(_get_p_text_no_del(sp))
                        # Chuyển đổi ký hiệu nhầm chéo NĐ30 <-> HD05
                        if reg == "nd30" and re.match(r"^(T/M|K/T|T/L)\s+", st):
                            repl = st.replace("T/M ", "TM. ").replace("K/T ", "KT. ").replace("T/L ", "TL. ")
                            edit_text(sp, signer_loc, "Nơi nhận & Người ký", "recipient", repl, "Đổi ký hiệu quyền hạn Đảng sang NĐ 30 (TM./KT./TL.).", "NĐ 30/2020, PL I, II.7.b")
                            auth_found_idx = idx
                            st = repl
                        elif reg == "hd05" and re.match(r"^(TM|KT|TL)\.\s+", st):
                            repl = st.replace("TM. ", "T/M ").replace("KT. ", "K/T ").replace("TL. ", "T/L ")
                            edit_text(sp, signer_loc, "Nơi nhận & Người ký", "recipient", repl, "Đổi ký hiệu quyền hạn NĐ 30 sang HD 05 (T/M, K/T, T/L).", "HD 05-HD/VPTW, II.I.7.1.1")
                            auth_found_idx = idx
                            st = repl
                        elif re.match(r"^(TM\.|KT\.|TL\.|TUQ\.|T/M|K/T|T/L|Q\.)\s+", st):
                            auth_found_idx = idx

                        if idx == auth_found_idx:
                            a_sz = 14 if reg == "hd05" else 13
                            if _apply_run_format_tracked(sp, rev, font_name="Times New Roman", size_pt=a_sz, bold=True, italic=False):
                                log_change("recipient", "format", "Nơi nhận & Người ký", signer_loc, f"Chuẩn hóa quyền hạn ký: {a_sz} pt, đứng, đậm.", st, f"TNR {a_sz} pt, đậm", f"{reg_ref_main} (quyền hạn ký)")

                    # Chức vụ người ký ngay sau quyền hạn ký (HD 05 PL 2: KHÔNG đậm!)
                    if reg == "hd05" and auth_found_idx >= 0 and auth_found_idx + 1 < len(signer_ps):
                        pos_p = signer_ps[auth_found_idx + 1]
                        pt = norm_ws(_get_p_text_no_del(pos_p))
                        if pt == pt.upper() and len(pt) >= 3:
                            if _apply_run_format_tracked(pos_p, rev, font_name="Times New Roman", size_pt=14, bold=False, italic=False):
                                log_change("recipient", "format", "Nơi nhận & Người ký", signer_loc, "Bỏ in đậm dòng chức vụ người ký (theo Phụ lục 2 HD 05).", pt, "TNR 14 pt, đứng (không đậm)", "HD 05-HD/VPTW, PL 2, Mục 7")

                    # Họ tên người ký & loại học hàm/học vị
                    acad_rx = re.compile(ACADEMIC_TITLES_PATTERN)
                    for sp in reversed(signer_ps[-3:]):
                        st = norm_ws(_get_p_text_no_del(sp))
                        if st and st != st.upper() and len(st.split()) in (2, 3, 4, 5, 6):
                            if acad_rx.search(st):
                                new_name = acad_rx.sub("", st).strip()
                                edit_text(sp, signer_loc, "Nơi nhận & Người ký", "recipient", new_name, "Lược bỏ học hàm/học vị trước họ tên người ký (xem xét Reject nếu thuộc ngoại lệ ngành).", f"{reg_ref_main} (họ tên người ký)")
                            n_sz = 14 if reg == "hd05" else 13
                            if _apply_run_format_tracked(sp, rev, font_name="Times New Roman", size_pt=n_sz, bold=True, italic=False):
                                log_change("recipient", "format", "Nơi nhận & Người ký", signer_loc, f"Chuẩn hóa họ tên người ký: {n_sz} pt, đứng, đậm.", st, f"TNR {n_sz} pt, đậm", f"{reg_ref_main} (họ tên người ký)")
                            break

    # 8. SỬA CHUYÊN BIỆT THEO LOẠI BÁO CÁO (BC, Phần/Mục I./1., Kính gửi cấp trên, Bí thư ký Đại hội)
    if "report" in active_groups and rep_det.is_report:
        rep_sz = 14 if reg == "hd05" else 13
        rep_ref_struct = "HD 05-HD/VPTW, II.I.6.2.4 & PL 2" if reg == "hd05" else "NĐ 30/2020, PL I, Mục V (6b)"

        # 8b. Báo cáo gửi cấp trên thiếu 'Kính gửi:' -> chèn dòng mẫu ngay sau trích yếu để điền
        if rep_det.is_upward_report:
            has_kg_now = any(re.match(r"^Kính\s+(?:gửi|trình)\b", norm_ws(_get_p_text_no_del(p)), re.IGNORECASE) for p, *_ in all_paras[:50])
            if not has_kg_now and subj_p_el is not None:
                anchor = subj_p_el
                nxt = anchor.getnext()
                if nxt is not None and nxt.tag == f"{W}p" and re.fullmatch(r"[\-–—_*\.=\s]+", norm_ws(_get_p_text_no_del(nxt))):
                    anchor = nxt
                kg_sample = "Kính gửi: [Tên cơ quan cấp trên]."
                anchor.addnext(_build_new_paragraph(kg_sample, size_pt=rep_sz, bold=False, italic=(reg == "hd05"), align="center", rev=rev))
                log_change("report", "insert", "Quy định riêng Báo cáo", "Sau trích yếu", "Đã chèn dòng mẫu 'Kính gửi:' cho Báo cáo gửi cấp trên (cần điền tên cơ quan nhận).", "Thiếu 'Kính gửi:'", kg_sample, f"{reg_ref_main} (Báo cáo gửi cấp trên)")

        # 8c. Báo cáo trình Đại hội Đảng (HD 05): đổi 'PHÓ BÍ THƯ' -> 'BÍ THƯ'
        if reg == "hd05" and rep_det.is_congress_report:
            for p_el, loc, *_ in all_paras[-25:]:
                st = norm_ws(_get_p_text_no_del(p_el))
                if st.upper() == "PHÓ BÍ THƯ":
                    edit_text(p_el, loc, "Quy định riêng Báo cáo", "report", "BÍ THƯ", "Báo cáo trình Đại hội Đảng phải do BÍ THƯ cấp uỷ ký (xem xét Accept/Reject).", "HD 05-HD/VPTW, II.I.7.1.b.(v)")
                    break

        # 8d. Chuẩn hóa đề mục cấu trúc Báo cáo (Phần I, Mục I., 1. Tiêu đề ngắn)
        phan_fix = 0
        roman_fix = 0
        sub_fix = 0
        for i, (p_el, loc, *_) in enumerate(body_only):
            if p_el is type_p_el or p_el is subj_p_el:
                continue
            raw_t = _get_p_text_no_del(p_el)
            t = norm_ws(raw_t)
            if not t:
                continue
            if RE_PHAN.match(t):
                norm_phan = re.sub(r"^PHẦN\b", "Phần", t, flags=re.IGNORECASE)
                if norm_phan != t:
                    edit_text(p_el, loc, "Quy định riêng Báo cáo", "report", norm_phan, "Chuẩn hóa chữ 'Phần' (chỉ viết hoa chữ P).", rep_ref_struct)
                f_chg = _apply_run_format_tracked(p_el, rev, font_name="Times New Roman", size_pt=rep_sz, bold=True, italic=False)
                p_chg = _apply_para_format_tracked(p_el, rev, align="center")
                if f_chg or p_chg:
                    phan_fix += 1
                # Dòng tên phần ngay liền kề bên dưới -> IN HOA, đậm, canh giữa
                if i + 1 < len(body_only):
                    np_el, nloc, *_ = body_only[i + 1]
                    nt = norm_ws(_get_p_text_no_del(np_el))
                    if nt and len(nt) <= 100 and not nt.endswith(".") and not RE_ROMAN_HEADING.match(nt):
                        if nt != nt.upper():
                            edit_text(np_el, nloc, "Quy định riêng Báo cáo", "report", nt.upper(), "Viết IN HOA tên Phần trong Báo cáo.", rep_ref_struct)
                        _apply_run_format_tracked(np_el, rev, font_name="Times New Roman", size_pt=rep_sz, bold=True, italic=False)
                        _apply_para_format_tracked(np_el, rev, align="center")
            elif is_roman_section_heading(t):
                m_rom = RE_ROMAN_HEADING.match(t)
                if m_rom and m_rom.group(2) != m_rom.group(2).upper():
                    new_rom = f"{m_rom.group(1)}. {m_rom.group(2).upper()}"
                    edit_text(p_el, loc, "Quy định riêng Báo cáo", "report", new_rom, "Chuyển tiêu đề mục lớn La Mã sang IN HOA.", rep_ref_struct)
                if _apply_run_format_tracked(p_el, rev, font_name="Times New Roman", size_pt=rep_sz, bold=True, italic=False):
                    roman_fix += 1
            elif is_short_numbered_heading(t):
                if _apply_run_format_tracked(p_el, rev, font_name="Times New Roman", size_pt=rep_sz, bold=True, italic=False):
                    sub_fix += 1

        if phan_fix:
            log_change("report", "format", "Quy định riêng Báo cáo", f"{phan_fix} mục", f"Chuẩn hóa đề mục 'Phần I, Phần II...' (đứng đậm, canh giữa, {rep_sz} pt).", "Chưa đúng chuẩn", f"TNR {rep_sz} pt, đậm, giữa", rep_ref_struct)
        if roman_fix:
            log_change("report", "format", "Quy định riêng Báo cáo", f"{roman_fix} mục", f"Chuẩn hóa mục lớn La Mã I., II., III. (IN HOA, đậm, {rep_sz} pt).", "Chưa đậm/sai cỡ", f"TNR {rep_sz} pt, đậm, IN HOA", rep_ref_struct)
        if sub_fix:
            log_change("report", "format", "Quy định riêng Báo cáo", f"{sub_fix} mục", f"In đậm & chuẩn hóa cỡ {rep_sz} pt cho tiêu đề khoản/mục con (1., 2., 3.).", "Chưa đậm/sai cỡ", f"TNR {rep_sz} pt, đậm", rep_ref_struct)

    # 9. SỬA VIẾT HOA (PL II), DẤU CÂU, KHOẢNG TRẮNG THỪA & ĐÁNH SỐ PHỤ LỤC
    if "language" in active_groups:
        for p_el, loc, *_ in all_paras:
            raw_t = _get_p_text_no_del(p_el)
            if not raw_t.strip() or re.fullmatch(r"[\-–—_*\.=\s]+", raw_t.strip()):
                continue
            is_draft_ph = bool(
                re.match(r"^Số\s*:?\s+[/\-]", raw_t.strip())
                or re.search(r"ngày\s{2,}tháng|tháng\s{2,}năm", raw_t, re.IGNORECASE)
            )
            new_t, l_notes = _fix_text_common(raw_t, is_draft_placeholder=is_draft_ph)

            # Đánh số Phụ lục (La Mã cho NĐ 30, Ả-rập cho HD 05)
            if reg == "nd30":
                m_ap = re.match(r"^(Phụ\s+lục\s+)(\d+)\b(.*)$", new_t.strip(), re.IGNORECASE)
                if m_ap:
                    num = int(m_ap.group(2))
                    if 1 <= num <= 100:
                        new_t = f"{m_ap.group(1)}{_int_to_roman(num)}{m_ap.group(3)}"
                        l_notes.append(f"đổi số Phụ lục {num} → {_int_to_roman(num)} (La Mã)")
            else:
                m_ap = re.match(r"^(Phụ\s+lục\s+)([IVXLCDM]+)\b(.*)$", new_t.strip())
                if m_ap:
                    num = _roman_to_int(m_ap.group(2))
                    if num:
                        new_t = f"{m_ap.group(1)}{num}{m_ap.group(3)}"
                        l_notes.append(f"đổi số Phụ lục {m_ap.group(2)} → {num} (Ả-rập)")

            if l_notes and new_t != raw_t:
                edit_text(
                    p_el, loc, "Chính tả & Viết hoa", "language", new_t,
                    "; ".join(l_notes) + ".",
                    "NĐ 30/2020, PL II & kỹ thuật trình bày",
                )

    # 9. BẬT TRACK CHANGES (<w:trackRevisions/>) TRONG word/settings.xml
    _enable_track_revisions_settings(zf_map)
    zf_map["word/document.xml"] = etree.tostring(doc_root, xml_declaration=True, encoding="UTF-8", standalone=True)

    # Đóng gói lại file .docx
    out_buf = io.BytesIO()
    with zipfile.ZipFile(out_buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in zf_map.items():
            zout.writestr(name, data)
    fixed_bytes = out_buf.getvalue()

    # Kiểm tra lại sau khi sửa
    after_check = check_docx(fixed_bytes, filename=filename, mode=reg, report_type=report_type)
    base, ext = (filename.rsplit(".", 1)[0], "." + filename.rsplit(".", 1)[1]) if "." in filename else (filename, ".docx")
    fixed_filename = f"{base}_da_sua_trackchanges{ext}"

    return FixResult(
        filename=filename,
        fixed_filename=fixed_filename,
        regulation=reg,
        regulation_name=reg_name,
        total_changes=len(changes),
        changes=changes,
        diff_preview=diff_preview,
        before_summary=before_check.summary,
        after_summary=after_check.summary,
        after_result=after_check.to_dict(),
        report_type=rep_det.report_type if rep_det.is_report else "",
        report_type_label=rep_det.report_type_label if rep_det.is_report else "",
        fixed_bytes=fixed_bytes,
    )


def fix_text(
    text: str,
    filename: str = "van_ban_dan_truc_tiep.txt",
    mode: str = "auto",
    groups: Optional[List[str]] = None,
    report_type: str = "auto",
) -> FixResult:
    """Chỉnh sửa tự động văn bản dán trực tiếp và trả về diff Track Changes trực quan."""
    active_groups: Set[str] = set(groups) if groups else set(ALL_FIX_GROUPS)
    before_check = check_text(text, filename=filename, mode=mode, report_type=report_type)
    reg = before_check.metadata.regulation
    reg_name = before_check.metadata.regulation_name
    reg_ref_main = "HD 05-HD/VPTW" if reg == "hd05" else "NĐ 30/2020"
    parsed_before = parse_plain_text(text, filename=filename)
    rep_det = detect_report_type(
        parsed_before, reg,
        doc_kind=before_check.metadata.doc_kind,
        so_ky_hieu=str(before_check.metadata.extracted_fields.get("so_ky_hieu", "")),
        trich_yeu=str(before_check.metadata.extracted_fields.get("trich_yeu", "")),
        requested_type=report_type,
    )

    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    new_lines: List[str] = []
    changes: List[ChangeRecord] = []
    diff_preview: List[DiffPreviewItem] = []

    for idx, line in enumerate(lines, start=1):
        loc = f"Dòng {idx}"
        cur = line
        notes: List[str] = []
        s = norm_ws(cur)

        if not s or _is_document_number_line(s):
            new_lines.append(cur)
            continue

        if "header" in active_groups:
            if reg == "nd30" and "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM" in normalize_hoa_variant(s).upper() and s != s.upper():
                cur = s.upper()
                notes.append("viết IN HOA Quốc hiệu")
            elif reg == "nd30" and re.search(r"Độc\s+lập\s*[\-–—]\s*Tự\s+do\s*[\-–—]\s*Hạnh\s+phúc", s, re.IGNORECASE) and s != "Độc lập - Tự do - Hạnh phúc":
                cur = "Độc lập - Tự do - Hạnh phúc"
                notes.append("chuẩn hóa Tiêu ngữ")
            elif re.match(r"^(.+?)(,?)\s+ngày\s*(\d{1,2}|\.{2,}|…+)?\s+tháng\s*(\d{1,2}|\.{2,}|…+)?\s+năm\s*(\d{4}|\.{2,}|…+)?\.?$", s, re.IGNORECASE):
                nd, n_dt = _fix_date_text(cur, reg)
                if n_dt:
                    cur = nd
                    notes.append(n_dt)

        if "recipient" in active_groups:
            if reg == "nd30" and re.match(r"^(T/M|K/T|T/L)\s+", norm_ws(cur)):
                cur = norm_ws(cur).replace("T/M ", "TM. ").replace("K/T ", "KT. ").replace("T/L ", "TL. ")
                notes.append("đổi ký hiệu quyền hạn sang NĐ 30")
            elif reg == "hd05" and re.match(r"^(TM|KT|TL)\.\s+", norm_ws(cur)):
                cur = norm_ws(cur).replace("TM. ", "T/M ").replace("KT. ", "K/T ").replace("TL. ", "T/L ")
                notes.append("đổi ký hiệu quyền hạn sang HD 05")
            acad_rx = re.compile(ACADEMIC_TITLES_PATTERN)
            if idx >= len(lines) - 6 and acad_rx.search(cur) and cur != cur.upper():
                cur = acad_rx.sub("", cur).strip()
                notes.append("lược bỏ học hàm/học vị trước họ tên người ký")

        if "report" in active_groups and rep_det.is_report:
            if RE_PHAN.match(norm_ws(cur)):
                n_phan = re.sub(r"^PHẦN\b", "Phần", norm_ws(cur), flags=re.IGNORECASE)
                if n_phan != cur:
                    cur = n_phan
                    notes.append("chuẩn hóa chữ 'Phần'")
            elif is_roman_section_heading(norm_ws(cur)):
                m_rom = RE_ROMAN_HEADING.match(norm_ws(cur))
                if m_rom and m_rom.group(2) != m_rom.group(2).upper():
                    cur = f"{m_rom.group(1)}. {m_rom.group(2).upper()}"
                    notes.append("viết IN HOA mục lớn La Mã trong Báo cáo")
            elif reg == "hd05" and rep_det.is_congress_report and norm_ws(cur).upper() == "PHÓ BÍ THƯ":
                cur = "BÍ THƯ"
                notes.append("Báo cáo trình Đại hội Đảng phải do BÍ THƯ cấp uỷ ký")

        if "language" in active_groups:
            is_draft_ph = bool(re.match(r"^Số\s*:?\s+[/\-]", cur.strip()) or re.search(r"ngày\s{2,}tháng|tháng\s{2,}năm", cur, re.IGNORECASE))
            cur2, l_notes = _fix_text_common(cur, is_draft_placeholder=is_draft_ph)
            if l_notes:
                cur = cur2
                notes.extend(l_notes)
            if reg == "nd30":
                m_ap = re.match(r"^(Phụ\s+lục\s+)(\d+)\b(.*)$", cur.strip(), re.IGNORECASE)
                if m_ap and 1 <= int(m_ap.group(2)) <= 100:
                    cur = f"{m_ap.group(1)}{_int_to_roman(int(m_ap.group(2)))}{m_ap.group(3)}"
                    notes.append("đổi số Phụ lục sang La Mã")
            else:
                m_ap = re.match(r"^(Phụ\s+lục\s+)([IVXLCDM]+)\b(.*)$", cur.strip())
                if m_ap and _roman_to_int(m_ap.group(2)):
                    cur = f"{m_ap.group(1)}{_roman_to_int(m_ap.group(2))}{m_ap.group(3)}"
                    notes.append("đổi số Phụ lục sang Ả-rập")

        if cur != line:
            segs = _compute_diff_segments(line, cur)
            diff_preview.append(DiffPreviewItem(location=loc, category="Chỉnh sửa nội dung", segments=segs))
            changes.append(ChangeRecord(
                id=len(changes) + 1, group="text", kind="text", category="Chỉnh sửa nội dung",
                location=loc, description="; ".join(notes) or "Chỉnh sửa theo quy định.",
                before=line[:120], after=cur[:120], regulation_ref=reg_ref_main,
            ))
        new_lines.append(cur)

    fixed_text = "\n".join(new_lines)
    after_check = check_text(fixed_text, filename=filename, mode=reg, report_type=report_type)
    base = filename.rsplit(".", 1)[0] if "." in filename else filename
    return FixResult(
        filename=filename,
        fixed_filename=f"{base}_da_sua.txt",
        regulation=reg,
        regulation_name=reg_name,
        total_changes=len(changes),
        changes=changes,
        diff_preview=diff_preview,
        before_summary=before_check.summary,
        after_summary=after_check.summary,
        after_result=after_check.to_dict(),
        report_type=rep_det.report_type if rep_det.is_report else "",
        report_type_label=rep_det.report_type_label if rep_det.is_report else "",
        fixed_text=fixed_text,
    )
