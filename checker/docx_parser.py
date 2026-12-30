"""Parser chuyên sâu cho tập tin Word (.docx) dựa trực tiếp trên OOXML (zipfile + lxml).
Trích xuất đầy đủ thuộc tính kế thừa từ docDefaults -> styles -> paragraph/run trực tiếp,
bảng biểu (ô tiêu đề/chữ ký/nơi nhận), section (khổ giấy, lề, mirror margins), header/footer (số trang),
đường kẻ ngang, và hình ảnh nhúng.
"""

from __future__ import annotations

import io
import re
import zipfile
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple, Union

from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
V_NS = "urn:schemas-microsoft-com:vml"
W = f"{{{W_NS}}}"
R = f"{{{R_NS}}}"

TWIPS_PER_MM = 1440.0 / 25.4   # ~56.6929
TWIPS_PER_PT = 20.0


def is_page_instruction(instruction: Optional[str]) -> bool:
    return bool(re.match(r"^\s*PAGE(?:\s|$)", instruction or "", re.IGNORECASE))


def twips_to_mm(val: Optional[str]) -> Optional[float]:
    if val is None:
        return None
    try:
        return round(int(val) / TWIPS_PER_MM, 2)
    except (ValueError, TypeError):
        return None


def twips_to_pt(val: Optional[str]) -> Optional[float]:
    if val is None:
        return None
    try:
        return round(int(val) / TWIPS_PER_PT, 2)
    except (ValueError, TypeError):
        return None


def halfpt_to_pt(val: Optional[str]) -> Optional[float]:
    if val is None:
        return None
    try:
        return round(int(val) / 2.0, 1)
    except (ValueError, TypeError):
        return None


def _parse_bool_toggle(el: Optional[etree._Element]) -> Optional[bool]:
    if el is None:
        return None
    v = el.get(f"{W}val")
    if v is None:
        return True
    return v.lower() not in ("0", "false", "none", "off")


def _parse_underline(el: Optional[etree._Element]) -> Optional[bool]:
    if el is None:
        return None
    v = el.get(f"{W}val")
    if v is None:
        return True
    return v.lower() not in ("none", "0", "false")


@dataclass
class RunStyle:
    text: str
    font_name: Optional[str] = None
    font_size_pt: Optional[float] = None
    bold: Optional[bool] = None
    italic: Optional[bool] = None
    underline: Optional[bool] = None
    color: Optional[str] = None


@dataclass
class ParagraphInfo:
    index: int
    text: str
    style_id: str = ""
    alignment: Optional[str] = None          # left / center / right / both (justify)
    first_line_indent_mm: Optional[float] = None
    left_indent_mm: Optional[float] = None
    space_before_pt: Optional[float] = None
    space_after_pt: Optional[float] = None
    line_spacing_val: Optional[float] = None  # pt nếu exact/atLeast, hệ số nếu auto
    line_spacing_rule: Optional[str] = None   # auto / exact / atLeast
    has_bottom_border: bool = False
    has_top_border: bool = False
    has_drawing: bool = False
    has_shape_line: bool = False
    has_page_field: bool = False
    in_table: bool = False
    table_index: Optional[int] = None
    row_index: Optional[int] = None
    col_index: Optional[int] = None
    location_label: str = ""
    runs: List[RunStyle] = field(default_factory=list)
    # Tổng hợp đặc trưng (dominant) của các run có chữ
    font_name: Optional[str] = None
    font_size_pt: Optional[float] = None
    bold: bool = False
    italic: bool = False
    underline: bool = False
    color: Optional[str] = None
    all_fonts: List[str] = field(default_factory=list)
    all_sizes: List[float] = field(default_factory=list)
    all_colors: List[str] = field(default_factory=list)


@dataclass
class SectionInfo:
    index: int
    width_mm: Optional[float] = None
    height_mm: Optional[float] = None
    orientation: str = "portrait"
    margin_top_mm: Optional[float] = None
    margin_bottom_mm: Optional[float] = None
    margin_left_mm: Optional[float] = None
    margin_right_mm: Optional[float] = None
    header_dist_mm: Optional[float] = None
    footer_dist_mm: Optional[float] = None
    title_pg: bool = False           # Different first page (ẩn số trang đầu)
    header_refs: Dict[str, str] = field(default_factory=dict)  # type -> rId
    footer_refs: Dict[str, str] = field(default_factory=dict)


@dataclass
class HeaderFooterInfo:
    kind: str         # "header" / "footer"
    ref_type: str     # "default" / "first" / "even"
    part_name: str
    paragraphs: List[ParagraphInfo] = field(default_factory=list)
    has_page_field: bool = False
    text: str = ""


@dataclass
class TableInfo:
    index: int
    rows: List[List[List[ParagraphInfo]]] = field(default_factory=list)
    num_rows: int = 0
    num_cols: int = 0
    has_borders: bool = True

    def cell_text(self, r: int, c: int) -> str:
        if r < len(self.rows) and c < len(self.rows[r]):
            return "\n".join(p.text for p in self.rows[r][c] if p.text.strip())
        return ""

    def all_text(self) -> str:
        parts = []
        for row in self.rows:
            for cell in row:
                for p in cell:
                    if p.text.strip():
                        parts.append(p.text)
        return "\n".join(parts)


@dataclass
class ParsedDocument:
    filename: str
    source_type: str  # "docx" hoặc "text"
    paragraphs: List[ParagraphInfo] = field(default_factory=list)        # Tất cả đoạn (cả trong bảng)
    body_paragraphs: List[ParagraphInfo] = field(default_factory=list)   # Chỉ đoạn ngoài bảng
    tables: List[TableInfo] = field(default_factory=list)
    sections: List[SectionInfo] = field(default_factory=list)
    headers: List[HeaderFooterInfo] = field(default_factory=list)
    footers: List[HeaderFooterInfo] = field(default_factory=list)
    mirror_margins: bool = False
    even_and_odd_headers: bool = False
    images: List[Dict[str, object]] = field(default_factory=list)
    page_count_hint: Optional[int] = None
    doc_default_font: Optional[str] = None
    doc_default_size_pt: Optional[float] = None
    raw_text: str = ""
    warnings: List[str] = field(default_factory=list)


def _extract_rpr_props(rpr: Optional[etree._Element]) -> Dict[str, object]:
    props: Dict[str, object] = {}
    if rpr is None:
        return props

    rfonts = rpr.find(f"{W}rFonts")
    if rfonts is not None:
        font = (
            rfonts.get(f"{W}ascii")
            or rfonts.get(f"{W}hAnsi")
            or rfonts.get(f"{W}cs")
            or rfonts.get(f"{W}eastAsia")
        )
        if font:
            props["font_name"] = font

    sz = rpr.find(f"{W}sz")
    if sz is not None and sz.get(f"{W}val") is not None:
        val = halfpt_to_pt(sz.get(f"{W}val"))
        if val is not None:
            props["font_size_pt"] = val

    b = rpr.find(f"{W}b")
    if b is not None:
        props["bold"] = _parse_bool_toggle(b)

    it = rpr.find(f"{W}i")
    if it is not None:
        props["italic"] = _parse_bool_toggle(it)

    u = rpr.find(f"{W}u")
    if u is not None:
        props["underline"] = _parse_underline(u)

    color = rpr.find(f"{W}color")
    if color is not None and color.get(f"{W}val") is not None:
        props["color"] = color.get(f"{W}val").upper()

    return props


def _extract_ppr_props(ppr: Optional[etree._Element]) -> Dict[str, object]:
    props: Dict[str, object] = {}
    if ppr is None:
        return props

    jc = ppr.find(f"{W}jc")
    if jc is not None and jc.get(f"{W}val") is not None:
        v = jc.get(f"{W}val").lower()
        if v == "justify":
            v = "both"
        props["alignment"] = v

    ind = ppr.find(f"{W}ind")
    if ind is not None:
        if ind.get(f"{W}firstLine") is not None:
            props["first_line_indent_mm"] = twips_to_mm(ind.get(f"{W}firstLine"))
        elif ind.get(f"{W}hanging") is not None:
            mm = twips_to_mm(ind.get(f"{W}hanging"))
            if mm is not None:
                props["first_line_indent_mm"] = -mm
        if ind.get(f"{W}left") is not None:
            props["left_indent_mm"] = twips_to_mm(ind.get(f"{W}left"))

    spacing = ppr.find(f"{W}spacing")
    if spacing is not None:
        if spacing.get(f"{W}before") is not None:
            props["space_before_pt"] = twips_to_pt(spacing.get(f"{W}before"))
        if spacing.get(f"{W}after") is not None:
            props["space_after_pt"] = twips_to_pt(spacing.get(f"{W}after"))
        line_val = spacing.get(f"{W}line")
        line_rule = spacing.get(f"{W}lineRule") or "auto"
        if line_val is not None:
            try:
                num = int(line_val)
                props["line_spacing_rule"] = line_rule
                if line_rule in ("exact", "atLeast"):
                    props["line_spacing_val"] = round(num / TWIPS_PER_PT, 2)
                else:
                    # auto: 240 = 1.0 line
                    props["line_spacing_val"] = round(num / 240.0, 2)
            except ValueError:
                pass

    pbdr = ppr.find(f"{W}pBdr")
    if pbdr is not None:
        bottom = pbdr.find(f"{W}bottom")
        if bottom is not None and (bottom.get(f"{W}val") or "none").lower() not in ("none", "nil"):
            props["has_bottom_border"] = True
        top = pbdr.find(f"{W}top")
        if top is not None and (top.get(f"{W}val") or "none").lower() not in ("none", "nil"):
            props["has_top_border"] = True

    return props


class _StyleResolver:
    def __init__(self, styles_xml: Optional[bytes]):
        self.doc_defaults_rpr: Dict[str, object] = {}
        self.doc_defaults_ppr: Dict[str, object] = {}
        self.styles: Dict[str, Dict[str, object]] = {}
        self.default_para_style_id: Optional[str] = None
        if not styles_xml:
            return
        try:
            root = etree.fromstring(styles_xml)
        except etree.XMLSyntaxError:
            return

        dd = root.find(f"{W}docDefaults")
        if dd is not None:
            rpr_def = dd.find(f"{W}rPrDefault/{W}rPr")
            ppr_def = dd.find(f"{W}pPrDefault/{W}pPr")
            self.doc_defaults_rpr = _extract_rpr_props(rpr_def)
            self.doc_defaults_ppr = _extract_ppr_props(ppr_def)

        for st in root.findall(f"{W}style"):
            sid = st.get(f"{W}styleId")
            stype = st.get(f"{W}type")
            if not sid:
                continue
            based_on_el = st.find(f"{W}basedOn")
            based_on = based_on_el.get(f"{W}val") if based_on_el is not None else None
            if stype == "paragraph" and st.get(f"{W}default") in ("1", "true"):
                self.default_para_style_id = sid
            self.styles[sid] = {
                "type": stype,
                "based_on": based_on,
                "ppr": _extract_ppr_props(st.find(f"{W}pPr")),
                "rpr": _extract_rpr_props(st.find(f"{W}rPr")),
            }

    def resolve_paragraph(self, style_id: Optional[str]) -> Tuple[Dict[str, object], Dict[str, object]]:
        ppr = dict(self.doc_defaults_ppr)
        rpr = dict(self.doc_defaults_rpr)
        sid = style_id or self.default_para_style_id
        chain: List[str] = []
        visited = set()
        while sid and sid in self.styles and sid not in visited:
            visited.add(sid)
            chain.append(sid)
            sid = self.styles[sid].get("based_on")  # type: ignore
        for s in reversed(chain):
            ppr.update(self.styles[s]["ppr"])  # type: ignore
            rpr.update(self.styles[s]["rpr"])  # type: ignore
        return ppr, rpr

    def resolve_run_style(self, rstyle_id: Optional[str]) -> Dict[str, object]:
        rpr: Dict[str, object] = {}
        sid = rstyle_id
        chain: List[str] = []
        visited = set()
        while sid and sid in self.styles and sid not in visited:
            visited.add(sid)
            chain.append(sid)
            sid = self.styles[sid].get("based_on")  # type: ignore
        for s in reversed(chain):
            rpr.update(self.styles[s]["rpr"])  # type: ignore
        return rpr


def _parse_paragraph_element(
    p_el: etree._Element,
    resolver: _StyleResolver,
    idx: int,
    location_label: str,
    in_table: bool = False,
    table_index: Optional[int] = None,
    row_index: Optional[int] = None,
    col_index: Optional[int] = None,
) -> ParagraphInfo:
    ppr_el = p_el.find(f"{W}pPr")
    pstyle_el = ppr_el.find(f"{W}pStyle") if ppr_el is not None else None
    style_id = pstyle_el.get(f"{W}val") if pstyle_el is not None else ""

    eff_ppr, eff_rpr_base = resolver.resolve_paragraph(style_id)
    direct_ppr = _extract_ppr_props(ppr_el)
    eff_ppr.update(direct_ppr)

    # Nếu trong pPr có rPr mặc định của đoạn
    p_mark_rpr = _extract_rpr_props(ppr_el.find(f"{W}rPr")) if ppr_el is not None else {}

    runs: List[RunStyle] = []
    text_parts: List[str] = []
    has_drawing = False
    has_shape_line = False
    has_page_field = False
    page_instruction_styles = []

    def _handle_run(r_el: etree._Element, in_hyperlink: bool = False) -> None:
        nonlocal has_drawing, has_shape_line, has_page_field
        rpr_el = r_el.find(f"{W}rPr")
        rstyle_el = rpr_el.find(f"{W}rStyle") if rpr_el is not None else None
        rstyle_id = rstyle_el.get(f"{W}val") if rstyle_el is not None else None

        run_rpr = dict(eff_rpr_base)
        if rstyle_id:
            run_rpr.update(resolver.resolve_run_style(rstyle_id))
        run_rpr.update(_extract_rpr_props(rpr_el))

        # Phát hiện hình ảnh / shape đường kẻ
        if r_el.find(f".//{W}drawing") is not None or r_el.find(f".//{{{V_NS}}}imagedata") is not None:
            has_drawing = True
        if r_el.find(f".//{{{V_NS}}}line") is not None or r_el.find(f".//{{{WP_NS}}}anchor") is not None:
            # Kiểm tra thêm nếu là line shape
            if r_el.find(f".//{{{V_NS}}}line") is not None or r_el.find(f".//{{{A_NS}}}prstGeom[@prst='line']") is not None:
                has_shape_line = True

        # Phát hiện PAGE field
        for instr in r_el.findall(f"{W}instrText"):
            if is_page_instruction(instr.text):
                has_page_field = True
                page_instruction_styles.append(run_rpr)

        # Thu thập text (hỗ trợ <w:t>, <w:tab>, <w:br>)
        buf: List[str] = []
        for child in r_el:
            tag = child.tag
            if tag == f"{W}t" and child.text:
                buf.append(child.text)
            elif tag == f"{W}tab":
                buf.append("\t")
            elif tag == f"{W}br":
                buf.append("\n")
            elif tag == f"{W}noBreakHyphen":
                buf.append("-")
            elif tag == f"{W}softHyphen":
                buf.append("")
        t = "".join(buf)
        if t:
            text_parts.append(t)
            runs.append(RunStyle(
                text=t,
                font_name=run_rpr.get("font_name"),  # type: ignore
                font_size_pt=run_rpr.get("font_size_pt"),  # type: ignore
                bold=run_rpr.get("bold"),  # type: ignore
                italic=run_rpr.get("italic"),  # type: ignore
                underline=run_rpr.get("underline"),  # type: ignore
                color=run_rpr.get("color"),  # type: ignore
            ))

    for child in p_el:
        if child.tag == f"{W}r":
            _handle_run(child)
        elif child.tag == f"{W}hyperlink":
            for sub in child.findall(f"{W}r"):
                _handle_run(sub, in_hyperlink=True)
        elif child.tag == f"{W}fldSimple":
            instr = child.get(f"{W}instr") or ""
            if is_page_instruction(instr):
                has_page_field = True
            for sub in child.findall(f"{W}r"):
                _handle_run(sub)
        elif child.tag == f"{W}ins":
            for sub in child.findall(f"{W}r"):
                _handle_run(sub)

    full_text = "".join(text_parts)

    # Tính đặc trưng chiếm ưu thế theo độ dài ký tự (bỏ qua khoảng trắng thuần)
    font_weights: Dict[str, int] = {}
    size_weights: Dict[float, int] = {}
    color_weights: Dict[str, int] = {}
    bold_w = 0
    italic_w = 0
    underline_w = 0
    total_w = 0

    for rs in runs:
        stripped = rs.text.strip()
        w = len(stripped)
        if w == 0:
            continue
        total_w += w
        if rs.font_name:
            font_weights[rs.font_name] = font_weights.get(rs.font_name, 0) + w
        if rs.font_size_pt is not None:
            size_weights[rs.font_size_pt] = size_weights.get(rs.font_size_pt, 0) + w
        if rs.color:
            color_weights[rs.color] = color_weights.get(rs.color, 0) + w
        if rs.bold:
            bold_w += w
        if rs.italic:
            italic_w += w
        if rs.underline:
            underline_w += w

    dom_font = max(font_weights.items(), key=lambda x: x[1])[0] if font_weights else (p_mark_rpr.get("font_name") or eff_rpr_base.get("font_name"))
    dom_size = max(size_weights.items(), key=lambda x: x[1])[0] if size_weights else (p_mark_rpr.get("font_size_pt") or eff_rpr_base.get("font_size_pt"))
    if not total_w and page_instruction_styles:
        dom_size = page_instruction_styles[0].get("font_size_pt") or dom_size
    dom_color = max(color_weights.items(), key=lambda x: x[1])[0] if color_weights else (p_mark_rpr.get("color") or eff_rpr_base.get("color"))

    # Nếu chưa có size từ runs thì lấy mặc định
    if dom_size is None:
        dom_size = 11.0  # mặc định Word nếu không khai báo
    if dom_font is None:
        dom_font = "Calibri"  # mặc định Word nếu không khai báo

    return ParagraphInfo(
        index=idx,
        text=full_text,
        style_id=style_id or "",
        alignment=eff_ppr.get("alignment"),  # type: ignore
        first_line_indent_mm=eff_ppr.get("first_line_indent_mm"),  # type: ignore
        left_indent_mm=eff_ppr.get("left_indent_mm"),  # type: ignore
        space_before_pt=eff_ppr.get("space_before_pt"),  # type: ignore
        space_after_pt=eff_ppr.get("space_after_pt"),  # type: ignore
        line_spacing_val=eff_ppr.get("line_spacing_val"),  # type: ignore
        line_spacing_rule=eff_ppr.get("line_spacing_rule"),  # type: ignore
        has_bottom_border=bool(eff_ppr.get("has_bottom_border", False)),
        has_top_border=bool(eff_ppr.get("has_top_border", False)),
        has_drawing=has_drawing,
        has_shape_line=has_shape_line,
        has_page_field=has_page_field,
        in_table=in_table,
        table_index=table_index,
        row_index=row_index,
        col_index=col_index,
        location_label=location_label,
        runs=runs,
        font_name=str(dom_font) if dom_font else None,
        font_size_pt=float(dom_size) if dom_size is not None else None,
        bold=(total_w > 0 and bold_w >= total_w * 0.5) if total_w > 0 else bool(p_mark_rpr.get("bold") or eff_rpr_base.get("bold")),
        italic=(total_w > 0 and italic_w >= total_w * 0.5) if total_w > 0 else bool(p_mark_rpr.get("italic") or eff_rpr_base.get("italic")),
        underline=(total_w > 0 and underline_w >= total_w * 0.5) if total_w > 0 else bool(p_mark_rpr.get("underline") or eff_rpr_base.get("underline")),
        color=str(dom_color).upper() if dom_color else None,
        all_fonts=sorted(font_weights.keys()),
        all_sizes=sorted(size_weights.keys()),
        all_colors=sorted(color_weights.keys()),
    )


def _parse_sect_pr(sect_el: etree._Element, index: int) -> SectionInfo:
    sec = SectionInfo(index=index)
    pg_sz = sect_el.find(f"{W}pgSz")
    if pg_sz is not None:
        sec.width_mm = twips_to_mm(pg_sz.get(f"{W}w"))
        sec.height_mm = twips_to_mm(pg_sz.get(f"{W}h"))
        orient = pg_sz.get(f"{W}orient")
        if orient:
            sec.orientation = orient.lower()
        elif sec.width_mm and sec.height_mm and sec.width_mm > sec.height_mm:
            sec.orientation = "landscape"

    pg_mar = sect_el.find(f"{W}pgMar")
    if pg_mar is not None:
        sec.margin_top_mm = twips_to_mm(pg_mar.get(f"{W}top"))
        sec.margin_bottom_mm = twips_to_mm(pg_mar.get(f"{W}bottom"))
        sec.margin_left_mm = twips_to_mm(pg_mar.get(f"{W}left"))
        sec.margin_right_mm = twips_to_mm(pg_mar.get(f"{W}right"))
        sec.header_dist_mm = twips_to_mm(pg_mar.get(f"{W}header"))
        sec.footer_dist_mm = twips_to_mm(pg_mar.get(f"{W}footer"))

    title_pg = sect_el.find(f"{W}titlePg")
    if title_pg is not None:
        sec.title_pg = bool(_parse_bool_toggle(title_pg))

    for href in sect_el.findall(f"{W}headerReference"):
        rtype = href.get(f"{W}type") or "default"
        rid = href.get(f"{R}id")
        if rid:
            sec.header_refs[rtype] = rid

    for fref in sect_el.findall(f"{W}footerReference"):
        rtype = fref.get(f"{W}type") or "default"
        rid = fref.get(f"{R}id")
        if rid:
            sec.footer_refs[rtype] = rid

    return sec


def parse_docx(source: Union[str, bytes, io.BytesIO], filename: str = "document.docx") -> ParsedDocument:
    """Đọc và phân tích cấu trúc tập tin .docx."""
    if isinstance(source, bytes):
        zf_ctx = zipfile.ZipFile(io.BytesIO(source), "r")
    elif isinstance(source, io.BytesIO):
        source.seek(0)
        zf_ctx = zipfile.ZipFile(source, "r")
    else:
        zf_ctx = zipfile.ZipFile(source, "r")

    doc = ParsedDocument(filename=filename, source_type="docx")

    with zf_ctx as zf:
        names = set(zf.namelist())
        if "word/document.xml" not in names:
            raise ValueError("Tập tin không phải định dạng .docx hợp lệ (thiếu word/document.xml).")

        styles_xml = zf.read("word/styles.xml") if "word/styles.xml" in names else None
        resolver = _StyleResolver(styles_xml)
        doc.doc_default_font = resolver.doc_defaults_rpr.get("font_name")  # type: ignore
        doc.doc_default_size_pt = resolver.doc_defaults_rpr.get("font_size_pt")  # type: ignore

        # Relationships
        rels: Dict[str, str] = {}
        if "word/_rels/document.xml.rels" in names:
            try:
                rels_root = etree.fromstring(zf.read("word/_rels/document.xml.rels"))
                for rel in rels_root.findall(f"{{{REL_NS}}}Relationship"):
                    rid = rel.get("Id")
                    target = rel.get("Target")
                    if rid and target:
                        if target.startswith("/"):
                            rels[rid] = target.lstrip("/")
                        elif target.startswith("word/"):
                            rels[rid] = target
                        else:
                            rels[rid] = f"word/{target}"
            except etree.XMLSyntaxError:
                pass

        # Settings (mirror margins, even/odd headers)
        if "word/settings.xml" in names:
            try:
                sroot = etree.fromstring(zf.read("word/settings.xml"))
                if sroot.find(f"{W}mirrorMargins") is not None:
                    doc.mirror_margins = bool(_parse_bool_toggle(sroot.find(f"{W}mirrorMargins")))
                if sroot.find(f"{W}evenAndOddHeaders") is not None:
                    doc.even_and_odd_headers = bool(_parse_bool_toggle(sroot.find(f"{W}evenAndOddHeaders")))
            except etree.XMLSyntaxError:
                pass

        # App properties (page count hint)
        if "docProps/app.xml" in names:
            try:
                aroot = etree.fromstring(zf.read("docProps/app.xml"))
                for el in aroot.iter():
                    if el.tag.endswith("Pages") and el.text and el.text.strip().isdigit():
                        doc.page_count_hint = int(el.text.strip())
                        break
            except etree.XMLSyntaxError:
                pass

        # Embedded images
        for name in sorted(names):
            if name.startswith("word/media/"):
                info = zf.getinfo(name)
                ext = name.rsplit(".", 1)[-1].lower() if "." in name else ""
                doc.images.append({
                    "name": name.split("/")[-1],
                    "ext": ext,
                    "size_bytes": info.file_size,
                })

        # Document body
        doc_root = etree.fromstring(zf.read("word/document.xml"))
        body = doc_root.find(f"{W}body")
        if body is None:
            raise ValueError("Không tìm thấy thẻ <w:body> trong word/document.xml.")

        p_counter = 0
        t_counter = 0
        sec_counter = 0

        for child in body:
            if child.tag == f"{W}p":
                p_counter += 1
                pinfo = _parse_paragraph_element(
                    child, resolver, p_counter,
                    location_label=f"Đoạn {p_counter}",
                )
                doc.paragraphs.append(pinfo)
                doc.body_paragraphs.append(pinfo)
                # Section break nằm trong pPr/sectPr
                ppr = child.find(f"{W}pPr")
                if ppr is not None:
                    spr = ppr.find(f"{W}sectPr")
                    if spr is not None:
                        sec_counter += 1
                        doc.sections.append(_parse_sect_pr(spr, sec_counter))

            elif child.tag == f"{W}tbl":
                t_counter += 1
                tbl_pr = child.find(f"{W}tblPr")
                has_borders = True
                if tbl_pr is not None:
                    tbdr = tbl_pr.find(f"{W}tblBorders")
                    if tbdr is not None:
                        vals = [
                            (tbdr.find(f"{W}{side}").get(f"{W}val") if tbdr.find(f"{W}{side}") is not None else "none")
                            for side in ("top", "bottom", "left", "right", "insideH", "insideV")
                        ]
                        if all((v or "none").lower() in ("none", "nil") for v in vals):
                            has_borders = False

                tbl = TableInfo(index=t_counter, has_borders=has_borders)
                max_cols = 0
                for r_idx, tr in enumerate(child.findall(f"{W}tr"), start=1):
                    row_cells: List[List[ParagraphInfo]] = []
                    for c_idx, tc in enumerate(tr.findall(f"{W}tc"), start=1):
                        cell_paras: List[ParagraphInfo] = []
                        for cp in tc.findall(f"{W}p"):
                            p_counter += 1
                            pinfo = _parse_paragraph_element(
                                cp, resolver, p_counter,
                                location_label=f"Bảng {t_counter} (Dòng {r_idx}, Cột {c_idx})",
                                in_table=True,
                                table_index=t_counter,
                                row_index=r_idx,
                                col_index=c_idx,
                            )
                            cell_paras.append(pinfo)
                            doc.paragraphs.append(pinfo)
                        row_cells.append(cell_paras)
                    max_cols = max(max_cols, len(row_cells))
                    tbl.rows.append(row_cells)
                tbl.num_rows = len(tbl.rows)
                tbl.num_cols = max_cols
                doc.tables.append(tbl)

            elif child.tag == f"{W}sectPr":
                sec_counter += 1
                doc.sections.append(_parse_sect_pr(child, sec_counter))

        # Parse referenced headers and footers
        seen_parts = set()
        for sec in doc.sections:
            for kind, refs in (("header", sec.header_refs), ("footer", sec.footer_refs)):
                for ref_type, rid in refs.items():
                    part_name = rels.get(rid)
                    if not part_name or part_name not in names:
                        continue
                    key = (kind, ref_type, part_name)
                    if key in seen_parts:
                        continue
                    seen_parts.add(key)
                    try:
                        hf_root = etree.fromstring(zf.read(part_name))
                        hf_info = HeaderFooterInfo(kind=kind, ref_type=ref_type, part_name=part_name)
                        hf_p_idx = 0
                        for pel in hf_root.findall(f".//{W}p"):
                            hf_p_idx += 1
                            pinfo = _parse_paragraph_element(
                                pel, resolver, hf_p_idx,
                                location_label=f"{'Header' if kind == 'header' else 'Footer'} ({ref_type})",
                            )
                            hf_info.paragraphs.append(pinfo)
                            if pinfo.has_page_field:
                                hf_info.has_page_field = True
                        # Kiểm tra instrText cấp cao hơn nếu lồng trong fldChar
                        if not hf_info.has_page_field:
                            raw_xml = zf.read(part_name).decode("utf-8", errors="ignore").upper()
                            if "INSTRTEXT" in raw_xml and "PAGE" in raw_xml:
                                # Tránh nhầm với NUMPAGES đơn lẻ
                                cleaned = raw_xml.replace("NUMPAGES", "")
                                if "PAGE" in cleaned:
                                    hf_info.has_page_field = True
                        hf_info.text = "\n".join(p.text for p in hf_info.paragraphs if p.text.strip())
                        if kind == "header":
                            doc.headers.append(hf_info)
                        else:
                            doc.footers.append(hf_info)
                    except etree.XMLSyntaxError:
                        pass

    doc.raw_text = "\n".join(p.text for p in doc.paragraphs if p.text.strip())
    return doc


def parse_plain_text(text: str, filename: str = "van_ban_dan_truc_tiep.txt") -> ParsedDocument:
    """Chuyển đổi văn bản thuần dán trực tiếp sang cấu trúc ParsedDocument."""
    doc = ParsedDocument(filename=filename, source_type="text")
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    for idx, line in enumerate(lines, start=1):
        pinfo = ParagraphInfo(
            index=idx,
            text=line,
            location_label=f"Dòng {idx}",
            font_name=None,
            font_size_pt=None,
        )
        doc.paragraphs.append(pinfo)
        doc.body_paragraphs.append(pinfo)
    doc.raw_text = text
    return doc
