"""Tạo tập tin .docx mẫu chuẩn NĐ 30/2020/NĐ-CP, mẫu chuẩn HD 05-HD/VPTW (2026)
và mẫu cố tình chứa lỗi để người dùng kiểm thử ngay (chỉ dùng zipfile + lxml).
"""

from __future__ import annotations

import os
from io import BytesIO
import zipfile
from typing import List, Optional, Tuple

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _xml_esc(s: str) -> str:
    return (
        s.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def _mm_to_twips(mm: float) -> int:
    return int(round(mm * 1440.0 / 25.4))


def _pt_to_halfpt(pt: float) -> int:
    return int(round(pt * 2))


def _pt_to_twips(pt: float) -> int:
    return int(round(pt * 20))


def _p(
    text: str,
    font: str = "Times New Roman",
    size_pt: float = 14,
    bold: bool = False,
    italic: bool = False,
    underline: bool = False,
    align: str = "left",
    first_line_mm: Optional[float] = None,
    space_before_pt: float = 0,
    space_after_pt: float = 6,
    line_rule: str = "auto",
    line_val: float = 1.15,
    color: str = "000000",
    bottom_border: bool = False,
) -> str:
    ppr_parts = [f'<w:jc w:val="{align}"/>']
    ind_attrs = []
    if first_line_mm is not None:
        ind_attrs.append(f'w:firstLine="{_mm_to_twips(first_line_mm)}"')
    if ind_attrs:
        ppr_parts.append(f'<w:ind {" ".join(ind_attrs)}/>')
    if line_rule in ("exact", "atLeast"):
        line_tw = _pt_to_twips(line_val)
    else:
        line_tw = int(round(line_val * 240))
    ppr_parts.append(
        f'<w:spacing w:before="{_pt_to_twips(space_before_pt)}" w:after="{_pt_to_twips(space_after_pt)}" '
        f'w:line="{line_tw}" w:lineRule="{line_rule}"/>'
    )
    if bottom_border:
        ppr_parts.append('<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="000000"/></w:pBdr>')

    rpr_parts = [
        f'<w:rFonts w:ascii="{_xml_esc(font)}" w:hAnsi="{_xml_esc(font)}" w:cs="{_xml_esc(font)}"/>',
        f'<w:sz w:val="{_pt_to_halfpt(size_pt)}"/>',
        f'<w:szCs w:val="{_pt_to_halfpt(size_pt)}"/>',
        f'<w:color w:val="{color}"/>',
    ]
    if bold:
        rpr_parts.append("<w:b/>")
    if italic:
        rpr_parts.append("<w:i/>")
    if underline:
        rpr_parts.append('<w:u w:val="single"/>')

    text_xml = '<w:br/>'.join(f'<w:t xml:space="preserve">{_xml_esc(line)}</w:t>' for line in text.split("\n"))
    return (
        f'<w:p><w:pPr>{"".join(ppr_parts)}</w:pPr>'
        f'<w:r><w:rPr>{"".join(rpr_parts)}</w:rPr>'
        f'{text_xml}</w:r></w:p>'
    )


def _tbl(cells_rows: List[List[Tuple[int, List[str]]]]) -> str:
    trs = []
    for row in cells_rows:
        tcs = []
        for width_tw, paras in row:
            tcs.append(
                f'<w:tc><w:tcPr><w:tcW w:w="{width_tw}" w:type="dxa"/></w:tcPr>'
                f'{"".join(paras)}</w:tc>'
            )
        trs.append(f'<w:tr>{"".join(tcs)}</w:tr>')
    return (
        '<w:tbl><w:tblPr>'
        '<w:tblW w:w="9350" w:type="dxa"/>'
        '<w:tblBorders>'
        '<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/>'
        '<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
        '</w:tblBorders></w:tblPr>'
        f'{"".join(trs)}</w:tbl>'
    )


def _write_minimal_docx(
    filepath: str | BytesIO,
    body_xml: str,
    width_mm: float = 210,
    height_mm: float = 297,
    top_mm: float = 20,
    bottom_mm: float = 20,
    left_mm: float = 30,
    right_mm: float = 15,
    header_mm: float = 10,
    title_pg: bool = True,
    page_num_in_header: bool = True,
    page_num_size_pt: float = 14,
) -> str | BytesIO:
    if isinstance(filepath, str):
        os.makedirs(os.path.dirname(filepath) or ".", exist_ok=True)

    sect_pr = (
        f'<w:sectPr>'
        f'{("<w:headerReference w:type=\"default\" r:id=\"rId2\"/>" if page_num_in_header else "")}'
        f'{("<w:headerReference w:type=\"first\" r:id=\"rId3\"/>" if page_num_in_header and title_pg else "")}'
        f'<w:pgSz w:w="{_mm_to_twips(width_mm)}" w:h="{_mm_to_twips(height_mm)}"/>'
        f'<w:pgMar w:top="{_mm_to_twips(top_mm)}" w:right="{_mm_to_twips(right_mm)}" '
        f'w:bottom="{_mm_to_twips(bottom_mm)}" w:left="{_mm_to_twips(left_mm)}" '
        f'w:header="{_mm_to_twips(header_mm)}" w:footer="{_mm_to_twips(10)}" w:gutter="0"/>'
        f'{("<w:titlePg/>" if title_pg else "")}'
        f'</w:sectPr>'
    )

    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}" xmlns:r="{R_NS}">'
        f'<w:body>{body_xml}{sect_pr}</w:body></w:document>'
    )

    header_default_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:hdr xmlns:w="{W_NS}">'
        '<w:p><w:pPr><w:jc w:val="center"/></w:pPr>'
        f'<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>'
        f'<w:sz w:val="{_pt_to_halfpt(page_num_size_pt)}"/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        '</w:p></w:hdr>'
    )

    header_first_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:hdr xmlns:w="{W_NS}"><w:p/></w:hdr>'
    )

    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:styles xmlns:w="{W_NS}">'
        '<w:docDefaults><w:rPrDefault><w:rPr>'
        '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>'
        '<w:sz w:val="28"/><w:szCs w:val="28"/>'
        '</w:rPr></w:rPrDefault></w:docDefaults>'
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
        '</w:styles>'
    )

    rels_entries = [
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>',
    ]
    if page_num_in_header:
        rels_entries.append('<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>')
        if title_pg:
            rels_entries.append('<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header2.xml"/>')
    doc_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f'{"".join(rels_entries)}</Relationships>'
    )

    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
        '</Relationships>'
    )

    app_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
        '<Pages>2</Pages></Properties>'
    )

    ct_overrides = [
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>',
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>',
        '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>',
    ]
    if page_num_in_header:
        ct_overrides.append('<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>')
        if title_pg:
            ct_overrides.append('<Override PartName="/word/header2.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>')
    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        f'{"".join(ct_overrides)}</Types>'
    )

    with zipfile.ZipFile(filepath, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml)
        zf.writestr("_rels/.rels", root_rels_xml)
        zf.writestr("docProps/app.xml", app_xml)
        zf.writestr("word/document.xml", document_xml)
        zf.writestr("word/styles.xml", styles_xml)
        zf.writestr("word/_rels/document.xml.rels", doc_rels_xml)
        if page_num_in_header:
            zf.writestr("word/header1.xml", header_default_xml)
            if title_pg:
                zf.writestr("word/header2.xml", header_first_xml)

    return filepath


def generate_sample_nd30(filepath: str) -> str:
    """Sinh file .docx mẫu Quyết định đúng chuẩn Nghị định 30/2020/NĐ-CP."""
    head_tbl = _tbl([
        [
            (4000, [
                _p("BỘ NỘI VỤ", size_pt=12, bold=False, align="center", space_after_pt=0),
                _p("CỤC VĂN THƯ VÀ LƯU TRỮ NHÀ NƯỚC", size_pt=12, bold=True, align="center", space_after_pt=4, bottom_border=True),
                _p("Số: 05/QĐ-VTLTNN", size_pt=13, align="center", space_before_pt=4, space_after_pt=0),
            ]),
            (5350, [
                _p("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", size_pt=12, bold=True, align="center", space_after_pt=0),
                _p("Độc lập - Tự do - Hạnh phúc", size_pt=13, bold=True, align="center", space_after_pt=4, bottom_border=True),
                _p("Hà Nội, ngày 05 tháng 01 năm 2026", size_pt=13, italic=True, align="center", space_before_pt=4, space_after_pt=0),
            ]),
        ]
    ])
    foot_tbl = _tbl([
        [
            (4500, [
                _p("Nơi nhận:", size_pt=12, bold=True, italic=True, space_after_pt=2),
                _p("- Như Điều 3;", size_pt=11, space_after_pt=1),
                _p("- Bộ trưởng (để b/c);", size_pt=11, space_after_pt=1),
                _p("- Lưu: VT, TCCB.", size_pt=11, space_after_pt=0),
            ]),
            (4850, [
                _p("KT. CỤC TRƯỞNG", size_pt=13, bold=True, align="center", space_after_pt=0),
                _p("PHÓ CỤC TRƯỞNG", size_pt=13, bold=True, align="center", space_after_pt=36),
                _p("Nguyễn Văn A", size_pt=13, bold=True, align="center", space_after_pt=0),
            ]),
        ]
    ])
    body = (
        head_tbl
        + _p("QUYẾT ĐỊNH", size_pt=14, bold=True, align="center", space_before_pt=14, space_after_pt=2)
        + _p("Về việc ban hành Kế hoạch kiểm tra công tác văn thư năm 2026", size_pt=14, bold=True, align="center", space_after_pt=8, bottom_border=True)
        + _p("Căn cứ Nghị định số 30/2020/NĐ-CP ngày 05 tháng 3 năm 2020 của Chính phủ về công tác văn thư;", size_pt=13, italic=True, align="both", first_line_mm=12.7, space_after_pt=6, line_val=1.2)
        + _p("Theo đề nghị của Trưởng phòng Tổ chức - Hành chính.", size_pt=13, italic=True, align="both", first_line_mm=12.7, space_after_pt=8, line_val=1.2)
        + _p("QUYẾT ĐỊNH:", size_pt=13, bold=True, align="center", space_after_pt=6)
        + _p("Điều 1. Ban hành kèm theo Quyết định này Kế hoạch kiểm tra công tác văn thư, lưu trữ năm 2026 tại các đơn vị trực thuộc nhằm đảm bảo việc thực hiện thống nhất quy định của Nhà nước và phục vụ tốt nhu cầu của Nhân dân.", size_pt=13, align="both", first_line_mm=12.7, space_after_pt=6, line_val=1.25)
        + _p("Điều 2. Các phòng, đơn vị trực thuộc có trách nhiệm rà soát thể thức, kỹ thuật trình bày văn bản điện tử theo đúng Phụ lục I Nghị định số 30/2020/NĐ-CP và báo cáo kết quả đúng thời hạn quy định tại điểm a khoản 2 Điều 15 của Quy chế làm việc.", size_pt=13, align="both", first_line_mm=12.7, space_after_pt=6, line_val=1.25)
        + _p("Điều 3. Quyết định này có hiệu lực thi hành kể từ ngày ký. Chánh Văn phòng và Thủ trưởng các đơn vị có liên quan chịu trách nhiệm thi hành Quyết định này./.", size_pt=13, align="both", first_line_mm=12.7, space_after_pt=12, line_val=1.25)
        + foot_tbl
    )
    return _write_minimal_docx(
        filepath, body,
        top_mm=20, bottom_mm=20, left_mm=30, right_mm=15,
        header_mm=10, title_pg=True, page_num_in_header=True, page_num_size_pt=13,
    )


def generate_sample_hd05(filepath: str) -> str:
    """Sinh file .docx mẫu Báo cáo đúng chuẩn Hướng dẫn 05-HD/VPTW ngày 27/5/2026."""
    head_tbl = _tbl([
        [
            (4200, [
                _p("ĐẢNG BỘ TỈNH LÂM ĐỒNG", size_pt=14, bold=False, align="center", space_after_pt=0),
                _p("ĐẢNG UỶ ĐẶC KHU PHÚ QUÝ", size_pt=14, bold=True, align="center", space_after_pt=0),
                _p("*", size_pt=14, bold=False, align="center", space_after_pt=2),
                _p("Số 08-BC/ĐU", size_pt=14, align="center", space_after_pt=0),
            ]),
            (5150, [
                _p("ĐẢNG CỘNG SẢN VIỆT NAM", size_pt=15, bold=True, align="center", space_after_pt=4, bottom_border=True),
                _p("Hà Nội, ngày 03 tháng 02 năm 2026", size_pt=14, italic=True, align="center", space_before_pt=6, space_after_pt=0),
            ]),
        ]
    ])
    foot_tbl = _tbl([
        [
            (4500, [
                _p("Nơi nhận:", size_pt=14, underline=True, space_after_pt=2),
                _p("- Các chi bộ trực thuộc;", size_pt=12, space_after_pt=1),
                _p("- Các đồng chí Uỷ viên Ban Thường vụ;", size_pt=12, space_after_pt=1),
                _p("- Lưu Văn phòng Đảng uỷ.", size_pt=12, space_after_pt=0),
            ]),
            (4850, [
                _p("T/M BAN THƯỜNG VỤ", size_pt=14, bold=True, align="center", space_after_pt=0),
                _p("PHÓ BÍ THƯ", size_pt=14, bold=False, align="center", space_after_pt=36),
                _p("Nguyễn Văn B", size_pt=14, bold=True, align="center", space_after_pt=0),
            ]),
        ]
    ])
    body = (
        head_tbl
        + _p("BÁO CÁO", size_pt=16, bold=True, align="center", space_before_pt=14, space_after_pt=2)
        + _p("kết quả triển khai Hướng dẫn số 05-HD/VPTW năm 2026", size_pt=14, bold=True, align="center", space_after_pt=0)
        + _p("-----", size_pt=14, bold=False, align="center", space_after_pt=10)
        + _p("- Thực hiện Quy định số 399-QĐ/TW ngày 09/01/2026 của Ban Bí thư Trung ương Đảng về thể loại, thẩm quyền ban hành và thể thức văn bản của Đảng;", size_pt=14, align="both", first_line_mm=10, space_after_pt=6, line_rule="exact", line_val=20)
        + _p("- Căn cứ Hướng dẫn số 05-HD/VPTW ngày 27/5/2026 của Văn phòng Trung ương Đảng về thể thức và kỹ thuật trình bày văn bản của Đảng.", size_pt=14, align="both", first_line_mm=10, space_after_pt=8, line_rule="exact", line_val=20)
        + _p("Trong quý III năm 2026, Ban Thường vụ đã chỉ đạo các cơ quan, tổ chức đảng trực thuộc tổ chức quán triệt và thống nhất áp dụng thể thức, kỹ thuật trình bày văn bản giấy và văn bản điện tử theo đúng quy định mới.", size_pt=14, align="both", first_line_mm=10, space_after_pt=6, line_rule="exact", line_val=20)
        + _p("Qua kiểm tra thực tế, 100% văn bản ban hành bảo đảm đúng tiêu đề Đảng, dấu sao dưới tên cơ quan ban hành, cách ghi số và ký hiệu không có dấu hai chấm, khoảng cách dòng Exactly 20 pt và cách trình bày nơi nhận theo Phụ lục 2.", size_pt=14, align="both", first_line_mm=10, space_after_pt=12, line_rule="exact", line_val=20)
        + foot_tbl
    )
    return _write_minimal_docx(
        filepath, body,
        top_mm=20, bottom_mm=20, left_mm=30, right_mm=15,
        header_mm=10, title_pg=True, page_num_in_header=True, page_num_size_pt=14,
    )


def generate_sample_flawed(filepath: str) -> str:
    """Sinh file .docx cố tình chứa nhiều lỗi phổ biến để minh họa bộ kiểm tra."""
    head_tbl = _tbl([
        [
            (4000, [
                _p("UBND PHƯỜNG MẪU", size_pt=11, bold=True, align="center", font="Arial", space_after_pt=2),
                _p("Số 5-CV/UBND", size_pt=12, align="center", space_after_pt=0),
            ]),
            (5350, [
                _p("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", size_pt=11, bold=False, align="center", space_after_pt=0),
                _p("Độc lập – Tự do – Hạnh phúc", size_pt=12, bold=True, align="center", space_after_pt=2),
                _p("hà nội ngày 5 tháng 1 năm 2026.", size_pt=12, italic=False, align="center", space_after_pt=0),
            ]),
        ]
    ])
    foot_tbl = _tbl([
        [
            (4500, [
                _p("Nơi nhận:", size_pt=14, underline=True, italic=False, bold=False, space_after_pt=2),
                _p("- Các phòng chuyên môn", size_pt=12, space_after_pt=1),
            ]),
            (4850, [
                _p("T/M ỦY BAN NHÂN DÂN", size_pt=12, bold=True, align="center", space_after_pt=28),
                _p("TS. Trần Văn C", size_pt=12, bold=False, align="center", space_after_pt=0),
            ]),
        ]
    ])
    body = (
        head_tbl
        + _p("QUY ĐỊNH", size_pt=16, bold=True, align="center", space_before_pt=10, space_after_pt=2)
        + _p("Về quy chế phối hợp nội bộ", size_pt=12, bold=False, align="left", space_after_pt=6)
        + _p("Căn cứ Nghị định 30/2020/NĐ-CP ngày 05/3/2020 của chính phủ", size_pt=12, italic=False, align="left", space_after_pt=2)
        + _p("Văn bản này có  hai khoảng trắng thừa ,và lỗi đặt dấu câu theo quy định tại Khoản 2 điều 5 của văn bản hướng dẫn tại thành phố Hồ Chí Minh", size_pt=12, font="Arial", align="left", space_after_pt=2, line_val=1.8, color="0033CC")
        + _p("Phụ lục 1", size_pt=12, bold=True, align="left", space_after_pt=8)
        + foot_tbl
    )
    return _write_minimal_docx(
        filepath, body,
        width_mm=215.9, height_mm=279.4,  # Letter (sai A4!)
        top_mm=15, bottom_mm=15, left_mm=20, right_mm=10,  # Sai lề!
        title_pg=False, page_num_in_header=False,
    )


def ensure_samples(samples_dir: str) -> dict:
    os.makedirs(samples_dir, exist_ok=True)
    paths = {
        "nd30": generate_sample_nd30(os.path.join(samples_dir, "mau_chuan_ND30_2020.docx")),
        "hd05": generate_sample_hd05(os.path.join(samples_dir, "mau_chuan_HD05_2026.docx")),
        "flawed": generate_sample_flawed(os.path.join(samples_dir, "mau_co_loi_de_test.docx")),
    }
    return paths
