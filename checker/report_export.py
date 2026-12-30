"""Xuất báo cáo kiểm tra văn bản sang Excel (.xlsx), HTML độc lập và JSON."""

from __future__ import annotations

import html
import io
import json
from datetime import datetime
from typing import List

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .models import CheckResult

SEV_LABELS = {
    "PASS": "ĐẠT",
    "INFO": "LƯU Ý",
    "WARNING": "CẢNH BÁO",
    "ERROR": "LỖI",
}

SEV_COLORS = {
    "PASS": ("DCFCE7", "166534"),
    "INFO": ("DBEAFE", "1E40AF"),
    "WARNING": ("FEF3C7", "92400E"),
    "ERROR": ("FEE2E2", "991B1B"),
}


def export_json(results: List[CheckResult]) -> bytes:
    payload = {
        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "total_documents": len(results),
        "results": [r.to_dict() for r in results],
    }
    return json.dumps(payload, ensure_ascii=False, indent=2).encode("utf-8")


def export_excel(results: List[CheckResult]) -> bytes:
    wb = Workbook()
    thin = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_fill = PatternFill("solid", fgColor="1E3A8A")
    hdr_font = Font(name="Times New Roman", size=11, bold=True, color="FFFFFF")
    cell_font = Font(name="Times New Roman", size=11)
    title_font = Font(name="Times New Roman", size=14, bold=True, color="0F172A")

    # Sheet 1: Tổng quan
    ws1 = wb.active
    ws1.title = "Tong_quan"
    ws1.merge_cells("A1:I1")
    ws1["A1"] = "BÁO CÁO TỔNG HỢP KIỂM TRA THỂ THỨC VÀ KỸ THUẬT TRÌNH BÀY VĂN BẢN"
    ws1["A1"].font = title_font
    ws1["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws1.row_dimensions[1].height = 28

    ws1.merge_cells("A2:I2")
    ws1["A2"] = f"Thời điểm xuất báo cáo: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}  |  Số văn bản: {len(results)}"
    ws1["A2"].font = Font(name="Times New Roman", size=10, italic=True, color="475569")
    ws1["A2"].alignment = Alignment(horizontal="center")

    headers = [
        "STT", "Tên tệp / Văn bản", "Quy định áp dụng", "Loại văn bản",
        "Điểm tuân thủ (%)", "Xếp loại", "Đạt", "Cảnh báo", "Lỗi",
    ]
    for col, text in enumerate(headers, start=1):
        c = ws1.cell(row=4, column=col, value=text)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border
    ws1.row_dimensions[4].height = 26

    for idx, res in enumerate(results, start=1):
        s = res.summary or res.compute_summary()
        cnt = s["counts"]
        vals = [
            idx,
            res.metadata.filename,
            res.metadata.regulation_name,
            res.metadata.doc_kind,
            s["score"],
            s["grade"],
            cnt["PASS"],
            cnt["WARNING"],
            cnt["ERROR"],
        ]
        r = 4 + idx
        for col, val in enumerate(vals, start=1):
            cell = ws1.cell(row=r, column=col, value=val)
            cell.font = cell_font
            cell.border = border
            if col in (1, 5, 7, 8, 9):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws1.row_dimensions[r].height = 22

    widths1 = [6, 36, 40, 18, 16, 22, 10, 11, 10]
    for i, w in enumerate(widths1, start=1):
        ws1.column_dimensions[get_column_letter(i)].width = w

    # Sheet 2: Chi tiết kết quả
    ws2 = wb.create_sheet("Chi_tiet_kiem_tra")
    d_headers = [
        "Tên văn bản", "Mức độ", "Nhóm tiêu chí", "Mã quy tắc",
        "Nội dung kiểm tra", "Chi tiết phát hiện", "Quy định chuẩn",
        "Thực tế", "Vị trí", "Gợi ý khắc phục", "Căn cứ pháp lý",
    ]
    for col, text in enumerate(d_headers, start=1):
        c = ws2.cell(row=1, column=col, value=text)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border
    ws2.row_dimensions[1].height = 28

    row = 2
    for res in results:
        for f in res.findings:
            sev = f.severity.value
            bg, fg = SEV_COLORS.get(sev, ("FFFFFF", "000000"))
            vals = [
                res.metadata.filename,
                SEV_LABELS.get(sev, sev),
                f.category,
                f.code,
                f.title,
                f.message,
                f.expected,
                f.actual,
                f.location,
                f.suggestion,
                f.regulation_ref,
            ]
            for col, val in enumerate(vals, start=1):
                cell = ws2.cell(row=row, column=col, value=val)
                cell.border = border
                if col == 2:
                    cell.fill = PatternFill("solid", fgColor=bg)
                    cell.font = Font(name="Times New Roman", size=10, bold=True, color=fg)
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    cell.font = Font(name="Times New Roman", size=10)
                    cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            row += 1

    widths2 = [28, 13, 20, 20, 32, 42, 28, 22, 20, 34, 24]
    for i, w in enumerate(widths2, start=1):
        ws2.column_dimensions[get_column_letter(i)].width = w
    ws2.auto_filter.ref = f"A1:K{max(1, row - 1)}"
    ws2.freeze_panes = "A2"

    # Sheet 3: Checklist thủ công
    ws3 = wb.create_sheet("Checklist_thu_cong")
    c_headers = ["Quy định", "Nhóm kiểm tra", "Nội dung cần kiểm tra thủ công", "Căn cứ", "Trạng thái (tự đánh dấu)"]
    for col, text in enumerate(c_headers, start=1):
        c = ws3.cell(row=1, column=col, value=text)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border
    ws3.row_dimensions[1].height = 26

    seen_regs = set()
    crow = 2
    for res in results:
        if res.metadata.regulation in seen_regs:
            continue
        seen_regs.add(res.metadata.regulation)
        for item in res.manual_checklist:
            vals = [res.metadata.regulation_name, item.group, item.item, item.regulation_ref, "[ ] Chưa kiểm tra"]
            for col, val in enumerate(vals, start=1):
                cell = ws3.cell(row=crow, column=col, value=val)
                cell.font = Font(name="Times New Roman", size=10)
                cell.border = border
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            crow += 1

    widths3 = [36, 22, 65, 28, 22]
    for i, w in enumerate(widths3, start=1):
        ws3.column_dimensions[get_column_letter(i)].width = w

    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()


def export_html(results: List[CheckResult]) -> bytes:
    """Xuất báo cáo HTML độc lập (dễ mở trên trình duyệt, in hoặc lưu PDF)."""
    sections = []
    for res in results:
        s = res.summary or res.compute_summary()
        cnt = s["counts"]
        rows = []
        for f in res.findings:
            sev = f.severity.value
            bg, fg = SEV_COLORS.get(sev, ("#fff", "#000"))
            rows.append(
                f"<tr>"
                f"<td style='background:#{bg};color:#{fg};font-weight:700;text-align:center;white-space:nowrap'>{html.escape(SEV_LABELS.get(sev, sev))}</td>"
                f"<td>{html.escape(f.category)}</td>"
                f"<td><b>{html.escape(f.title)}</b><br><span style='color:#475569'>{html.escape(f.message)}</span>"
                f"{('<br><small><i>Gợi ý: ' + html.escape(f.suggestion) + '</i></small>') if f.suggestion else ''}</td>"
                f"<td><small>{html.escape(f.expected)}</small></td>"
                f"<td><small>{html.escape(f.actual)}</small></td>"
                f"<td><small>{html.escape(f.location)}</small></td>"
                f"<td><small>{html.escape(f.regulation_ref)}</small></td>"
                f"</tr>"
            )
        check_rows = "".join(
            f"<tr><td>{html.escape(m.group)}</td><td>{html.escape(m.item)}</td><td><small>{html.escape(m.regulation_ref)}</small></td></tr>"
            for m in res.manual_checklist
        )
        sections.append(f"""
        <section class="doc">
          <h2>{html.escape(res.metadata.filename)}</h2>
          <p class="meta"><b>Quy định:</b> {html.escape(res.metadata.regulation_name)} |
             <b>Loại văn bản:</b> {html.escape(res.metadata.doc_kind)} |
             <b>Điểm tuân thủ:</b> <strong>{s['score']}%</strong> ({html.escape(s['grade'])})</p>
          <div class="badges">
            <span class="b pass">Đạt: {cnt['PASS']}</span>
            <span class="b warn">Cảnh báo: {cnt['WARNING']}</span>
            <span class="b err">Lỗi: {cnt['ERROR']}</span>
            <span class="b info">Lưu ý: {cnt['INFO']}</span>
          </div>
          <h3>Chi tiết kiểm tra tự động</h3>
          <table>
            <thead><tr><th>Mức độ</th><th>Nhóm</th><th>Nội dung &amp; Giải thích</th><th>Quy định chuẩn</th><th>Thực tế</th><th>Vị trí</th><th>Căn cứ</th></tr></thead>
            <tbody>{''.join(rows)}</tbody>
          </table>
          <h3>Hạng mục cần kiểm tra thủ công</h3>
          <table>
            <thead><tr><th>Nhóm</th><th>Nội dung</th><th>Căn cứ</th></tr></thead>
            <tbody>{check_rows}</tbody>
          </table>
        </section>
        """)

    doc_html = f"""<!doctype html>
<html lang="vi"><head><meta charset="utf-8"><title>Báo cáo kiểm tra văn bản</title>
<style>
  body{{font-family:'Segoe UI',Arial,sans-serif;margin:24px;color:#0f172a;background:#f8fafc}}
  h1{{margin:0 0 6px;color:#1e3a8a}} .sub{{color:#475569;margin-bottom:20px}}
  .doc{{background:#fff;border:1px solid #cbd5e1;border-radius:10px;padding:18px;margin-bottom:22px}}
  .meta{{font-size:13px;color:#334155}} .badges{{display:flex;gap:8px;margin:10px 0 14px}}
  .b{{padding:4px 10px;border-radius:999px;font-size:12px;font-weight:700}}
  .pass{{background:#dcfce7;color:#166534}} .warn{{background:#fef3c7;color:#92400e}}
  .err{{background:#fee2e2;color:#991b1b}} .info{{background:#dbeafe;color:#1e40af}}
  table{{width:100%;border-collapse:collapse;font-size:12.5px;margin-bottom:14px}}
  th,td{{border:1px solid #cbd5e1;padding:6px 8px;vertical-align:top;text-align:left}}
  th{{background:#1e3a8a;color:#fff}}
  @media print{{body{{background:#fff;margin:0}} .doc{{border:none;padding:0}}}}
</style></head><body>
<h1>Báo cáo kiểm tra thể thức &amp; kỹ thuật trình bày văn bản</h1>
<div class="sub">Xuất lúc: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')} | Căn cứ: Nghị định 30/2020/NĐ-CP &amp; Hướng dẫn 05-HD/VPTW (27/5/2026)</div>
{''.join(sections)}
</body></html>"""
    return doc_html.encode("utf-8")
