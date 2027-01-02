"""Bộ kiểm thử tự động cho chương trình kiểm tra thể thức văn bản."""

from __future__ import annotations

import io
import os
import sys
import unittest
import zipfile

from lxml import etree

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

import app as web_app
from checker.auto_fixer import fix_docx, fix_text
from checker.engine import check_docx, check_text
from checker.report_export import export_excel, export_html, export_json
from checker.sample_generator import ensure_samples


class TestDocumentChecker(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.samples = ensure_samples(os.path.join(BASE_DIR, "samples"))

    def test_sample_nd30_passes(self) -> None:
        res = check_docx(self.samples["nd30"], mode="auto")
        self.assertEqual(res.metadata.regulation, "nd30")
        self.assertTrue(res.metadata.detected_automatically)
        self.assertEqual(res.summary["counts"]["ERROR"], 0, f"Lỗi không mong muốn: {[f.to_dict() for f in res.findings if f.severity.value == 'ERROR']}")
        self.assertGreaterEqual(res.summary["score"], 95.0)

    def test_autofix_preserves_document_number(self) -> None:
        fx = fix_docx(self.samples["nd30"], mode="nd30", report_type="bc_dinh_ky")
        self.assertIsNotNone(fx.fixed_bytes)
        fixed = check_docx(fx.fixed_bytes, mode="nd30")
        original = check_docx(self.samples["nd30"], mode="nd30")
        self.assertEqual(fixed.metadata.extracted_fields["so_ky_hieu"],
                         original.metadata.extracted_fields["so_ky_hieu"])

    def test_flask_rejects_non_text_payload(self) -> None:
        client = web_app.app.test_client()
        self.assertEqual(client.post("/api/check/text", json={"text": 123}).status_code, 400)

    def test_sample_hd05_passes(self) -> None:
        res = check_docx(self.samples["hd05"], mode="auto")
        self.assertEqual(res.metadata.regulation, "hd05")
        self.assertTrue(res.metadata.detected_automatically)
        self.assertEqual(res.summary["counts"]["ERROR"], 0, f"Lỗi không mong muốn: {[f.to_dict() for f in res.findings if f.severity.value == 'ERROR']}")
        self.assertGreaterEqual(res.summary["score"], 95.0)

    def test_sample_flawed_detects_many_errors(self) -> None:
        res = check_docx(self.samples["flawed"], mode="auto")
        self.assertEqual(res.metadata.regulation, "nd30")
        codes = {f.code for f in res.findings if f.severity.value in ("ERROR", "WARNING")}
        expected_codes = {
            "ND30-PAGE-SIZE",
            "ND30-MARGINS",
            "ND30-FONT-FAMILY",
            "ND30-FONT-COLOR",
            "ND30-QUOC-HIEU",
            "ND30-TIEU-NGU",
            "ND30-SO-KY-HIEU",
            "ND30-DATE-PLACE",
            "ND30-NOI-NHAN",
            "ND30-SIGNER-AUTH-MIX",
            "ND30-SIGNER-TITLE",
            "ND30-APPENDIX-NUM",
            "ND30-CAP-CITATION",
            "ND30-CAP-SPECIAL",
            "ND30-TYPO-DOUBLE-SPACE",
            "ND30-TYPO-SPACE-BEFORE-PUNCT",
            "ND30-TYPO-SPACE-AFTER-PUNCT",
        }
        missing = expected_codes - codes
        self.assertFalse(missing, f"Thiếu phát hiện lỗi: {missing}")

    def test_hd05_cross_regulation_mixup_detection(self) -> None:
        party_with_nd30_habits = """BAN CHẤP HÀNH TRUNG ƯƠNG
BAN NỘI CHÍNH
ĐẢNG CỘNG SẢN VIỆT NAM
Số: 5/QyĐ-BNCTW
Hà Nội, ngày 5 tháng 1 năm 2026
QUY ĐỊNH
về công tác phối hợp
Căn cứ Điều lệ Đảng;
Nội dung văn bản kiểm thử.
Nơi nhận:
- Như trên;
- Lưu VT.
TM. BAN NỘI CHÍNH
TRƯỞNG BAN
PGS. Nguyễn Văn D
"""
        res = check_text(party_with_nd30_habits, mode="auto")
        self.assertEqual(res.metadata.regulation, "hd05")
        codes = {f.code for f in res.findings}
        self.assertIn("HD05-SO-KY-HIEU", codes)
        self.assertIn("HD05-SIGNER-AUTH-MIX", codes)
        self.assertIn("HD05-SIGNER-TITLE", codes)
        self.assertIn("HD05-DATE-PLACE", codes)

    def test_nd30_plain_text_cv(self) -> None:
        cv = """BỘ NỘI VỤ
CỤC VĂN THƯ VÀ LƯU TRỮ NHÀ NƯỚC
CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM
Độc lập - Tự do - Hạnh phúc
Số: 12/VTLTNN-HC
Hà Nội, ngày 15 tháng 5 năm 2026
V/v báo cáo tình hình công tác văn thư
Kính gửi: Các đơn vị trực thuộc.
Đề nghị các đơn vị gửi báo cáo trước ngày 30 tháng 5 năm 2026./.
Nơi nhận:
- Như trên;
- Lưu: VT, HC.
KT. CỤC TRƯỞNG
PHÓ CỤC TRƯỞNG
Lê Thị E
"""
        res = check_text(cv, mode="auto")
        self.assertEqual(res.metadata.regulation, "nd30")
        self.assertEqual(res.metadata.doc_kind, "Công văn")
        self.assertEqual(res.summary["counts"]["ERROR"], 0, f"Lỗi: {[f.to_dict() for f in res.findings if f.severity.value == 'ERROR']}")

    def test_exports(self) -> None:
        res = check_docx(self.samples["flawed"], mode="auto")
        xlsx_bytes = export_excel([res])
        html_bytes = export_html([res])
        json_bytes = export_json([res])
        self.assertTrue(xlsx_bytes.startswith(b"PK"))
        self.assertIn("Báo cáo kiểm tra".encode("utf-8"), html_bytes)
        self.assertIn(b"summary", json_bytes)

    def test_flask_api(self) -> None:
        client = web_app.app.test_client()
        self.assertEqual(client.get("/").status_code, 200)
        ref = client.get("/api/reference")
        self.assertEqual(ref.status_code, 200)
        self.assertTrue(len(ref.get_json()["comparison"]) > 10)

        r = client.post("/api/check/sample/flawed", json={"mode": "auto"})
        self.assertEqual(r.status_code, 200)
        payload = r.get_json()
        sid = payload["session_id"]
        self.assertGreater(payload["results"][0]["summary"]["counts"]["ERROR"], 5)

        for fmt in ("xlsx", "html", "json"):
            ex = client.get(f"/api/export/{fmt}/{sid}")
            self.assertEqual(ex.status_code, 200)
            self.assertGreater(len(ex.data), 200)

        # Download sample
        with client.get("/api/sample/download/nd30") as dl:
            self.assertEqual(dl.status_code, 200)

    def test_real_workspace_docx_readonly(self) -> None:
        real_path = os.environ.get("KIEM_TRA_VAN_BAN_TEST_DOCX", "")
        if not os.path.exists(real_path):
            self.skipTest("Không có file thực tế trong workspace")
        res = check_docx(real_path, filename=os.path.basename(real_path), mode="auto")
        self.assertIn(res.metadata.regulation, ("nd30", "hd05"))
        self.assertGreater(res.summary["total_checks"], 5)

    def test_autofix_docx_track_changes_on_flawed(self) -> None:
        fx = fix_docx(self.samples["flawed"], filename="mau_co_loi_de_test.docx", mode="auto")
        self.assertGreater(fx.total_changes, 10)
        self.assertLess(fx.after_summary["counts"]["ERROR"], fx.before_summary["counts"]["ERROR"])
        self.assertGreater(fx.after_summary["score"], fx.before_summary["score"])
        self.assertIsNotNone(fx.fixed_bytes)

        # Kiểm tra cấu trúc Track Changes gốc của Microsoft Word
        with zipfile.ZipFile(io.BytesIO(fx.fixed_bytes or b""), "r") as zf:
            names = set(zf.namelist())
            self.assertIn("word/settings.xml", names)
            settings_xml = zf.read("word/settings.xml")
            s_root = etree.fromstring(settings_xml)
            W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
            self.assertIsNotNone(s_root.find(f"{W}trackRevisions"), "Thiếu <w:trackRevisions/> trong settings.xml")

            doc_xml = zf.read("word/document.xml")
            d_root = etree.fromstring(doc_xml)
            self.assertTrue(d_root.findall(f".//{W}del"), "Thiếu thẻ <w:del>")
            self.assertTrue(d_root.findall(f".//{W}ins"), "Thiếu thẻ <w:ins>")
            self.assertTrue(d_root.findall(f".//{W}rPrChange"), "Thiếu thẻ <w:rPrChange>")
            self.assertTrue(d_root.findall(f".//{W}pPrChange"), "Thiếu thẻ <w:pPrChange>")
            self.assertTrue(d_root.findall(f".//{W}sectPrChange"), "Thiếu thẻ <w:sectPrChange>")

            # Mọi target trong document.xml.rels phải tồn tại trong gói docx
            rels_root = etree.fromstring(zf.read("word/_rels/document.xml.rels"))
            for rel in rels_root:
                tgt = rel.get("Target") or ""
                if tgt and not tgt.startswith("http"):
                    full = tgt.lstrip("/") if tgt.startswith("/") else (tgt if tgt.startswith("word/") else f"word/{tgt}")
                    self.assertIn(full, names, f"Thiếu part {full} được tham chiếu trong rels")

            # Parse lại các file XML header mới đảm bảo hợp lệ
            for name in names:
                if name.endswith(".xml"):
                    etree.fromstring(zf.read(name))

    def test_autofix_real_workspace_docx_in_memory(self) -> None:
        real_path = os.environ.get("KIEM_TRA_VAN_BAN_TEST_DOCX", "")
        if not os.path.exists(real_path):
            self.skipTest("Không có file thực tế trong workspace")
        fx = fix_docx(real_path, filename=os.path.basename(real_path), mode="auto")
        self.assertGreater(fx.total_changes, 5)
        self.assertEqual(fx.after_summary["counts"]["ERROR"], 0, f"Lỗi còn lại sau sửa: {[f for f in fx.after_result['findings'] if f['severity'] == 'ERROR']}")
        self.assertGreaterEqual(fx.after_summary["score"], 95.0)

    def test_autofix_text_hd05(self) -> None:
        party = """BAN CHẤP HÀNH TRUNG ƯƠNG
BAN NỘI CHÍNH
ĐẢNG CỘNG SẢN VIỆT NAM
Số: 5/QyĐ-BNCTW
Hà Nội, ngày 5 tháng 1 năm 2026
QUY ĐỊNH
về công tác phối hợp
Nội dung có  hai dấu cách ,sai dấu câu tại Khoản 2 điều 5 của văn bản.
Phụ lục I
TM. BAN NỘI CHÍNH
TRƯỞNG BAN
PGS. Nguyễn Văn D
"""
        fx = fix_text(party, mode="auto")
        self.assertGreaterEqual(fx.total_changes, 5)
        self.assertIn("Số: 5/QyĐ-BNCTW", fx.fixed_text or "")
        self.assertIn("ngày 05 tháng 01 năm 2026", fx.fixed_text or "")
        self.assertIn("T/M BAN NỘI CHÍNH", fx.fixed_text or "")
        self.assertNotIn("PGS.", fx.fixed_text or "")
        self.assertIn("khoản 2 Điều 5", fx.fixed_text or "")
        self.assertIn("Phụ lục 1", fx.fixed_text or "")

    def test_word_review_exports_only_approved_choices(self) -> None:
        from io import BytesIO
        from pathlib import Path
        from zipfile import ZipFile

        client = web_app.app.test_client()
        source = Path(self.samples["flawed"]).read_bytes()
        check = client.post("/api/check/sample/flawed", json={})
        session = check.json["session_id"]
        preview = client.post(f"/api/fix/{session}/0", json={"review": True})
        self.assertEqual(preview.status_code, 200)
        plan = preview.json
        self.assertNotIn("download_url", plan)
        self.assertEqual(client.get(f"/api/fix/download/{plan['fix_id']}").status_code, 404)
        self.assertEqual(client.post(plan["review_url"], json={"selected": [99999]}).status_code, 400)

        def export(ids):
            approval = client.post(plan["review_url"], json={"selected": ids})
            self.assertEqual(approval.status_code, 200)
            result = client.get(approval.json["download_url"])
            self.assertEqual(result.status_code, 200)
            return result.data

        self.assertEqual(export([]), source)
        ids = [item["id"] for item in plan["review_items"]]
        self.assertGreater(len(ids), 2)
        partial = export([ids[1]])
        full = export(ids)
        with ZipFile(BytesIO(partial)) as chosen, ZipFile(BytesIO(source)) as original, ZipFile(BytesIO(full)) as all_changes:
            self.assertIsNone(chosen.testzip())
            self.assertEqual(chosen.read("word/_rels/document.xml.rels"),
                             original.read("word/_rels/document.xml.rels"))
            self.assertNotEqual(chosen.read("word/document.xml"), original.read("word/document.xml"))
            self.assertNotEqual(chosen.read("word/document.xml"), all_changes.read("word/document.xml"))
            self.assertNotEqual(all_changes.read("word/_rels/document.xml.rels"),
                                original.read("word/_rels/document.xml.rels"))

    def test_fix_cv_subject_and_simple_page_field(self) -> None:
        from io import BytesIO
        from zipfile import ZipFile
        from checker.drafting import draft_docx

        expected = draft_docx("nd30", "Công văn", dict(
            issuer="CƠ QUAN MẪU", place="Đông Hưng Thuận", number="01", code="CAP",
            subject="kiểm tra thể thức", addressee="Đơn vị A", content="Nội dung kiểm tra.",
        ))
        changed = BytesIO()
        with ZipFile(BytesIO(expected)) as source, ZipFile(changed, "w") as target:
            for name in source.namelist():
                data = source.read(name)
                if name == "word/document.xml":
                    data = data.replace(b"V/v ", "Về việc ".encode())
                if name == "word/header1.xml":
                    data = (
                        '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                        '<w:p><w:pPr><w:jc w:val="right"/></w:pPr>'
                        '<w:fldSimple w:instr=" PAGE "><w:r><w:rPr><w:sz w:val="20"/></w:rPr>'
                        '<w:t>2</w:t></w:r></w:fldSimple></w:p></w:hdr>'
                    ).encode()
                target.writestr(name, data)
        original = changed.getvalue()
        before = check_docx(original, mode="nd30")
        self.assertEqual(before.metadata.doc_kind, "Công văn")
        self.assertTrue(any(f.code == "ND30-PAGE-NUM-FORMAT" for f in before.findings))
        fixed = fix_docx(original, mode="nd30")
        after = check_docx(fixed.fixed_bytes, mode="nd30")
        self.assertEqual(after.metadata.extracted_fields["trich_yeu"], "V/v kiểm tra thể thức")
        self.assertEqual(after.metadata.extracted_fields["so_ky_hieu"], before.metadata.extracted_fields["so_ky_hieu"])
        self.assertFalse(any(f.code == "ND30-PAGE-NUM-FORMAT" for f in after.findings))
        with ZipFile(BytesIO(fixed.fixed_bytes)) as out:
            self.assertIn(b'fldSimple', out.read("word/header1.xml"))
            self.assertFalse(any("header_ktvb" in name for name in out.namelist()))

    def test_hd05_organ_block_fixed_with_and_without_table(self) -> None:
        from io import BytesIO
        from pathlib import Path
        from zipfile import ZipFile
        from lxml import etree
        from checker.docx_parser import W, parse_docx
        from checker.check_hd05 import find_organ_block

        for flat in (False, True):
            with self.subTest(flat=flat):
                output = BytesIO()
                with ZipFile(BytesIO(Path(self.samples["hd05"]).read_bytes())) as src, ZipFile(output, "w") as dst:
                    for name in src.namelist():
                        data = src.read(name)
                        if name == "word/document.xml":
                            root = etree.fromstring(data)
                            body = root.find(f"{W}body")
                            table = body.find(f"{W}tbl")
                            left, right = table.find(f"{W}tr").findall(f"{W}tc")
                            parent, issuer, star, number = left.findall(f"{W}p")
                            parent.find(f".//{W}t").text = "Đảng bộ Thành phố Hồ Chí Minh"
                            issuer.find(f".//{W}t").text = "Đảng ủy phường Đông Hưng Thuận"
                            issuer.find(f".//{W}sz").set(f"{W}val", "26")
                            left.remove(star)
                            if flat:
                                for paragraph in [right.find(f"{W}p"), parent, issuer, number]:
                                    table.addprevious(paragraph)
                                body.remove(table)
                            data = etree.tostring(root)
                        dst.writestr(name, data)
                sample = output.getvalue()
                fixed = fix_docx(sample, mode="hd05", groups=["header"])
                result = check_docx(fixed.fixed_bytes, mode="hd05")
                self.assertFalse(any(f.code == "HD05-ORGAN" and f.severity.value == "ERROR" for f in result.findings))
                names, star, number = find_organ_block(parse_docx(fixed.fixed_bytes))
                self.assertEqual([p.font_size_pt for p in names], [14, 14])
                self.assertEqual([p.bold for p in names], [False, True])
                self.assertEqual(star.text, "*")
                self.assertEqual(number.text, "Số 08-BC/ĐU")

    def test_draft_party_submission_keeps_five_line_left_header(self) -> None:
        from checker.drafting import draft_docx
        from checker.docx_parser import parse_docx
        from checker.check_hd05 import find_organ_block

        data = draft_docx("hd05", "Tờ trình", dict(
            parent="Đảng bộ phường Đông Hưng Thuận", issuer="Đảng ủy Công an phường",
            place="Đông Hưng Thuận", code="ĐUCA", subject="Ban hành quyết định",
            addressee="Ban Thường vụ Đảng ủy phường", content="Dòng này  có dấu cách dư.",
        ))
        doc = parse_docx(data)
        names, star, number = find_organ_block(doc)
        self.assertEqual(names[0].text, "ĐẢNG BỘ PHƯỜNG ĐÔNG HƯNG\nTHUẬN")
        self.assertEqual(names[1].text, "ĐẢNG ỦY CÔNG AN PHƯỜNG")
        self.assertEqual(star.text, "*")
        self.assertIn("-TTr/ĐUCA", number.text)
        self.assertEqual(doc.body_paragraphs[0].text, "TỜ TRÌNH")
        result = check_docx(data, mode="hd05")
        spacing = [f for f in result.findings if f.code == "HD05-TYPO-DOUBLE-SPACE"]
        self.assertEqual(len(spacing), 1)
        self.assertIn("này [2 dấu cách] có", spacing[0].message)

    def test_review_can_apply_five_line_layout_to_existing_submission(self) -> None:
        from io import BytesIO
        from zipfile import ZipFile
        from checker.check_hd05 import find_organ_block
        from checker.docx_parser import parse_docx
        from checker.drafting import draft_docx
        from checker.review import WordReview

        data = draft_docx("hd05", "Tờ trình", dict(
            parent="Đảng bộ phường Đông Hưng Thuận", issuer="Đảng ủy Công an phường",
            place="Đông Hưng Thuận", number="03", code="ĐUCA", subject="Ban hành quyết định",
            addressee="Ban Thường vụ Đảng ủy phường", content="Nội dung trình.",
        ))
        source = BytesIO()
        with ZipFile(BytesIO(data)) as original, ZipFile(source, "w") as modified:
            for name in original.namelist():
                part = original.read(name)
                if name == "word/document.xml":
                    part = part.replace(b'</w:t><w:br/><w:t xml:space="preserve">', b' ')
                modified.writestr(name, part)
        original = source.getvalue()
        result = fix_docx(original, mode="hd05", groups=["header"])
        review = WordReview(original, result.fixed_bytes)
        layout = next(i for i in review.items if i["label"].startswith("Áp dụng bố cục năm dòng"))
        self.assertEqual(review.export(set()), original)
        approved = review.export({layout["id"]})
        parsed = parse_docx(approved)
        names, star, number = find_organ_block(parsed)
        self.assertEqual(names[0].text, "ĐẢNG BỘ PHƯỜNG ĐÔNG HƯNG\nTHUẬN")
        self.assertEqual(star.text, "*")
        self.assertEqual(number.text, "Số 03-TTr/ĐUCA")
        self.assertEqual(parsed.body_paragraphs[0].text, "TỜ TRÌNH")
        repeated = fix_docx(approved, mode="hd05", groups=["header"])
        self.assertFalse(any(c.category == "Bố cục Tờ trình" for c in repeated.changes))

    def test_flask_fix_api(self) -> None:
        client = web_app.app.test_client()
        r = client.post("/api/check/sample/flawed", json={"mode": "auto"})
        self.assertEqual(r.status_code, 200)
        sid = r.get_json()["session_id"]

        fr = client.post(f"/api/fix/{sid}/0", json={"mode": "auto"})
        self.assertEqual(fr.status_code, 200)
        fdata = fr.get_json()
        self.assertGreater(fdata["total_changes"], 5)
        self.assertTrue(len(fdata["diff_preview"]) > 0)

        dl = client.get(fdata["download_url"])
        self.assertEqual(dl.status_code, 200)
        self.assertTrue(dl.data.startswith(b"PK"))

    def test_records_roundtrip(self) -> None:
        import tempfile
        from openpyxl import load_workbook
        from records import DIRECTIONS, STATUSES, Records
        with tempfile.TemporaryDirectory() as folder:
            source = os.path.join(folder, "a.txt")
            with open(source, "w") as handle:
                handle.write("x")
            store = Records(os.path.join(folder, "so"))
            values = dict(direction=DIRECTIONS[0], subject="=Đề nghị", issued="05/01/2027", status=STATUSES[0])
            key = store.save(values, attach=source)
            self.assertEqual(len(store.search("đề NGHỊ")), 1)
            self.assertEqual(store.search(direction=DIRECTIONS[1]), [])
            target = os.path.join(folder, "so.xlsx")
            store.export(target, store.search())
            self.assertEqual(load_workbook(target).active["E2"].value, "=Đề nghị")
            attached = store.path(store.get(key)["file"])
            with self.assertRaises(ValueError):
                store.save(dict(values, issued="31/02/2027"), key)
            store.delete(key)
            self.assertFalse(attached.exists())


if __name__ == "__main__":
    unittest.main(verbosity=2)
