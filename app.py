"""Ứng dụng Web kiểm tra thể thức & kỹ thuật trình bày văn bản
theo Nghị định 30/2020/NĐ-CP và Hướng dẫn 05-HD/VPTW (27/5/2026).
"""

from __future__ import annotations

import io
import logging
import os
import sys
import threading
import webbrowser
from datetime import datetime
from logging.handlers import RotatingFileHandler
from typing import Dict, List
from uuid import uuid4

from flask import Flask, jsonify, render_template, request, send_file

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from checker.auto_fixer import fix_docx, fix_text
from checker.engine import check_docx, check_text
from checker.drafting import CATALOGS, DRAFT_FIELDS, REQUIRED_DETAILS, draft_docx
from checker.review import WordReview
from checker.models import CheckResult
from checker.report_export import export_excel, export_html, export_json
from checker.report_types import REPORT_TYPE_LABELS
from checker.rules_data import (
    COMPARISON_TABLE,
    HD05_STANDARD_ORGAN_ABBRS,
    HD05_TYPOGRAPHY_SPEC,
    ND30_TYPOGRAPHY_SPEC,
)
from checker.sample_generator import ensure_samples

SAMPLES_DIR = os.path.join(BASE_DIR, "samples")
SAMPLE_PATHS = ensure_samples(SAMPLES_DIR)

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 25 * 1024 * 1024  # 25 MB
_RUN_LOG = logging.getLogger("kiem_tra_van_ban.runtime")


@app.after_request
def log_operation(response):
    endpoint = request.endpoint
    if endpoint and (endpoint.startswith("api_") or endpoint in {"index", "drafting"}):
        operation = endpoint
        if endpoint == "drafting" and request.method == "POST":
            operation = "draft_check" if request.form.get("action") == "check" else "draft_download"
        _RUN_LOG.info("%s %s HTTP %s", request.method, operation, response.status_code)
    return response

# Lưu kết quả kiểm tra & dữ liệu gốc gần nhất trong bộ nhớ phiên để xuất báo cáo / tự động sửa lỗi
_LAST_RESULTS: Dict[str, List[CheckResult]] = {}
_LAST_SOURCES: Dict[str, List[Dict[str, object]]] = {}
_FIXED_FILES: Dict[str, Dict[str, object]] = {}
_WORD_REVIEWS = {}


def _counts(summary):
    counts = summary["counts"]
    return counts["ERROR"], counts["WARNING"]


def _store_results(session_id: str, results: List[CheckResult], sources: List[Dict[str, object]] | None = None) -> None:
    _LAST_RESULTS[session_id] = results
    if sources is not None:
        _LAST_SOURCES[session_id] = sources
    for index, result in enumerate(results, start=1):
        metadata = result.metadata
        _RUN_LOG.info(
            "check session=%s doc=%d system=%s kind=%r errors=%d warnings=%d",
            session_id, index, metadata.regulation, metadata.doc_kind, *_counts(result.summary),
        )
    # Giới hạn số phiên lưu trong RAM
    if len(_LAST_RESULTS) > 50:
        oldest_key = next(iter(_LAST_RESULTS))
        _LAST_RESULTS.pop(oldest_key, None)
        _LAST_SOURCES.pop(oldest_key, None)


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/soan-thao", methods=["GET", "POST"])
def drafting():
    values = request.form if request.method == "POST" else request.args
    mode = values.get("mode", "nd30")
    kind = values.get("kind", "Công văn")
    if mode not in CATALOGS or kind not in DRAFT_FIELDS:
        return "Hệ thể thức hoặc loại văn bản không hợp lệ.", 400

    error = None
    result = None
    if request.method == "POST":
        try:
            content = draft_docx(mode, kind, values)
        except ValueError as exc:
            error = str(exc)
        else:
            if values.get("action") == "check":
                result = check_docx(content, filename="du_thao.docx", mode=mode).to_dict()
            else:
                return send_file(io.BytesIO(content), as_attachment=True,
                                 download_name=f"Dự thảo {kind}.docx",
                                 mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document")

    return render_template(
        "drafting.html", mode=mode, kind=kind, values=values,
        catalog=CATALOGS[mode], draft_fields=DRAFT_FIELDS, required_details=REQUIRED_DETAILS,
        error=error, result=result,
    ), 400 if error else 200


@app.route("/api/reference", methods=["GET"])
def api_reference():
    return jsonify({
        "comparison": COMPARISON_TABLE,
        "nd30_typography": ND30_TYPOGRAPHY_SPEC,
        "hd05_typography": HD05_TYPOGRAPHY_SPEC,
        "nd30_doc_types": [{"name": k, "abbr": v or "Theo cơ quan và đơn vị soạn thảo"} for k, v in CATALOGS["nd30"].items()],
        "hd05_doc_types": [{"name": k, "abbr": v} for k, v in CATALOGS["hd05"].items()],
        "hd05_organs": [{"name": k, "abbr": v} for k, v in HD05_STANDARD_ORGAN_ABBRS.items()],
        "report_types": [{"key": k, "label": v} for k, v in REPORT_TYPE_LABELS.items()],
    })


@app.route("/api/check/files", methods=["POST"])
def api_check_files():
    mode = request.form.get("mode", "auto")
    report_type = request.form.get("report_type", "auto")
    files = request.files.getlist("files")
    if not files:
        return jsonify({"error": "Vui lòng chọn ít nhất một tệp .docx hoặc .txt."}), 400

    results: List[CheckResult] = []
    sources: List[Dict[str, object]] = []
    errors: List[str] = []

    for f in files:
        filename = f.filename or "tai_lieu.docx"
        ext = os.path.splitext(filename)[1].lower()
        data = f.read()
        try:
            if ext == ".docx":
                res = check_docx(data, filename=filename, mode=mode, report_type=report_type)
                results.append(res)
                sources.append({"type": "docx", "filename": filename, "data": data, "mode": mode, "report_type": report_type})
            elif ext in (".txt", ".md"):
                txt = data.decode("utf-8", errors="replace")
                res = check_text(txt, filename=filename, mode=mode, report_type=report_type)
                results.append(res)
                sources.append({"type": "text", "filename": filename, "data": txt, "mode": mode, "report_type": report_type})
            else:
                errors.append(f"{filename}: chưa hỗ trợ định dạng '{ext}'. Vui lòng dùng .docx hoặc .txt.")
        except Exception as exc:
            errors.append(f"{filename}: lỗi đọc tập tin ({exc}).")

    if not results:
        return jsonify({"error": " | ".join(errors) or "Không thể kiểm tra tệp đã gửi."}), 400

    session_id = uuid4().hex
    _store_results(session_id, results, sources)
    for index, source in enumerate(sources, start=1):
        data = source["data"] if source["type"] == "docx" else source["data"].encode("utf-8")
        for fix_id, item in reversed(_FIXED_FILES.copy().items()):
            if data == item["data"]:
                _RUN_LOG.info("reupload session=%s doc=%d parent_session=%s fix=%s",
                              session_id, index, item["session_id"], fix_id)
                break
    return jsonify({
        "session_id": session_id,
        "warnings": errors,
        "results": [r.to_dict() for r in results],
    })


@app.route("/api/check/text", methods=["POST"])
def api_check_text():
    payload = request.get_json(silent=True) or {}
    if not isinstance(payload, dict) or any(
        key in payload and not isinstance(payload[key], str)
        for key in ("text", "title", "mode", "report_type")
    ):
        return jsonify({"error": "Dữ liệu kiểm tra văn bản không hợp lệ."}), 400
    text = (payload.get("text") or "").strip()
    mode = payload.get("mode", "auto")
    report_type = payload.get("report_type", "auto")
    title = (payload.get("title") or "van_ban_dan_truc_tiep.txt").strip()
    if not text:
        return jsonify({"error": "Vui lòng dán nội dung văn bản cần kiểm tra."}), 400

    res = check_text(text, filename=title, mode=mode, report_type=report_type)
    session_id = uuid4().hex
    _store_results(session_id, [res], [{"type": "text", "filename": title, "data": text, "mode": mode, "report_type": report_type}])
    return jsonify({
        "session_id": session_id,
        "warnings": [],
        "results": [res.to_dict()],
    })


@app.route("/api/check/sample/<sample_key>", methods=["POST"])
def api_check_sample(sample_key: str):
    path = SAMPLE_PATHS.get(sample_key)
    if not path or not os.path.exists(path):
        return jsonify({"error": "Không tìm thấy tập tin mẫu."}), 404
    body = request.get_json(silent=True) or {}
    mode = body.get("mode", "auto")
    report_type = body.get("report_type", "auto")
    with open(path, "rb") as f:
        data = f.read()
    fname = os.path.basename(path)
    res = check_docx(data, filename=fname, mode=mode, report_type=report_type)
    session_id = uuid4().hex
    _store_results(session_id, [res], [{"type": "docx", "filename": fname, "data": data, "mode": mode, "report_type": report_type}])
    return jsonify({
        "session_id": session_id,
        "warnings": [],
        "results": [res.to_dict()],
    })


@app.route("/api/fix/<session_id>/<int:doc_index>", methods=["POST"])
def api_fix_document(session_id: str, doc_index: int):
    sources = _LAST_SOURCES.get(session_id)
    if not sources or doc_index < 0 or doc_index >= len(sources):
        return jsonify({"error": "Không tìm thấy dữ liệu gốc của văn bản, vui lòng tải lên và kiểm tra lại."}), 404

    payload = request.get_json(silent=True) or {}
    if not isinstance(payload, dict):
        return jsonify({"error": "Dữ liệu tự sửa không hợp lệ."}), 400
    groups = payload.get("groups")
    if isinstance(groups, list) and not groups:
        return jsonify({"error": "Vui lòng chọn ít nhất một nhóm lỗi để tự động chỉnh sửa."}), 400

    src = sources[doc_index]
    mode = payload.get("mode") or str(src.get("mode", "auto"))
    report_type = payload.get("report_type") or str(src.get("report_type", "auto"))
    filename = str(src["filename"])

    fix_id = uuid4().hex
    try:
        if src["type"] == "docx":
            fix_res = fix_docx(src["data"], filename=filename, mode=mode, groups=groups, report_type=report_type)
            fixed_item = {
                "filename": fix_res.fixed_filename,
                "data": fix_res.fixed_bytes,
                "mimetype": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            }
        else:
            fix_res = fix_text(str(src["data"]), filename=filename, mode=mode, groups=groups, report_type=report_type)
            fixed_item = {
                "filename": fix_res.fixed_filename,
                "data": (fix_res.fixed_text or "").encode("utf-8"),
                "mimetype": "text/plain; charset=utf-8",
            }
    except Exception as exc:
        return jsonify({"error": f"Lỗi khi tự động chỉnh sửa: {exc}"}), 500

    out = fix_res.to_dict()
    out["fix_id"] = fix_id
    out["download_url"] = f"/api/fix/download/{fix_id}"
    out["recheck_url"] = f"/api/fix/{fix_id}/recheck"
    out["session_id"] = session_id
    out["source_type"] = src["type"]
    if src["type"] == "docx" and payload.get("review") is True:
        review = WordReview(src["data"], fixed_item["data"])
        _WORD_REVIEWS[fix_id] = (
            review, fixed_item["filename"], session_id, doc_index,
            fix_res.regulation, report_type,
        )
        while len(_WORD_REVIEWS) > 10:
            _WORD_REVIEWS.pop(next(iter(_WORD_REVIEWS)), None)
        out.pop("download_url")
        out.pop("recheck_url")
        out["review_items"] = review.items
        out["review_url"] = f"/api/fix/{fix_id}/approve"
        _RUN_LOG.info("preview session=%s doc=%d review=%s choices=%d",
                      session_id, doc_index + 1, fix_id, len(review.items))
        return jsonify(out)
    _FIXED_FILES[fix_id] = dict(
        fixed_item, session_id=session_id, doc_index=doc_index,
        mode=fix_res.after_result["metadata"]["regulation"],
        report_type=report_type, source_type=src["type"],
    )
    while len(_FIXED_FILES) > 50:
        _FIXED_FILES.pop(next(iter(_FIXED_FILES)), None)
    _RUN_LOG.info("fix session=%s doc=%d fix=%s errors=%d->%d warnings=%d->%d changes=%d",
                  session_id, doc_index + 1, fix_id,
                  _counts(fix_res.before_summary)[0], _counts(fix_res.after_summary)[0],
                  _counts(fix_res.before_summary)[1], _counts(fix_res.after_summary)[1],
                  fix_res.total_changes)
    return jsonify(out)


@app.route("/api/fix/<review_id>/approve", methods=["POST"])
def api_approve_fixed(review_id: str):
    pending = _WORD_REVIEWS.get(review_id)
    if pending is None:
        return jsonify({"error": "Phiên duyệt đã hết. Vui lòng tạo lại đề xuất."}), 404
    review, filename, session_id, doc_index, mode, report_type = pending
    payload = request.get_json(silent=True)
    selected = payload.get("selected") if isinstance(payload, dict) else None
    if not isinstance(selected, list) or any(
        type(item) is not int or not 1 <= item <= len(review.items) for item in selected
    ):
        return jsonify({"error": "Danh sách thay đổi đã chọn không hợp lệ."}), 400
    approved = set(selected)
    data = review.export(approved)
    result = check_docx(data, filename=filename, mode=mode, report_type=report_type)
    fix_id = uuid4().hex
    _FIXED_FILES[fix_id] = dict(
        filename=filename, data=data, session_id=session_id, doc_index=doc_index,
        mode=mode, report_type=report_type, source_type="docx",
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )
    while len(_FIXED_FILES) > 50:
        _FIXED_FILES.pop(next(iter(_FIXED_FILES)), None)
    _RUN_LOG.info("approve session=%s doc=%d review=%s fix=%s selected=%d/%d errors=%d warnings=%d",
                  session_id, doc_index + 1, review_id, fix_id, len(approved), len(review.items),
                  *_counts(result.summary))
    return jsonify(fix_id=fix_id, download_url=f"/api/fix/download/{fix_id}",
                   recheck_url=f"/api/fix/{fix_id}/recheck",
                   after_summary=result.summary, after_result=result.to_dict(), selected_count=len(approved))


@app.route("/api/fix/<fix_id>/recheck", methods=["POST"])
def api_recheck_fixed(fix_id: str):
    item = _FIXED_FILES.get(fix_id)
    if not item:
        return jsonify({"error": "Bản đã sửa đã hết phiên. Vui lòng tải lại tệp để kiểm tra."}), 404
    kwargs = dict(filename=item["filename"], mode=item["mode"], report_type=item["report_type"])
    if item["source_type"] == "docx":
        result = check_docx(item["data"], **kwargs)
    else:
        result = check_text(item["data"].decode("utf-8"), **kwargs)
    _RUN_LOG.info("recheck session=%s doc=%d fix=%s errors=%d warnings=%d",
                  item["session_id"], item["doc_index"] + 1, fix_id, *_counts(result.summary))
    return jsonify(result.to_dict())


@app.route("/api/fix/download/<fix_id>", methods=["GET"])
def api_download_fixed(fix_id: str):
    item = _FIXED_FILES.get(fix_id)
    if not item or not item.get("data"):
        return jsonify({"error": "Tập tin đã sửa không còn trong phiên làm việc, vui lòng bấm sửa lại."}), 404
    _RUN_LOG.info("download session=%s doc=%d fix=%s", item["session_id"], item["doc_index"] + 1, fix_id)
    return send_file(
        io.BytesIO(item["data"]),  # type: ignore
        as_attachment=True,
        download_name=str(item["filename"]),
        mimetype=str(item["mimetype"]),
    )


@app.route("/api/sample/download/<sample_key>", methods=["GET"])
def api_download_sample(sample_key: str):
    path = SAMPLE_PATHS.get(sample_key)
    if not path or not os.path.exists(path):
        return jsonify({"error": "Không tìm thấy tập tin mẫu."}), 404
    return send_file(path, as_attachment=True, download_name=os.path.basename(path))


@app.route("/api/export/<fmt>/<session_id>", methods=["GET"])
def api_export(fmt: str, session_id: str):
    results = _LAST_RESULTS.get(session_id)
    if not results:
        return jsonify({"error": "Phiên kiểm tra đã hết hạn, vui lòng kiểm tra lại."}), 404

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    fmt_l = fmt.lower()
    if fmt_l == "xlsx":
        data = export_excel(results)
        return send_file(
            io.BytesIO(data),
            as_attachment=True,
            download_name=f"bao_cao_kiem_tra_{stamp}.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    if fmt_l == "html":
        data = export_html(results)
        return send_file(
            io.BytesIO(data),
            as_attachment=True,
            download_name=f"bao_cao_kiem_tra_{stamp}.html",
            mimetype="text/html; charset=utf-8",
        )
    if fmt_l == "json":
        data = export_json(results)
        return send_file(
            io.BytesIO(data),
            as_attachment=True,
            download_name=f"bao_cao_kiem_tra_{stamp}.json",
            mimetype="application/json; charset=utf-8",
        )
    return jsonify({"error": "Định dạng xuất không hợp lệ (chọn xlsx, html hoặc json)."}), 400


def main() -> None:
    port = int(os.environ.get("PORT", "5050"))
    host = "127.0.0.1"
    url = f"http://{host}:{port}"
    log_dir = os.path.join(BASE_DIR, "logs")
    try:
        os.makedirs(log_dir, exist_ok=True)
        handler = RotatingFileHandler(os.path.join(log_dir, "runtime.log"),
                                      maxBytes=1024 * 1024, backupCount=3, encoding="utf-8")
        handler.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
        _RUN_LOG.addHandler(handler)
        _RUN_LOG.setLevel(logging.INFO)
        _RUN_LOG.propagate = False
    except OSError as exc:
        print(f"Không tạo được nhật ký chạy: {exc}", file=sys.stderr)
    _RUN_LOG.info("Khởi động ứng dụng tại %s", url)
    print("=" * 64)
    print("  CHƯƠNG TRÌNH KIỂM TRA THỂ THỨC VĂN BẢN")
    print("  Căn cứ: Nghị định 30/2020/NĐ-CP & Hướng dẫn 05-HD/VPTW (2026)")
    print(f"  Đang chạy tại: {url}")
    print("  Nhấn Ctrl+C để dừng chương trình.")
    print("=" * 64)
    if os.environ.get("NO_BROWSER") != "1":
        threading.Timer(1.0, lambda: webbrowser.open(url)).start()
    try:
        app.run(host=host, port=port, debug=False)
    finally:
        _RUN_LOG.info("Phiên chạy ứng dụng kết thúc")


if __name__ == "__main__":
    main()
