"""Các mô hình dữ liệu kết quả kiểm tra văn bản."""

from __future__ import annotations

from dataclasses import dataclass, field, asdict
from enum import Enum
from typing import Any, Dict, List, Optional


class Severity(str, Enum):
    PASS = "PASS"        # Đạt
    INFO = "INFO"        # Lưu ý / Gợi ý
    WARNING = "WARNING"  # Cảnh báo (nên sửa / có ngoại lệ)
    ERROR = "ERROR"      # Lỗi thể thức / kỹ thuật bắt buộc


class Regulation(str, Enum):
    AUTO = "auto"
    ND30 = "nd30"   # Nghị định 30/2020/NĐ-CP
    HD05 = "hd05"   # Hướng dẫn 05-HD/VPTW (27/5/2026)


@dataclass
class Finding:
    code: str                   # Mã quy tắc, VD: ND30-MARGIN-TOP
    category: str               # Nhóm tiêu chí, VD: "Định lề trang"
    severity: Severity          # PASS / INFO / WARNING / ERROR
    title: str                  # Tiêu đề ngắn gọn
    message: str                # Giải thích chi tiết
    regulation_ref: str         # Trích dẫn điều khoản (VD: "NĐ 30/2020, PL I, I.3")
    expected: str = ""          # Giá trị mong đợi
    actual: str = ""            # Giá trị thực tế đo được
    location: str = ""          # Vị trí (VD: "Trang 1, đoạn 2", "Header")
    suggestion: str = ""        # Gợi ý cách sửa
    excerpt: str = ""           # Đoạn trích mẫu liên quan

    def to_dict(self) -> Dict[str, Any]:
        d = asdict(self)
        d["severity"] = self.severity.value
        return d


@dataclass
class ManualChecklistItem:
    group: str
    item: str
    regulation_ref: str
    note: str = ""

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


@dataclass
class DocumentMetadata:
    filename: str
    source_type: str                     # "docx" hoặc "text"
    regulation: str                      # "nd30" hoặc "hd05"
    regulation_name: str
    detected_automatically: bool = False
    detection_reason: str = ""
    doc_kind: str = "Không xác định"     # VD: "Công văn", "Quyết định", "Báo cáo"...
    report_type: str = ""                # VD: "bc_dinh_ky", "bc_so_ket_tong_ket", "bc_chinh_tri"...
    report_type_label: str = ""
    page_count_hint: Optional[int] = None
    paragraph_count: int = 0
    table_count: int = 0
    section_count: int = 0
    image_count: int = 0
    extracted_fields: Dict[str, Any] = field(default_factory=dict)

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


@dataclass
class CheckResult:
    metadata: DocumentMetadata
    findings: List[Finding] = field(default_factory=list)
    manual_checklist: List[ManualChecklistItem] = field(default_factory=list)
    summary: Dict[str, Any] = field(default_factory=dict)

    def compute_summary(self) -> Dict[str, Any]:
        counts = {
            "PASS": 0,
            "INFO": 0,
            "WARNING": 0,
            "ERROR": 0,
        }
        for f in self.findings:
            counts[f.severity.value] = counts.get(f.severity.value, 0) + 1

        # Điểm tuân thủ chỉ tính trên các mục kiểm tra đạt / cảnh báo / lỗi
        weighted_total = counts["PASS"] + counts["WARNING"] + counts["ERROR"]
        if weighted_total > 0:
            score_raw = (counts["PASS"] + 0.5 * counts["WARNING"]) / weighted_total * 100
        else:
            score_raw = 0.0
        score = round(score_raw, 1)

        if counts["ERROR"] == 0 and counts["WARNING"] == 0:
            grade = "Đạt chuẩn"
        elif counts["ERROR"] == 0 and counts["WARNING"] <= 3:
            grade = "Cơ bản đạt (có lưu ý)"
        elif counts["ERROR"] <= 3:
            grade = "Cần chỉnh sửa"
        else:
            grade = "Chưa đạt"

        # Tổng hợp theo nhóm category
        by_category: Dict[str, Dict[str, int]] = {}
        for f in self.findings:
            cat = by_category.setdefault(
                f.category,
                {"PASS": 0, "INFO": 0, "WARNING": 0, "ERROR": 0},
            )
            cat[f.severity.value] += 1

        self.summary = {
            "total_checks": len(self.findings),
            "counts": counts,
            "score": score,
            "grade": grade,
            "by_category": by_category,
        }
        return self.summary

    def to_dict(self) -> Dict[str, Any]:
        if not self.summary:
            self.compute_summary()
        return {
            "metadata": self.metadata.to_dict(),
            "summary": self.summary,
            "findings": [f.to_dict() for f in self.findings],
            "manual_checklist": [m.to_dict() for m in self.manual_checklist],
        }
