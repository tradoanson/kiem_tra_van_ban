"""Bộ kiểm tra thể thức và kỹ thuật trình bày văn bản theo NĐ 30/2020/NĐ-CP và HD 05-HD/VPTW (2026)."""

from .engine import check_docx, check_text, check_file

__all__ = ["check_docx", "check_text", "check_file"]
