"""Sổ quản lý văn bản đến/đi, lưu cục bộ bằng SQLite."""
from contextlib import closing
from datetime import datetime
from pathlib import Path
import shutil
import sqlite3
from uuid import uuid4

from openpyxl import Workbook

FIELDS = (("direction", "Loại sổ"), ("symbol", "Số, ký hiệu"), ("issued", "Ngày văn bản"),
          ("organ", "Cơ quan gửi/nhận"), ("subject", "Trích yếu"), ("status", "Trạng thái"))
DIRECTIONS = ("Văn bản đến", "Văn bản đi")
STATUSES = ("Chờ xử lý", "Đang xử lý", "Hoàn thành")
KEYS = [key for key, _ in FIELDS]


class Records:
    def __init__(self, folder):
        self.folder = Path(folder)

    def _db(self):
        self.folder.mkdir(parents=True, exist_ok=True)
        db = sqlite3.connect(self.folder / "van_ban.db")
        db.row_factory = sqlite3.Row
        db.execute("CREATE TABLE IF NOT EXISTS docs (id INTEGER PRIMARY KEY, "
                   + ", ".join(f"{k} TEXT NOT NULL" for k in KEYS) + ", file TEXT NOT NULL DEFAULT '')")
        return closing(db)

    def path(self, name):
        return self.folder / "tep" / name if name else None

    def get(self, record_id):
        with self._db() as db:
            row = db.execute("SELECT * FROM docs WHERE id=?", (record_id,)).fetchone()
        return dict(row) if row else None

    def save(self, values, record_id=None, attach=None):
        data = {k: str(values.get(k, "")).strip() for k in KEYS}
        if not data["subject"]:
            raise ValueError("Vui lòng nhập trích yếu.")
        if data["issued"]:
            try:
                datetime.strptime(data["issued"], "%d/%m/%Y")
            except ValueError:
                raise ValueError("Ngày văn bản phải có dạng ngày/tháng/năm, ví dụ 05/01/2027.") from None
        old = self.get(record_id) if record_id else None
        data["file"] = old["file"] if old else ""
        if attach:
            source = Path(attach)
            data["file"] = f"{uuid4().hex[:8]}_{source.name}"
            self.path(data["file"]).parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(source, self.path(data["file"]))
        columns = list(data)
        with self._db() as db, db:
            if record_id:
                db.execute(f"UPDATE docs SET {', '.join(c + '=?' for c in columns)} WHERE id=?",
                           (*data.values(), record_id))
            else:
                record_id = db.execute(f"INSERT INTO docs ({', '.join(columns)}) VALUES "
                                       f"({', '.join('?' * len(columns))})", tuple(data.values())).lastrowid
        if attach and old and old["file"]:
            self.path(old["file"]).unlink(missing_ok=True)
        return record_id

    def search(self, text="", direction="", status=""):
        with self._db() as db:
            rows = [dict(r) for r in db.execute("SELECT * FROM docs ORDER BY id DESC")]
        needle = text.strip().casefold()
        return [r for r in rows
                if (not direction or r["direction"] == direction) and (not status or r["status"] == status)
                and needle in " ".join(r[k] for k in KEYS).casefold()]

    def delete(self, record_id):
        old = self.get(record_id)
        with self._db() as db, db:
            db.execute("DELETE FROM docs WHERE id=?", (record_id,))
        if old and old["file"]:
            self.path(old["file"]).unlink(missing_ok=True)

    def export(self, target, rows):
        book = Workbook()
        sheet = book.active
        sheet.title = "Sổ văn bản"
        sheet.append([label for _, label in FIELDS])
        for row in rows:
            sheet.append([row[k] for k in KEYS])
            for cell in sheet[sheet.max_row]:
                cell.data_type = "s"  # không để nội dung bắt đầu bằng "=" thành công thức
        for letter, width in zip("ABCDEF", (16, 20, 16, 30, 60, 16)):
            sheet.column_dimensions[letter].width = width
        book.save(target)
