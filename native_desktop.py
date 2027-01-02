"""Native Windows interface for the shared document tools."""

from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass
from difflib import SequenceMatcher
from io import BytesIO
import logging
from logging.handlers import RotatingFileHandler
import os
from pathlib import Path
import sys
from tempfile import NamedTemporaryFile, TemporaryDirectory
from uuid import uuid4
from zipfile import ZipFile

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from checker.auto_fixer import fix_docx, fix_text
from checker.drafting import CATALOGS, DRAFT_FIELDS, REQUIRED_DETAILS, draft_docx
from checker.engine import check_docx, check_text
from checker.models import CheckResult
from checker.report_export import export_excel, export_html, export_json
from checker.report_types import REPORT_TYPE_LABELS
from checker.review import WordReview
from checker.rules_data import COMPARISON_TABLE
from records import DIRECTIONS, FIELDS, STATUSES, Records


APP = "Kiểm tra và soạn thảo văn bản"
DESIGN_CREDIT = "Design by Trà Sơn"
COPYRIGHT = "Copyright © Trà Sơn, 2027"
SPLASH_MS = 1800
ROOT = Path(__file__).resolve().parent
DATA = Path(os.environ.get("LOCALAPPDATA", Path.home() / "AppData" / "Local")) / "KiemTraVanBan"
LOG = logging.getLogger("kiem_tra_van_ban.native")
NAVY = "#102f25"
BLUE = "#25634a"
BG = "#eff3f0"
INK = "#13243d"
MUTED = "#445972"
WHITE = "#ffffff"
LINE = "#d4dfed"
SYSTEMS = {"Tự động nhận diện": "auto", "Hành chính · NĐ 30": "nd30", "Văn bản Đảng · HD 05": "hd05"}
REPORTS = {label: key for key, label in REPORT_TYPE_LABELS.items()}
LEVELS = {"ERROR": "Lỗi", "WARNING": "Cảnh báo", "INFO": "Lưu ý", "PASS": "Đạt"}
GROUPS = {"page": "Khổ, lề và số trang", "font": "Phông và màu chữ", "header": "Phần đầu văn bản",
          "body": "Trích yếu và nội dung", "report": "Bố cục báo cáo", "recipient": "Nơi nhận và chữ ký",
          "language": "Viết hoa, dấu câu và khoảng trắng"}


@dataclass
class Document:
    name: str
    content: bytes | str
    mode: str
    report: str
    result: CheckResult
    source: Path | None = None


def analyze(name, content, mode, report="auto", source=None):
    checker = check_docx if isinstance(content, bytes) else check_text
    result = checker(content, filename=name, mode=mode, report_type=report)
    return Document(name, content, mode, report, result, source)


def error_counts(doc):
    counts = doc.result.summary["counts"]
    return counts["ERROR"], counts["WARNING"]


class TextReview:
    def __init__(self, original, proposed):
        before, after = original.splitlines(keepends=True), proposed.splitlines(keepends=True)
        self.items = []
        self.parts = []
        for op, i, j, k, l in SequenceMatcher(None, before, after, autojunk=False).get_opcodes():
            old, new = "".join(before[i:j]), "".join(after[k:l])
            item_id = 0 if op == "equal" else len(self.items) + 1
            if item_id:
                self.items.append(dict(id=item_id, label="Chỉnh nội dung văn bản",
                                       location=f"Dòng {i + 1}", before=old, after=new))
            self.parts.append((item_id, old, new))

    def export(self, selected):
        return "".join(new if item_id in selected else old for item_id, old, new in self.parts)


def propose(doc, groups):
    is_word = isinstance(doc.content, bytes)
    fixer = fix_docx if is_word else fix_text
    result = fixer(doc.content, filename=doc.name, mode=doc.mode, groups=groups, report_type=doc.report)
    review = (WordReview(doc.content, result.fixed_bytes) if is_word
              else TextReview(doc.content, result.fixed_text))
    return review, result.fixed_filename


def configure_log():
    folder = DATA / "logs"
    folder.mkdir(parents=True, exist_ok=True)
    handler = RotatingFileHandler(folder / "runtime.log", maxBytes=1024 * 1024, backupCount=3, encoding="utf-8")
    handler.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
    LOG.addHandler(handler)
    LOG.setLevel(logging.INFO)


def save_bytes(path, data):
    temporary = None
    try:
        with NamedTemporaryFile(dir=path.parent, suffix=".tmp", delete=False) as handle:
            temporary = Path(handle.name)
            handle.write(data)
        os.replace(temporary, path)
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)


def text_area(parent, height=6, editable=True):
    shell = ttk.Frame(parent, style="Panel.TFrame")
    area = tk.Text(shell, height=height, wrap="word", font=("Segoe UI", 10), foreground=INK,
                   background=WHITE, relief="flat", highlightthickness=1, highlightbackground=LINE,
                   padx=10, pady=8, undo=editable)
    scroll = ttk.Scrollbar(shell, orient="vertical", command=area.yview)
    area.configure(yscrollcommand=scroll.set)
    scroll.pack(side="right", fill="y")
    area.pack(side="left", fill="both", expand=True)
    if not editable:
        area.configure(state="disabled")
    return shell, area


def show_text(area, content):
    area.configure(state="normal")
    area.delete("1.0", "end")
    area.insert("1.0", content)
    area.configure(state="disabled")


def table(parent, columns, height=8):
    wrapper = ttk.Frame(parent, style="Panel.TFrame")
    widget = ttk.Treeview(wrapper, columns=[c[0] for c in columns], show="headings", height=height)
    for key, caption, width, stretch in columns:
        widget.heading(key, text=caption, anchor="w")
        widget.column(key, width=width, minwidth=min(45, width), stretch=stretch, anchor="w")
    scroll = ttk.Scrollbar(wrapper, orient="vertical", command=widget.yview)
    widget.configure(yscrollcommand=scroll.set)
    scroll.pack(side="right", fill="y")
    widget.pack(side="left", fill="both", expand=True)
    return wrapper, widget


class Desktop:
    def __init__(self, root):
        self.root = root
        root.title(APP)
        root.configure(background=BG)
        root.minsize(950, 610)
        width = min(1320, root.winfo_screenwidth() - 40)
        height = min(890, root.winfo_screenheight() - 90)
        root.geometry(f"{max(950, width)}x{max(610, height)}")
        self.worker = ThreadPoolExecutor(max_workers=1)
        self.pending = None
        self.docs = []
        self.active = 0
        self.visible_findings = []
        self.session_id = None
        self.status = tk.StringVar(value="Sẵn sàng")
        self.sections = {}
        self.nav = {}
        self.logo = tk.PhotoImage(master=root, file=str(ROOT / "assets" / "logo_header.png"))
        root.iconphoto(True, self.logo)
        self.setup_style()
        self.build_shell()
        self.build_check()
        self.build_draft()
        self.build_reference()
        self.build_manage()
        self.select_page("check")
        root.bind("<Control-o>", lambda _event: self.open_files())
        root.protocol("WM_DELETE_WINDOW", self.close)

    def setup_style(self):
        style = ttk.Style(self.root)
        style.theme_use("clam")
        style.configure(".", font=("Segoe UI", 10), background=BG, foreground=INK)
        style.configure("TFrame", background=BG)
        style.configure("Panel.TFrame", background=WHITE)
        style.configure("Panel.TLabel", background=WHITE, foreground=INK)
        style.configure("Panel.TCheckbutton", background=WHITE, foreground=INK)
        style.configure("Muted.TLabel", foreground=MUTED)
        style.configure("Page.TLabel", font=("Segoe UI Semibold", 23), foreground=INK)
        style.configure("Title.TLabel", font=("Segoe UI Semibold", 12), background=WHITE)
        style.configure("TButton", padding=(12, 7), background=WHITE, bordercolor=LINE)
        style.map("TButton", background=[("active", "#e0ebfc")])
        style.configure("Primary.TButton", background=BLUE, foreground=WHITE, bordercolor=BLUE)
        style.map("Primary.TButton", background=[("disabled", "#7694bc"), ("active", "#1b4a37")],
                  foreground=[("disabled", WHITE)])
        style.configure("TCombobox", padding=5, fieldbackground=WHITE)
        style.configure("TEntry", padding=5, fieldbackground=WHITE)
        style.configure("Treeview", background=WHITE, fieldbackground=WHITE, rowheight=29, bordercolor=LINE)
        style.configure("Treeview.Heading", font=("Segoe UI Semibold", 10), background="#e6edf7", padding=6)
        style.map("Treeview", background=[("selected", "#dce8ff")], foreground=[("selected", INK)])

    def build_shell(self):
        # Xếp đầu và chân cửa sổ trước để không bị che khi cửa sổ thu nhỏ.
        header = tk.Frame(self.root, bg=WHITE, highlightthickness=1, highlightbackground=LINE)
        header.pack(fill="x", side="top")
        self.emblem = tk.PhotoImage(master=self.root, file=str(ROOT / "assets" / "emblem.png"))
        tk.Label(header, image=self.emblem, bg=WHITE, bd=0).pack(side="left", padx=(18, 14), pady=4)
        titles = tk.Frame(header, bg=WHITE)
        titles.pack(side="left")
        for text, color, size in (("CÔNG AN THÀNH PHỐ HỒ CHÍ MINH", MUTED, 11),
                                  ("CÔNG AN PHƯỜNG ĐÔNG HƯNG THUẬN", INK, 15)):
            tk.Label(titles, text=text, bg=WHITE, fg=color, font=("Segoe UI Semibold", size)).pack(anchor="w")
        self.credit_label = tk.Label(titles, text=DESIGN_CREDIT, bg=WHITE, fg=BLUE,
                                     font=("Segoe UI Semibold", 10))
        self.credit_label.pack(anchor="w")
        self.logo_label = tk.Label(header, image=self.logo, bg=WHITE, bd=0)
        self.logo_label.pack(side="right", padx=16, pady=4)
        tk.Frame(self.root, bg="#d9b662", height=3).pack(fill="x", side="top")
        footer = ttk.Frame(self.root, padding=(12, 5))
        footer.pack(fill="x", side="bottom")
        main = ttk.Frame(self.root)
        main.pack(fill="both", expand=True)
        rail = tk.Frame(main, bg=NAVY, width=208)
        rail.pack(side="left", fill="y")
        rail.pack_propagate(False)
        tk.Label(rail, text="VĂN BẢN", bg=NAVY, fg=WHITE, font=("Segoe UI Semibold", 15),
                 anchor="w").pack(fill="x", padx=20, pady=(24, 2))
        tk.Label(rail, text="Kiểm tra và soạn thảo", bg=NAVY, fg="#c5d9cf", anchor="w",
                 font=("Segoe UI", 10)).pack(fill="x", padx=20, pady=(0, 24))
        for key, label in (("check", "Kiểm tra văn bản"), ("draft", "Soạn dự thảo"), ("reference", "Tra cứu thể thức"),
                           ("manage", "Quản lý văn bản")):
            button = tk.Button(rail, text=label, command=lambda key=key: self.select_page(key),
                               bg=NAVY, fg=WHITE, activebackground="#2d5e4b", activeforeground=WHITE,
                               bd=0, anchor="w", padx=12, pady=11, font=("Segoe UI Semibold", 10))
            button.pack(fill="x", padx=10, pady=2)
            self.nav[key] = button
        tk.Button(rail, text="Mở thư mục nhật ký", command=self.open_logs, bg=NAVY, fg="#c5d9cf",
                  activebackground="#2d5e4b", activeforeground=WHITE, bd=0, anchor="w",
                  font=("Segoe UI", 10)).pack(side="bottom", fill="x", padx=20, pady=16)
        self.canvas = ttk.Frame(main, padding=(22, 16, 22, 8))
        self.canvas.pack(side="left", fill="both", expand=True)
        self.copyright_label = ttk.Label(footer, text=COPYRIGHT, style="Muted.TLabel")
        self.copyright_label.pack(side="right", padx=(12, 0))
        ttk.Label(footer, textvariable=self.status, style="Muted.TLabel").pack(side="left")
        self.progress = ttk.Progressbar(footer, mode="indeterminate", length=130)

    def page(self, key, title, subtitle):
        page = ttk.Frame(self.canvas)
        self.sections[key] = page
        ttk.Label(page, text=title, style="Page.TLabel").pack(anchor="w")
        ttk.Label(page, text=subtitle, style="Muted.TLabel").pack(anchor="w", pady=(2, 14))
        return page

    def select_page(self, key):
        for page in self.sections.values():
            page.pack_forget()
        self.sections[key].pack(fill="both", expand=True)
        for section, button in self.nav.items():
            button.configure(bg="#2d5e4b" if key == section else NAVY)

    def close(self):
        if self.pending is not None:
            messagebox.showinfo(APP, "Ứng dụng đang xử lý tài liệu. Vui lòng đợi thao tác hoàn tất.")
            return
        self.worker.shutdown(wait=False, cancel_futures=True)
        LOG.info("Đóng ứng dụng")
        self.root.destroy()

    def open_logs(self):
        folder = DATA / "logs"
        try:
            folder.mkdir(parents=True, exist_ok=True)
            os.startfile(folder)
        except OSError as exc:
            messagebox.showerror(APP, f"Không mở được thư mục nhật ký.\n{exc}")

    def work(self, label, task, completed):
        if self.pending is not None:
            return False
        self.status.set(label)
        self.progress.pack(side="right")
        self.progress.start(10)
        future = self.worker.submit(task)
        self.pending = future

        def poll():
            if not future.done():
                self.root.after(60, poll)
                return
            self.pending = None
            self.progress.stop()
            self.progress.pack_forget()
            self.status.set("Sẵn sàng")
            try:
                completed(future.result())
            except Exception as exc:
                LOG.error("Thao tác thất bại: %s", type(exc).__name__)
                messagebox.showerror(APP, str(exc) or type(exc).__name__)
        self.root.after(60, poll)
        return True

    def build_check(self):
        page = self.page("check", "Kiểm tra văn bản", "Mở một hoặc nhiều tài liệu, xem từng cảnh báo và duyệt thay đổi trước khi lưu.")
        controls = ttk.Frame(page, padding=12, style="Panel.TFrame")
        controls.pack(fill="x")
        ttk.Button(controls, text="Mở tệp…", command=self.open_files, style="Primary.TButton").pack(side="left")
        ttk.Button(controls, text="Dán nội dung…", command=self.paste_text).pack(side="left", padx=7)
        ttk.Button(controls, text="Mẫu kiểm thử", command=self.load_sample).pack(side="left")
        self.mode = tk.StringVar(value=next(iter(SYSTEMS)))
        ttk.Combobox(controls, textvariable=self.mode, values=list(SYSTEMS), width=22,
                     state="readonly").pack(side="right")
        ttk.Label(controls, text="Thể thức", style="Panel.TLabel").pack(side="right", padx=8)
        selector = ttk.Frame(page)
        selector.pack(fill="x", pady=(9, 6))
        self.report = tk.StringVar(value=next(iter(REPORTS)))
        ttk.Combobox(selector, textvariable=self.report, values=list(REPORTS), state="readonly",
                     width=32).pack(side="right")
        ttk.Label(selector, text="Loại báo cáo").pack(side="right", padx=(6, 8))
        self.doc_picker = ttk.Combobox(selector, state="disabled")
        self.doc_picker.pack(side="left", fill="x", expand=True)
        self.doc_picker.bind("<<ComboboxSelected>>", self.select_doc)
        stats = ttk.Frame(page, padding=(12, 9), style="Panel.TFrame")
        stats.pack(fill="x")
        self.heading = tk.StringVar(value="Chưa mở tài liệu")
        ttk.Label(stats, textvariable=self.heading, style="Title.TLabel").pack(side="left")
        self.counters = tk.StringVar(value="—")
        ttk.Label(stats, textvariable=self.counters, style="Panel.TLabel").pack(side="right")
        actions = ttk.Frame(page)
        actions.pack(fill="x", pady=8)
        self.fix_button = ttk.Button(actions, text="Duyệt chỉnh sửa…", command=self.start_review, state="disabled")
        self.fix_button.pack(side="left")
        self.report_button = ttk.Button(actions, text="Xuất kết quả…", command=self.export_result, state="disabled")
        self.report_button.pack(side="left", padx=7)
        self.filter = ttk.Combobox(actions, state="readonly", width=15,
                                   values=("Lỗi & cảnh báo", "Tất cả", *LEVELS.values()))
        self.filter.current(0)
        self.filter.pack(side="right")
        self.filter.bind("<<ComboboxSelected>>", lambda _event: self.fill_findings())
        ttk.Label(actions, text="Hiển thị").pack(side="right", padx=8)
        # Khung chi tiết được xếp từ đáy trước, danh sách co lại khi cửa sổ thấp.
        detail, self.detail = text_area(page, height=3, editable=False)
        detail.pack(side="bottom", fill="x")
        ttk.Label(page, text="Chi tiết và căn cứ").pack(side="bottom", anchor="w", pady=(8, 3))
        show_text(self.detail, "Chọn một mục trong danh sách để xem chi tiết.")
        wrapper, self.findings = table(page, (("level", "Mức độ", 100, False), ("rule", "Nội dung", 390, True),
                                                ("location", "Vị trí", 140, True)), height=7)
        wrapper.pack(fill="both", expand=True)
        self.center = tk.PhotoImage(master=self.root, file=str(ROOT / "assets" / "logo_center.png"))
        self.watermark = tk.Label(wrapper, image=self.center, bg=WHITE, bd=0)
        self.watermark.place(relx=.5, rely=.55, anchor="center")
        self.findings.tag_configure("ERROR", foreground="#a51e38")
        self.findings.tag_configure("WARNING", foreground="#875406")
        self.findings.bind("<<TreeviewSelect>>", self.show_finding)

    def build_manage(self):
        page = self.page("manage", "Quản lý văn bản", "Sổ văn bản đến và đi, lưu ngay trên máy này.")
        self.records = Records(DATA / "so_van_ban")
        bar = ttk.Frame(page)
        bar.pack(fill="x", pady=(0, 8))
        self.query = tk.StringVar()
        ttk.Label(bar, text="Tìm").pack(side="left", padx=(0, 6))
        ttk.Entry(bar, textvariable=self.query).pack(side="left", fill="x", expand=True)
        self.query.trace_add("write", lambda *_: self.fill_records())
        self.filters = []
        for values in (("Mọi loại sổ", *DIRECTIONS), ("Mọi trạng thái", *STATUSES)):
            box = ttk.Combobox(bar, values=values, state="readonly", width=15)
            box.current(0)
            box.pack(side="left", padx=(8, 0))
            box.bind("<<ComboboxSelected>>", lambda _event: self.fill_records())
            self.filters.append(box)
        actions = ttk.Frame(page)
        actions.pack(side="bottom", fill="x", pady=(8, 0))
        for label, command in (("Thêm…", self.edit_record), ("Sửa…", lambda: self.with_record(self.edit_record)),
                               ("Mở tệp", lambda: self.with_record(self.open_record)),
                               ("Kiểm tra thể thức", lambda: self.with_record(self.check_record)),
                               ("Xóa", lambda: self.with_record(self.delete_record)),
                               ("Xuất Excel…", self.export_records)):
            ttk.Button(actions, text=label, command=command).pack(side="left", padx=(0, 6))
        wrapper, self.record_table = table(page, tuple(
            (key, label, 260 if key == "subject" else 110, key in ("subject", "organ")) for key, label in FIELDS))
        wrapper.pack(fill="both", expand=True)
        self.record_table.bind("<Double-1>", lambda _event: self.with_record(self.edit_record))
        self.fill_records()

    def filtered_records(self):
        direction, status = (box.get() if box.current() > 0 else "" for box in self.filters)
        return self.records.search(self.query.get(), direction, status)

    def fill_records(self):
        self.record_table.delete(*self.record_table.get_children())
        try:
            for row in self.filtered_records():
                self.record_table.insert("", "end", iid=str(row["id"]), values=[row[k] for k, _ in FIELDS])
        except Exception as exc:
            LOG.error("Không đọc được sổ văn bản: %s", type(exc).__name__)
            self.status.set("Không đọc được sổ văn bản")

    def with_record(self, action):
        chosen = self.record_table.selection()
        if not chosen:
            messagebox.showinfo(APP, "Hãy chọn một văn bản trong danh sách.")
            return
        action(int(chosen[0]))

    def edit_record(self, record_id=None):
        old = self.records.get(record_id) if record_id else {"direction": DIRECTIONS[0], "status": STATUSES[0]}
        dialog = tk.Toplevel(self.root)
        dialog.title("Thông tin văn bản")
        dialog.transient(self.root)
        frame = ttk.Frame(dialog, padding=16)
        frame.pack(fill="both", expand=True)
        choices = {"direction": DIRECTIONS, "status": STATUSES}
        inputs, attach = {}, tk.StringVar()
        for row, (key, label) in enumerate(FIELDS):
            ttk.Label(frame, text=label).grid(row=row, column=0, sticky="w", pady=4, padx=(0, 10))
            value = tk.StringVar(value=old.get(key, ""))
            widget = (ttk.Combobox(frame, textvariable=value, values=choices[key], state="readonly")
                      if key in choices else ttk.Entry(frame, textvariable=value))
            widget.grid(row=row, column=1, sticky="ew", pady=4)
            inputs[key] = value
        frame.columnconfigure(1, minsize=380, weight=1)

        def pick():
            path = filedialog.askopenfilename(parent=dialog, title="Chọn tệp đính kèm", filetypes=[
                ("Văn bản", "*.docx *.doc *.pdf *.txt"), ("Tất cả", "*.*")])
            if path:
                attach.set(path)

        def save():
            try:
                self.records.save({k: v.get() for k, v in inputs.items()}, record_id, attach.get())
            except Exception as exc:
                messagebox.showerror(APP, str(exc), parent=dialog)
                return
            dialog.destroy()
            self.fill_records()
        ttk.Button(frame, text="Đính kèm tệp…", command=pick).grid(row=len(FIELDS), column=0, sticky="w", pady=6)
        ttk.Label(frame, textvariable=attach, wraplength=380).grid(row=len(FIELDS), column=1, sticky="w")
        ttk.Button(frame, text="Lưu", command=save, style="Primary.TButton").grid(
            row=len(FIELDS) + 1, column=1, sticky="e", pady=(8, 0))

    def record_file(self, record_id):
        path = self.records.path(self.records.get(record_id)["file"])
        if path is None or not path.exists():
            messagebox.showinfo(APP, "Văn bản này chưa có tệp đính kèm.")
            return None
        return path

    def open_record(self, record_id):
        path = self.record_file(record_id)
        if path:
            try:
                os.startfile(path)
            except OSError as exc:
                messagebox.showerror(APP, f"Không mở được tệp.\n{exc}")

    def check_record(self, record_id):
        path = self.record_file(record_id)
        if path:
            self.select_page("check")
            self.check_paths([path])

    def delete_record(self, record_id):
        if messagebox.askyesno(APP, "Xóa văn bản này và bản sao tệp đính kèm?"):
            self.records.delete(record_id)
            self.fill_records()

    def export_records(self):
        target = filedialog.asksaveasfilename(parent=self.root, defaultextension=".xlsx",
                                              initialfile="so_van_ban.xlsx", filetypes=[("Excel", "*.xlsx")])
        if target:
            try:
                self.records.export(target, self.filtered_records())
            except OSError as exc:
                messagebox.showerror(APP, f"Không lưu được tệp Excel.\n{exc}")

    def open_files(self):
        if self.pending is not None:
            return
        paths = filedialog.askopenfilenames(parent=self.root, title="Chọn tài liệu",
                                            filetypes=[("Văn bản hỗ trợ", "*.docx *.txt *.md"), ("Tất cả", "*.*")])
        if paths:
            self.check_paths(paths)

    def check_paths(self, paths):
        mode, report = SYSTEMS[self.mode.get()], REPORTS[self.report.get()]

        def task():
            docs, failed = [], []
            for item in paths:
                path = Path(item)
                try:
                    if path.suffix.lower() not in {".docx", ".txt", ".md"}:
                        raise ValueError("Chỉ hỗ trợ DOCX, TXT và Markdown.")
                    data = path.read_bytes() if path.suffix.lower() == ".docx" else path.read_text(encoding="utf-8-sig")
                    docs.append(analyze(path.name, data, mode, report, path))
                except Exception as exc:
                    failed.append(f"{path.name}: {exc}")
            return docs, failed

        def completed(result):
            docs, failed = result
            if docs:
                self.display_documents(docs)
            if failed:
                messagebox.showwarning(APP, "Tệp chưa kiểm tra được:\n" + "\n".join(failed))
        self.work("Đang kiểm tra tài liệu…", task, completed)

    def load_sample(self):
        path = ROOT / "samples" / "mau_co_loi_de_test.docx"
        self.check_paths([path])

    def paste_text(self):
        dialog = tk.Toplevel(self.root)
        dialog.title("Kiểm tra nội dung văn bản")
        dialog.transient(self.root)
        dialog.geometry("700x440")
        frame = ttk.Frame(dialog, padding=16)
        frame.pack(fill="both", expand=True)
        area, entry = text_area(frame, 12)
        area.pack(fill="both", expand=True, pady=(0, 12))
        entry.focus_set()

        def check():
            data = entry.get("1.0", "end-1c").strip()
            if not data:
                return
            mode, report = SYSTEMS[self.mode.get()], REPORTS[self.report.get()]
            if self.work("Đang kiểm tra nội dung…", lambda: analyze("Văn bản dán.txt", data, mode, report),
                         lambda doc: self.display_documents([doc])):
                dialog.destroy()
        ttk.Button(frame, text="Kiểm tra", command=check, style="Primary.TButton").pack(side="right")

    def display_documents(self, docs):
        self.watermark.place_forget()
        self.docs = docs
        self.session_id = uuid4().hex
        self.doc_picker.configure(state="readonly", values=[f"{i}. {doc.name}" for i, doc in enumerate(docs, 1)])
        self.doc_picker.current(0)
        for i, doc in enumerate(docs, 1):
            LOG.info("check session=%s doc=%d system=%s kind=%r errors=%d warnings=%d",
                     self.session_id, i, doc.result.metadata.regulation, doc.result.metadata.doc_kind, *error_counts(doc))
        self.select_page("check")
        self.select_doc()

    def select_doc(self, _event=None):
        self.active = self.doc_picker.current()
        if not self.docs or self.active < 0:
            return
        doc = self.docs[self.active]
        metadata = doc.result.metadata
        label = next((label for label, code in SYSTEMS.items() if code == metadata.regulation), metadata.regulation)
        self.heading.set(f"{metadata.doc_kind}  ·  {label}")
        errors, warnings = error_counts(doc)
        self.counters.set(f"{errors} lỗi    {warnings} cảnh báo    {doc.result.summary['score']:g}%")
        for button in (self.fix_button, self.report_button):
            button.configure(state="normal")
        self.fill_findings()

    def fill_findings(self):
        self.findings.delete(*self.findings.get_children())
        self.visible_findings = []
        if not self.docs or self.active < 0:
            return
        choice = self.filter.get()
        for finding in self.docs[self.active].result.findings:
            severity = finding.severity.value
            if (choice == "Lỗi & cảnh báo" and severity not in {"ERROR", "WARNING"}) or (
                choice not in {"Tất cả", "Lỗi & cảnh báo"} and choice != LEVELS[severity]
            ):
                continue
            self.findings.insert("", "end", iid=str(len(self.visible_findings)),
                                 values=(LEVELS[severity], finding.title, finding.location), tags=(severity,))
            self.visible_findings.append(finding)
        if self.visible_findings:
            self.findings.selection_set("0")
            self.show_finding()
        else:
            show_text(self.detail, "Không có mục nào trong bộ lọc hiện tại.")

    def show_finding(self, _event=None):
        selected = self.findings.selection()
        if selected and int(selected[0]) < len(self.visible_findings):
            finding = self.visible_findings[int(selected[0])]
            fields = (("Vị trí", finding.location), ("Căn cứ", finding.regulation_ref),
                      ("Thể thức cần có", finding.expected), ("Gợi ý", finding.suggestion),
                      ("Trích đoạn", finding.excerpt))
            show_text(self.detail, "\n".join([finding.message] + [f"{k}: {v}" for k, v in fields if v]))

    def export_result(self):
        if not self.docs:
            return
        path = filedialog.asksaveasfilename(parent=self.root, defaultextension=".xlsx",
                initialfile="ket_qua_kiem_tra.xlsx", filetypes=[("Excel", "*.xlsx"), ("JSON", "*.json"), ("HTML", "*.html")])
        if not path:
            return
        destination = Path(path)
        exporter = {".xlsx": export_excel, ".json": export_json, ".html": export_html}.get(destination.suffix.lower())
        if not exporter:
            messagebox.showerror(APP, "Chọn định dạng XLSX, JSON hoặc HTML.")
            return
        results = [doc.result for doc in self.docs]
        self.work("Đang lưu báo cáo…", lambda: save_bytes(destination, exporter(results)),
                  lambda _: self.status.set("Đã lưu kết quả kiểm tra."))

    def start_review(self):
        if self.pending is not None or not self.docs:
            return
        doc = self.docs[self.active]
        session, index = self.session_id, self.active + 1
        dialog = tk.Toplevel(self.root)
        dialog.title("Nhóm thay đổi")
        dialog.transient(self.root)
        dialog.grab_set()
        frame = ttk.Frame(dialog, padding=18)
        frame.pack(fill="both", expand=True)
        variables = {key: tk.BooleanVar(value=True) for key in GROUPS}
        for key, label in GROUPS.items():
            ttk.Checkbutton(frame, text=label, variable=variables[key]).pack(anchor="w", pady=2)

        def start():
            groups = [key for key, enabled in variables.items() if enabled.get()]
            if not groups:
                messagebox.showinfo(APP, "Chọn ít nhất một nhóm.", parent=dialog)
                return
            if self.work("Đang tạo đề xuất…", lambda: propose(doc, groups),
                         lambda result: self.review_window(doc, *result, session, index)):
                dialog.destroy()
        ttk.Button(frame, text="Tạo đề xuất", command=start, style="Primary.TButton").pack(anchor="e", pady=(10, 0))

    def review_window(self, doc, review, filename, session, index):
        review_id = uuid4().hex
        LOG.info("preview session=%s doc=%d review=%s choices=%d", session, index, review_id, len(review.items))
        dialog = tk.Toplevel(self.root)
        dialog.title("Duyệt thay đổi")
        dialog.transient(self.root)
        dialog.geometry(f"{max(750, self.root.winfo_width() - 120)}x{max(480, self.root.winfo_height() - 100)}")
        frame = ttk.Frame(dialog, padding=15)
        frame.pack(fill="both", expand=True)
        ttk.Label(frame, text="Duyệt thay đổi", style="Page.TLabel").pack(anchor="w")
        ttk.Label(frame, text="Nhấp cột Chọn hoặc nhấn Space để bật/tắt từng mục.").pack(anchor="w", pady=(2, 9))
        bar = ttk.Frame(frame)
        bar.pack(fill="x", pady=(0, 8))
        selected = set()
        info = tk.StringVar()
        report = tk.StringVar(value="Kiểm tra bản gốc: %d lỗi, %d cảnh báo." % error_counts(doc))
        listing, rows = table(frame, (("choice", "Chọn", 70, False), ("change", "Thay đổi", 380, True),
                                       ("location", "Vị trí", 220, True)), height=7)
        listing.pack(fill="both", expand=True)
        row_items = {str(item["id"]): item for item in review.items}
        for key, item in row_items.items():
            rows.insert("", "end", iid=key, values=("☐", item["label"], item["location"]))
        panel, detail = text_area(frame, height=6, editable=False)
        panel.pack(fill="x", pady=8)
        ttk.Label(frame, textvariable=report).pack(anchor="w", pady=(0, 6))

        def refresh():
            for key, item in row_items.items():
                rows.set(key, "choice", "✓" if item["id"] in selected else "☐")
            info.set(f"Đã chọn {len(selected)}/{len(review.items)}")

        def show(_event=None):
            if rows.selection():
                item = row_items[rows.selection()[0]]
                show_text(detail, f"TRƯỚC\n{item['before'] or '—'}\n\nSAU\n{item['after'] or '—'}")

        def toggle(key):
            if key:
                item_id = row_items[key]["id"]
                if item_id in selected:
                    selected.remove(item_id)
                else:
                    selected.add(item_id)
                refresh()

        def click(event):
            if rows.identify_column(event.x) == "#1":
                toggle(rows.identify_row(event.y))

        def all_selected():
            selected.update(item["id"] for item in review.items)
            refresh()

        def clear():
            selected.clear()
            refresh()

        def save():
            extension = ".docx" if isinstance(doc.content, bytes) else ".txt"
            chosen = filedialog.asksaveasfilename(parent=dialog, initialfile=filename, defaultextension=extension,
                                                  filetypes=[("Tệp đã duyệt", f"*{extension}")])
            if not chosen:
                return
            destination = Path(chosen)
            if doc.source is not None and destination.resolve() == doc.source.resolve():
                messagebox.showerror(APP, "Chọn tên khác để giữ tệp gốc.", parent=dialog)
                return
            selection = set(selected)
            fix_id = uuid4().hex

            def task():
                output = review.export(selection)
                checked = analyze(destination.name, output, doc.result.metadata.regulation, doc.report)
                save_bytes(destination, output if isinstance(output, bytes) else output.encode("utf-8"))
                return error_counts(checked)

            def done(counts):
                LOG.info("approve session=%s doc=%d review=%s fix=%s selected=%d/%d errors=%d warnings=%d",
                         session, index, review_id, fix_id, len(selection), len(review.items), *counts)
                self.status.set("Đã lưu và kiểm tra lại bản đã duyệt.")
                if dialog.winfo_exists():
                    report.set(f"Bản vừa lưu: {counts[0]} lỗi, {counts[1]} cảnh báo.")
            self.work("Đang lưu và kiểm tra lại bản sửa…", task, done)

        rows.bind("<ButtonRelease-1>", click)
        rows.bind("<space>", lambda _event: toggle(rows.focus()))
        rows.bind("<<TreeviewSelect>>", show)
        ttk.Button(bar, text="Chọn tất cả", command=all_selected).pack(side="left")
        ttk.Button(bar, text="Bỏ chọn tất cả", command=clear).pack(side="left", padx=7)
        ttk.Label(bar, textvariable=info).pack(side="left", padx=6)
        ttk.Button(frame, text="Lưu bản đã duyệt…", command=save, style="Primary.TButton").pack(anchor="e")
        refresh()
        if row_items:
            first = next(iter(row_items))
            rows.focus(first)
            rows.selection_set(first)
            show()
        else:
            show_text(detail, "Không có đề xuất tự sửa cho văn bản này.")

    def build_draft(self):
        page = self.page("draft", "Soạn dự thảo", "Chọn hệ thể thức và loại văn bản để nhập và xuất bản Word.")
        toolbar = ttk.Frame(page)
        toolbar.pack(fill="x", pady=(0, 10))
        self.draft_mode = ttk.Combobox(toolbar, state="readonly", values=list(SYSTEMS)[1:], width=25)
        self.draft_mode.current(0)
        self.draft_mode.pack(side="left")
        self.draft_kind = ttk.Combobox(toolbar, state="readonly", values=list(DRAFT_FIELDS), width=18)
        self.draft_kind.current(0)
        self.draft_kind.pack(side="left", padx=7)
        self.draft_kind.bind("<<ComboboxSelected>>", self.draft_details)
        ttk.Button(toolbar, text="Kiểm tra thể thức", command=self.check_draft).pack(side="right")
        ttk.Button(toolbar, text="Lưu Word…", command=self.save_draft, style="Primary.TButton").pack(side="right", padx=7)

        scroll_frame = ttk.Frame(page, style="Panel.TFrame")
        scroll_frame.pack(fill="both", expand=True)
        canvas = tk.Canvas(scroll_frame, background=WHITE, highlightthickness=0)
        scrollbar = ttk.Scrollbar(scroll_frame, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)
        form = ttk.Frame(canvas, style="Panel.TFrame", padding=(15, 10))
        viewport = canvas.create_window((0, 0), window=form, anchor="nw")
        form.bind("<Configure>", lambda _event: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>", lambda event: canvas.itemconfigure(viewport, width=event.width))

        def scroll_on_wheel(event):
            if not page.winfo_ismapped():
                return
            widget = self.root.winfo_containing(event.x_root, event.y_root)
            if widget is None or isinstance(widget, tk.Text):
                return
            if str(widget).startswith(str(canvas)):
                canvas.yview_scroll(-int(event.delta / 120) or (-1 if event.delta > 0 else 1), "units")
        self.root.bind_all("<MouseWheel>", scroll_on_wheel, add="+")

        self.draft_inputs = {}
        shared = ttk.Frame(form, style="Panel.TFrame")
        shared.pack(fill="x")
        for column in (0, 1):
            shared.columnconfigure(column, weight=1, uniform="draft-field")
        labels = (
            ("parent", "Cơ quan cấp trên"), ("issuer", "Cơ quan ban hành *"),
            ("number", "Số văn bản"), ("code", "Ký hiệu cơ quan"),
            ("place", "Địa danh *"), ("date", "Ngày ban hành (YYYY-MM-DD)"),
        )
        for index, (key, label) in enumerate(labels):
            row, column = divmod(index, 2)
            block = ttk.Frame(shared, style="Panel.TFrame")
            block.grid(row=row, column=column, padx=(0, 12) if column == 0 else 0, pady=(0, 9), sticky="ew")
            ttk.Label(block, text=label, style="Panel.TLabel").pack(anchor="w")
            field = ttk.Entry(block)
            field.pack(fill="x")
            self.draft_inputs[key] = field
        self.add_form_field(form, self.draft_inputs, "subject", "Trích yếu *")
        self.draft_dynamic = ttk.Frame(form, style="Panel.TFrame")
        self.draft_dynamic.pack(fill="x")
        self.dynamic_inputs = {}
        self.draft_details()
        self.add_form_field(form, self.draft_inputs, "position", "Quyền hạn và chức vụ người ký", 2)
        self.add_form_field(form, self.draft_inputs, "signer", "Họ và tên người ký")
        self.add_form_field(form, self.draft_inputs, "recipients", "Nơi nhận (mỗi dòng một mục)", 3)

    def add_form_field(self, parent, fields, key, label, height=0):
        ttk.Label(parent, text=label, style="Panel.TLabel").pack(anchor="w", pady=(2, 1))
        if height:
            shell, field = text_area(parent, height)
            shell.pack(fill="x", pady=(0, 9))
        else:
            field = ttk.Entry(parent)
            field.pack(fill="x", pady=(0, 9))
        fields[key] = field

    def draft_details(self, _event=None):
        previous = {key: self.field_value(field) for key, field in self.dynamic_inputs.items()}
        for child in self.draft_dynamic.winfo_children():
            child.destroy()
        self.dynamic_inputs = {}
        kind = self.draft_kind.get()
        for key, label in DRAFT_FIELDS[kind]:
            self.add_form_field(self.draft_dynamic, self.dynamic_inputs, key,
                                label + (" *" if key in REQUIRED_DETAILS else ""),
                                7 if key == "content" else 2)
            if key in previous:
                self.dynamic_inputs[key].insert("1.0", previous[key])
        if kind == "Biên bản":
            self.add_form_field(self.draft_dynamic, self.dynamic_inputs, "recorder", "Họ và tên người lập biên bản")

    @staticmethod
    def field_value(field):
        return field.get("1.0", "end-1c") if isinstance(field, tk.Text) else field.get()

    def draft_values(self):
        fields = {**self.draft_inputs, **self.dynamic_inputs}
        return SYSTEMS[self.draft_mode.get()], self.draft_kind.get(), {
            key: self.field_value(field) for key, field in fields.items()
        }

    def check_draft(self):
        mode, kind, values = self.draft_values()

        def task():
            data = draft_docx(mode, kind, values)
            return analyze(f"Dự thảo {kind}.docx", data, mode)
        self.work("Đang tạo và kiểm tra dự thảo…", task, lambda doc: self.display_documents([doc]))

    def save_draft(self):
        if self.pending is not None:
            return
        mode, kind, values = self.draft_values()
        chosen = filedialog.asksaveasfilename(parent=self.root, initialfile=f"Dự thảo {kind}.docx",
                                               defaultextension=".docx", filetypes=[("Tài liệu Word", "*.docx")])
        if chosen:
            def saved(_result):
                LOG.info("draft_save system=%s kind=%r", mode, kind)
                self.status.set("Đã lưu dự thảo Word.")
            self.work("Đang lưu dự thảo…", lambda: save_bytes(Path(chosen), draft_docx(mode, kind, values)), saved)

    def build_reference(self):
        page = self.page("reference", "Tra cứu thể thức", "Xem điểm khác nhau giữa văn bản hành chính và văn bản Đảng.")
        tabs = ttk.Notebook(page)
        tabs.pack(fill="both", expand=True)
        compare = ttk.Frame(tabs, padding=12)
        types = ttk.Frame(tabs, padding=12)
        tabs.add(compare, text="So sánh quy định")
        tabs.add(types, text="Loại văn bản và ký hiệu")
        wrapper, rows = table(compare, (("item", "Thành phần thể thức", 520, True),), height=10)
        wrapper.pack(fill="both", expand=True)
        detail, text = text_area(compare, 8, editable=False)
        detail.pack(fill="x", pady=(8, 0))
        for index, item in enumerate(COMPARISON_TABLE):
            rows.insert("", "end", iid=str(index), values=(item["item"],))

        def show(_event=None):
            if rows.selection():
                item = COMPARISON_TABLE[int(rows.selection()[0])]
                show_text(text, f"NGHỊ ĐỊNH 30\n{item['nd30']}\n\nHƯỚNG DẪN 05\n{item['hd05']}")
        rows.bind("<<TreeviewSelect>>", show)
        if COMPARISON_TABLE:
            rows.selection_set("0")
            show()
        system = ttk.Combobox(types, state="readonly", values=list(SYSTEMS)[1:], width=26)
        system.current(0)
        system.pack(anchor="w", pady=(0, 8))
        wrapper, catalog = table(types, (("name", "Loại văn bản", 340, True),
                                         ("code", "Ký hiệu", 210, True), ("draft", "Mẫu soạn", 100, False)))
        wrapper.pack(fill="both", expand=True)

        def load(_event=None):
            catalog.delete(*catalog.get_children())
            for name, code in CATALOGS[SYSTEMS[system.get()]].items():
                catalog.insert("", "end", values=(name, code or "Theo ký hiệu đơn vị",
                                                 "Có" if name in DRAFT_FIELDS else "—"))
        system.bind("<<ComboboxSelected>>", load)
        load()


def show_splash(root):
    """Hiện màn hình chờ có logo, sau đó mở cửa sổ chính."""
    root.withdraw()
    splash = tk.Toplevel(root)
    splash.overrideredirect(True)
    splash.configure(background=WHITE, highlightthickness=1, highlightbackground=LINE)
    splash.image = tk.PhotoImage(master=splash, file=str(ROOT / "assets" / "logo_splash.png"))
    tk.Label(splash, image=splash.image, bg=WHITE, bd=0).pack(padx=30, pady=(20, 4))
    tk.Label(splash, text=DESIGN_CREDIT, bg=WHITE, fg=INK, font=("Segoe UI Semibold", 11)).pack()
    tk.Label(splash, text=COPYRIGHT, bg=WHITE, fg=MUTED, font=("Segoe UI", 9)).pack(pady=(2, 16))
    splash.update_idletasks()
    x = (splash.winfo_screenwidth() - splash.winfo_reqwidth()) // 2
    y = (splash.winfo_screenheight() - splash.winfo_reqheight()) // 2
    splash.geometry(f"+{max(0, x)}+{max(0, y)}")

    def finish():
        splash.destroy()
        root.deiconify()

    root.after(SPLASH_MS, finish)
    return splash


def self_test(root, gui, result_path):
    messages = ["Kiểm thử bản Windows desktop trực tiếp"]
    original = (ROOT / "samples" / "mau_co_loi_de_test.docx").read_bytes()
    splash = show_splash(root)
    root.update()
    assert splash.image.width() == 420
    splash_end = root.tk.call("after", "info")
    for job in root.tk.splitlist(splash_end):
        root.after_cancel(job)
    splash.destroy()
    assert gui.logo.width() == 72 and gui.emblem.width() == 88 and gui.logo_label.cget("image")
    assert gui.credit_label.cget("text") == DESIGN_CREDIT
    assert str(gui.copyright_label.cget("text")) == COPYRIGHT
    messages.append("Nhận diện: màn hình chờ, logo góc trên bên phải, dòng ghi công và bản quyền: ĐẠT")
    checked = analyze("Mẫu thử.docx", original, "auto")
    gui.display_documents([checked])
    root.update()
    assert gui.findings.get_children() and "lỗi" in gui.counters.get()
    messages.append("Khởi tạo cửa sổ Tk/ttk, mở trang kiểm tra và hiển thị kết quả mẫu: ĐẠT")
    review, _name = propose(checked, list(GROUPS))
    assert review.items and review.export(set()) == original
    gui.review_window(checked, review, _name, "self-test", 1)
    root.update()
    for child in root.winfo_children():
        if isinstance(child, tk.Toplevel):
            child.destroy()
    approved = review.export({item["id"] for item in review.items})
    with ZipFile(BytesIO(approved)) as output:
        assert output.testzip() is None
    rechecked = analyze("Bản sửa.docx", approved, checked.result.metadata.regulation)
    assert error_counts(rechecked)[0] < error_counts(checked)[0]
    for exporter in (export_excel, export_json, export_html):
        assert exporter([rechecked.result])
    messages.append("Mở cửa sổ duyệt; kiểm tra bỏ hết và chọn hết; xuất Word, kiểm tra lại và xuất kết quả: ĐẠT")
    gui.select_page("draft")
    gui.draft_kind.set("Tờ trình")
    gui.draft_details()
    assert "addressee" in gui.dynamic_inputs
    values = dict(parent="Đảng bộ phường Đông Hưng Thuận", issuer="Đảng ủy Công an phường",
                  place="Đông Hưng Thuận", code="ĐUCA", subject="Ban hành quyết định",
                  addressee="Ban Thường vụ Đảng ủy phường", content="Nội dung Tờ trình.")
    draft = draft_docx("hd05", "Tờ trình", values)
    with ZipFile(BytesIO(draft)) as output:
        assert output.testzip() is None and b"<w:br/>" in output.read("word/document.xml")
    gui.select_page("reference")
    root.update()
    messages.append("Mở trang soạn dự thảo và tra cứu; xuất mẫu Tờ trình năm dòng: ĐẠT")
    assert not any(module in sys.modules for module in ("flask", "werkzeug", "webbrowser"))
    with TemporaryDirectory() as folder:
        gui.records = Records(folder)
        gui.records.save(dict(direction=DIRECTIONS[0], subject="Thử sổ văn bản", status=STATUSES[0]))
        gui.select_page("manage")
        gui.fill_records()
        root.update()
        assert len(gui.record_table.get_children()) == 1
    messages.append("Trang quản lý văn bản: thêm và hiển thị bản ghi: ĐẠT")
    messages.append("Không nạp Flask, Werkzeug hoặc trình mở trình duyệt khi chạy thử.")
    messages.append("Chưa xác nhận bố cục hiển thị của tệp xuất bằng Microsoft Word.")
    result_path.write_text("\n".join(messages) + "\n", encoding="utf-8")


def main():
    test_path = Path(sys.argv[2]) if len(sys.argv) == 3 and sys.argv[1] == "--self-test" else None
    root = None
    try:
        if test_path is None:
            configure_log()
        root = tk.Tk()
        if test_path is not None:
            root.withdraw()
        gui = Desktop(root)
        if test_path is not None:
            self_test(root, gui, test_path)
            gui.close()
        else:
            LOG.info("Khởi động ứng dụng Windows")
            show_splash(root)
            root.mainloop()
        return 0
    except Exception as exc:
        if test_path is not None:
            import traceback
            test_path.write_text(traceback.format_exc(), encoding="utf-8")
        else:
            LOG.error("Lỗi khởi động: %s", type(exc).__name__)
            import ctypes
            ctypes.windll.user32.MessageBoxW(None, str(exc), APP, 0x10)
        if root is not None:
            root.destroy()
        return 1


if __name__ == "__main__":
    sys.exit(main())
