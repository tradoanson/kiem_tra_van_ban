"""Cơ sở dữ liệu quy định trích xuất từ hai văn bản người dùng gửi:
1. Nghị định số 30/2020/NĐ-CP ngày 05/3/2020 của Chính phủ về công tác văn thư.
2. Hướng dẫn số 05-HD/VPTW ngày 27/5/2026 của Văn phòng Trung ương Đảng về thể thức
   và kỹ thuật trình bày văn bản của Đảng (thực hiện Quy định 399-QĐ/TW ngày 09/01/2026).
"""

from __future__ import annotations

from typing import Dict, List, Tuple

# ---------------------------------------------------------------------------
# 1. KHỔ GIẤY & ĐỊNH LỀ (đơn vị: mm)
# ---------------------------------------------------------------------------
A4_SIZE_MM = (210.0, 297.0)
A5_SIZE_MM = (148.0, 210.0)
SIZE_TOLERANCE_MM = 2.0

# Nghị định 30/2020/NĐ-CP, Phụ lục I, Phần I, Mục I.3
ND30_MARGINS_MM: Dict[str, Tuple[float, float]] = {
    "top": (20.0, 25.0),
    "bottom": (20.0, 25.0),
    "left": (30.0, 35.0),
    "right": (15.0, 20.0),
}
MARGIN_TOLERANCE_MM = 1.0  # dung sai quy đổi twips/cm trong Word

# Hướng dẫn 05-HD/VPTW (2026), Phần II, Mục IV.4
HD05_MARGINS_MM: Dict[str, float] = {
    "top": 20.0,
    "bottom": 20.0,
    "left": 30.0,
    "right": 15.0,
}
HD05_MARGINS_BACK_MM: Dict[str, float] = {
    "top": 20.0,
    "bottom": 20.0,
    "left": 15.0,
    "right": 30.0,
}

# ---------------------------------------------------------------------------
# 2. BẢNG CHỮ VIẾT TẮT TÊN LOẠI VĂN BẢN
# ---------------------------------------------------------------------------
# NĐ 30/2020/NĐ-CP, Phụ lục III, Mục I (trang 40 PDF)
ND30_DOC_TYPES: Dict[str, str] = {
    "Nghị quyết": "NQ",
    "Quyết định": "QĐ",
    "Chỉ thị": "CT",
    "Quy chế": "QC",
    "Quy định": "QyĐ",
    "Thông cáo": "TC",
    "Thông báo": "TB",
    "Hướng dẫn": "HD",
    "Chương trình": "CTr",
    "Kế hoạch": "KH",
    "Phương án": "PA",
    "Đề án": "ĐA",
    "Dự án": "DA",
    "Báo cáo": "BC",
    "Biên bản": "BB",
    "Tờ trình": "TTr",
    "Hợp đồng": "HĐ",
    "Công điện": "CĐ",
    "Bản ghi nhớ": "BGN",
    "Bản thỏa thuận": "BTT",
    "Giấy ủy quyền": "GUQ",
    "Giấy uỷ quyền": "GUQ",
    "Giấy mời": "GM",
    "Giấy giới thiệu": "GGT",
    "Giấy nghỉ phép": "GNP",
    "Phiếu gửi": "PG",
    "Phiếu chuyển": "PC",
    "Phiếu báo": "PB",
    # Bản sao văn bản
    "Bản sao y": "SY",
    "Bản trích sao": "TrS",
    "Bản sao lục": "SL",
}
ND30_ABBR_TO_TYPE: Dict[str, str] = {v: k for k, v in ND30_DOC_TYPES.items()}
ND30_ABBR_SET = set(ND30_DOC_TYPES.values())

# Tên loại in hoa xuất hiện trong văn bản hành chính (bao gồm Công văn, Thư công)
ND30_DOC_TYPE_TITLES: List[str] = [
    "NGHỊ QUYẾT", "QUYẾT ĐỊNH", "CHỈ THỊ", "QUY CHẾ", "QUY ĐỊNH",
    "THÔNG CÁO", "THÔNG BÁO", "HƯỚNG DẪN", "CHƯƠNG TRÌNH", "KẾ HOẠCH",
    "PHƯƠNG ÁN", "ĐỀ ÁN", "DỰ ÁN", "BÁO CÁO", "BIÊN BẢN", "TỜ TRÌNH",
    "HỢP ĐỒNG", "CÔNG ĐIỆN", "BẢN GHI NHỚ", "BẢN THỎA THUẬN", "BẢN THOẢ THUẬN",
    "GIẤY ỦY QUYỀN", "GIẤY UỶ QUYỀN", "GIẤY MỜI", "GIẤY GIỚI THIỆU",
    "GIẤY NGHỈ PHÉP", "PHIẾU GỬI", "PHIẾU CHUYỂN", "PHIẾU BÁO", "THƯ CÔNG",
]

# HD 05-HD/VPTW (2026), Phần II, Mục 3.1.2.a (trang 7 PDF)
HD05_DOC_TYPES: Dict[str, str] = {
    "Nghị quyết": "NQ",
    "Quyết định": "QĐ",
    "Quy định": "QĐ",       # HD 05: Quyết định và Quy định đều ký hiệu QĐ!
    "Chỉ thị": "CT",
    "Kết luận": "KL",
    "Quy chế": "QC",
    "Chương trình": "CTr",
    "Thông tri": "TT",
    "Tờ trình": "TTr",
    "Báo cáo": "BC",
    "Biên bản": "BB",
    "Công văn": "CV",
    "Thông báo": "TB",
    "Hướng dẫn": "HD",
    "Kế hoạch": "KH",
    "Đề án": "ĐA",
    "Phương án": "PA",
    "Công điện": "CĐ",
    "Giấy mời": "GM",
    "Giấy giới thiệu": "GGT",
    "Giấy ủy quyền": "GUQ",
    "Thư": "T",
    "Bản sao văn bản": "BS",  # PL 3, 1.2.(2)
}
HD05_DOC_TYPE_TITLES: List[str] = [
    "NGHỊ QUYẾT", "QUYẾT ĐỊNH", "QUY ĐỊNH", "CHỈ THỊ", "KẾT LUẬN",
    "QUY CHẾ", "CHƯƠNG TRÌNH", "THÔNG TRI", "TỜ TRÌNH", "BÁO CÁO",
    "BIÊN BẢN", "THÔNG BÁO", "HƯỚNG DẪN", "KẾ HOẠCH", "ĐỀ ÁN",
    "PHƯƠNG ÁN", "CÔNG ĐIỆN", "GIẤY MỜI", "GIẤY GIỚI THIỆU",
    "GIẤY ỦY QUYỀN", "GIẤY UỶ QUYỀN",
]

# Ký hiệu cơ quan thống nhất theo HD 05-HD/VPTW, Phần II, Mục 3.1.2.b.(iv) (trang 8-9 PDF)
HD05_STANDARD_ORGAN_ABBRS: Dict[str, str] = {
    "Đảng uỷ quân sự": "ĐUQS",
    "Quân uỷ Trung ương": "QUTW",
    "Đảng uỷ công an": "ĐUCA",
    "Đảng uỷ biên phòng": "ĐUBP",
    "Các đảng uỷ khác": "ĐU",
    "Chi bộ": "CB",
    "Uỷ ban Kiểm tra": "UBKT",
    "Cơ quan uỷ ban kiểm tra": "CQUBKT",
    "Ban tuyên giáo và dân vận": "BTGDV",
    "Ban xây dựng đảng": "BXDĐ",
    "Ban chỉ đạo": "BCĐ",
    "Tiểu ban": "TB",
    "Hội đồng": "HĐ",
    "Báo Nhân Dân": "BND",
    "Tạp chí Cộng sản": "TCCS",
    "Học viện Chính trị quốc gia Hồ Chí Minh": "HVCTQGHCM",
    "Đài Truyền hình Việt Nam": "ĐTHVN",
    "Đài Tiếng nói Việt Nam": "ĐTNVN",
    "Thông tấn xã Việt Nam": "TTXVN",
    "Viện Hàn lâm Khoa học xã hội Việt Nam": "VHLKHXHVN",
    "Viện Hàn lâm Khoa học và Công nghệ Việt Nam": "VHLKHCNVN",
    "Trường chính trị": "TCT",
    "Trung tâm chính trị": "TTCT",
    "Cơ quan báo và phát thanh truyền hình": "CQBPTTH",
    "Đại hội": "ĐH",
}

# ---------------------------------------------------------------------------
# 3. QUYỀN HẠN KÝ VĂN BẢN
# ---------------------------------------------------------------------------
ND30_AUTHORITY_PREFIXES = ("TM.", "Q.", "KT.", "TL.", "TUQ.")
HD05_AUTHORITY_PREFIXES = ("T/M", "K/T", "T/L", "Q.")

# Các học hàm, học vị, quân hàm, danh hiệu không ghi trước họ tên người ký (trừ ngoại lệ)
ACADEMIC_TITLES_PATTERN = (
    r"\b(?:GS\.?TS\.?|PGS\.?TS\.?|PGS\.?|GS\.?|TS\.?|ThS\.?|THS\.?|CN\.?|KS\.?|"
    r"BS\.?CKI+|BS\.?|DS\.?|NGND\.?|NGƯT\.?|TTND\.?|TTƯT\.?|NSND\.?|NSƯT\.?|"
    r"Đại\s+tướng|Thượng\s+tướng|Trung\s+tướng|Thiếu\s+tướng|"
    r"Đại\s+tá|Thượng\s+tá|Trung\s+tá|Thiếu\s+tá)\s+"
)

# ---------------------------------------------------------------------------
# 4. PHÔNG CHỮ CŨ KHÔNG CHUẨN UNICODE (TCVN 6909:2001)
# ---------------------------------------------------------------------------
LEGACY_FONT_PREFIXES = (
    ".vn", "vni-", "vn", "vk", "tcvn", "abc", "uv-", "vi-", "vps", "bkhcm",
)

# ---------------------------------------------------------------------------
# 5. QUY TẮC CỠ CHỮ CHUẨN ĐỂ SO SÁNH & HIỂN THỊ TRA CỨU
# ---------------------------------------------------------------------------
ND30_TYPOGRAPHY_SPEC = [
    {"name": "Quốc hiệu", "case": "In hoa", "size": "12 - 13", "style": "Đứng, đậm", "ref": "PL I, II.1 & V"},
    {"name": "Tiêu ngữ", "case": "In thường", "size": "13 - 14", "style": "Đứng, đậm", "ref": "PL I, II.1 & V"},
    {"name": "Tên CQ chủ quản trực tiếp", "case": "In hoa", "size": "12 - 13", "style": "Đứng", "ref": "PL I, II.2 & V"},
    {"name": "Tên CQ ban hành văn bản", "case": "In hoa", "size": "12 - 13", "style": "Đứng, đậm", "ref": "PL I, II.2 & V"},
    {"name": "Số, ký hiệu văn bản", "case": "In thường (Số:), In hoa (KH)", "size": "13", "style": "Đứng", "ref": "PL I, II.3 & V"},
    {"name": "Địa danh, ngày tháng năm", "case": "In thường", "size": "13 - 14", "style": "Nghiêng", "ref": "PL I, II.4 & V"},
    {"name": "Tên loại văn bản", "case": "In hoa", "size": "13 - 14", "style": "Đứng, đậm", "ref": "PL I, II.5 & V"},
    {"name": "Trích yếu (VB có tên loại)", "case": "In thường", "size": "13 - 14", "style": "Đứng, đậm", "ref": "PL I, II.5 & V"},
    {"name": "Trích yếu (Công văn: V/v)", "case": "In thường", "size": "12 - 13", "style": "Đứng", "ref": "PL I, II.5 & V"},
    {"name": "Nội dung văn bản", "case": "In thường", "size": "13 - 14", "style": "Đứng (canh đều 2 lề)", "ref": "PL I, II.6 & V"},
    {"name": "Căn cứ ban hành", "case": "In thường", "size": "13 - 14", "style": "Nghiêng", "ref": "PL I, II.6.a"},
    {"name": "Quyền hạn, chức vụ người ký", "case": "In hoa", "size": "13 - 14", "style": "Đứng, đậm", "ref": "PL I, II.7 & V"},
    {"name": "Họ tên người ký", "case": "In thường", "size": "13 - 14", "style": "Đứng, đậm", "ref": "PL I, II.7 & V"},
    {"name": "Từ \"Kính gửi:\"", "case": "In thường", "size": "13 - 14", "style": "Đứng", "ref": "PL I, II.9 & V"},
    {"name": "Từ \"Nơi nhận:\"", "case": "In thường", "size": "12", "style": "Nghiêng, đậm", "ref": "PL I, II.9 & V"},
    {"name": "Danh sách nơi nhận", "case": "In thường", "size": "11", "style": "Đứng", "ref": "PL I, II.9 & V"},
    {"name": "Từ \"Phụ lục\" & số La Mã", "case": "In thường", "size": "14", "style": "Đứng, đậm", "ref": "PL I, III.1 & V"},
    {"name": "Tiêu đề Phụ lục", "case": "In hoa", "size": "13 - 14", "style": "Đứng, đậm", "ref": "PL I, III.1 & V"},
    {"name": "Dấu chỉ mức độ khẩn", "case": "In hoa", "size": "13 - 14", "style": "Đứng, đậm (khung)", "ref": "PL I, III.2.b"},
    {"name": "Ký hiệu người soạn & SL bản", "case": "In hoa + số", "size": "11", "style": "Đứng", "ref": "PL I, III.3 & V"},
    {"name": "Thông tin liên hệ (trang đầu)", "case": "In thường", "size": "11 - 12", "style": "Đứng", "ref": "PL I, III.4 & V"},
    {"name": "Số trang (giữa lề trên, ẩn tr.1)", "case": "Số Ả-rập", "size": "13 - 14", "style": "Đứng", "ref": "PL I, I.7 & V"},
]

HD05_TYPOGRAPHY_SPEC = [
    {"name": "Tiêu đề \"ĐẢNG CỘNG SẢN VIỆT NAM\"", "case": "In hoa", "size": "15", "style": "Đứng, đậm (kẻ liền)", "ref": "II.I.1 & PL 2"},
    {"name": "Tên CQ cấp trên trực tiếp", "case": "In hoa", "size": "14", "style": "Đứng", "ref": "II.I.2 & PL 2"},
    {"name": "Tên CQ ban hành văn bản", "case": "In hoa", "size": "14", "style": "Đứng, đậm (dưới dấu *)", "ref": "II.I.2 & PL 2"},
    {"name": "Số và ký hiệu văn bản", "case": "In thường (Số), In hoa (KH)", "size": "14", "style": "Đứng (Số 01-QĐ/TW)", "ref": "II.I.3 & PL 2"},
    {"name": "Địa danh, ngày tháng năm", "case": "In thường", "size": "14", "style": "Nghiêng", "ref": "II.I.4 & PL 2"},
    {"name": "Thể loại văn bản", "case": "In hoa", "size": "15 - 16", "style": "Đứng, đậm", "ref": "II.I.5 & PL 2"},
    {"name": "Trích yếu (VB có tên loại)", "case": "In thường", "size": "14 - 15", "style": "Đứng, đậm (dưới -----)", "ref": "II.I.5 & PL 2"},
    {"name": "Trích yếu Công văn", "case": "In thường", "size": "12", "style": "Nghiêng", "ref": "II.I.5 & PL 2"},
    {"name": "Nội dung văn bản", "case": "In thường", "size": "14 - 15", "style": "Đứng (Exactly 18-22pt)", "ref": "II.I.6 & PL 2"},
    {"name": "Quyền hạn ký", "case": "In hoa", "size": "14", "style": "Đứng, đậm (T/M, K/T, T/L)", "ref": "II.I.7 & PL 2"},
    {"name": "Chức vụ người ký", "case": "In hoa", "size": "14", "style": "Đứng (không đậm)", "ref": "II.I.7 & PL 2"},
    {"name": "Họ tên người ký", "case": "In thường", "size": "14", "style": "Đứng, đậm", "ref": "II.I.7 & PL 2"},
    {"name": "Từ \"Kính gửi:\" / \"Kính trình:\"", "case": "In thường", "size": "14", "style": "Nghiêng", "ref": "II.I.9 & PL 2"},
    {"name": "Đơn vị sau \"Kính gửi\" / \"Kính trình\"", "case": "In thường", "size": "14 - 15", "style": "Đứng", "ref": "II.I.9 & PL 2"},
    {"name": "Từ \"Nơi nhận:\"", "case": "In thường", "size": "14", "style": "Đứng, gạch chân", "ref": "II.I.9 & PL 2"},
    {"name": "Danh sách nơi nhận", "case": "In thường", "size": "12", "style": "Đứng", "ref": "II.I.9 & PL 2"},
    {"name": "Dấu chỉ mức độ khẩn", "case": "In hoa", "size": "14", "style": "Đứng, đậm", "ref": "II.II.3 & PL 2"},
    {"name": "Chỉ dẫn phạm vi lưu hành", "case": "In hoa", "size": "12", "style": "Đứng, đậm", "ref": "II.II.4 & PL 2"},
    {"name": "Chỉ dẫn dự thảo văn bản", "case": "In thường", "size": "14", "style": "Nghiêng", "ref": "II.II.4.2 & PL 2"},
    {"name": "Ký hiệu người soạn & SL bản", "case": "In thường", "size": "11", "style": "Đứng", "ref": "II.II.5 & PL 2"},
    {"name": "Thông tin liên hệ (trang cuối)", "case": "In thường", "size": "10", "style": "Đứng", "ref": "II.II.6 & PL 2"},
    {"name": "Số trang (cách mép trên 10mm, ẩn tr.1)", "case": "Số Ả-rập", "size": "14", "style": "Đứng", "ref": "II.IV.5 & PL 2"},
]

COMPARISON_TABLE = [
    {"item": "Quốc hiệu / Tiêu đề", "nd30": "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM (12-13, đậm) + Độc lập - Tự do - Hạnh phúc (13-14, đậm, gạch liền)", "hd05": "ĐẢNG CỘNG SẢN VIỆT NAM (15, đứng, đậm, gạch liền dưới tiêu đề)"},
    {"item": "Ngăn cách tên cơ quan", "nd30": "Đường kẻ ngang nét liền dài 1/3 đến 1/2 độ dài dòng chữ", "hd05": "Dấu sao (*) canh giữa dưới tên cơ quan ban hành"},
    {"item": "Số và ký hiệu văn bản", "nd30": "Số: 15/QĐ-BNV (có dấu ':', sau số là '/', giữa các nhóm KH là '-')", "hd05": "Số 127-QĐ/TW (KHÔNG dấu ':', sau số là '-', trước tên CQ là '/')"},
    {"item": "Chữ viết tắt Quy định", "nd30": "QyĐ (PL III)", "hd05": "QĐ (chung với Quyết định)"},
    {"item": "Ngày tháng năm", "nd30": "Thêm số 0 cho ngày < 10 và tháng 1, 2 (cỡ 13-14 nghiêng)", "hd05": "Thêm số 0 cho ngày < 10 và tháng < 3 (cỡ 14 nghiêng)"},
    {"item": "Ngăn cách trích yếu", "nd30": "Đường kẻ ngang nét liền dài 1/3 đến 1/2", "hd05": "05 dấu gạch nối (-----)"},
    {"item": "Trích yếu Công văn", "nd30": "Có \"V/v ...\", cỡ 12-13, đứng", "hd05": "Viết \"về việc ...\", cỡ 12, nghiêng"},
    {"item": "Lề trang (dọc, A4)", "nd30": "Trên/Dưới 20-25mm; Trái 30-35mm; Phải 15-20mm", "hd05": "Cố định: Trên 20mm; Dưới 20mm; Trái 30mm; Phải 15mm (mặt sau đảo trái/phải)"},
    {"item": "Cỡ chữ & giãn dòng nội dung", "nd30": "13-14pt; giãn dòng đơn (1.0) đến 1.5 lines; lùi 10 hoặc 12.7mm", "hd05": "14-15pt; giãn dòng Exactly 18-22pt; lùi khoảng 10mm"},
    {"item": "Căn cứ ban hành", "nd30": "Nghiêng, không yêu cầu gạch đầu dòng", "hd05": "Mỗi căn cứ bắt đầu bằng 1 dấu gạch ngang (-), cuối dòng ';', dòng cuối '.'"},
    {"item": "Ký hiệu quyền hạn ký", "nd30": "TM., Q., KT., TL., TUQ. (có dấu chấm)", "hd05": "T/M, K/T, T/L, Q. (dùng gạch chéo trừ Q.)"},
    {"item": "Chức vụ người ký", "nd30": "In hoa, 13-14, đứng, ĐẬM", "hd05": "In hoa, 14, đứng (KHÔNG đậm theo PL 2)"},
    {"item": "Từ \"Kính gửi:\"", "nd30": "13-14, đứng", "hd05": "14, nghiêng (Tờ trình dùng \"Kính trình:\")"},
    {"item": "Từ \"Nơi nhận:\"", "nd30": "12, nghiêng, đậm", "hd05": "14, đứng, gạch chân"},
    {"item": "Danh sách nơi nhận", "nd30": "11, đứng; dòng cuối \"Lưu: VT, ...\"", "hd05": "12, đứng; dòng cuối \"Lưu ...\""},
    {"item": "Đánh số Phụ lục", "nd30": "Số La Mã (Phụ lục I, II...)", "hd05": "Số Ả-rập (Phụ lục 1, 2...)"},
    {"item": "Thông tin liên hệ", "nd30": "Trang đầu, cỡ 11-12", "hd05": "Trang cuối, cỡ 10"},
    {"item": "Số trang", "nd30": "13-14, đứng, giữa lề trên, ẩn trang 1", "hd05": "14, đứng, cách mép trên 10mm, ẩn trang 1"},
]

# Checklist thủ công (các yêu cầu không thể kiểm chứng hoàn toàn bằng phần mềm)
ND30_MANUAL_CHECKLIST = [
    {"group": "Thể thức & Chữ ký", "item": "Kiểm tra đường kẻ ngang dưới Tiêu ngữ (bằng độ dài dòng chữ), dưới Tên CQ và dưới Trích yếu (1/3 - 1/2 dòng chữ).", "regulation_ref": "NĐ 30/2020, PL I, II.1, II.2, II.5"},
    {"group": "Thể thức & Chữ ký", "item": "Văn bản giấy: chữ ký dùng bút mực màu xanh, không dùng mực dễ phai; dấu đỏ rõ ràng, ngay ngắn, trùm khoảng 1/3 chữ ký về bên trái.", "regulation_ref": "NĐ 30/2020, Điều 13.6 & Điều 33.1"},
    {"group": "Thể thức & Chữ ký", "item": "Văn bản điện tử: ảnh chữ ký số cá nhân màu xanh (.png nền trong suốt); ảnh dấu cơ quan màu đỏ (.png nền trong suốt, kích thước thực tế, trùm 1/3 chữ ký về bên trái).", "regulation_ref": "NĐ 30/2020, PL I, II.7.d & II.8.a"},
    {"group": "Thẩm quyền & Nội dung", "item": "Kiểm tra đúng thẩm quyền ban hành, hình thức văn bản, thể thức ký (chế độ thủ trưởng hay tập thể), văn bản ủy quyền/thừa lệnh.", "regulation_ref": "NĐ 30/2020, Điều 4.2.a & Điều 13"},
    {"group": "Thẩm quyền & Nội dung", "item": "Kiểm tra tính chính xác của nội dung, viện dẫn căn cứ pháp lý còn hiệu lực và kiểm tra tên địa danh chính thức.", "regulation_ref": "NĐ 30/2020, Điều 12 & PL I, II.4, II.6"},
    {"group": "Quản lý văn bản đi", "item": "Cấp số, thời gian liên tiếp từ số 01 (01/01 - 31/12); đăng ký vào Sổ đăng ký/Hệ thống; phát hành trong ngày (chậm nhất ngày làm việc tiếp theo); văn bản khẩn gửi ngay.", "regulation_ref": "NĐ 30/2020, Điều 15, 16, 18 & PL IV"},
    {"group": "Quản lý văn bản đi", "item": "Lưu bản gốc có đóng dấu tại Văn thư theo thứ tự đăng ký; lưu bản chính tại hồ sơ công việc (hoặc lưu điện tử nếu Hệ thống đạt chuẩn PL VI).", "regulation_ref": "NĐ 30/2020, Điều 19"},
    {"group": "Bản sao văn bản", "item": "Bản sao sang điện tử: định dạng .pdf >= 1.4, ảnh màu, độ phân giải tối thiểu 200dpi, tỷ lệ số hóa 100%, ký số cơ quan góc trên phải (ô 14).", "regulation_ref": "NĐ 30/2020, PL I, Phần II, I.2 & I.3"},
    {"group": "Lập hồ sơ & Lưu trữ", "item": "Lập hồ sơ theo Danh mục hồ sơ năm (PL V); đánh số tờ (bảo quản >= 5 năm); viết Mục lục văn bản (bảo quản vĩnh viễn); nộp lưu trong 03 tháng (XDCB) / 01 năm (khác).", "regulation_ref": "NĐ 30/2020, Điều 28-30 & PL V"},
    {"group": "Hệ thống QLTLDT", "item": "Kiểm tra tiêu chuẩn dữ liệu đầu vào (FileCode, OrganId 13 ký tự, CodeNumber 11, Subject 500...) và an ninh thông tin, sao lưu.", "regulation_ref": "NĐ 30/2020, PL VI"},
]

HD05_MANUAL_CHECKLIST = [
    {"group": "Thể thức & Chữ ký", "item": "Kiểm tra đường kẻ ngang dưới \"ĐẢNG CỘNG SẢN VIỆT NAM\" (bằng độ dài tiêu đề) và dấu sao (*) dưới tên cơ quan ban hành.", "regulation_ref": "HD 05-HD/VPTW, II.I.1 & II.I.2"},
    {"group": "Thể thức & Chữ ký", "item": "Văn bản giấy: chữ ký bút mực màu xanh (không bút chì, mực đỏ/mực nhạt); không ký nháy/ký tắt; dấu đỏ tươi, rõ ràng, trùm 1/3 chữ ký về bên trái.", "regulation_ref": "HD 05-HD/VPTW, II.I.7.1.4, 7.2.2, 8.2.2"},
    {"group": "Thể thức & Chữ ký", "item": "Văn bản điện tử: chữ ký số cá nhân màu xanh (.png nền trong suốt); chữ ký số tổ chức màu đỏ (.png nền trong suốt, kích thước thực tế).", "regulation_ref": "HD 05-HD/VPTW, II.I.7.2.2 & 8.2.3"},
    {"group": "Quyền hạn ký đặc thù", "item": "Kiểm tra quy tắc ký của Đại hội (có/không con dấu riêng), Cấp uỷ (T/M), Cơ quan tham mưu (K/T, Q.), Uỷ quyền (T/L), Ban chỉ đạo (ghi \"kiêm\" nếu không dấu riêng).", "regulation_ref": "HD 05-HD/VPTW, II.I.7.1"},
    {"group": "Đánh số theo nhiệm kỳ", "item": "Số văn bản cấp uỷ/cơ quan đảng ghi liên tục từ 01 theo TỪNG tên loại trong 1 nhiệm kỳ cấp uỷ (VB mật và không mật chung chuỗi số).", "regulation_ref": "HD 05-HD/VPTW, II.I.3.1.1"},
    {"group": "Dấu chỉ & Chỉ dẫn", "item": "Nếu có \"Không phổ biến trên phương tiện thông tin đại chúng\": đặt ở trang cuối, chính giữa, cách mép dưới 10mm. Các chỉ dẫn khác ở ô 11a (góc phải, cách mép trên 10mm).", "regulation_ref": "HD 05-HD/VPTW, II.II.4.1"},
    {"group": "Bản sao văn bản", "item": "Bản sao giấy: đóng dấu \"BẢN SAO VĂN BẢN\" chữ nhật 80x50mm màu đỏ (tiêu đề in hoa 13pt đậm), ký hiệu chung \"BS\", đánh số theo nhiệm kỳ. Bản sao điện tử: scan đạt chuẩn + ký số cơ quan (ô 14) + cá nhân (ô 15).", "regulation_ref": "HD 05-HD/VPTW, II.III.2, 3 & PL 3"},
    {"group": "Kiểm tra lề in 2 mặt", "item": "Nếu in hai mặt: mặt trước (trên 20, dưới 20, trái 30, phải 15mm); mặt sau (trên 20, dưới 20, trái 15, phải 30mm).", "regulation_ref": "HD 05-HD/VPTW, II.IV.4.1 & 4.2"},
    {"group": "Văn phong & Viết tắt", "item": "Chữ viết tắt lần đầu phải đặt trong ngoặc đơn ngay sau cụm từ đầy đủ; giải thích rõ thuật ngữ chuyên môn; đúng chủ trương, đường lối của Đảng.", "regulation_ref": "HD 05-HD/VPTW, II.I.6.1.1 - 6.1.5"},
]
