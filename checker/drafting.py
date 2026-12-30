"""Build editable draft documents from user-supplied fields."""

from datetime import date
from io import BytesIO

from .rules_data import HD05_DOC_TYPES, ND30_DOC_TYPES
from .sample_generator import _p, _tbl, _write_minimal_docx

CATALOGS = {
    "nd30": {"Công văn": "", **{
        name: code for name, code in ND30_DOC_TYPES.items() if name != "Giấy uỷ quyền"
    }},
    "hd05": HD05_DOC_TYPES,
}

# Field names stay stable across the administrative and Party forms.
DRAFT_FIELDS = {
    "Công văn": (("addressee", "Kính gửi"), ("content", "Nội dung công văn")),
    "Quyết định": (("basis", "Căn cứ và đề nghị"), ("content", "Các điều")),
    "Kế hoạch": (("basis", "Căn cứ triển khai"), ("content", "Mục đích, nhiệm vụ và tổ chức thực hiện")),
    "Thông báo": (("content", "Nội dung thông báo"),),
    "Tờ trình": (("addressee", "Cơ quan được trình"), ("content", "Nội dung và đề nghị")),
    "Biên bản": (("meeting", "Thời gian và địa điểm"), ("participants", "Thành phần"), ("content", "Diễn biến và kết luận")),
    "Báo cáo": (("content", "Kết quả, hạn chế và kiến nghị"),),
    "Giấy mời": (("invitee", "Người hoặc đơn vị được mời"), ("meeting", "Thời gian và địa điểm"), ("content", "Nội dung làm việc")),
}

REQUIRED_DETAILS = {"addressee", "meeting", "participants", "invitee", "content"}
SINGLE_LINE = {"parent", "issuer", "number", "code", "place", "date", "subject", "signer", "recorder"}
LOCAL_PARTY_PARENT = "ĐẢNG BỘ PHƯỜNG ĐÔNG HƯNG THUẬN"
LOCAL_PARTY_ISSUER = "ĐẢNG ỦY CÔNG AN PHƯỜNG"
LOCAL_PARTY_PARENT_LAYOUT = "ĐẢNG BỘ PHƯỜNG ĐÔNG HƯNG\nTHUẬN"


def draft_docx(mode: str, kind: str, values) -> bytes:
    if mode not in CATALOGS or kind not in DRAFT_FIELDS:
        raise ValueError("Hệ thể thức hoặc mẫu soạn thảo chưa được hỗ trợ.")

    fields = dict(DRAFT_FIELDS[kind])
    keys = SINGLE_LINE | {"position", "recipients"} | fields.keys()
    data = {key: values.get(key, "").strip() for key in keys}
    if any(len(value) > 12000 or any(
        ord(char) < 32 and char not in "\t\r\n" or ord(char) in (0xFFFE, 0xFFFF)
        for char in value
    ) for value in data.values()):
        raise ValueError("Một trường quá dài hoặc có ký tự không hợp lệ.")
    if any(len(data[key]) > 250 or len(data[key].splitlines()) > 1 for key in SINGLE_LINE):
        raise ValueError("Các trường thông tin đầu văn bản chỉ nhận một dòng, tối đa 250 ký tự.")
    for key, label in {"issuer": "Cơ quan ban hành", "place": "Địa danh", "subject": "Trích yếu",
                       **{key: label for key, label in fields.items() if key in REQUIRED_DETAILS}}.items():
        if not data[key]:
            raise ValueError(f"Vui lòng nhập {label.lower()}.")

    party = mode == "hd05"
    letter = kind == "Công văn"
    abbreviation = CATALOGS[mode][kind]
    number = data["number"] or "…"
    code = data["code"] or "…"
    if party:
        number_line = f"Số {number}-{abbreviation}/{code}"
    elif letter:
        number_line = f"Số: {number}/{code}"
    else:
        number_line = f"Số: {number}/{abbreviation}-{code}"
    calendar = "ngày … tháng … năm …"
    if data["date"]:
        try:
            issued = date.fromisoformat(data["date"])
        except ValueError as exc:
            raise ValueError("Ngày ban hành không hợp lệ.") from exc
        month = f"{issued.month:02d}" if issued.month <= 2 else str(issued.month)
        calendar = f"ngày {issued.day:02d} tháng {month} năm {issued.year}"

    header_size = 14 if party else 12
    left = []
    if data["parent"]:
        parent = data["parent"].upper()
        if party and kind == "Tờ trình" and parent == LOCAL_PARTY_PARENT:
            parent = LOCAL_PARTY_PARENT_LAYOUT
        left.append(_p(parent, size_pt=header_size, align="center", space_after_pt=0))
    left.append(_p(data["issuer"].upper(), size_pt=header_size, bold=True, align="center",
                   bottom_border=not party, space_after_pt=2))
    if party:
        left.append(_p("*", align="center", space_after_pt=2))
    left.append(_p(number_line, size_pt=14 if party else 13, align="center"))
    subject = data["subject"]
    if letter:
        prefix = "về việc " if party else "V/v "
        if not subject.casefold().startswith(prefix.casefold()):
            subject = prefix + subject
        left.append(_p(subject, size_pt=12 if party else 13, align="center", italic=party))
    if party:
        right = [_p("ĐẢNG CỘNG SẢN VIỆT NAM", size_pt=15, bold=True, align="center", bottom_border=True)]
    else:
        right = [
            _p("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", size_pt=12, bold=True, align="center", space_after_pt=0),
            _p("Độc lập - Tự do - Hạnh phúc", size_pt=13, bold=True, align="center", bottom_border=True),
        ]
    right.append(_p(f"{data['place']}, {calendar}", italic=True, align="center"))
    left_width = 4650 if party and kind == "Tờ trình" and data["parent"].upper() == LOCAL_PARTY_PARENT else 4000
    body = [_tbl([[(left_width, left), (9350 - left_width, right)]])]
    if not letter:
        body.extend([
            _p(kind.upper(), size_pt=16 if party else 14, bold=True, align="center", space_before_pt=12),
            _p(subject, bold=True, align="center", bottom_border=not party),
        ])
        if party:
            body.append(_p("-----", align="center"))

    for key, label in DRAFT_FIELDS[kind]:
        lines = [line.strip() for line in data[key].splitlines() if line.strip()]
        if key == "addressee":
            prefix = "Kính trình" if party and kind == "Tờ trình" else "Kính gửi"
            body.extend(_p(f"{prefix}: {line}" if index == 0 else line, align="center")
                        for index, line in enumerate(lines))
        else:
            if key in {"meeting", "participants", "invitee"} and lines:
                lines[0] = f"{label}: {lines[0]}"
            body.extend(_p(line, align="both", first_line_mm=10, italic=key == "basis" and not party,
                           line_rule="exact" if party else "auto", line_val=20 if party else 1.15)
                        for line in lines)

    recipients = [_p("Nơi nhận:", size_pt=14 if party else 12, underline=party,
                     bold=not party, italic=not party)]
    recipients.extend(_p(line.strip(), size_pt=12 if party else 11, space_after_pt=2)
                      for line in data["recipients"].splitlines() if line.strip())
    signature = [_p(line.strip(), bold=True, align="center", space_after_pt=0)
                 for line in data["position"].splitlines() if line.strip()]
    signature.append(_p(data["signer"], bold=True, align="center", space_before_pt=36))
    if kind == "Biên bản" and data["recorder"]:
        recorder = [
            _p("NGƯỜI LẬP BIÊN BẢN", bold=True, align="center"),
            _p(data["recorder"], bold=True, align="center", space_before_pt=36),
        ]
        body.append(_tbl([[(4500, recorder), (4850, signature)]]))
        if data["recipients"]:
            body.extend(recipients)
    else:
        body.append(_tbl([[(4500, recipients), (4850, signature)]]))
    output = BytesIO()
    _write_minimal_docx(output, "".join(body), page_num_size_pt=14 if party else 13)
    return output.getvalue()
