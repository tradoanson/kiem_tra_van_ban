"""Build and apply review choices to the actual exported Word package."""

from copy import deepcopy
from difflib import SequenceMatcher
from io import BytesIO
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree

from .auto_fixer import W

DOCUMENT = "word/document.xml"
CONTAINERS = {W + name for name in ("document", "body", "tbl", "tr", "tc")}


def _text(nodes):
    return "".join("\n" if child.tag == W + "br" else (child.text or "")
                   for node in nodes for child in node.iter(W + "t", W + "br")
                   if next(child.iterancestors(W + "del"), None) is None).strip()


def _key(node, proposed):
    if node.tag == W + "sectPr":
        return (node.tag, "")
    if node.tag not in {W + name for name in ("p", "tbl", "tr", "tc")}:
        return etree.tostring(node)
    tags = {W + "t", W + "delText"} if proposed else {W + "t"}
    return (node.tag, "".join(
        child.text or "" for child in node.iter()
        if child.tag in tags and not (
            proposed and child.tag == W + "t" and next(child.iterancestors(W + "ins"), None) is not None
        )
    ))


def _display(nodes):
    text = _text(nodes)
    properties = []
    for node in nodes:
        for child in node.iter():
            if child.tag in {W + "sz", W + "jc", W + "spacing", W + "ind", W + "pgMar", W + "pgSz"}:
                if any(etree.QName(a).localname.endswith("Change") for a in child.iterancestors()
                       if isinstance(a.tag, str)):
                    continue
                name = {"sz": "Cỡ chữ", "jc": "Căn lề", "spacing": "Giãn dòng/đoạn",
                        "ind": "Thụt dòng", "pgMar": "Lề trang", "pgSz": "Khổ trang"}[etree.QName(child).localname]
                value = ", ".join(f"{etree.QName(k).localname}={v}" for k, v in child.attrib.items())
                if child.tag == W + "sz" and child.get(W + "val", "").isdigit():
                    value = f'{int(child.get(W + "val")) / 2:g} pt'
                properties.append(f"{name}: {value}")
    return " · ".join(([text] if text else []) + list(dict.fromkeys(properties)))


def _label(nodes):
    names = {"pPr": "Căn lề, thụt đầu dòng hoặc giãn đoạn",
             "rPr": "Định dạng chữ", "sectPr": "Thiết lập trang",
             "p": "Đoạn văn", "r": "Nội dung hoặc định dạng chữ",
             "ins": "Chèn chữ", "del": "Xóa chữ", "pgMar": "Lề trang",
             "pgSz": "Khổ và hướng trang"}
    return ", ".join(dict.fromkeys(names.get(etree.QName(n).localname, etree.QName(n).localname)
                                   for n in nodes if isinstance(n.tag, str)))


class WordReview:
    def __init__(self, original: bytes, proposed: bytes):
        self.original = original
        with ZipFile(BytesIO(original)) as source, ZipFile(BytesIO(proposed)) as fixed:
            self.old = {name: source.read(name) for name in source.namelist()}
            self.new = {name: fixed.read(name) for name in fixed.namelist()}
        self.items = []
        self.package_parts = [
            name for name in sorted(self.old.keys() | self.new.keys())
            if name != DOCUMENT and self.old.get(name) != self.new.get(name)
        ]
        linked_parts = set(self.package_parts) - {"word/settings.xml"}
        self.page_choice = None
        if linked_parts:
            self.page_choice = self._choice("Số trang và thiết lập trang liên quan",
                                            "Đầu trang và thiết lập trang", "Thiết lập hiện tại",
                                            "Áp dụng thay đổi phần đầu trang, số trang và tham chiếu liên quan")
        self.build = self._plan(
            etree.fromstring(self.old[DOCUMENT]), etree.fromstring(self.new[DOCUMENT]), "Thân văn bản"
        )

    def _choice(self, label, location, before, after):
        item_id = len(self.items) + 1
        self.items.append(dict(id=item_id, label=label, location=location,
                               before=before[:600], after=after[:600]))
        return item_id

    def _segment(self, old, new, location):
        if self.page_choice and any(
            node.tag == W + "sectPr" or next(node.iter(W + "sectPr"), None) is not None
            for node in [*old, *new]
        ):
            item_id = self.page_choice
        else:
            before, after = _display(old), _display(new)
            label = _label(new or old) or "Cấu trúc văn bản"
            if "ĐÔNG HƯNG\nTHUẬN" in _text(new) and "ĐÔNG HƯNG\nTHUẬN" not in _text(old):
                label = "Áp dụng bố cục năm dòng của Tờ trình Đảng ủy Công an phường"
            item_id = self._choice(label, location, before, after)
        return lambda selected: [deepcopy(n) for n in (new if item_id in selected else old)]

    def _plan(self, old, new, location):
        if etree.tostring(old) == etree.tostring(new):
            return lambda selected: deepcopy(old)
        if old.tag != new.tag or old.attrib != new.attrib or old.text != new.text or old.tail != new.tail:
            segment = self._segment([old], [new], location)
            return lambda selected: segment(selected)[0]
        if old.tag == W + "p":
            # Keep paired insertions/deletions and any replacement runs together.
            # Paragraph properties are independent of those text revisions.
            old_props = [n for n in old if n.tag == W + "pPr"]
            new_props = [n for n in new if n.tag == W + "pPr"]
            old_runs = [n for n in old if n.tag != W + "pPr"]
            new_runs = [n for n in new if n.tag != W + "pPr"]
            children = []
            for a, b in ((old_props, new_props), (old_runs, new_runs)):
                if [etree.tostring(n) for n in a] == [etree.tostring(n) for n in b]:
                    children.append(lambda selected, a=a: [deepcopy(n) for n in a])
                else:
                    children.append(self._segment(a, b, location))
        elif old.tag in CONTAINERS:
            children = []
            a, b = list(old), list(new)
            matcher = SequenceMatcher(None, [_key(n, False) for n in a],
                                      [_key(n, True) for n in b], autojunk=False)
            for op, i, j, k, l in matcher.get_opcodes():
                if op == "equal" or (
                    op == "replace" and j-i == l-k and all(x.tag == y.tag for x, y in zip(a[i:j], b[k:l]))
                ):
                    for offset, (x, y) in enumerate(zip(a[i:j], b[k:l]), start=i+1):
                        child = self._plan(x, y, f"{location} / {_label([x]) or 'phần'} {offset}")
                        children.append(lambda selected, child=child: [child(selected)])
                else:
                    children.append(self._segment(a[i:j], b[k:l], location))
        else:
            segment = self._segment([old], [new], location)
            return lambda selected: segment(selected)[0]

        def build(selected):
            result = deepcopy(old)
            for node in list(result):
                result.remove(node)
            for child in children:
                result.extend(child(selected))
            return result
        return build

    def export(self, selected: set[int]) -> bytes:
        if not selected:
            return self.original
        parts = self.old.copy()
        parts[DOCUMENT] = etree.tostring(self.build(selected), encoding="UTF-8",
                                         xml_declaration=True, standalone=True)
        for name in self.package_parts:
            if name != "word/settings.xml" and self.page_choice not in selected:
                continue
            if name in self.new:
                parts[name] = self.new[name]
            else:
                parts.pop(name, None)
        output = BytesIO()
        with ZipFile(output, "w", ZIP_DEFLATED) as archive:
            for name, data in parts.items():
                archive.writestr(name, data)
        return output.getvalue()
