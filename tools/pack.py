"""Offline manifest preview and optional ZIP writer for trusted local inputs."""
import argparse
import hashlib
import io
import os
from pathlib import Path
import re
import stat
import sys
import tempfile
import unicodedata
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile, ZipInfo, is_zipfile

HEADER = ["编号", "文件名称", "本次处理"]
ACTIONS = ("本次打包", "原包已有", "仅供对照", "待补")
LIMIT = 32 * 1024 * 1024


def require(test, message="格式不明确，请检查清单"):
    if not test:
        raise ValueError(message)


def tag(element):
    return element.tag.split("}")[-1]


def text(element):
    return "".join(t.text or "" for t in element.iterfind(".//{*}t"))


def read_xml(z, path):
    raw = z.read(path)
    require(b"\0" not in raw and b"<!DOCTYPE" not in raw.upper()
            and b"<!ENTITY" not in raw.upper(), "不支持含实体声明或非 UTF-8 的 XML")
    return ET.fromstring(raw.decode("utf-8-sig"))


def word(z):
    body = read_xml(z, "word/document.xml").find("{*}body")
    title = "本次打包附件清单"
    nodes = [n for n in body if tag(n) != "sectPr"]
    while nodes and tag(nodes[-1]) == "p" and not text(nodes[-1]) and not nodes[-1].findall("{*}r"):
        nodes.pop()
    require(len(nodes) >= 2 and tag(nodes[-1]) == "tbl"
            and [p for p in body.iterfind(".//{*}p") if text(p).strip() == title] == [nodes[-2]]
            and text(nodes[-2]) == title, "请检查文末清单标题和表格")
    table = nodes[-1]
    forbidden = {"del", "delText", "ins", "moveFrom", "moveTo", "sdt", "ruby", "gridSpan",
                 "gridBefore", "gridAfter", "hMerge", "vMerge", "vanish", "webHidden", "hidden",
                 "fldChar", "instrText", "fldSimple", "drawing", "object", "br", "tab", "cr",
                 "hyperlink", "numPr", "altChunk", "AlternateContent"}
    require(not any(tag(e) in forbidden for n in nodes[-2:] for e in n.iter()))
    require(len(table.findall("{*}tblGrid/{*}gridCol")) == 3
            and all(tag(e) in ("tblPr", "tblGrid", "tr") for e in table))
    rows = []
    for row in table.findall("{*}tr"):
        cells = row.findall("{*}tc")
        require(len(cells) == 3 and all(len(c.findall("{*}p")) == 1 for c in cells))
        rows.append([text(c) for c in cells])
    require(len(rows) == len(table.findall(".//{*}tr")))
    return rows


def literal(item):
    require(len(item) > 0 and (len(item) == 1 and tag(item[0]) == "t"
            or all(tag(v) == "r" and len(v.findall("{*}t")) == 1 for v in item)))
    require(len(item.findall(".//{*}t")) == len(item))
    return text(item)


def excel(z):
    sheets = read_xml(z, "xl/workbook.xml").find("{*}sheets")
    targets = [s for s in sheets if s.get("name") == "打包附件"]
    require(len(targets) == 1 and targets[0].get("state", "visible") == "visible",
            "需要一张名为打包附件且可见的工作表")
    ids = [v for k, v in targets[0].attrib.items() if k.endswith("}id")]
    rels = read_xml(z, "xl/_rels/workbook.xml.rels")
    links = [e for e in rels if [e.get("Id")] == ids]
    require(len(links) == 1 and links[0].get("Type", "").endswith("/worksheet")
            and links[0].get("TargetMode", "Internal") == "Internal")
    path = links[0].get("Target", "").removeprefix("/xl/")
    require(re.fullmatch(r"worksheets/[\w.-]+\.xml", path))
    sheet = read_xml(z, "xl/" + path)
    require(len(sheet.findall("{*}sheetData")) == 1)
    for e in sheet.iter():
        require(tag(e) not in {"f", "mergeCell", "drawing", "hyperlink", "AlternateContent"}
                and all(e.get(k, "0") in ("0", "false") for k in ("hidden", "zeroHeight"))
                and all(float(e.get(k, "1")) > 0 for k in ("width", "ht")),
                "请检查隐藏、公式、合并及链接")
    shared = (read_xml(z, "xl/sharedStrings.xml").findall("{*}si")
              if "xl/sharedStrings.xml" in z.namelist() else [])
    rows = []
    for row in sheet.find("{*}sheetData"):
        require(tag(row) == "row" and all(tag(c) == "c" for c in row))
        cells = [c for c in row if len(c)]
        if not cells:
            continue
        n = str(len(rows) + 1)
        require(row.get("r") == n and [c.get("r") for c in cells] == [k+n for k in "ABC"],
                "请从 A1 连续填写三列")
        values = []
        for c in cells:
            kind = c.get("t", "n")
            require(len(c) == 1)
            if kind == "inlineStr":
                require(tag(c[0]) == "is")
                value = literal(c[0])
            else:
                require(tag(c[0]) == "v" and not len(c[0]))
                value = c[0].text or ""
                if kind == "s":
                    require(value.isdigit() and int(value) < len(shared))
                    value = literal(shared[int(value)])
                else:
                    require(kind == "str", "请按文本保存清单编号和其他字段")
            values.append(value)
        rows.append(values)
    return rows


def parse(data, suffix):
    require(suffix in (".docx", ".xlsx"), "仅接受 docx 或 xlsx")
    with ZipFile(io.BytesIO(data)) as z:
        require(len(z.infolist()) == len(set(z.namelist())) <= 2000
                and sum(x.file_size for x in z.infolist()) <= LIMIT * 2)
        rows = word(z) if suffix == ".docx" else excel(z)
    require(rows and rows[0] == HEADER, "三列表头不符")
    seen, names, parts = set(), set(), {}
    for i, (number, name, action) in enumerate(rows[1:], 2):
        msg = f"第 {i} 行编号、文件名或状态有误"
        require(re.fullmatch(r"[0-9]{1,4}(-[0-9]{2})?", number), msg)
        key = tuple(map(int, number.split("-")))
        require(all(key) and key not in seen and parts.setdefault(key[0], len(key)) == len(key), msg)
        require(action in ACTIONS and name and name == name.strip() and not name.startswith((".", "~", "$"))
                and not name.endswith(".") and not re.search(r'[/\\:*?"<>|]', name)
                and not any(unicodedata.category(c).startswith("C") for c in name), msg)
        canonical = normalize(name)
        require(canonical not in names and not re.fullmatch(
            r"(con|prn|aux|nul|com[1-9]|lpt[1-9])", canonical.split(".")[0].rstrip()), msg)
        prefix = re.match(r"^([0-9]{1,4}(?:-[0-9]{2})?)[_ ]", name)
        require(not prefix or key == tuple(map(int, prefix[1].split("-"))), msg)
        names.add(canonical)
        seen.add(key)
    require(any(r[2] == ACTIONS[0] for r in rows[1:]), "无选入项")
    return rows[1:]


def normalize(name):
    return unicodedata.normalize("NFC", name).casefold()


def read_file(path):
    st = path.lstat()
    require(stat.S_ISREG(st.st_mode) and st.st_nlink == 1 and 0 < st.st_size <= LIMIT
            and not getattr(st, "st_flags", 0) & 0x8000, "文件为空、过大、隐藏或不是普通独立文件")
    with os.fdopen(os.open(path, os.O_RDONLY | os.O_NOFOLLOW | os.O_NONBLOCK), "rb") as f:
        require(os.path.samestat(st, os.fstat(f.fileno())))
        raw = f.read(LIMIT + 1)
        require(len(raw) == st.st_size)
        return raw


def plan(doc):
    require(hasattr(os, "O_NOFOLLOW"), "需要支持 O_NOFOLLOW 的本地系统")
    require(doc.absolute() == doc.resolve(strict=True), "请使用无链接的直接路径")
    source = read_file(doc)
    rows = parse(source, doc.suffix.lower())
    files = list(doc.parent.iterdir())
    payload, hashes, total = {}, set(), 0
    for number, name, action in rows:
        if action != ACTIONS[0]:
            print("排除", number, action)
            continue
        matches = [p for p in files if normalize(p.name) == normalize(name)]
        require(len(matches) == 1 and matches[0] != doc, f"{number} 缺件或重名")
        f = matches[0]
        ext = f.suffix.lower()
        require(ext in {".txt", ".pdf", ".jpg", ".jpeg", ".png"}, "示范工具仅支持文本、PDF、JPEG 和 PNG")
        data = read_file(f)
        total += len(data)
        require(total <= 128 * 1024 * 1024 and not is_zipfile(io.BytesIO(data)),
                "总量超限或包含压缩包")
        if ext == ".txt":
            require("\0" not in data.decode("utf-8-sig"))
        else:
            signature = {".pdf": b"%PDF-", ".png": b"\x89PNG\r\n\x1a\n"}.get(ext, b"\xff\xd8\xff")
            require(data.startswith(signature), "扩展名与文件内容不符")
        sha = hashlib.sha256(data).hexdigest()
        require(sha not in hashes, "文件内容重复")
        hashes.add(sha)
        if re.search("ATO|税务|税号|护照|身份证|个人资料", name, re.I):
            print("提醒：可能含敏感资料，核对收件范围")
        print("选入", number, name, sha)
        payload[f"{len(payload)+1:03d}_附件{number}/{name}"] = data
    return payload


def archive(payload):
    buf = io.BytesIO()
    with ZipFile(buf, "w") as z:
        for path, data in payload.items():
            z.writestr(ZipInfo(path), data)
    with ZipFile(buf) as z:
        require(z.namelist() == list(payload) and all(z.read(k) == v for k, v in payload.items()))
    return buf.getvalue()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("document", type=Path)
    parser.add_argument("--output", type=Path)
    parser.add_argument("--confirm")
    args = parser.parse_args()
    require(bool(args.output) == bool(args.confirm), "输出和确认摘要须一起指定")
    require(hasattr(os, "O_NOFOLLOW") and args.document.absolute() == args.document.resolve(strict=True),
            "请使用无链接的本地路径和支持 O_NOFOLLOW 的系统")
    before = read_file(args.document)
    buf = archive(plan(args.document))
    require(before == read_file(args.document), "主件发生变化")
    digest = hashlib.sha256(hashlib.sha256(before).digest() + buf).hexdigest()
    print("预览摘要", digest)
    if args.output:
        require(args.confirm == digest, "预览摘要已变化")
        out = args.output
        require(out.suffix.lower() == ".zip" and out.parent.resolve(strict=True) == out.parent.absolute())
        with tempfile.NamedTemporaryFile(dir=out.parent) as stream:
            stream.write(buf)
            stream.flush()
            os.fsync(stream.fileno())
            os.link(stream.name, out)
        print("已生成，请复核后再使用")


if __name__ == "__main__":
    try:
        main()
    except (OSError, ValueError, BadZipFile, ET.ParseError, KeyError, RuntimeError) as exc:
        sys.exit(f"已停止。{exc}")
