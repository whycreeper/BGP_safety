#!/usr/bin/env python3
"""第三部分 PPTX 的拆分和重建工具。仅使用 Python 3.9+ 标准库。

首次在仓库中运行时，若两份源文件都不存在，则从第三部分的 PPTX 提取。
编辑 zheng/content.json 时保留每页的文本段数量和顺序。图表与版式
可直接在 PowerPoint 中修改，保存后用 --extract 更新两份源文件。
"""

import argparse
from copy import copy
import json
from pathlib import Path
import posixpath
import re
from tempfile import TemporaryDirectory
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape
from zipfile import ZipFile


HERE = Path(__file__).resolve().parent
LAYOUT = HERE / "zheng" / "layout.zip"
CONTENT = HERE / "zheng" / "content.json"
OUTPUT = HERE.parent / "郑嘉宇部分_深度学习与路由语义及大模型.pptx"

# 只替换文本节点的内容，不重新序列化字体、段落、表格或命名空间。
TEXT = re.compile(r'(<a:t(?:\s+[^>]*)?>)([^<]*)(</a:t>)')


def relationships(package, part, kind):
    folder, name = posixpath.split(part)
    rels = posixpath.join(folder, "_rels", name + ".rels")
    if rels not in package.namelist():
        return {}
    return {
        rel.get("Id"): posixpath.normpath(posixpath.join(folder, rel.get("Target"))).lstrip("/")
        for rel in ET.fromstring(package.read(rels))
        if rel.get("Type", "").endswith("/" + kind) and rel.get("TargetMode") != "External"
    }


def ordered_parts(package):
    """按放映顺序查找页面及其备注，不假设 XML 文件编号连续。"""
    root = "ppt/presentation.xml"
    slides = relationships(package, root, "slide")
    ids = ET.fromstring(package.read(root)).findall("{*}sldIdLst/{*}sldId")
    if not ids:
        raise ValueError("演示文稿没有幻灯片")
    for number, item in enumerate(ids, 1):
        rid = next(k for k in item.attrib if k.endswith("}id"))
        slide = slides[item.get(rid)]
        page = f"第 {number} 页"
        yield slide, page, "正文"
        for notes in relationships(package, slide, "notesSlide").values():
            yield notes, page, "备注"


def decode(raw):
    if "<" in raw:
        raise ValueError("文本段中不能嵌入 XML 标签")
    return ET.fromstring("<t>" + raw + "</t>").text or ""


def encode(item):
    if isinstance(item, dict):
        value, original = item["文本"], item["原始转义"]
        if decode(original) == value:
            return original
    else:
        value = item
    if not isinstance(value, str):
        raise ValueError("文本段必须是字符串")
    return escape(value).replace("\r", "&#13;")


def transform(data, runs, extract):
    xml = data.decode("utf-8")
    matches = list(TEXT.finditer(xml))
    if not extract and (not isinstance(runs, list) or len(runs) != len(matches)):
        raise ValueError(f"需要 {len(matches)} 段文本，请保留原有段数及顺序")
    chunks, start = [], 0
    for i, match in enumerate(matches):
        raw = match.group(2)
        token = f"{{{{{i}}}}}"
        if extract:
            value = decode(raw)
            # 部分导出器会把引号等写成字符引用，保留其原始写法。
            runs.append(value if encode(value) == raw else {"文本": value, "原始转义": raw})
            replacement = token
        else:
            if raw != token:
                raise ValueError("版式与源稿不匹配，请重新提取")
            replacement = encode(runs[i])
        chunks.extend((xml[start:match.start(2)], replacement))
        start = match.end(2)
    chunks.append(xml[start:])
    result = "".join(chunks).encode("utf-8")
    ET.fromstring(result)  # 拒绝 XML 禁用的控制字符，避免发布损坏的文稿。
    return result


def convert(source, output, extract):
    if source.resolve() == output.resolve() or output.resolve() == CONTENT.resolve():
        raise ValueError("源文件和输出文件不能相同")
    pages = {} if extract else json.loads(CONTENT.read_text(encoding="utf-8"))
    output.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=output.parent) as tmp:
        new_file = Path(tmp) / "result.zip"
        with ZipFile(source) as src, ZipFile(new_file, "w") as dst:
            parts = {path: (page, kind) for path, page, kind in ordered_parts(src)}
            if not extract and set(pages) != {page for page, _ in parts.values()}:
                raise ValueError("源稿页数或页号与版式不一致")
            dst.comment = src.comment
            for entry in src.infolist():
                data = src.read(entry)
                if entry.filename in parts:
                    page, kind = parts[entry.filename]
                    if extract:
                        pages.setdefault(page, {})[kind] = []
                    try:
                        data = transform(data, pages[page][kind], extract)
                    except (KeyError, ValueError, ET.ParseError) as error:
                        raise ValueError(f"{page} {kind}：{error}") from error
                dst.writestr(copy(entry), data)
        if extract:
            draft = Path(tmp) / "content.json"
            draft.write_text(json.dumps(pages, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
            draft.replace(CONTENT)
        new_file.replace(output)
    print(f"{len(pages)} 页，已生成 {output}")
    if extract:
        print(CONTENT)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    group = parser.add_mutually_exclusive_group()
    group.add_argument("--extract", type=Path, metavar="PPTX", help="从定稿更新版式和文本源稿")
    group.add_argument("--output", type=Path, default=OUTPUT, help="重建时指定 PPTX 输出路径")
    args = parser.parse_args()
    if args.extract:
        convert(args.extract, LAYOUT, True)
    else:
        if not LAYOUT.exists() and not CONTENT.exists():
            if not OUTPUT.is_file():
                parser.error(f"请先下载仓库根目录中的 {OUTPUT.name}")
            convert(OUTPUT, LAYOUT, True)
        if not LAYOUT.is_file() or not CONTENT.is_file():
            parser.error("版式或文本缺失，请先备份现有修改，再用 --extract 从定稿提取")
        convert(LAYOUT, args.output, False)
