#!/usr/bin/env python3
"""仅使用 Python 标准库提取 DOCX 的正文、公式、表格及嵌入式图片。"""

import argparse
from pathlib import Path
import sys
import xml.etree.ElementTree as ET
import zipfile

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W = f"{{{W_NS}}}"
M = f"{{{M_NS}}}"
NS = {"w": W_NS}
PROJECT_ROOT = Path(__file__).resolve().parent.parent
IMAGE_OUTPUT_DIR = PROJECT_ROOT / "inbox" / "extracted_images"


def paragraph_text(paragraph):
    """按顺序拼接普通文本与公式，避免嵌套公式重复提取。"""
    chunks = []

    def visit(node):
        if node.tag in (f"{M}oMath", f"{M}oMathPara"):
            formula = "".join(
                text_node.text or "" for text_node in node.iter(f"{M}t")
            )
            chunks.append(f"【公式：{formula}】")
            return

        if node.tag == f"{W}t":
            chunks.append(node.text or "")
        elif node.tag == f"{W}tab":
            chunks.append("\t")
        elif node.tag in (f"{W}br", f"{W}cr"):
            chunks.append("\n")

        for child in node:
            visit(child)

    for child in paragraph:
        visit(child)
    return "".join(chunks)


def table_rows(table):
    """逐行提取表格，单元格之间使用制表符分隔。"""
    for row in table.findall("w:tr", NS):
        cells = []
        for cell in row.findall("w:tc", NS):
            paragraphs = (
                paragraph_text(node).strip()
                for node in cell.findall(".//w:p", NS)
            )
            cells.append("\n".join(text for text in paragraphs if text))
        if any(cells):
            yield "\t".join(cells)


def iter_blocks(parent):
    """按文档顺序遍历正文块，兼容内容控件等包裹结构。"""
    for child in parent:
        if child.tag in (f"{W}p", f"{W}tbl"):
            yield child
        elif child.tag != f"{W}sectPr":
            yield from iter_blocks(child)


def extract_images(archive):
    """提取 word/media/ 中的嵌入图片，返回项目相对路径。"""
    media_members = sorted(
        name
        for name in archive.namelist()
        if name.startswith("word/media/") and not name.endswith("/")
    )
    if not media_members:
        return []

    IMAGE_OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    image_paths = []
    for member in media_members:
        filename = Path(member).name
        if not filename:
            continue
        destination = IMAGE_OUTPUT_DIR / filename
        destination.write_bytes(archive.read(member))
        image_paths.append(destination.relative_to(PROJECT_ROOT).as_posix())
    return image_paths


def extract_docx(path):
    if path.suffix.lower() != ".docx":
        raise ValueError("仅支持 .docx 文件")

    with zipfile.ZipFile(path) as archive:
        try:
            document_xml = archive.read("word/document.xml")
        except KeyError as exc:
            raise ValueError("无效的 DOCX：缺少 word/document.xml") from exc

        root = ET.fromstring(document_xml)
        body = root.find("w:body", NS)
        if body is None:
            raise ValueError("无效的 DOCX：缺少正文")
        image_paths = extract_images(archive)

    lines = []
    for block in iter_blocks(body):
        if block.tag == f"{W}p":
            text = paragraph_text(block).strip()
            if text:
                lines.append(text)
        else:
            lines.extend(table_rows(block))
    return "\n".join(lines), image_paths


def main():
    # 在 Windows 终端和重定向场景下统一使用 UTF-8，避免中文乱码。
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")

    parser = argparse.ArgumentParser(description="提取 DOCX 正文、公式、表格及嵌入式图片")
    parser.add_argument("docx", type=Path, help="待读取的 .docx 文件路径")
    args = parser.parse_args()

    try:
        text, image_paths = extract_docx(args.docx)
    except (OSError, ValueError, zipfile.BadZipFile, ET.ParseError) as exc:
        print(f"读取失败：{exc}", file=sys.stderr)
        return 1

    if text:
        print(text)
    if image_paths:
        if text:
            print()
        print("提取出的图片路径清单（请按需提供给 AI 看图识别）：")
        for image_path in image_paths:
            print(f"- {image_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
