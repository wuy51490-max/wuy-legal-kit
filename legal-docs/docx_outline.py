#!/usr/bin/env python3
"""列出 docx 正文段落序号与文字，供 redline_docx.py 的 edits.json 使用。

用法：
    python3 docx_outline.py <文件.docx> [--start 0] [--limit 200]

序号只数 body 直属的 w:p，从 0 起，与 redline_docx.py 的 para 字段一致。
表格内段落不编号，但会在末尾提示表格数量。
"""
import argparse
import zipfile

from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def qn(tag):
    return f"{{{W}}}{tag}"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("path")
    ap.add_argument("--start", type=int, default=0)
    ap.add_argument("--limit", type=int, default=200)
    args = ap.parse_args()

    with zipfile.ZipFile(args.path) as zf:
        root = etree.fromstring(zf.read("word/document.xml"))
    body = root.find(qn("body"))
    paras = [el for el in body if el.tag == qn("p")]
    tables = [el for el in body if el.tag == qn("tbl")]

    for i, p in enumerate(paras):
        if i < args.start or i >= args.start + args.limit:
            continue
        text = "".join((t.text or "") for t in p.iter(qn("t")))
        text = " ".join(text.split())
        if text:
            print(f"{i:04d}  {text}")
    print(f"\n共 {len(paras)} 个正文段落，{len(tables)} 个表格。"
          f"表格内文字不参与 para 编号。")


if __name__ == "__main__":
    main()
