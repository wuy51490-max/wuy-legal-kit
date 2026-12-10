#!/usr/bin/env python3
"""Minimal DOCX unpack for fill.py.

Compatible with the CLI used by fill.py:
    python3 unpack.py <file.docx> <out_dir> --merge-runs true

Only the behaviour fill.py depends on is implemented: extract the ZIP, merge
adjacent runs with identical formatting, and remove proofing/rsid markers.
"""
import sys
import zipfile
from pathlib import Path

from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def qn(tag):
    return f"{{{W}}}{tag}"


def _rpr_xml(run):
    rpr = run.find(qn("rPr"))
    return None if rpr is None else etree.tostring(rpr)


def _can_merge(a, b):
    ra, rb = _rpr_xml(a), _rpr_xml(b)
    if (ra is None) != (rb is None):
        return False
    return ra is None or ra == rb


def _consolidate_text(run):
    texts = [c for c in run if c.tag == qn("t")]
    for i in range(len(texts) - 1, 0, -1):
        cur, prev = texts[i], texts[i - 1]
        # adjacent if no element between them
        node = prev.getnext()
        adjacent = True
        while node is not None and node is not cur:
            if isinstance(node.tag, str):
                adjacent = False
                break
            node = node.getnext()
        if not adjacent:
            continue
        merged = (prev.text or "") + (cur.text or "")
        prev.text = merged
        if merged[:1].isspace() or merged[-1:].isspace():
            prev.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        run.remove(cur)


def _merge_in_container(parent):
    runs = [c for c in parent if c.tag == qn("r")]
    for run in runs:
        if run.getparent() is not parent:
            continue
        nxt = run.getnext()
        while nxt is not None and nxt.tag == qn("r") and _can_merge(run, nxt):
            after = nxt.getnext()
            for child in list(nxt):
                if child.tag != qn("rPr"):
                    run.append(child)
            parent.remove(nxt)
            nxt = after
        _consolidate_text(run)


def merge_runs(tree):
    root = tree.getroot()
    for err in root.xpath("//w:proofErr", namespaces={"w": W}):
        err.getparent().remove(err)
    for el in root.iter():
        for attr in list(el.attrib):
            if "rsid" in attr.lower():
                del el.attrib[attr]
    for el in root.iter():
        if any(c.tag == qn("r") for c in el):
            _merge_in_container(el)


def main():
    inp, out = Path(sys.argv[1]), Path(sys.argv[2])
    merge = True
    if "--merge-runs" in sys.argv:
        val = sys.argv[sys.argv.index("--merge-runs") + 1].lower()
        merge = val == "true"
    out.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(inp) as zf:
        zf.extractall(out)
    doc = out / "word" / "document.xml"
    if doc.exists() and merge:
        parser = etree.XMLParser(remove_blank_text=False)
        tree = etree.parse(str(doc), parser)
        merge_runs(tree)
        doc.write_bytes(etree.tostring(
            tree, xml_declaration=True, encoding="UTF-8", standalone=True))
    print(f"Unpacked {inp.name}")


if __name__ == "__main__":
    main()
