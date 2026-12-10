#!/usr/bin/env python3
"""Minimal DOCX pack for fill.py.

CLI compatible with the call made by fill.py:
    python3 pack.py <dir> <out.docx> --original <template.docx> --validate false
"""
import sys
import zipfile
from pathlib import Path


def main():
    src = Path(sys.argv[1])
    out = Path(sys.argv[2])
    original = None
    if "--original" in sys.argv:
        original = Path(sys.argv[sys.argv.index("--original") + 1])
    out.parent.mkdir(parents=True, exist_ok=True)

    names = []
    if original and original.exists():
        with zipfile.ZipFile(original) as zf:
            names = zf.namelist()

    files = {str(p.relative_to(src)): p for p in src.rglob("*") if p.is_file()}
    order = []
    if "[Content_Types].xml" in files:
        order.append("[Content_Types].xml")
    for n in names:
        if n != "[Content_Types].xml" and n in files and n not in order:
            order.append(n)
    for n in files:
        if n not in order:
            order.append(n)

    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zf:
        for n in order:
            zf.writestr(n, files[n].read_bytes(),
                        compress_type=zipfile.ZIP_DEFLATED)
    print(f"Packed {out.name}")


if __name__ == "__main__":
    main()
