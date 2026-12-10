#!/usr/bin/env python3
"""Basic DOCX validation used by fill.py.

Checks that the output is a readable ZIP and every XML part parses.
"""
import sys
import zipfile

from lxml import etree


def main():
    path = sys.argv[1]
    with zipfile.ZipFile(path) as zf:
        names = zf.namelist()
        if "[Content_Types].xml" not in names:
            raise SystemExit("ERROR: [Content_Types].xml missing")
        for name in names:
            if name.endswith((".xml", ".rels")):
                etree.fromstring(zf.read(name))
    print("Validation passed")


if __name__ == "__main__":
    main()
