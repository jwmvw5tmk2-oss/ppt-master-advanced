#!/usr/bin/env python3
"""PPT Master - post-export fixes for right-to-left (Arabic, Hebrew, Persian) decks.

Run after svg_to_pptx.py on an RTL deck. Writes a new file; the input is kept.

  1. Latin-only paragraphs inside RTL text get rtl="0". Without it PowerPoint
     lays out a handle, an e-mail or a URL right-to-left and moves its
     punctuation: "@SaudiDRPY" shows as "SaudiDRPY@". Paragraphs with any
     RTL letter are left alone.
  2. xml:space="preserve" on <a:t> is removed (optional --keep-space keeps it).
     The attribute is legal but not needed by PowerPoint for DrawingML text,
     and some older readers reject it.
  3. Media part names with non-ASCII characters (e.g. Arabic image file names)
     are reported. Rename the image files to ASCII and export again: PowerPoint
     may offer to repair a deck whose part names are not plain ASCII.

Usage:
    python3 pptx_rtl_fix.py deck.pptx -o deck_fixed.pptx [--keep-space]

Dependencies: lxml
"""

from __future__ import annotations

import argparse
import re
import sys
import zipfile

from lxml import etree

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
RTL_CHARS = re.compile("[֐-ࣿיִ-﷿ﹰ-﻿]")
LATIN = re.compile("[A-Za-z]")
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
SLIDE_PART = re.compile(r"ppt/(slides|slideLayouts|slideMasters|notesSlides)/[^/]+\.xml$")


def fix_part(data: bytes, keep_space: bool) -> tuple[bytes, int, int]:
    root = etree.fromstring(data)
    ltr = spaces = 0
    for p in root.iter(f"{{{A}}}p"):
        text = "".join(t.text or "" for t in p.iter(f"{{{A}}}t"))
        if not text.strip() or RTL_CHARS.search(text) or not LATIN.search(text):
            continue
        ppr = p.find(f"{{{A}}}pPr")
        if ppr is None:
            ppr = etree.Element(f"{{{A}}}pPr")
            p.insert(0, ppr)
        if ppr.get("rtl") != "0":
            ppr.set("rtl", "0")
            ltr += 1
        for r in p.iter(f"{{{A}}}rtl"):  # run-level RTL flag
            r.getparent().remove(r)
    if not keep_space:
        for t in root.iter(f"{{{A}}}t"):
            if XML_SPACE in t.attrib:
                del t.attrib[XML_SPACE]
                spaces += 1
    out = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    return out, ltr, spaces


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("pptx"); ap.add_argument("-o", "--output", required=True)
    ap.add_argument("--keep-space", action="store_true", help="keep xml:space on <a:t>")
    a = ap.parse_args(argv)
    if a.output == a.pptx:
        print("write to a new file (-o) so the export stays as it was", file=sys.stderr)
        return 2
    zin = zipfile.ZipFile(a.pptx)
    zout = zipfile.ZipFile(a.output, "w", zipfile.ZIP_DEFLATED)
    ltr = spaces = 0
    odd = []
    for it in zin.infolist():
        data = zin.read(it.filename)
        if SLIDE_PART.match(it.filename):
            data, n1, n2 = fix_part(data, a.keep_space)
            ltr += n1; spaces += n2
        if not it.filename.isascii():
            odd.append(it.filename)
        zout.writestr(it, data)
    zout.close()
    print(f"Latin-only paragraphs set to LTR: {ltr}")
    print(f"xml:space attributes removed: {spaces}")
    if odd:
        print("Non-ASCII part names (rename the source files to ASCII and export again):")
        for n in odd:
            print("  " + n)
    print(f"saved {a.output}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
