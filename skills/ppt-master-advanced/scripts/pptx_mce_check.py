#!/usr/bin/env python3
"""PPT Master - schema check of slides that hold mc:AlternateContent.

A deck with 3D models (or other Office 2016+ features) wraps them in
mc:AlternateContent: a Choice branch for new PowerPoint and a Fallback
branch for everything else. A plain XSD check skips both. This script
resolves the wrapper one branch at a time and validates each slide against
the PresentationML schema, so a fault in the Fallback picture (what older
PowerPoint actually reads) is not hidden.

Usage:
    python3 pptx_mce_check.py deck.pptx --xsd <dir with pml.xsd> [--branch fallback|choice|both]

The schema folder is the ISO/IEC 29500 transitional set (pml.xsd and the
files it imports), as shipped for example with the pptx skill under
scripts/office/schemas/ISO-IEC29500-4_2016. Expect unknown-element errors
for Microsoft extension namespaces (am3d, p14 ...) on the Choice branch:
the ISO schema does not know them. The Fallback branch should be clean.

Exit code: 0 when the checked branches have no errors, 1 otherwise.
Dependencies: lxml
"""

from __future__ import annotations

import argparse
import copy
import re
import sys
import zipfile
from pathlib import Path

from lxml import etree

MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"


def resolve(root, branch: str):
    root = copy.deepcopy(root)
    for ac in list(root.iter(f"{MC}AlternateContent")):
        pick = ac.find(f"{MC}{'Choice' if branch == 'choice' else 'Fallback'}")
        parent = ac.getparent()
        i = parent.index(ac)
        for k, child in enumerate(list(pick) if pick is not None else []):
            parent.insert(i + k, child)
        parent.remove(ac)
    return root


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("pptx"); ap.add_argument("--xsd", required=True)
    ap.add_argument("--branch", choices=["fallback", "choice", "both"], default="fallback")
    a = ap.parse_args(argv)
    schema = etree.XMLSchema(etree.parse(str(Path(a.xsd) / "pml.xsd")))
    branches = ["fallback", "choice"] if a.branch == "both" else [a.branch]
    z = zipfile.ZipFile(a.pptx)
    bad = {b: 0 for b in branches}
    for name in sorted(n for n in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n)):
        root = etree.fromstring(z.read(name))
        for b in branches:
            if not schema.validate(resolve(root, b)):
                for e in schema.error_log:
                    bad[b] += 1
                    print(f"[{b}] {name}:{e.line} {e.message[:220]}")
    for b in branches:
        print(f"{b}: {bad[b]} error(s)")
    return 1 if bad.get("fallback", 0) or (a.branch == "choice" and bad["choice"]) else 0


if __name__ == "__main__":
    sys.exit(main())
