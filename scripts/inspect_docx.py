#!/usr/bin/env python3
"""
Inspect a Word (.docx) file and print every non-empty paragraph in both the main
document body and nested tables with stable location IDs for insert_crossrefs.py.
"""

import argparse
import zipfile
import lxml.etree as ET

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def w(tag: str) -> str:
    return f"{{{W_NS}}}{tag}"


def get_text(elem) -> str:
    return "".join(t.text or "" for t in elem.findall(f".//{w('t')}"))


def inspect_docx(path: str) -> str:
    with zipfile.ZipFile(path, "r") as z:
        has_numbering = "word/numbering.xml" in z.namelist()
        doc_root = ET.fromstring(z.read("word/document.xml"))

    body = doc_root.find(w("body"))
    lines = [f"# File: {path}", f"# Has word/numbering.xml: {has_numbering}", ""]

    body_p_idx = 0
    tbl_idx = 0
    for child in body:
        if child.tag == w("p"):
            txt = get_text(child).strip()
            if txt:
                lines.append(f"[body:p{body_p_idx}] {txt}")
            body_p_idx += 1
        elif child.tag == w("tbl"):
            lines.append(f"=== TABLE {tbl_idx} ===")
            for r_i, tr in enumerate(child.findall(w("tr"))):
                for c_i, tc in enumerate(tr.findall(w("tc"))):
                    for p_i, p in enumerate(tc.findall(w("p"))):
                        txt = get_text(p).strip()
                        if txt:
                            lines.append(f"  [tbl{tbl_idx}:r{r_i}:c{c_i}:p{p_i}] {txt}")
            tbl_idx += 1

    return "\n".join(lines) + "\n"


def main():
    parser = argparse.ArgumentParser(description="Inspect .docx structure and paragraph IDs.")
    parser.add_argument("input", help="Path to input .docx file")
    parser.add_argument("--out", "-o", help="Optional output text file path (UTF-8)")
    args = parser.parse_args()

    report = inspect_docx(args.input)
    if args.out:
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(report)
        print(f"Wrote {len(report.splitlines())} lines to {args.out}")
    else:
        print(report)


if __name__ == "__main__":
    main()
