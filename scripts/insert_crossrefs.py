#!/usr/bin/env python3
"""
Inject a numbered bibliography and live Word cross-reference fields (REF fields
with bookmarks) into a .docx file based on a JSON configuration, preserving all
original styles, tables, equations, images, headers, and footers.
"""

import argparse
import copy
import json
import re
import zipfile
import lxml.etree as ET

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"


def w(tag: str) -> str:
    return f"{{{W_NS}}}{tag}"


def bm_name(prefix: str, ref_num: int) -> str:
    return f"{prefix}{ref_num:04d}"


def resolve_paragraph(doc_root, location: str):
    """Resolve a location ID ('body:p5' or 'tbl2:r3:c0:p11') to its w:p element."""
    body = doc_root.find(w("body"))
    m_body = re.fullmatch(r"body:p(\d+)", location)
    if m_body:
        ps = body.findall(w("p"))
        idx = int(m_body.group(1))
        if idx >= len(ps):
            raise IndexError(f"Location {location} out of range (body has {len(ps)} paragraphs)")
        return ps[idx]

    m_tbl = re.fullmatch(r"tbl(\d+):r(\d+):c(\d+):p(\d+)", location)
    if m_tbl:
        t_i, r_i, c_i, p_i = map(int, m_tbl.groups())
        tbls = body.findall(w("tbl"))
        tc = tbls[t_i].findall(w("tr"))[r_i].findall(w("tc"))[c_i]
        return tc.findall(w("p"))[p_i]

    raise ValueError(f"Invalid location ID format: {location!r}")


def make_ref_field_runs(ref_num: int, base_rPr, bm_prefix: str, font_ascii: str, superscript: bool = True):
    """Create the 5 w:r elements for a live Word REF field with cached display [ref_num]."""
    def make_rPr():
        rPr = copy.deepcopy(base_rPr) if base_rPr is not None else ET.Element(w("rPr"))
        rFonts = rPr.find(w("rFonts"))
        if rFonts is None:
            rFonts = ET.Element(w("rFonts"))
            rPr.insert(0, rFonts)
        rFonts.set(w("ascii"), font_ascii)
        rFonts.set(w("hAnsi"), font_ascii)
        rFonts.set(w("cs"), font_ascii)
        va = rPr.find(w("vertAlign"))
        if superscript:
            if va is None:
                va = ET.SubElement(rPr, w("vertAlign"))
            va.set(w("val"), "superscript")
        else:
            if va is not None:
                rPr.remove(va)
        return rPr

    runs = []
    # 1. fldChar begin
    r1 = ET.Element(w("r"))
    r1.append(make_rPr())
    ET.SubElement(r1, w("fldChar")).set(w("fldCharType"), "begin")
    runs.append(r1)

    # 2. instrText
    r2 = ET.Element(w("r"))
    r2.append(make_rPr())
    instr = ET.SubElement(r2, w("instrText"))
    instr.set(f"{{{XML_NS}}}space", "preserve")
    instr.text = f" REF {bm_name(bm_prefix, ref_num)} \\r \\h "
    runs.append(r2)

    # 3. fldChar separate
    r3 = ET.Element(w("r"))
    r3.append(make_rPr())
    ET.SubElement(r3, w("fldChar")).set(w("fldCharType"), "separate")
    runs.append(r3)

    # 4. cached display text
    r4 = ET.Element(w("r"))
    r4.append(make_rPr())
    t4 = ET.SubElement(r4, w("t"))
    t4.text = f"[{ref_num}]"
    runs.append(r4)

    # 5. fldChar end
    r5 = ET.Element(w("r"))
    r5.append(make_rPr())
    ET.SubElement(r5, w("fldChar")).set(w("fldCharType"), "end")
    runs.append(r5)

    return runs


def collect_text_segments(p):
    segments = []
    full_text = ""
    for child in list(p):
        if child.tag == w("r"):
            if child.find(w("fldChar")) is not None or child.find(w("instrText")) is not None:
                continue
            for t in child.findall(w("t")):
                txt = t.text or ""
                if txt:
                    start = len(full_text)
                    full_text += txt
                    segments.append((child, t, start, len(full_text)))
    return segments, full_text


def insert_citation_in_paragraph(p, anchor: str, replace_trailing: int, ref_nums, bm_prefix: str, font_ascii: str, superscript: bool):
    segments, full_text = collect_text_segments(p)
    pos = full_text.find(anchor)
    if pos == -1:
        raise ValueError(f"Anchor not found: {anchor!r}\nParagraph text: {full_text[:200]}")

    end_pos = pos + len(anchor)
    cut_start = end_pos - replace_trailing

    if replace_trailing > 0:
        for _, t_elem, s, e in segments:
            if e <= cut_start or s >= end_pos:
                continue
            txt = t_elem.text or ""
            del_s = max(0, cut_start - s)
            del_e = min(len(txt), end_pos - s)
            new_txt = txt[:del_s] + txt[del_e:]
            t_elem.text = new_txt
            if new_txt.startswith(" ") or new_txt.endswith(" "):
                t_elem.set(f"{{{XML_NS}}}space", "preserve")
        segments, full_text = collect_text_segments(p)
        insert_pos = cut_start
    else:
        insert_pos = end_pos

    target_seg = None
    for seg in segments:
        _, _, s, e = seg
        if s < insert_pos <= e:
            target_seg = seg
            break
    if target_seg is None:
        raise ValueError(f"Could not locate insert_pos={insert_pos} for anchor={anchor!r}")

    run_elem, t_elem, s, _ = target_seg
    base_rPr = run_elem.find(w("rPr"))
    offset = insert_pos - s
    txt = t_elem.text or ""

    ref_runs = []
    for rn in ref_nums:
        ref_runs.extend(make_ref_field_runs(rn, base_rPr, bm_prefix, font_ascii, superscript=superscript))

    parent_idx = list(p).index(run_elem)
    if offset == len(txt):
        for i, rr in enumerate(ref_runs):
            p.insert(parent_idx + 1 + i, rr)
    else:
        left_txt = txt[:offset]
        right_txt = txt[offset:]
        t_elem.text = left_txt
        if left_txt.startswith(" ") or left_txt.endswith(" "):
            t_elem.set(f"{{{XML_NS}}}space", "preserve")

        right_run = ET.Element(w("r"))
        if base_rPr is not None:
            right_run.append(copy.deepcopy(base_rPr))
        right_t = ET.SubElement(right_run, w("t"))
        right_t.text = right_txt
        if right_txt.startswith(" ") or right_txt.endswith(" "):
            right_t.set(f"{{{XML_NS}}}space", "preserve")

        for i, rr in enumerate(ref_runs):
            p.insert(parent_idx + 1 + i, rr)
        p.insert(parent_idx + 1 + len(ref_runs), right_run)


def ensure_bracket_numbering(files: dict, font_ascii: str, font_east_asia: str, sz_half_pt: int) -> int:
    """Create or extend word/numbering.xml with a dedicated decimal '[%1]' list and return its numId."""
    if "word/numbering.xml" not in files:
        xml_str = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="{W_NS}">
  <w:abstractNum w:abstractNumId="0">
    <w:multiLevelType w:val="singleLevel"/>
    <w:lvl w:ilvl="0">
      <w:start w:val="1"/>
      <w:numFmt w:val="decimal"/>
      <w:lvlText w:val="[%1]"/>
      <w:lvlJc w:val="left"/>
      <w:pPr><w:ind w:left="420" w:hanging="420"/></w:pPr>
      <w:rPr>
        <w:rFonts w:ascii="{font_ascii}" w:eastAsia="{font_east_asia}" w:hAnsi="{font_ascii}" w:cs="{font_ascii}"/>
        <w:sz w:val="{sz_half_pt}"/>
        <w:szCs w:val="{sz_half_pt}"/>
      </w:rPr>
    </w:lvl>
  </w:abstractNum>
  <w:num w:numId="1">
    <w:abstractNumId w:val="0"/>
  </w:num>
</w:numbering>'''
        files["word/numbering.xml"] = xml_str.encode("utf-8")

        ct_root = ET.fromstring(files["[Content_Types].xml"])
        if not any(el.get("PartName") == "/word/numbering.xml" for el in ct_root.findall(f"{{{CT_NS}}}Override")):
            ov = ET.SubElement(ct_root, f"{{{CT_NS}}}Override")
            ov.set("PartName", "/word/numbering.xml")
            ov.set("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml")
            files["[Content_Types].xml"] = ET.tostring(ct_root, xml_declaration=True, encoding="UTF-8", standalone=True)

        rels_root = ET.fromstring(files["word/_rels/document.xml.rels"])
        existing_rids = {el.get("Id") for el in rels_root.findall(f"{{{REL_NS}}}Relationship")}
        if not any(el.get("Target") == "numbering.xml" for el in rels_root.findall(f"{{{REL_NS}}}Relationship")):
            n = 1
            while f"rId{n}" in existing_rids:
                n += 1
            rel = ET.SubElement(rels_root, f"{{{REL_NS}}}Relationship")
            rel.set("Id", f"rId{n}")
            rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering")
            rel.set("Target", "numbering.xml")
            files["word/_rels/document.xml.rels"] = ET.tostring(rels_root, xml_declaration=True, encoding="UTF-8", standalone=True)
        return 1

    num_root = ET.fromstring(files["word/numbering.xml"])
    abs_ids = [int(el.get(w("abstractNumId"))) for el in num_root.findall(w("abstractNum"))]
    num_ids = [int(el.get(w("numId"))) for el in num_root.findall(w("num"))]
    new_abs_id = (max(abs_ids) + 1) if abs_ids else 0
    new_num_id = (max(num_ids) + 1) if num_ids else 1

    abs_xml = ET.fromstring(f'''<w:abstractNum xmlns:w="{W_NS}" w:abstractNumId="{new_abs_id}">
      <w:multiLevelType w:val="singleLevel"/>
      <w:lvl w:ilvl="0">
        <w:start w:val="1"/>
        <w:numFmt w:val="decimal"/>
        <w:lvlText w:val="[%1]"/>
        <w:lvlJc w:val="left"/>
        <w:pPr><w:ind w:left="420" w:hanging="420"/></w:pPr>
        <w:rPr>
          <w:rFonts w:ascii="{font_ascii}" w:eastAsia="{font_east_asia}" w:hAnsi="{font_ascii}" w:cs="{font_ascii}"/>
          <w:sz w:val="{sz_half_pt}"/>
          <w:szCs w:val="{sz_half_pt}"/>
        </w:rPr>
      </w:lvl>
    </w:abstractNum>''')

    first_num = num_root.find(w("num"))
    if first_num is not None:
        num_root.insert(list(num_root).index(first_num), abs_xml)
    else:
        num_root.append(abs_xml)

    num_el = ET.SubElement(num_root, w("num"))
    num_el.set(w("numId"), str(new_num_id))
    ET.SubElement(num_el, w("abstractNumId")).set(w("val"), str(new_abs_id))

    files["word/numbering.xml"] = ET.tostring(num_root, xml_declaration=True, encoding="UTF-8", standalone=True)
    return new_num_id


def make_reference_paragraph(ref_num: int, ref_text: str, bm_id: int, bm_prefix: str, ref_num_id: int, font_ascii: str, font_east_asia: str, sz_half_pt: int):
    p = ET.Element(w("p"))
    pPr = ET.SubElement(p, w("pPr"))
    ET.SubElement(pPr, w("widowControl"))
    numPr = ET.SubElement(pPr, w("numPr"))
    ET.SubElement(numPr, w("ilvl")).set(w("val"), "0")
    ET.SubElement(numPr, w("numId")).set(w("val"), str(ref_num_id))

    spacing = ET.SubElement(pPr, w("spacing"))
    spacing.set(w("before"), "40")
    spacing.set(w("after"), "40")
    spacing.set(w("line"), "300")
    spacing.set(w("lineRule"), "auto")

    ind = ET.SubElement(pPr, w("ind"))
    ind.set(w("left"), "420")
    ind.set(w("hanging"), "420")

    ET.SubElement(pPr, w("jc")).set(w("val"), "both")

    p_rPr = ET.SubElement(pPr, w("rPr"))
    p_rFonts = ET.SubElement(p_rPr, w("rFonts"))
    p_rFonts.set(w("ascii"), font_ascii)
    p_rFonts.set(w("eastAsia"), font_east_asia)
    p_rFonts.set(w("hAnsi"), font_ascii)
    p_rFonts.set(w("cs"), font_ascii)
    ET.SubElement(p_rPr, w("sz")).set(w("val"), str(sz_half_pt))
    ET.SubElement(p_rPr, w("szCs")).set(w("val"), str(sz_half_pt))

    bm_start = ET.SubElement(p, w("bookmarkStart"))
    bm_start.set(w("id"), str(bm_id))
    bm_start.set(w("name"), bm_name(bm_prefix, ref_num))

    r = ET.SubElement(p, w("r"))
    rPr = ET.SubElement(r, w("rPr"))
    rFonts = ET.SubElement(rPr, w("rFonts"))
    rFonts.set(w("ascii"), font_ascii)
    rFonts.set(w("eastAsia"), font_east_asia)
    rFonts.set(w("hAnsi"), font_ascii)
    rFonts.set(w("cs"), font_ascii)
    ET.SubElement(rPr, w("sz")).set(w("val"), str(sz_half_pt))
    ET.SubElement(rPr, w("szCs")).set(w("val"), str(sz_half_pt))
    ET.SubElement(r, w("t")).text = ref_text

    ET.SubElement(p, w("bookmarkEnd")).set(w("id"), str(bm_id))
    return p


def find_heading_container(doc_root, heading_text: str):
    """Find a paragraph matching heading_text anywhere in body or table cells."""
    body = doc_root.find(w("body"))
    # Check table cells first (common in thesis proposal forms)
    for tc in doc_root.iter(w("tc")):
        for p in tc.findall(w("p")):
            txt = "".join(t.text or "" for t in p.findall(f".//{w('t')}")).strip()
            if txt == heading_text:
                return tc, p
    # Check body paragraphs
    for p in body.findall(w("p")):
        txt = "".join(t.text or "" for t in p.findall(f".//{w('t')}")).strip()
        if txt == heading_text:
            return body, p
    return None, None


def verify_docx(path: str, total_refs: int, bm_prefix: str):
    with zipfile.ZipFile(path, "r") as z:
        assert "word/numbering.xml" in z.namelist(), "Missing word/numbering.xml"
        num_doc = ET.fromstring(z.read("word/numbering.xml"))
        ET.fromstring(z.read("[Content_Types].xml"))
        ET.fromstring(z.read("word/_rels/document.xml.rels"))
        doc = ET.fromstring(z.read("word/document.xml"))

    num_to_abs = {el.get(w("numId")): el.find(w("abstractNumId")).get(w("val")) for el in num_doc.findall(w("num"))}
    abs_to_fmt = {}
    for el in num_doc.findall(w("abstractNum")):
        lvl0 = el.find(f"{w('lvl')}[@{w('ilvl')}='0']")
        if lvl0 is not None:
            abs_to_fmt[el.get(w("abstractNumId"))] = (
                lvl0.find(w("numFmt")).get(w("val")),
                lvl0.find(w("lvlText")).get(w("val")),
            )

    bms = {}
    verified_nid = None
    for bm in doc.iter(w("bookmarkStart")):
        name = bm.get(w("name")) or ""
        if name.startswith(bm_prefix):
            bms[name] = bm.get(w("id"))
            p = bm.getparent()
            nid = p.find(f".//{w('numId')}").get(w("val"))
            fmt, txt = abs_to_fmt[num_to_abs[nid]]
            assert fmt == "decimal" and txt == "[%1]", f"Wrong numbering on {name}: numId={nid} -> {fmt}, {txt}"
            verified_nid = nid

    ref_order = []
    seen = set()
    first_appear = []
    for instr in doc.iter(w("instrText")):
        txt = (instr.text or "").strip()
        if txt.startswith(f"REF {bm_prefix}"):
            target = txt.split()[1]
            assert target in bms, f"Broken REF target: {target}"
            num = int(target.replace(bm_prefix, ""))
            ref_order.append(num)
            if num not in seen:
                seen.add(num)
                first_appear.append(num)

    assert len(bms) == total_refs, f"Expected {total_refs} bookmarks, got {len(bms)}"
    assert len(seen) == total_refs, f"Uncited references: {sorted(set(range(1, total_refs + 1)) - seen)}"
    if first_appear != list(range(1, total_refs + 1)):
        print(f"WARNING: First-appearance order is not strictly 1..{total_refs}: {first_appear}")
    else:
        print(f"First-appearance sequence: 1..{total_refs} STRICTLY IN ORDER!")

    print(f"Verified reference numbering: numId={verified_nid} -> decimal '[%1]'")
    print(f"Total bookmarks: {len(bms)} | Total REF fields: {len(ref_order)} (unique: {len(seen)})")
    print("All XML integrity & cross-reference checks PASSED!")


def main():
    parser = argparse.ArgumentParser(description="Inject cross-referenced citations into a .docx file.")
    parser.add_argument("--input", "-i", required=True, help="Input .docx path")
    parser.add_argument("--config", "-c", required=True, help="Path to citations JSON config")
    parser.add_argument("--output", "-o", required=True, help="Output .docx path (must differ from input)")
    args = parser.parse_args()

    if args.input == args.output:
        raise ValueError("Output path must differ from input path to protect the original file.")

    with open(args.config, "r", encoding="utf-8") as f:
        cfg = json.load(f)

    references = cfg["references"]
    citations = cfg["citations"]
    heading_text = cfg.get("heading_text", "参考文献")
    bm_prefix = cfg.get("bookmark_prefix", "_RefCite")
    font_ascii = cfg.get("font_ascii", "Times New Roman")
    font_east_asia = cfg.get("font_east_asia", "宋体")
    sz_half_pt = int(round(float(cfg.get("font_size_pt", 10.5)) * 2))

    with zipfile.ZipFile(args.input, "r") as zin:
        files = {name: zin.read(name) for name in zin.namelist()}

    doc_root = ET.fromstring(files["word/document.xml"])

    # 1. Insert REF fields in body/table paragraphs
    for item in citations:
        p = resolve_paragraph(doc_root, item["location"])
        insert_citation_in_paragraph(
            p=p,
            anchor=item["anchor"],
            replace_trailing=int(item.get("replace_trailing", 0)),
            ref_nums=item["refs"],
            bm_prefix=bm_prefix,
            font_ascii=font_ascii,
            superscript=bool(item.get("superscript", True)),
        )
    print(f"Inserted {len(citations)} citation locations.")

    # 2. Ensure dedicated [%1] numbering
    ref_num_id = ensure_bracket_numbering(files, font_ascii, font_east_asia, sz_half_pt)

    # 3. Find max existing bookmark id
    max_bm_id = 0
    for bm in doc_root.iter(w("bookmarkStart")):
        try:
            max_bm_id = max(max_bm_id, int(bm.get(w("id"), "0")))
        except ValueError:
            pass

    # 4. Find or create heading container and append references
    container, heading_p = find_heading_container(doc_root, heading_text)
    if container is None:
        container = doc_root.find(w("body"))
        heading_p = ET.Element(w("p"))
        r = ET.SubElement(heading_p, w("r"))
        ET.SubElement(r, w("t")).text = heading_text
        # Insert before w:sectPr if present
        sectPr = container.find(w("sectPr"))
        if sectPr is not None:
            container.insert(list(container).index(sectPr), heading_p)
        else:
            container.append(heading_p)

    insert_at = list(container).index(heading_p) + 1
    for i, ref_text in enumerate(references, start=1):
        ref_p = make_reference_paragraph(
            ref_num=i,
            ref_text=ref_text,
            bm_id=max_bm_id + i,
            bm_prefix=bm_prefix,
            ref_num_id=ref_num_id,
            font_ascii=font_ascii,
            font_east_asia=font_east_asia,
            sz_half_pt=sz_half_pt,
        )
        container.insert(insert_at + i - 1, ref_p)

    files["word/document.xml"] = ET.tostring(doc_root, xml_declaration=True, encoding="UTF-8", standalone=True)

    with zipfile.ZipFile(args.output, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in files.items():
            zout.writestr(name, data)
    print(f"Saved output to {args.output}")

    verify_docx(args.output, len(references), bm_prefix)


if __name__ == "__main__":
    main()
