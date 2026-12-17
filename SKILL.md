---
name: word-crossref-citations
description: >-
  Automatically analyze a Word (.docx) document to identify where academic
  citations are needed, verify real bibliographic metadata (reusing local
  PDF/BibTeX sources and web search), format references in GB/T 7714-2015
  (or custom style), and inject true dynamic Word cross-reference fields
  (REF fields + bookmarks + numbered list) without altering original layout.
  Use when the user asks to add, update, or convert cross-referenced
  references/citations in a Word (.docx) thesis, proposal, or paper.
---

# Word Cross-Referenced Citations Skill

This skill guides an agent through end-to-end insertion of **real, clickable, auto-updating Word cross-referenced citations** into `.docx` documents (supporting both standard flowing documents and table-based university thesis/proposal forms).

## Prerequisites

- Python 3.8+ with `lxml` (`pip install lxml`).
- Never overwrite the user's original `.docx` file; always write to a new output filename (e.g., `<name>_含参考文献交叉引用.docx`).

## Workflow

### Step 1: Inspect the Target Word Document

Run the bundled inspection script [inspect_docx.py](./scripts/inspect_docx.py) on the target `.docx` (and optionally on any style-example `.docx` provided by the user):

```bash
python scripts/inspect_docx.py "<target.docx>" --out inspect_target.txt
```

The output assigns a stable location ID to every non-empty paragraph:
- `body:p<idx>` for top-level body paragraphs
- `tbl<t>:r<r>:c<c>:p<p>` for paragraphs inside table cells

Read `inspect_target.txt` thoroughly to understand the document structure, locate any existing `参考文献` heading, and check for leftover static citation markers (such as `[9]`).

### Step 2: Identify Citation Points & Verify Real References

1. **Locate citation points**: Scan the body text for:
   - Background claims, domain challenges, and survey statements;
   - Named algorithms, architectures, modules, and loss functions;
   - Public datasets, baseline methods, and evaluation metrics.
   - Avoid forcing citations onto the author's own original proposed method descriptions.
2. **Verify every reference** (strict zero-fabrication rule):
   - First reuse verified entries from any local reference source provided by the user (e.g., a `.pdf` paper or `.bib` file).
   - For any remaining citation points, search online to verify exact publication metadata (authors, title, venue, year, volume/issue, pages or arXiv ID).
   - Never fabricate papers, authors, years, or page numbers.
3. **Order strictly by first appearance**: Number references `[1]`, `[2]`, ..., `[N]` strictly in the order they first appear in the body text. Reuse the same number when a paper is cited multiple times.
4. **Format references**: Default to **GB/T 7714-2015** sequential numbering. Consult [gbt7714-2015.md](./references/gbt7714-2015.md) when needed.

### Step 3: Build the JSON Configuration

Create a JSON config file following [citations_config.example.json](./examples/citations_config.example.json):

- `heading_text`: Heading text after which references are inserted (default `"参考文献"`). If the heading exists in a table cell or body, references are inserted immediately after it; otherwise a new `"参考文献"` heading is appended at the end of the document body.
- `references`: Ordered list of formatted bibliography strings (without leading `[1]` — Word's numbering list provides `[%1]`).
- `citations`: Ordered list of citation insertion specs:
  - `location`: Paragraph location ID from Step 1 (e.g. `"tbl2:r3:c0:p11"` or `"body:p5"`).
  - `anchor`: Exact unique substring in that paragraph immediately after which the citation should be inserted.
  - `replace_trailing` (optional, default `0`): Number of trailing characters of `anchor` to delete before inserting the `REF` field (useful for replacing leftover static text like `"参考文献[9]"` with `replace_trailing: 3` and `superscript: false`).
  - `refs`: List of 1-based reference indices (e.g., `[4, 5]` inserts two adjacent clickable `REF` fields `[4][5]`).
  - `superscript` (optional, default `true`): `true` for standard superscript citations `^[1]`, `false` for inline text like `参考文献[37]`.

### Step 4: Inject Cross-References & Run Automated Verification

Run [insert_crossrefs.py](./scripts/insert_crossrefs.py):

```bash
python scripts/insert_crossrefs.py \
  --input "<target.docx>" \
  --config citations.json \
  --output "<output.docx>"
```

What the script guarantees at the OOXML level:
- **Collision-free `[%1]` numbering**: If `word/numbering.xml` already exists (for example, when the document uses bullet lists), the script allocates a fresh `abstractNumId` and `numId` with `numFmt="decimal"` and `lvlText="[%1]"` (never reusing an existing bullet `numId`). If absent, it creates `word/numbering.xml` and registers it in `[Content_Types].xml` and `word/_rels/document.xml.rels`.
- **True Word `REF` fields + bookmarks**: Wraps each reference paragraph in a unique bookmark (`_Ref...`) and inserts complete 5-run `fldChar begin / instrText REF _Ref... \r \h / fldChar separate / cached [N] / fldChar end` fields in the body, preserving surrounding run formatting (`rPr`) and all equations, images, tables, headers, and footers.
- **Built-in self-verification**: Automatically asserts valid XML across all modified parts, confirms the reference `numId` resolves to `decimal` + `"[%1]"`, confirms every `REF` field targets an existing bookmark, confirms zero uncited references, and confirms first-appearance order is strictly `1..N`.

### Step 5: Deliver Report to the User

Provide a concise report containing:
1. Path to the newly generated `.docx` file (confirming the original file is untouched);
2. Table mapping every body citation location to its reference number and source;
3. Total reference count and verification summary;
4. Reminder that in Microsoft Word / WPS, `Ctrl + Click` jumps to the reference, and after any manual edits to the reference list, pressing `Ctrl + A` followed by `F9` (or `Fn + F9`) refreshes all cross-reference numbers.
