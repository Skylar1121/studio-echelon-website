#!/usr/bin/env python3
"""Typeset a Studio Echelon document (agreement, statement, memo) on the letterhead.

The text comes from a plain content file; the look comes from se-tokens.json
through build_letterhead.py. This script never edits the wording it is given.

Usage (from the repository root):
    python3 studio-echelon-corporate/production/document-generation-script/build_document.py \
        studio-echelon-corporate/production/content/operating-agreement.se.txt \
        studio-echelon-corporate/governance/SE_Operating_Agreement_DRAFT

Content file format (one block per line; blank lines separate paragraphs):

    @meta: Operating agreement          first-page classification line
    @short: Operating Agreement         continuation-page header
    @version: 0.1                       footer version
    @draft                              adds "DRAFT — SUBJECT TO LEGAL REVIEW"
    @style: legal | editorial           editorial = Statement of Purpose treatment
    # OPERATING AGREEMENT               title line (repeat for more lines)
    > Subtitle text                     subtitle / standfirst
    [[toc]]                             table of contents (page numbers are filled in)
    [[pagebreak]]
    ## ARTICLE I — ORGANIZATION         article heading (TOC level 1)
    ### 1.1 Formation                   section heading (TOC level 2)
    Paragraph text, kept exactly as written.
    - list item
    | cell | cell | cell                table row (first row is the header)
    [[execution]]                       starts a block kept together on one page
    [[sign: Member | Name: ________ | Date: ________]]   signature line and caption lines
    [[end]]
"""
from __future__ import annotations

import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import build_letterhead as L  # noqa: E402
from docx import Document  # noqa: E402
from docx.enum.text import WD_BREAK, WD_TAB_ALIGNMENT, WD_TAB_LEADER  # noqa: E402
from docx.oxml import OxmlElement  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402
from docx.shared import Inches, Pt  # noqa: E402

T, S, C = L.T, L.S, L.C


def parse(path: Path):
    meta = {"style": "legal", "version": "1.0", "draft": False}
    blocks, para = [], []

    def flush():
        if para:
            blocks.append(("p", " ".join(para)))
            para.clear()

    for raw in path.read_text(encoding="utf-8").splitlines():
        line = raw.rstrip()
        if not line.strip():
            flush(); continue
        if line.startswith("@"):
            flush()
            k, _, v = line[1:].partition(":")
            meta[k.strip()] = v.strip() if v else True
            continue
        m = re.match(r"^(#{1,3}) (.*)$", line)
        if m:
            flush(); blocks.append(({1: "title", 2: "h1", 3: "h2"}[len(m.group(1))], m.group(2))); continue
        if line.startswith("> "):
            flush(); blocks.append(("sub", line[2:])); continue
        if line.startswith("- "):
            flush(); blocks.append(("li", line[2:])); continue
        if line.startswith("|"):
            flush(); blocks.append(("tr", [c.strip() for c in line.strip("|").split("|")])); continue
        m = re.match(r"^\[\[(\w+)(?::\s*(.*))?\]\]$", line.strip())
        if m:
            flush(); blocks.append((m.group(1), m.group(2) or "")); continue
        para.append(line.strip())
    flush()
    return meta, blocks


def bookmark(paragraph, name: str, bid: int) -> None:
    start = OxmlElement("w:bookmarkStart"); start.set(qn("w:id"), str(bid)); start.set(qn("w:name"), name)
    end = OxmlElement("w:bookmarkEnd"); end.set(qn("w:id"), str(bid))
    paragraph._p.insert(1 if paragraph._p.pPr is not None else 0, start)
    paragraph._p.append(end)


def outline(paragraph, level: int) -> None:
    ppr = paragraph._p.get_or_add_pPr()
    o = OxmlElement("w:outlineLvl"); o.set(qn("w:val"), str(level)); ppr.append(o)


def add_toc(doc, entries, pages):
    """A real TOC field whose cached result already holds the page numbers."""
    width = L.text_width_in()
    p = doc.add_paragraph(style="SE Kicker")
    p.add_run("Contents")
    p.paragraph_format.space_after = Pt(S["md"])
    first = True
    for i, (level, text, bm) in enumerate(entries):
        q = doc.add_paragraph(style="SE TOC")
        q.paragraph_format.tab_stops.add_tab_stop(Inches(width), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
        if level == 2:
            q.paragraph_format.left_indent = Inches(L.PG["section_hang_in"])
        else:
            q.paragraph_format.space_before = Pt(S["sm"] if i else 0)
        if first:
            r = q.add_run(); fc = OxmlElement("w:fldChar"); fc.set(qn("w:fldCharType"), "begin"); r._r.append(fc)
            r = q.add_run(); it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve")
            it.text = ' TOC \\o "1-2" \\h \\z \\u '; r._r.append(it)
            r = q.add_run(); fc = OxmlElement("w:fldChar"); fc.set(qn("w:fldCharType"), "separate"); r._r.append(fc)
            first = False
        r = q.add_run(text)
        if level == 1:
            L.set_run_font(r._r, L.FONT["medium"])
        q.add_run("\t" + str(pages.get(bm, "")))
    if not first:
        r = doc.paragraphs[-1].add_run(); fc = OxmlElement("w:fldChar"); fc.set(qn("w:fldCharType"), "end"); r._r.append(fc)


def build(meta, blocks, out_docx: Path, pages: dict) -> list:
    doc = Document()
    L.build_styles(doc)
    L.define_style(doc, "SE TOC", "toc", after=0)
    L.define_style(doc, "SE List", "body", after=S["xs"])
    doc.styles["SE List"].paragraph_format.left_indent = Inches(L.PG["list_hang_in"])
    doc.styles["SE List"].paragraph_format.first_line_indent = Inches(-L.PG["list_hang_in"] + 0.15)
    editorial = meta.get("style") == "editorial"
    if editorial:
        L.define_style(doc, "Heading 1", "provision", before=S["xl"], after=S["sm"], keep_next=True)
        doc.styles["Heading 1"].font.bold = False

    sec = doc.sections[0]
    sec.page_width, sec.page_height = Inches(L.PG["size_in"][0]), Inches(L.PG["size_in"][1])
    sec.left_margin, sec.right_margin = Inches(L.PG["margin_left_in"]), Inches(L.PG["margin_right_in"])
    sec.top_margin, sec.bottom_margin = Inches(L.PG["margin_top_in"]), Inches(L.PG["margin_bottom_in"])
    sec.header_distance, sec.footer_distance = Inches(L.PG["header_distance_in"]), Inches(L.PG["footer_distance_in"])
    first_meta = meta.get("meta", L.LH["first_page_meta_default"])
    if meta.get("draft"):
        first_meta = L.LH["draft_mark"]
    L.build_header_footer(sec, meta.get("short", "Document"), first_meta)
    for part in (sec.first_page_footer, sec.footer):
        for r in part.paragraphs[0].runs:
            if "{VERSION}" in r.text:   # setting .text on a field run would erase the field
                r.text = r.text.replace("{VERSION}", str(meta["version"]))
    if meta.get("draft"):
        # Continuation pages repeat the draft mark beside the short title.
        cell = sec.header.tables[0].rows[0].cells[1].paragraphs[0]
        cell.runs[0].text = f'{meta.get("short", "Document")}  ·  DRAFT'

    spacer = doc.add_paragraph(style="Normal")
    spacer.paragraph_format.space_after = Pt(S["masthead_to_title"] - T["body"]["leading"] - S["paragraph_after"])

    entries, bid, keep, table = [], 1, False, None
    article_n = 0
    for kind, val in blocks:
        if kind != "tr":
            table = None
        if kind == "title":
            doc.add_paragraph(val, style="Title").paragraph_format.space_after = Pt(0)
        elif kind == "sub":
            doc.paragraphs[-1].paragraph_format.space_after = Pt(S["md"]) if doc.paragraphs[-1].style.name == "Title" else doc.paragraphs[-1].paragraph_format.space_after
            doc.add_paragraph(val, style="Subtitle")
        elif kind == "toc":
            add_toc(doc, [e for e in pages.get("_entries", [])], pages)
        elif kind == "pagebreak":
            doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
        elif kind in ("h1", "h2"):
            style = "Heading 1" if kind == "h1" else "Heading 2"
            if editorial and kind == "h1":
                article_n += 1
                k = doc.add_paragraph(f"{article_n:02d}", style="SE Kicker")
                k.paragraph_format.space_before = Pt(S["xl"])
                k.paragraph_format.space_after = Pt(S["xs"])
                para_rule = k
                L.para_border(para_rule, "top", L.RULE["article"], "silver", space_pt=6)
            p = doc.add_paragraph(val, style=style)
            if editorial and kind == "h1":
                p.paragraph_format.space_before = Pt(0)
            outline(p, 0 if kind == "h1" else 1)
            name = f"_se{bid}"
            bookmark(p, name, bid); bid += 1
            entries.append((1 if kind == "h1" else 2, val, name))
            if keep:
                p.paragraph_format.keep_with_next = True
        elif kind == "p":
            p = doc.add_paragraph(val, style="Normal")
            p.paragraph_format.keep_with_next = keep
        elif kind == "li":
            p = doc.add_paragraph("–\t" + val, style="SE List")
            p.paragraph_format.tab_stops.add_tab_stop(Inches(L.PG["list_hang_in"]))
            p.paragraph_format.keep_with_next = keep
        elif kind == "tr":
            if table is None:
                table = doc.add_table(rows=0, cols=len(val))
                table.style = None
                tblpr = table._tbl.tblPr
                b = OxmlElement("w:tblBorders")
                for side in ("top", "bottom", "insideH"):
                    e = OxmlElement(f"w:{side}"); e.set(qn("w:val"), "single"); e.set(qn("w:sz"), "4")
                    e.set(qn("w:color"), C["silver"]); b.append(e)
                tblpr.append(b)
                header = True
            else:
                header = False
            row = table.add_row()
            trpr = row._tr.get_or_add_trPr()
            cs = OxmlElement("w:cantSplit"); trpr.append(cs)
            if header:
                th = OxmlElement("w:tblHeader"); trpr.append(th)
            for cell, text in zip(row.cells, val):
                cp = cell.paragraphs[0]
                cp.style = "SE Notice"
                cp.paragraph_format.space_before = Pt(S["xs"])
                cp.paragraph_format.space_after = Pt(S["xs"])
                r = cp.add_run(text)
                r.font.color.rgb = L.rgb("ink")
                if header:
                    L.set_run_font(r._r, L.FONT["medium"])
        elif kind == "execution":
            keep = True
        elif kind == "end":
            keep = False
        elif kind == "sign":
            parts = [x.strip() for x in val.split("|")]
            gap = doc.add_paragraph(style="SE Signature")
            gap.paragraph_format.space_before = Pt(S["signature_gap"])
            gap.paragraph_format.right_indent = Inches(L.text_width_in() - 3.25)
            L.para_border(gap, "bottom", L.RULE["signature_line"], "ink", space_pt=1)
            for i, line in enumerate(parts):
                q = doc.add_paragraph(line, style="SE Caption" if i else "SE Signature")
                q.paragraph_format.keep_with_next = keep or i < len(parts) - 1
    title_ppr = doc.styles["Title"].element.pPr
    if title_ppr is not None and title_ppr.find(qn("w:pBdr")) is not None:
        title_ppr.remove(title_ppr.find(qn("w:pBdr")))
    core = doc.core_properties
    core.title = " ".join(v for k, v in blocks if k == "title")
    core.author = "Studio Echelon"
    doc.save(out_docx)
    return entries


def page_map(pdf: Path, entries) -> dict:
    """Find the page each heading lands on in the rendered PDF."""
    out = subprocess.run(["pdftotext", "-layout", str(pdf), "-"], capture_output=True, text=True, check=True).stdout
    pages = out.split("\f")
    norm = lambda s: re.sub(r"\s+", " ", s).strip().upper()  # noqa: E731
    result, start = {}, 0
    # Headings are searched for only after the contents pages (the ones with dot leaders).
    for n, page in enumerate(pages):
        if re.search(r"\.{5,}\s*\d+", page):
            start = n + 1
    for _, text, bm in entries:
        key = norm(text)[:60]
        for n in range(start, len(pages)):
            body = norm(pages[n])
            # Skip the contents page itself: a heading counts where it is followed by more than a page number.
            if key in body:
                result[bm] = n + 1; start = n
                break
    return result


def main() -> None:
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    src, out = Path(sys.argv[1]), Path(sys.argv[2])
    out.parent.mkdir(parents=True, exist_ok=True)
    meta, blocks = parse(src)
    docx = out.with_suffix(".docx")
    # Pass 1 lays the document out with a contents list of the right length,
    # pass 2 fills in the real page numbers.
    entries = build(meta, blocks, docx, {"_entries": []})
    pages = {"_entries": entries}
    for _ in range(3):
        build(meta, blocks, docx, pages)
        pdf = L.to_pdf(docx, out.parent)
        found = page_map(pdf, entries)
        if all(pages.get(bm) == found.get(bm) for _, _, bm in entries):
            break
        pages.update(found)
    missing = [t for _, t, bm in entries if bm not in pages]
    if missing:
        print("warning: page not found for", missing, file=sys.stderr)
    print("wrote", docx, pdf, sep="\n")


if __name__ == "__main__":
    main()
