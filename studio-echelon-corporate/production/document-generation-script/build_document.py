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
    """Read a content file: Markdown as supplied, or the explicit format above.

    Markdown rules: '#' and any '##' before the first article are title lines;
    a line wholly in *italics* is the subtitle; '##' is an article, '###' a
    section; 'a.' items are lettered lists; '- ' items are bullet lists;
    '---' starts a new page; '**bold**' becomes Inter Medium; lines that open
    with '**' or follow a bold line stay on their own line; a heading starting
    with EXECUTION keeps everything after it on one page.
    """
    meta = {"style": "legal", "version": "1.0", "draft": False}
    blocks, para = [], []
    seen_article = False

    def flush():
        if para:
            blocks.append(("p", " ".join(para)))
            para.clear()

    for raw in path.read_text(encoding="utf-8").splitlines():
        line = raw.rstrip().replace("\\_", "_")
        stripped = line.strip()
        if not stripped:
            flush(); continue
        if line.startswith("@"):
            flush()
            k, _, v = line[1:].partition(":")
            meta[k.strip()] = v.strip() if v else True
            continue
        if stripped == "---":
            flush(); blocks.append(("pagebreak", "")); continue
        m = re.match(r"^(#{1,3}) (.*)$", line)
        if m:
            flush()
            level, text = len(m.group(1)), m.group(2).strip()
            if level == 1 or (level == 2 and not seen_article and blocks and blocks[-1][0] == "title"):
                blocks.append(("title", text)); continue
            if level == 2:
                if not seen_article and meta.get("auto_toc", True):
                    blocks.append(("pagebreak", "")); blocks.append(("toc", "")); blocks.append(("pagebreak", ""))
                seen_article = True
                if text.upper().startswith("EXECUTION"):
                    blocks.append(("execution", ""))
                blocks.append(("h1", text)); continue
            blocks.append(("h2", text)); continue
        if re.match(r"^\*[^*].*[^*]\*$", stripped):
            flush(); blocks.append(("sub", stripped[1:-1])); continue
        if line.startswith("> "):
            flush(); blocks.append(("sub", line[2:])); continue
        if line.startswith("- "):
            flush(); blocks.append(("li", line[2:])); continue
        m = re.match(r"^([a-z])\.\s+(.*)$", stripped)
        if m and not para:
            blocks.append(("ol", (m.group(1) + ".", m.group(2)))); continue
        if line.startswith("|"):
            flush()
            cells = [c.strip() for c in line.strip().strip("|").split("|")]
            if all(re.fullmatch(r":?-{3,}:?", c) for c in cells):
                blocks.append(("align", ["right" if c.endswith(":") else "left" for c in cells]))
            else:
                blocks.append(("tr", cells))
            continue
        m = re.match(r"^\[\[(\w+)(?::\s*(.*))?\]\]$", stripped)
        if m:
            flush(); blocks.append((m.group(1), m.group(2) or "")); continue
        if para and (stripped.startswith("**") or para[-1].endswith("**")):
            flush()
        if re.match(r"^(By|Date):", stripped):
            flush(); blocks.append(("signline", stripped)); continue
        para.append(stripped)
    flush()
    return meta, blocks


def add_rich(paragraph, text: str) -> None:
    """Add text, setting **bold** spans in Inter Medium (never faux bold)."""
    for i, chunk in enumerate(re.split(r"\*\*(.+?)\*\*", text)):
        if not chunk:
            continue
        r = paragraph.add_run(chunk)
        if i % 2:
            L.set_run_font(r._r, L.FONT["medium"])


def bookmark(paragraph, name: str, bid: int) -> None:
    start = OxmlElement("w:bookmarkStart"); start.set(qn("w:id"), str(bid)); start.set(qn("w:name"), name)
    end = OxmlElement("w:bookmarkEnd"); end.set(qn("w:id"), str(bid))
    paragraph._p.insert(1 if paragraph._p.pPr is not None else 0, start)
    paragraph._p.append(end)


def outline(paragraph, level: int) -> None:
    ppr = paragraph._p.get_or_add_pPr()
    o = OxmlElement("w:outlineLvl"); o.set(qn("w:val"), str(level)); ppr.append(o)


def add_toc(doc, entries, pages, depth=2):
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
            it.text = f' TOC \\o "1-{depth}" \\h \\z \\u '; r._r.append(it)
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
    L.define_style(doc, "SE Promise", "secondary", after=S["lg"], keep_next=True)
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

    entries, bid, keep, table, aligns = [], 1, False, None, []
    article_n = 0
    prev_kind = None
    break_next = None
    for idx, (kind, val) in enumerate(blocks):
        if break_next is not None and len(doc.paragraphs) > break_next:
            doc.paragraphs[break_next].paragraph_format.page_break_before = True
            break_next = None
        nxt = blocks[idx + 1] if idx + 1 < len(blocks) else ("", "")
        if prev_kind is not None and doc.paragraphs:
            last = doc.paragraphs[-1]
            # Keep an introducing line with what it introduces, a run of bold
            # lines together, and the last two items of a list together.
            if prev_kind == "p" and isinstance(prev_val, str) and (
                    prev_val.rstrip().endswith(":") or
                    (prev_val.startswith("**") and prev_val.endswith("**") and kind == "p"
                     and val.startswith("**"))):
                last.paragraph_format.keep_with_next = True
        prev_kind, prev_val = kind, val
        if kind not in ("tr", "align"):
            table = None
        if kind == "title":
            doc.add_paragraph(val, style="Title").paragraph_format.space_after = Pt(0)
        elif kind == "sub":
            doc.paragraphs[-1].paragraph_format.space_after = Pt(S["md"]) if doc.paragraphs[-1].style.name == "Title" else doc.paragraphs[-1].paragraph_format.space_after
            doc.add_paragraph(val, style="Subtitle")
        elif kind == "toc":
            depth = int(meta.get("toc_depth", 2))
            add_toc(doc, [e for e in pages.get("_entries", []) if e[0] <= depth], pages, depth)
        elif kind == "pagebreak":
            # Applied as "page break before" on the next paragraph, so a page
            # that ends exactly full never leaves a blank page behind.
            break_next = len(doc.paragraphs)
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
            fact = val.startswith("**") and ":**" in val[:60]
            p = doc.add_paragraph(style="SE Address" if fact else "Normal")
            add_rich(p, val)
            if fact:
                p.paragraph_format.space_after = Pt(0)
                if idx and not (blocks[idx - 1][0] == "p" and blocks[idx - 1][1].startswith("**")):
                    p.paragraph_format.space_before = Pt(S["md"])
            elif doc.paragraphs[-2].style.name == "SE Address":
                p.paragraph_format.space_before = Pt(S["md"])
            p.paragraph_format.keep_with_next = keep or bool(p.paragraph_format.keep_with_next)
        elif kind == "promise":
            p = doc.add_paragraph(val, style="SE Promise")
            p.paragraph_format.space_before = Pt(S["md"])
        elif kind == "close":
            p = doc.add_paragraph(style="Normal")
            p.paragraph_format.space_before = Pt(S["xl"])
            p.paragraph_format.space_after = Pt(S["md"])
            p.paragraph_format.line_spacing = Pt(1)
            L.para_border(p, "bottom", L.RULE["article"], "silver", space_pt=0)
        elif kind == "signline":
            p = doc.add_paragraph(style="Normal")
            add_rich(p, val)
            p.paragraph_format.space_before = Pt(S["signature_gap"])
            p.paragraph_format.keep_with_next = keep or bool(p.paragraph_format.keep_with_next)
        elif kind == "ol":
            p = doc.add_paragraph(style="SE List")
            p.paragraph_format.tab_stops.add_tab_stop(Inches(L.PG["list_hang_in"]))
            add_rich(p, val[0] + "\t" + val[1])
            after = blocks[idx + 2][0] if idx + 2 < len(blocks) else ""
            p.paragraph_format.keep_with_next = keep or (nxt[0] == "ol" and after != "ol")
        elif kind == "align":
            aligns = val
            if table is not None:
                for row in table.rows:
                    for ci, cell in enumerate(row.cells):
                        if ci < len(aligns) and aligns[ci] == "right":
                            cell.paragraphs[0].alignment = 2
        elif kind == "li":
            p = doc.add_paragraph(style="SE List")
            add_rich(p, "–\t" + val)
            after = blocks[idx + 2][0] if idx + 2 < len(blocks) else ""
            if nxt[0] == "li" and after != "li":
                p.paragraph_format.keep_with_next = True
            p.paragraph_format.tab_stops.add_tab_stop(Inches(L.PG["list_hang_in"]))
            p.paragraph_format.keep_with_next = keep or bool(p.paragraph_format.keep_with_next)
        elif kind == "tr":
            if table is None:
                aligns = []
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
            for ci, (cell, text) in enumerate(zip(row.cells, val)):
                cp = cell.paragraphs[0]
                if ci < len(aligns) and aligns[ci] == "right":
                    cp.alignment = 2
                cp.style = "SE Notice"
                cp.paragraph_format.space_before = Pt(S["xs"])
                cp.paragraph_format.space_after = Pt(S["xs"])
                add_rich(cp, f"**{text}**" if header else text)
                for r in cp.runs:
                    r.font.color.rgb = L.rgb("ink")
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
    if break_next is not None and len(doc.paragraphs) > break_next:
        doc.paragraphs[break_next].paragraph_format.page_break_before = True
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
    import argparse
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("source", type=Path, help="content file (.md or .se.txt)")
    ap.add_argument("output", type=Path, help="output path without extension")
    ap.add_argument("--draft", action="store_true", help='mark as "DRAFT — SUBJECT TO LEGAL REVIEW"')
    ap.add_argument("--short", help="short title for continuation pages")
    ap.add_argument("--meta", help="first-page classification line")
    ap.add_argument("--version", help="footer version")
    ap.add_argument("--style", choices=("legal", "editorial"))
    ap.add_argument("--toc-depth", type=int, choices=(1, 2), help="1 = articles only, 2 = articles and sections")
    args = ap.parse_args()
    out = args.output
    out.parent.mkdir(parents=True, exist_ok=True)
    meta, blocks = parse(args.source)
    for key in ("draft", "short", "meta", "version", "style", "toc_depth"):
        v = getattr(args, key)
        if v:
            meta[key] = v
    if meta.get("style") == "editorial":
        # A line wholly in bold is the brand promise before the body starts,
        # and a numbered activity heading after it.
        seen_body, shaped = False, []
        for kind, val in blocks:
            bold = kind == "p" and re.fullmatch(r"\*\*[^*]+\*\*", val)
            if bold and not seen_body:
                shaped.append(("promise", val[2:-2]))
            elif bold:
                shaped.append(("h1", val[2:-2]))
            else:
                if kind == "p":
                    seen_body = True
                shaped.append((kind, val))
        blocks = shaped
    docx = out.with_suffix(".docx")
    # Pass 1 lays the document out; later passes fill in the real page numbers
    # until they stop changing.
    entries = build(meta, blocks, docx, {"_entries": []})
    pages = {"_entries": entries}
    pdf = None
    for _ in range(4):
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
