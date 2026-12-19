#!/usr/bin/env python3
"""Build the Studio Echelon corporate letterhead from se-tokens.json.

Every colour, size, space and margin comes from
production/document-styles/se-tokens.json. Change the tokens, not this file.

Usage (from the repository root):
    python3 studio-echelon-corporate/production/document-generation-script/build_letterhead.py
    python3 .../build_letterhead.py --specimen   # also builds a two-page specimen for QA

Outputs:
    studio-echelon-corporate/stationery/SE_Corporate_Letterhead.docx  (editable template)
    studio-echelon-corporate/stationery/SE_Corporate_Letterhead.pdf   (via LibreOffice, if installed)
    studio-echelon-corporate/previews/letterhead-preview.png          (via pdftoppm, if installed)

Requires python-docx and the Inter font (SIL OFL) installed on the machine.
"""
from __future__ import annotations

import argparse
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

HERE = Path(__file__).resolve().parent
CORP = HERE.parent.parent                      # studio-echelon-corporate/
REPO = CORP.parent                             # repository root
TOKENS = json.loads((CORP / "production/document-styles/se-tokens.json").read_text())

C = TOKENS["color"]
T = TOKENS["type"]
S = TOKENS["space"]
PG = TOKENS["page"]
RULE = TOKENS["rules_pt"]
MH = TOKENS["masthead"]
LH = TOKENS["letterhead"]
FONT = TOKENS["font"]["word_names"]


def rgb(name: str) -> RGBColor:
    return RGBColor.from_string(C[name])


# ---------------------------------------------------------------- low-level XML

def set_run_font(rpr_owner, family: str) -> None:
    """Set all four font slots so Word never falls back to a theme font."""
    rpr = rpr_owner.get_or_add_rPr()
    fonts = rpr.find(qn("w:rFonts"))
    if fonts is None:
        fonts = OxmlElement("w:rFonts")
        rpr.insert(0, fonts)
    for attr in list(fonts.attrib):
        if attr.endswith("Theme"):
            del fonts.attrib[attr]
    for slot in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        fonts.set(qn(slot), family)


def set_tracking(rpr_owner, points: float) -> None:
    rpr = rpr_owner.get_or_add_rPr()
    sp = OxmlElement("w:spacing")
    sp.set(qn("w:val"), str(round(points * 20)))
    rpr.append(sp)


def para_border(paragraph, side: str, pt: float, color: str, space_pt: float = 4) -> None:
    ppr = paragraph._p.get_or_add_pPr()
    bdr = ppr.find(qn("w:pBdr"))
    if bdr is None:
        bdr = OxmlElement("w:pBdr")
        ppr.append(bdr)
    el = OxmlElement(f"w:{side}")
    el.set(qn("w:val"), "single")
    el.set(qn("w:sz"), str(round(pt * 8)))        # eighths of a point
    el.set(qn("w:space"), str(round(space_pt)))
    el.set(qn("w:color"), C[color])
    bdr.append(el)


def add_field(paragraph, instr: str, placeholder: str = "1"):
    """Insert a live Word field (PAGE, NUMPAGES ...)."""
    def fld(kind):
        r = paragraph.add_run()
        e = OxmlElement("w:fldChar")
        e.set(qn("w:fldCharType"), kind)
        r._r.append(e)
        return r
    fld("begin")
    r = paragraph.add_run()
    it = OxmlElement("w:instrText")
    it.set(qn("xml:space"), "preserve")
    it.text = f" {instr} "
    r._r.append(it)
    fld("separate")
    paragraph.add_run(placeholder)
    fld("end")


def tab_stop_right(paragraph, inches: float) -> None:
    paragraph.paragraph_format.tab_stops.add_tab_stop(Inches(inches), WD_TAB_ALIGNMENT.RIGHT)


# ---------------------------------------------------------------- styles

WEIGHT_FONT = {"regular": FONT["regular"], "medium": FONT["medium"],
               "semibold": FONT["semibold"], "bold": FONT["regular"]}


def define_style(doc, name: str, role: str, *, base="Normal", color="ink",
                 before=0.0, after=0.0, keep_next=False, kind=WD_STYLE_TYPE.PARAGRAPH):
    spec = T[role]
    styles = doc.styles
    try:
        st = styles[name]
    except KeyError:
        st = styles.add_style(name, kind)
    if kind == WD_STYLE_TYPE.PARAGRAPH and name != "Normal":
        st.base_style = styles[base]
        st.quick_style = True
    f = st.font
    f.size = Pt(spec["size"])
    f.color.rgb = rgb(spec.get("color", color))
    f.bold = spec["weight"] == "bold"
    f.italic = False
    f.all_caps = bool(spec.get("caps"))
    set_run_font(st.element, WEIGHT_FONT[spec["weight"]])
    if spec.get("tracking"):
        set_tracking(st.element, spec["tracking"])
    if kind == WD_STYLE_TYPE.PARAGRAPH:
        pf = st.paragraph_format
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = Pt(spec["leading"])
        pf.space_before = Pt(before)
        pf.space_after = Pt(after)
        pf.keep_with_next = keep_next
        pf.widow_control = True
    return st


def build_styles(doc) -> None:
    # Strip theme fonts from document defaults so nothing renders in Calibri.
    rpr_default = doc.styles.element.find(qn("w:docDefaults")).find(qn("w:rPrDefault")).find(qn("w:rPr"))
    for el in rpr_default.findall(qn("w:rFonts")):
        rpr_default.remove(el)
    fonts = OxmlElement("w:rFonts")
    for slot in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        fonts.set(qn(slot), FONT["regular"])
    rpr_default.insert(0, fonts)

    define_style(doc, "Normal", "body", after=S["paragraph_after"])
    define_style(doc, "Title", "title", after=S["md"], keep_next=True)
    define_style(doc, "Subtitle", "body", color="soft", after=S["lg"], keep_next=True)
    define_style(doc, "Heading 1", "article", before=S["lg"], after=S["sm"], keep_next=True)
    define_style(doc, "Heading 2", "section", before=S["heading_before"], after=S["heading_after"], keep_next=True)
    define_style(doc, "SE Kicker", "kicker", keep_next=True)
    define_style(doc, "SE Meta", "meta", color="soft")
    define_style(doc, "SE Subject", "subject", before=S["md"], after=S["md"], keep_next=True)
    define_style(doc, "SE Address", "body", after=0)
    define_style(doc, "SE Notice", "notice", color="soft", after=S["sm"])
    define_style(doc, "SE Caption", "caption", color="soft")
    define_style(doc, "SE Signature", "body", after=0, keep_next=True)
    define_style(doc, "Footer", "footer", color="soft")
    define_style(doc, "Header", "footer", color="soft")
    # Drop the default template's centre/right tabs so ours are the only stops.
    for st in ("Header", "Footer"):
        tabs = doc.styles[st].element.pPr.find(qn("w:tabs"))
        if tabs is not None:
            doc.styles[st].element.pPr.remove(tabs)
    for st in ("Heading 1", "Heading 2", "Title"):
        doc.styles[st].font.bold = False
        doc.styles[st].font.italic = False


# ---------------------------------------------------------------- header / footer

def text_width_in() -> float:
    return PG["size_in"][0] - PG["margin_left_in"] - PG["margin_right_in"]


def header_row(part, width_in: float, mast_w: float, label: str, rule_pt: float, rule_color: str, gap_pt: float) -> None:
    """Masthead in the left cell, label in the right cell, rule under the row.

    A borderless two-cell table keeps the masthead and the label on the same
    baseline grid in Word, LibreOffice and Pages alike.
    """
    first = part.paragraphs[0]
    tbl = part.add_table(rows=1, cols=2, width=Inches(width_in))
    tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
    tbl.autofit = False
    left_w = 3.0
    for cell, w in zip(tbl.rows[0].cells, (left_w, width_in - left_w)):
        cell.width = Inches(w)
    tblpr = tbl._tbl.tblPr
    ind = OxmlElement("w:tblInd"); ind.set(qn("w:w"), "0"); ind.set(qn("w:type"), "dxa")
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{side}")
        if side == "bottom":
            e.set(qn("w:val"), "single"); e.set(qn("w:sz"), str(round(rule_pt * 8)))
            e.set(qn("w:space"), "0"); e.set(qn("w:color"), C[rule_color])
        else:
            e.set(qn("w:val"), "nil")
        borders.append(e)
    lay = OxmlElement("w:tblLayout"); lay.set(qn("w:type"), "fixed")
    mar = OxmlElement("w:tblCellMar")
    for side in ("top", "left", "bottom", "right"):
        e = OxmlElement(f"w:{side}"); e.set(qn("w:w"), "0"); e.set(qn("w:type"), "dxa"); mar.append(e)
    # Schema order matters to Word: tblInd, tblBorders, tblLayout, tblCellMar, then tblLook.
    for old in ("w:tblStyle", "w:tblInd", "w:tblBorders", "w:tblLayout", "w:tblCellMar"):
        for e in tblpr.findall(qn(old)):
            tblpr.remove(e)
    look = tblpr.find(qn("w:tblLook"))
    for e in (ind, borders, lay, mar):
        if look is not None:
            look.addprevious(e)
        else:
            tblpr.append(e)

    lc, rc = tbl.rows[0].cells
    for cell in (lc, rc):
        tcpr = cell._tc.get_or_add_tcPr()
        tcmar = OxmlElement("w:tcMar")
        for side in ("top", "left", "bottom", "right"):
            e = OxmlElement(f"w:{side}"); e.set(qn("w:w"), "0"); e.set(qn("w:type"), "dxa"); tcmar.append(e)
        tcpr.append(tcmar)
    lp = lc.paragraphs[0]
    lp.style = "Header"
    lp.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    lp.paragraph_format.space_after = Pt(gap_pt)
    pic = lp.add_run().add_picture(str(REPO / MH["asset"]), width=Inches(mast_w))
    # Zero wrap distances (LibreOffice otherwise pads inline images by ~0.1 in),
    # then pull left by the bitmap's own blank margin so the ink sits on the grid.
    for d in ("distT", "distB", "distL", "distR"):
        pic._inline.set(d, "0")
    lp.paragraph_format.left_indent = Inches(-MH["ink_box_px"][0] / MH["pixels"][0] * mast_w)
    pic._inline.docPr.set("descr", "Studio Echelon")
    rp = rc.paragraphs[0]
    rp.style = "Header"
    rp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r = rp.add_run(label)
    r.font.size = Pt(T["meta"]["size"])
    r.font.all_caps = True
    r.font.color.rgb = rgb("soft")
    set_tracking(r._r, T["meta"]["tracking"])
    from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
    rc.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
    # Move the table above the empty default paragraph and shrink that paragraph.
    first._p.addprevious(tbl._tbl)
    first.paragraph_format.line_spacing = Pt(1)
    first.paragraph_format.space_after = Pt(0)


def build_header_footer(section, short_title: str, first_meta: str) -> None:
    section.different_first_page_header_footer = True
    width = text_width_in()
    # First page: masthead left, classification right, fine cobalt rule.
    header_row(section.first_page_header, width, MH["first_page_width_in"], first_meta,
               RULE["header_first"], RULE["_colors"]["header_first"], S["sm"])
    # Continuation pages: reduced masthead, abbreviated title, silver rule.
    header_row(section.header, width, MH["continuation_width_in"], short_title,
               RULE["header_continuation"], RULE["_colors"]["header_continuation"], S["sm"])

    # Footer (same on every page): identity left, version + page number right.
    for footer in (section.first_page_footer, section.footer):
        fp = footer.paragraphs[0]
        fp.style = "Footer"
        para_border(fp, "top", RULE["footer"], RULE["_colors"]["footer"], space_pt=6)
        tab_stop_right(fp, width)
        ident = LH["footer_identity"]
        r = fp.add_run(ident[0])
        set_run_font(r._r, FONT["medium"])
        r.font.color.rgb = rgb("ink")
        fp.add_run(LH["footer_separator"] + LH["footer_separator"].join(ident[1:]))
        fp.add_run("\t")
        fp.add_run("v{VERSION}   ")
        add_field(fp, "PAGE")
        fp.add_run(" / ")
        add_field(fp, "NUMPAGES")


# ---------------------------------------------------------------- body

def placeholder(doc, text: str, style: str = "Normal"):
    return doc.add_paragraph(text, style=style)


def build_body(doc, specimen: bool) -> None:
    space = doc.add_paragraph(style="Normal")
    space.paragraph_format.space_after = Pt(S["masthead_to_title"] - S["paragraph_after"] - T["body"]["leading"])
    space.paragraph_format.line_spacing = Pt(T["body"]["leading"])

    placeholder(doc, "[Month Day, Year]", "SE Meta").paragraph_format.space_after = Pt(S["lg"])
    for line in ("[Recipient name]", "[Title]", "[Organization]", "[Street address]", "[City, State ZIP]"):
        placeholder(doc, line, "SE Address")
    placeholder(doc, "Re: [Subject of this letter]", "SE Subject")
    placeholder(doc, "Dear [Recipient name],")
    placeholder(doc, "[Opening paragraph. State the purpose of the correspondence in one or two "
                     "sentences. Body text is Inter Regular 10.5 pt on a 15 pt line.]")
    placeholder(doc, "[Supporting paragraph. Keep paragraphs to four to six lines. Longer documents "
                     "continue onto pages that carry the reduced masthead and the short title set "
                     "in the header.]")
    if specimen:
        doc.add_paragraph("Section heading", style="Heading 1")
        doc.add_paragraph("1.1  Subsection heading", style="Heading 2")
        for _ in range(12):
            placeholder(doc, "[Specimen text used only to check how the template paginates. "
                             "It is not part of the delivered template and is never shipped. "
                             "Studio Echelon documents keep paragraphs short and the measure "
                             "comfortable, so the eye returns to the left edge without effort.]")
    placeholder(doc, "[Closing paragraph.]")
    p = placeholder(doc, "Sincerely,", "SE Signature")
    p.paragraph_format.space_after = Pt(S["signature_gap"])
    sig = placeholder(doc, "", "SE Signature")
    sig.paragraph_format.right_indent = Inches(text_width_in() - 2.75)
    para_border(sig, "bottom", RULE["signature_line"], RULE["_colors"]["signature_line"], space_pt=1)
    placeholder(doc, "[Name]", "SE Signature")
    placeholder(doc, "[Title], Studio Echelon", "SE Signature")
    placeholder(doc, "Skylevel Ventures LLC", "SE Caption")


def build(out_docx: Path, *, specimen: bool, version: str, short_title: str, first_meta: str) -> None:
    doc = Document()
    build_styles(doc)
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Inches(PG["size_in"][0]), Inches(PG["size_in"][1])
    sec.left_margin = Inches(PG["margin_left_in"])
    sec.right_margin = Inches(PG["margin_right_in"])
    sec.top_margin = Inches(PG["margin_top_in"])
    sec.bottom_margin = Inches(PG["margin_bottom_in"])
    sec.header_distance = Inches(PG["header_distance_in"])
    sec.footer_distance = Inches(PG["footer_distance_in"])
    build_header_footer(sec, short_title, first_meta)
    build_body(doc, specimen)

    # Replace the version placeholder in the footers.
    for part in (sec.first_page_footer, sec.footer):
        for r in part.paragraphs[0].runs:
            if "{VERSION}" in r.text:
                r.text = r.text.replace("{VERSION}", version)

    core = doc.core_properties
    core.title = "Studio Echelon corporate letterhead"
    core.author = "Studio Echelon"
    core.subject = "Corporate letterhead template"
    core.keywords = "Studio Echelon; Skylevel Ventures LLC; letterhead"
    out_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(out_docx)


def to_pdf(docx: Path, outdir: Path) -> Path | None:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        print("LibreOffice not found; skipping PDF.", file=sys.stderr)
        return None
    subprocess.run([soffice, "--headless", "--convert-to",
                    'pdf:writer_pdf_Export:{"EmbedStandardFonts":{"type":"boolean","value":"true"}}',
                    "--outdir", str(outdir), str(docx)], check=True, capture_output=True)
    return outdir / (docx.stem + ".pdf")


def preview(pages: list[tuple[Path, int]], out_png: Path) -> None:
    """Contact sheet of the given (pdf, page) pairs on a silver ground."""
    if not shutil.which("pdftoppm"):
        print("pdftoppm not found; skipping preview.", file=sys.stderr)
        return
    from PIL import Image
    with tempfile.TemporaryDirectory() as tmp:
        imgs = []
        for i, (pdf, n) in enumerate(pages):
            stem = f"{tmp}/p{i}"
            subprocess.run(["pdftoppm", "-r", "110", "-png", "-singlefile", "-f", str(n), "-l", str(n),
                            str(pdf), stem], check=True)
            imgs.append(Image.open(stem + ".png").convert("RGB"))
        gap = 40
        w = sum(p.width for p in imgs) + gap * (len(imgs) + 1)
        h = max(p.height for p in imgs) + gap * 2
        sheet = Image.new("RGB", (w, h), tuple(int(C["silver"][i:i + 2], 16) for i in (0, 2, 4)))
        x = gap
        for p in imgs:
            sheet.paste(p, (x, gap))
            x += p.width + gap
        out_png.parent.mkdir(parents=True, exist_ok=True)
        sheet.save(out_png, optimize=True)


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--version", default="1.0", help="document version shown in the footer")
    ap.add_argument("--short-title", default="Correspondence", help="title on continuation pages")
    ap.add_argument("--meta", default=LH["first_page_meta_default"], help="first-page classification line")
    ap.add_argument("--specimen", action="store_true", help="also build a two-page specimen for the preview")
    args = ap.parse_args()

    stationery = CORP / "stationery"
    template = stationery / "SE_Corporate_Letterhead.docx"
    build(template, specimen=False, version=args.version, short_title=args.short_title, first_meta=args.meta)
    pdf = to_pdf(template, stationery)
    print("wrote", template.relative_to(REPO))
    if pdf:
        print("wrote", pdf.relative_to(REPO))

    if pdf:
        pages = [(pdf, 1)]
        with tempfile.TemporaryDirectory() as tmp:
            if args.specimen:
                # Page 2 of a throwaway specimen shows the continuation header.
                spec = Path(tmp) / "SE_Letterhead_Specimen.docx"
                build(spec, specimen=True, version=args.version, short_title=args.short_title,
                      first_meta=args.meta)
                spec_pdf = to_pdf(spec, Path(tmp))
                if spec_pdf:
                    pages.append((spec_pdf, 2))
            preview(pages, CORP / "previews" / "letterhead-preview.png")
    if (CORP / "previews" / "letterhead-preview.png").exists():
        print("wrote", (CORP / "previews" / "letterhead-preview.png").relative_to(REPO))


if __name__ == "__main__":
    main()
