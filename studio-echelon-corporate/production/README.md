# Studio Echelon document production

Everything here builds Studio Echelon's corporate documents from one set of style tokens, so new letters, memoranda and governance documents look the same without anyone redrawing the identity.

## Layout

```
studio-echelon-corporate/
  governance/      Operating Agreement (draft) and Corporate Statement of Purpose
  stationery/      SE_Corporate_Letterhead.docx (editable template) and .pdf
  previews/        PNG previews of each document
  production/
    document-styles/se-tokens.json        the single source for colour, type, space and page geometry
    document-generation-script/           build scripts that read the tokens
    content/                              source texts exactly as supplied (Markdown)
    legal-review-checklist.md             facts to confirm before anything is signed
```

The masthead is `email/studio-echelon-masthead-black.png` at the repository root. It is used as supplied (ink on white) and is never redrawn or recoloured.

## Building

Requirements: Python 3.10+, `python-docx`, `Pillow`, the Inter font installed (SIL Open Font License, https://github.com/rsms/inter), LibreOffice for the PDF and Poppler (`pdftoppm`) for previews.

```
python3 studio-echelon-corporate/production/document-generation-script/build_letterhead.py --specimen
```

Options: `--version 1.1` sets the footer version, `--short-title "Member resolution"` sets the continuation-page header, `--meta "Formal notice"` sets the first-page classification line. `--specimen` adds a continuation page to the preview so the second-page header can be checked.

## Typesetting a document

```
python3 studio-echelon-corporate/production/document-generation-script/build_document.py \
    studio-echelon-corporate/production/content/<name>.se.txt \
    studio-echelon-corporate/governance/<Output_Name>
```

The content file holds the wording exactly as supplied, marked up with a few line prefixes (`#` title, `>` subtitle, `##` article, `###` section, `-` list item, `|` table row, `[[toc]]`, `[[pagebreak]]`, `[[execution]] … [[end]]` to keep a signing block on one page, `[[sign: … ]]` for a signature line). The full format is in the script's docstring. The script builds the DOCX, renders the PDF, reads back where each heading landed and fills the contents page numbers, repeating until they are stable. `@draft` puts "DRAFT — SUBJECT TO LEGAL REVIEW" in the first-page header and "DRAFT" on every continuation page. `@style: editorial` gives the Statement of Purpose its numbered, more open treatment.

## The letterhead

- US Letter, margins 1.0 in left and 0.875 in right (an asymmetric Swiss grid), 1.35 in top, 1.05 in bottom.
- First page: masthead 2.0 in wide on the left margin, classification line right-aligned in small caps, fine cobalt (#0A31FF) rule.
- Continuation pages: masthead at 1.3 in, short title on the right, silver hairline.
- Footer on every page: STUDIO ECHELON, Skylevel Ventures LLC, studioechelon.co, then the version and "page / pages" as live fields.
- Body text: Inter Regular 10.5 pt on a 15 pt line, ink #0B0B0B on white. All spacing is on a 7.5 pt half-line grid.

In Word, use the built-in styles the template carries rather than direct formatting: Title, Subtitle, Heading 1 (article, small caps), Heading 2 (section), SE Subject, SE Address, SE Meta, SE Kicker, SE Notice, SE Caption and SE Signature. Text that flows past page one picks up the continuation header on its own.

## Changing the look

Edit `se-tokens.json`, then rebuild. Do not hard-code colours or sizes in the scripts. The guardrails in the `letterhead` block of the tokens are not style choices: do not add an address, telephone number, registration number or DBA status until it is confirmed, and do not present Studio Echelon as a separate entity.

## Typography note

Inter is the face used on studioechelon.co and the one family named in the brand system revision of 19 December 2026, so the tokens use it. It is licensed under the SIL OFL, which permits embedding; the PDFs embed subsets of Inter Regular and Inter Medium.

## Rebuilding the Operating Agreement

```
python3 studio-echelon-corporate/production/document-generation-script/build_document.py \
    studio-echelon-corporate/production/content/operating-agreement.md \
    studio-echelon-corporate/governance/SE_Operating_Agreement_DRAFT \
    --draft --short "Operating Agreement" --version 0.1 --toc-depth 1
```

## Rebuilding the Statement of Purpose

```
python3 studio-echelon-corporate/production/document-generation-script/build_document.py \
    studio-echelon-corporate/production/content/statement-of-purpose.md \
    studio-echelon-corporate/governance/SE_Corporate_Statement_of_Purpose \
    --style editorial --short "Statement of Purpose" --meta "Corporate statement" --version 1.0
```

In the editorial style a line wholly in bold before the body becomes the brand promise (18 pt), and each later bold line becomes a numbered activity with a hairline above it. `[[close]]` in the content file draws the rule before the closing paragraphs.
