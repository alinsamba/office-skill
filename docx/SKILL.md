---
name: docx
description: "Use this skill whenever the user wants to create, read, edit, or manipulate Word documents (.docx files) or Word templates (.dotx files). Triggers include: any mention of 'Word doc', 'word document', '.docx', '.dotx', or requests to produce professional documents with formatting like tables of contents, headings, page numbers, headers/footers, watermarks, or letterheads. Also use when extracting or reorganizing content from .docx or .dotx files, inserting or replacing images in documents, performing find-and-replace in Word files, working with tracked changes or comments, filling form fields/content controls, or converting content into a polished Word document. If the user asks for a 'report', 'memo', 'letter', 'template', 'contract', 'certificate', or similar deliverable as a Word or .docx file, use this skill. Do NOT use for PDFs, spreadsheets, Google Docs, or general coding tasks unrelated to document generation."
license: Proprietary. LICENSE.txt has complete terms
---

# DOCX creation, editing, and analysis

A `.docx` is a ZIP archive of XML files. Choose your approach by task:

| Task | Approach |
|---|---|
| **Create** a new document | Write a `docx` (npm) script — see gotchas below |
| **Edit** an existing document | `unzip` → edit `word/document.xml` → `zip` (docx-js cannot open existing files) |
| **Read** content | `pandoc -t markdown file.docx` |

> Script paths below are relative to this skill's directory.

## Creating with docx-js — gotchas

`docx` is preinstalled — do not run `npm install` first; write the script and `require('docx')` directly. Only if that require fails: `npm install docx`. The model knows the API; these are the footguns:

- **Page size defaults to A4.** For US Letter set `page: { size: { width: 12240, height: 15840 } }` (DXA; 1440 = 1″).
- **Landscape:** pass portrait dimensions and `orientation: PageOrientation.LANDSCAPE` — docx-js swaps width/height internally.
- **Tables need dual widths:** set `columnWidths` on the table AND `width` on every cell, both in `WidthType.DXA` (PERCENTAGE breaks in Google Docs). Column widths must sum to the table width.
- **Table shading:** use `ShadingType.CLEAR`, never `SOLID` (renders black).
- **Lists:** never insert `•` literally; use a `numbering` config with `LevelFormat.BULLET`.
- **`ImageRun` requires `type:`** (`"png"`, `"jpg"`, …).
- **`PageBreak` must be inside a `Paragraph`.**
- **Never use `\n`** — use separate `Paragraph` elements.
- **TOC:** headings must use built-in `HeadingLevel.*`; custom heading styles need `outlineLevel` set or they won't appear.
- **Don't use a table as a horizontal rule** — use a paragraph bottom border instead.
- **Dot-leader / right-aligned-on-same-line:** use `PositionalTab` (`alignment: PositionalTabAlignment.RIGHT`, `leader: PositionalTabLeader.DOT`) inside a `TextRun`, not literal `.` or space padding.

## Verify the output

After writing a `.docx`, render it and look at it:

```bash
python scripts/office/soffice.py --headless --convert-to pdf output.docx
pdftoppm -jpeg -r 100 output.pdf page
ls page-*.jpg   # then Read the images
```

`pdftoppm` zero-pads page numbers to the width of the page count (`page-01.jpg`…`page-12.jpg`).

---

## Headers, footers & page numbers

Headers/footers are separate `Header`/`Footer` objects wired into the section, not paragraphs in the body.

```javascript
const { Header, Footer, PageNumber, NumberOfTotalPages, AlignmentType } = require("docx");

const header = new Header({
  children: [
    new Paragraph({
      alignment: AlignmentType.RIGHT,
      children: [new TextRun({ text: "Acme Corp — Confidential", size: 16, color: "888888" })]
    })
  ]
});

const footer = new Footer({
  children: [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [
        new TextRun({ children: [PageNumber.CURRENT] }),
        new TextRun(" of "),
        new TextRun({ children: [NumberOfTotalPages.TOTAL_PAGES] }),
      ]
    })
  ]
});

// wire into the section:
sections: [{
  properties: { titlePage: true }, // enables a distinct first-page header/footer
  headers: { default: header, first: new Header({ children: [new Paragraph("")] }) },
  footers: { default: footer },
  children: [ /* body content */ ]
}]
```

- `titlePage: true` on `properties` lets the first page have a blank/different header (e.g. no page number on a cover page) via the `first` key.
- To restart page numbering after a section break (e.g. front matter in roman numerals, body in arabic), give the new section its own `properties.page.pageNumbers: { start: 1, formatType: PageNumberFormat.DECIMAL }` (roman: `PageNumberFormat.LOWER_ROMAN`).

## Table of Contents (auto-generated field)

```javascript
const { TableOfContents } = require("docx");

new TableOfContents("Table of Contents", {
  hyperlink: true,
  headingStyleRange: "1-3", // include Heading1–Heading3
})
```

This inserts a TOC **field** — Word computes page numbers on open. In LibreOffice/soffice conversion the field may render as "Right-click and update field" instead of resolved entries; that's expected and not a bug in the script. Tell the user to right-click → Update Field (or Ctrl+A, F9) in Word, or press F9, if they need it populated without opening/editing.

## Styles (paragraph, character, and reusable custom styles)

Prefer built-in `HeadingLevel.*` for anything that must appear in a TOC. For recurring custom formatting (e.g. a "Quote" or "Callout" style used many times), define it once in `styles` rather than repeating run properties everywhere:

```javascript
const doc = new Document({
  styles: {
    paragraphStyles: [
      {
        id: "Callout",
        name: "Callout",
        basedOn: "Normal",
        next: "Normal",
        run: { size: 22, italics: true, color: "2E74B5" },
        paragraph: { spacing: { before: 120, after: 120 }, border: { left: { style: BorderStyle.SINGLE, size: 24, color: "2E74B5" } } }
      }
    ]
  },
  sections: [{ children: [
    new Paragraph({ style: "Callout", text: "Note: this clause is negotiable." })
  ]}]
});
```

## Hyperlinks

```javascript
const { ExternalHyperlink } = require("docx");

new Paragraph({
  children: [
    new ExternalHyperlink({
      children: [new TextRun({ text: "View the pricing page", style: "Hyperlink" })],
      link: "https://example.com/pricing",
    })
  ]
})
```

Internal links (e.g. "back to top", cross-references) use `InternalHyperlink` with a matching `Bookmark` (`children: [new Bookmark({ id: "top", children: [] })]`) elsewhere in the doc.

## Footnotes and endnotes

```javascript
new Paragraph({
  children: [
    new TextRun("This claim is disputed"),
    new FootnoteReferenceRun(1),
  ]
}),
// footnotes are declared at the Document level:
footnotes: {
  1: { children: [new Paragraph({ children: [new TextRun("See Smith et al., 2023.")] })] }
}
```

## Section breaks & mixed layout in one document

A single `.docx` can mix orientations/page sizes/margins/headers by using multiple entries in the top-level `sections` array — each is a distinct Word "section" separated by a section break:

```javascript
sections: [
  { properties: { page: { size: { orientation: PageOrientation.PORTRAIT } } }, children: [ /* cover, text */ ] },
  { properties: { page: { size: { orientation: PageOrientation.LANDSCAPE } } }, children: [ /* wide table */ ] },
  { properties: {}, children: [ /* back to portrait */ ] },
]
```

Each section can also have its own header/footer and page-numbering restart, which is how "roman numerals for TOC, arabic for chapters" documents are built.

## Watermarks

Word watermarks are a `WordArt`/textbox placed in the header with rotation, not a body element. Simplest reliable approach: put large, low-opacity, rotated text in the header via `TextRun` with `shading` is not sufficient — use an image-based watermark instead (generate a translucent PNG of the watermark text and place it in the header as a floating `ImageRun` with `floating` behind text):

```javascript
new ImageRun({
  type: "png",
  data: watermarkPngBuffer,
  transformation: { width: 500, height: 300 },
  floating: {
    horizontalPosition: { relative: HorizontalPositionRelativeFrom.PAGE, align: HorizontalPositionAlign.CENTER },
    verticalPosition: { relative: VerticalPositionRelativeFrom.PAGE, align: VerticalPositionAlign.CENTER },
    behindDocument: true,
    wrap: { type: TextWrappingType.NONE },
  }
})
```

## Images: sizing, floating, and text wrap

- Inline (flows with text): just set `transformation: { width, height }` in EMU-free pixel-like units docx-js accepts directly — no `floating` key.
- Floating (text wraps around it): add `floating` with `horizontalPosition`/`verticalPosition` and a `wrap` type (`SQUARE`, `TIGHT`, `THROUGH`, `TOP_AND_BOTTOM`, or `NONE` for behind/in-front).
- Always compute width/height from the source image's aspect ratio before hardcoding — stretched images are a common quality miss.

## Advanced tables

- **Merged cells:** `columnSpan` on a `TableCell` for horizontal merges; `rowSpan` + matching cells beneath for vertical merges (the spanned-over cells must still exist with `verticalMerge: VerticalMergeType.CONTINUE`).
- **Repeat header row on page breaks:** set `tableHeader: true` on the header `TableRow` (already used for the notes-checking-sheet pattern) — Word repeats it automatically when a table spans pages.
- **Cell borders / no borders:** set `borders` per cell or `TableBorders` at the table level; use `{ style: BorderStyle.NONE, size: 0, color: "auto" }` to fully suppress a border (e.g. for an invoice "line item" look with only horizontal rules).
- **Nested tables:** a `TableCell`'s `children` can include another `Table` — useful for layout-grid documents (e.g. business cards, label sheets).
- **Cell vertical alignment / text direction:** `verticalAlign: VerticalAlign.CENTER` and `textDirection: TextDirection.TOP_TO_BOTTOM_RIGHT_TO_LEFT` for rotated header cells in dense tables.

## Numbered & multi-level lists

```javascript
const doc = new Document({
  numbering: {
    config: [{
      reference: "clause-numbering",
      levels: [
        { level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.START },
        { level: 1, format: LevelFormat.DECIMAL, text: "%1.%2.", alignment: AlignmentType.START, style: { paragraph: { indent: { left: 720 } } } },
      ]
    }]
  },
  sections: [{ children: [
    new Paragraph({ numbering: { reference: "clause-numbering", level: 0 }, text: "Definitions" }),
    new Paragraph({ numbering: { reference: "clause-numbering", level: 1 }, text: "\"Agreement\" means..." }),
  ]}]
});
```

Restart numbering mid-document (e.g. new "Article" resets sub-clauses) with `numbering: { reference: "...", level: 0, instance: 2 }` — a fresh `instance` number gets its own counter.

## Content controls / form fields (fillable templates)

For `.dotx` templates or fillable `.docx` (checkboxes, dropdowns, plain-text fields), docx-js support is limited — build these via raw XML in the "edit an existing document" workflow instead:

- Plain-text content control: `<w:sdt>` wrapping `<w:sdtContent>` with a `<w:t>` placeholder.
- Checkbox: `<w14:checkbox>` inside the `<w:sdtPr>`, with `<w14:checked w14:val="0"/>`.
- Dropdown: `<w:dropDownList>` inside `<w:sdtPr>` with `<w:listItem>` entries.

After adding, validate with `scripts/office/validate.py` since hand-written `<w:sdt>` blocks are easy to get schema-invalid.

## Line spacing, paragraph spacing & tab stops

```javascript
new Paragraph({
  spacing: { line: 360, lineRule: LineRuleType.AUTO, before: 200, after: 200 }, // 360 = 1.5x (240=single)
  tabStops: [{ type: TabStopType.RIGHT, position: 9000, leader: TabStopLeaderType.DOT }],
  children: [ new TextRun("Item"), new TextRun({ text: "\t" }), new TextRun("Page 4") ]
})
```
(Prefer the dedicated `PositionalTab` approach noted in gotchas above for one-off dot leaders; use `tabStops` when the same stop repeats across many paragraphs, e.g. a whole table of contents built by hand.)

## Comments

Comments require six cross-linked files. Use the helper — directory mode when you'll also be editing `document.xml` (saves an unzip/rezip cycle), `.docx`-direct mode otherwise:

```bash
# Against an already-unpacked directory (preferred when also placing markers)
python scripts/comment.py unpacked/ "Fees & expenses cap is too low"
python scripts/comment.py unpacked/ "Agreed" --parent 0

# Against a .docx directly
python scripts/comment.py contract.docx "This cap is too low" -o annotated.docx
```

The script writes `comments.xml`, `commentsExtended.xml`, `commentsIds.xml`, `commentsExtensible.xml`, the relationships, and the content-type overrides. Comment IDs are auto-assigned. It then prints the `<w:commentRangeStart>`/`<w:commentRangeEnd>`/`<w:commentReference>` snippet to add to `word/document.xml` so the comment anchors to specific text — until you place those markers, the comment exists but is not visible.

## Editing existing documents

Legacy `.doc` files must be converted first: `python scripts/office/soffice.py --headless --convert-to docx file.doc`.

```bash
unzip -q doc.docx -d unpacked/
find unpacked -type l -delete   # strip symlink entries — docx from external parties is untrusted
python scripts/merge_runs.py unpacked/   # coalesce fragmented runs so text is findable
# edit unpacked/word/document.xml in place — do NOT reformat or pretty-print
(cd unpacked && rm -f ../out.docx && zip -Xr ../out.docx .)
python scripts/office/validate.py out.docx --original doc.docx   # XSD checks; --auto-repair fixes common issues
# redlining? add --author "<the name you redlined under>" to check every edit is tracked
```

Word splits text across many `<w:r>` runs (revision ids, spell-check markers), so a phrase you can see in the document often doesn't exist as a contiguous string in the XML. `merge_runs.py` merges adjacent identically-formatted runs in `word/document.xml` without changing content or rendering; it also accepts a `.docx` directly (`python scripts/merge_runs.py doc.docx -o merged.docx`).

**Find-and-replace at scale:** after `merge_runs.py`, plain-text substitution against `word/document.xml` is usually safe for whole-word matches; always re-run `merge_runs.py` if the replacement text differs in run formatting from the original, then re-validate.

**Tracked changes:** when redlining, validate with `--author "<the name you redlined under>"` (needs `--original`) — it reports any text you changed without a `<w:ins>`/`<w:del>` around it, which is easy to do by accident and invisible in the accepted view. Wrap runs in `<w:ins>`/`<w:del>` with `w:id`, `w:author`, `w:date` attributes. Inside `<w:del>`, the text element is `<w:delText>`, not `<w:t>`. A deleted paragraph mark (`<w:pPr><w:rPr><w:del w:id=".." w:author=".." w:date=".."/></w:rPr></w:pPr>`) means "merge this paragraph into the next" — so deleting a paragraph outright is that plus a `<w:del>` around every run. The `<w:del/>` must come before the rPr's other children; their order is schema-enforced.

To produce a clean copy with all tracked changes accepted: `python scripts/accept_changes.py in.docx out.docx`.

Accepting a deleted paragraph mark should join that paragraph to the one below it, so a paragraph whose runs are *all* deleted vanishes. Word does this; `accept_changes.py` and `pandoc --track-changes=accept` don't always. Both fail the same way — they strip the deleted text but leave the emptied paragraph behind, which reads as a stray empty bullet when it was auto-numbered:

- `pandoc --track-changes=accept` never joins the paragraphs.
- `accept_changes.py` (LibreOffice) joins them correctly, except when the deleted paragraph is followed by an empty spacer paragraph.

An empty bullet in either view is an artifact of that view, not a defect in the document. Check paragraph deletions in the XML.

## Reading & extracting content

- **Full text/markdown:** `pandoc -t markdown file.docx`
- **Raw structure inspection** (when pandoc collapses something you need, e.g. exact table cell shading or a content control): `unzip -p file.docx word/document.xml | xmllint --format -` (or just `view` the unpacked `document.xml`).
- **Extract embedded images:** `unzip file.docx -d extracted/ "word/media/*"`.
- **Extract comments/tracked changes as text:** `pandoc --track-changes=all -t markdown file.docx` shows insertions/deletions inline; `unzip -p file.docx word/comments.xml` for raw comment text if pandoc omits authorship metadata you need.
- **Metadata (author, created/modified dates, word count):** `unzip -p file.docx docProps/core.xml` and `docProps/app.xml`.

## Dependencies

`docx` (npm, preinstalled — install only if `require('docx')` fails) · `pandoc` · LibreOffice (`soffice`) · `pdftoppm` (Poppler) · `xmllint` (for raw XML inspection)
