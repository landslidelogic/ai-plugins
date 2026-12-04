---
name: doc-to-word
description: Turn a Claude Doc (or any Word file) into a Landslide Logic branded Word file and PDF with a cover page, ready to send to a client, optionally with Claude Design proposal pages in front in one PDF. Use for "make this SOW a Word doc", "export the proposal to PDF with our branding", "brand this docx", or before sending a statement of work, proposal or report.
---

# Claude Doc to branded Word and PDF

The result is two files the person downloads or opens: `<name>.docx` (editable) and
`<name>.pdf` (to send). The text is theirs; this only changes the look and adds a cover.
Nothing is saved anywhere else (no OneDrive, no CRM).

Scripts are in this skill's `scripts/` folder and need only Python 3. Run them by their
path inside this skill (in claude.ai the skill folder is copied next to your working folder).

## 1. Get the Word file

Use the first of these that fits:

- **The person attached a .docx**: use it.
- **You have the Claude Docs connector and a shell on the person's computer (Claude Code)**:
  export the doc yourself. One tab: `export` with `format: "docx"`, `paper: "letter"`. Every
  tab in one file: `read` the doc with `payload: {"export": {"format": "docx"}}`. The result
  is large, so it's saved to a file whose path the tool gives you. Turn it into a .docx with
  `python3 scripts/save_export.py "<that path>" --out "<work folder>/export.docx"`.
  Never copy the base64 by hand.
- **Otherwise (claude.ai, the desktop or mobile app)**: the connector's export can't reach the
  place scripts run. Ask the person to open the doc, click its name at the top,
  choose **Export › Word**, and attach the file here. Then use it.

## 2. Read it and fill in the cover

Read the document's text (for example `python3 -c "import zipfile,re;print(re.sub('<[^>]+>',' ',zipfile.ZipFile('in.docx').read('word/document.xml').decode()))"`)
and write `cover.json`. Take every value from the document; leave a field out rather than
guess.

```json
{
  "eyebrow": "Statement of Work · Phase 3",
  "title": "A weekly cash flow forecast",
  "title_accent": "cash flow forecast",
  "summary": "One sentence on what the work delivers, from the document's opening.",
  "doc_id": "LL-SOW-20261204-001",
  "prepared_for": "Client name",
  "prepared_by": "Landslide Logic",
  "prepared_by_note": "Names of the people who prepared it, if the document gives them",
  "details": [
    {"label": "Proposal date", "value": "December 4, 2026", "note": "Valid through January 4, 2027"},
    {"label": "Term", "value": "January 4 to June 30, 2027"}
  ],
  "milestones": [
    {"date": "Jan 4", "label": "Work starts"},
    {"date": "Feb 12", "label": "Go-live", "highlight": true}
  ],
  "header_title": "Phase 3 SOW · Client name"
}
```

- `eyebrow`: the document type (Statement of Work, Proposal, Report), plus phase or version.
- `title`: a short cover title (under about 8 words); the document's first heading moves to the
  cover, so it may be a shorter form of it. `title_accent`: optional words at the end of the
  title to show in orange.
- `details`: up to 4 items; two read best. `milestones`: 3 to 5 dated steps from the
  document's timeline, at most one `highlight`; leave out if it has no dates.
- `header_title`: the running header on pages 2 onward.
- Missing fields fall back to what the script finds in the document's first two-column table
  (rows such as "Prepared for", "SOW number", "Proposal date").

**Internal sections.** Look for headings that are notes to the team, such as "Open items",
"Internal", "Notes for", "remove before sending", "TODO". Leave them out with
`--drop-heading "<start of the heading>"` (repeatable; drops the heading and everything under
it). Also look for leftover drafting notes in the text and tell the person; don't edit their
words.

Tell the person in one short list what the cover will say and what you'll leave out, then go
on (they can correct it after). On a schedule with nobody to ask, go on with what the document
says.

## 3. Proposal pages from Claude Design (if there are any)

When the document goes out with designed pages, such as a proposal summary made in Claude
Design, the PDF can carry them in front of the document (or behind it). Ask if it isn't clear
whether there are any. Get them as a PDF, first that fits:

- **The person exports them** (exact, works everywhere): in Claude Design, **Export ›
  All artboards** as .pdf, then attach the file. Ask for this in claude.ai.
- **Claude Code with the Claude Artifacts connector**: save the design's `project/` files
  (`read_file` with `paths`: every `.dc.html` artboard, `canvas.json` and the files under
  `ds/`), then render them with a local Chrome, Edge, Brave or Chromium:

  ```bash
  python3 scripts/design_pages.py "<saved project folder>" --out "<work folder>/design-pages.pdf"
  ```

  It follows the canvas order (or the `.dc.html` files you list, in that order). A warning that
  an artboard "runs past the bottom" means the PDF cuts off its end: tell the person, and fix
  it in the design (tighten the text) only if they agree, then render again.

Look at the pages before using them (`pdftoppm -r 50 -png design-pages.pdf p`).

## 4. Build

```bash
python3 scripts/brand_docx.py "<in.docx>" --cover cover.json --out-dir "<out folder>" \
  --name "<Client> - <Short title>" [--drop-heading "Open items"] \
  [--front-pdf design-pages.pdf --package-name "<Client> - <Short title> proposal and SOW"]
```

- `--front-pdf` / `--back-pdf` (repeatable) add a combined PDF: those pages, then the branded
  document. The document's own PDF is still written. The Word file is the document alone.

- **Out folder**: in claude.ai, `/mnt/user-data/outputs` if it exists (files there are offered
  as downloads), otherwise the folder your environment uses for files the person downloads.
  In Claude Code, the folder the person names, or the input's folder. Never overwrite an
  existing file there without asking; pick another name.
- The last line printed is JSON: `docx`, `pdf`, `package`, `cover`, `dropped_sections`, `warnings`.
- **No PDF** (no LibreOffice): give the Word file and tell the person to use
  File › Save as PDF in Word. In claude.ai you may install LibreOffice first if the
  environment allows package installs.
- **Fonts warning**: the PDF has Crimson Pro and Public Sans built in either way. On the
  person's own computer, offer to re-run with `--install-fonts` (copies 8 font files into
  their user fonts folder) so Word shows the right fonts; ask first. Don't use it in claude.ai.

What the script changes: brand styles (Crimson Pro headings, Public Sans body, orange accents),
tables (dark header row, light row shading, bold Total rows, numbers right-aligned), a header
with the logo and title, a footer with "Confidential · Prepared for ..." and page numbers, and
a cover page. It removes the first heading (now on the cover), the date and @author line under
it, @ signs on names, and links to claude.ai. It doesn't change any other words.

## 5. Check and hand over

- If you can render pages (`pdftoppm -r 60 -png -f 1 -l 3 file.pdf page`), look at the cover
  and a page with a table: nothing cut off, the cover fits on one page.
- Give the person the files (the Word file, the PDF, and the combined PDF if there is one;
  claude.ai shows files in the outputs folder as downloads; in Claude Code give the paths), what the cover says, any sections you left out, and the
  script's warnings.
- They can edit the Word file and save it as PDF again; for content changes, change the
  Claude Doc and run this again so the two stay the same.
