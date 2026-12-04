#!/usr/bin/env python3
"""End-to-end test for the doc-to-word skill's brand_docx.py.

Builds a Word file shaped like a Claude Docs export (same renderer styles and numbering, made-up
content), brands it, and checks the result. Makes a PDF too when LibreOffice is installed.

    python3 tests/test_doc_to_word.py
"""
import json, shutil, subprocess, sys, tempfile, zipfile
import xml.dom.minidom as minidom
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SKILL = ROOT / "plugins/landslide/skills/doc-to-word"
FIX = Path(__file__).resolve().parent / "fixtures/claude-docs-export"
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"'


def p(text, style=None, runs=None):
    ppr = '<w:pPr><w:pStyle w:val="%s"/></w:pPr>' % style if style else "<w:pPr></w:pPr>"
    body = runs or '<w:r><w:t xml:space="preserve">%s</w:t></w:r>' % text
    return "<w:p>%s%s</w:p>" % (ppr, body)


def li(text, num=2):
    return ('<w:p><w:pPr><w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="%d"/></w:numPr></w:pPr>'
            '<w:r><w:t xml:space="preserve">%s</w:t></w:r></w:p>') % (num, text)


def tbl(rows, widths):
    out = '<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>%s</w:tblGrid>' % "".join('<w:gridCol w:w="%d"/>' % w for w in widths)
    for i, r in enumerate(rows):
        out += "<w:tr>%s" % ("<w:trPr><w:tblHeader/></w:trPr>" if i == 0 else "")
        for c, w in zip(r, widths):
            shd = '<w:shd w:val="clear" w:color="auto" w:fill="F2F2F2"/>' if i == 0 else ""
            out += '<w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/>%s</w:tcPr>%s</w:tc>' % (w, shd, p(c))
        out += "</w:tr>"
    return out + "</w:tbl>"


def image():
    return ('<w:p><w:pPr></w:pPr><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="9144000" cy="914400"/>'
            '<wp:docPr id="1" name="image1"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
            '<pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="image1"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId3"/>'
            '<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9144000" cy="914400"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>')


def pages(pdf):
    """Page count: pdfinfo when installed, else count uncompressed page objects."""
    import re
    if shutil.which("pdfinfo"):
        info = subprocess.run(["pdfinfo", str(pdf)], capture_output=True, text=True).stdout
        return int(re.search(r"Pages:\s+(\d+)", info).group(1))
    return len(re.findall(rb"/Type\s*/Page(?![s\w])", Path(pdf).read_bytes()))


def make_fixture(path):
    body = "".join([
        p("Statement of Work: Northwind Cash Flow Forecast", "Heading1"),
        p("", runs='<w:r><w:t xml:space="preserve">Dec 4, 2026</w:t></w:r><w:r><w:t xml:space="preserve"> · </w:t></w:r><w:r><w:t xml:space="preserve">@Jordan Lee</w:t></w:r>'),
        p("Landslide Logic will build a weekly cash flow forecast for Northwind, live by March 1, 2027."),
        tbl([["Item", "Detail"], ["SOW number", "LL-SOW-20261204-002"], ["Prepared for", "Northwind Traders"],
             ["Prepared by", "Landslide Logic, LLC"], ["Proposal date", "December 4, 2026"], ["Valid through", "January 4, 2027"]], [2362, 6997]),
        p("01 Project overview", "Heading2"),
        p("What success looks like", "Heading3"),
        li("Finance sees thirteen weeks of cash, refreshed daily."),
        li("Every number ties to the bank feed."),
        p("", runs='<w:r><w:t xml:space="preserve">Built on </w:t></w:r><w:r><w:rPr><w:rStyle w:val="CodeChar"/></w:rPr><w:t xml:space="preserve">fct_cash_daily</w:t></w:r><w:r><w:t xml:space="preserve"> in the warehouse.</w:t></w:r>'),
        image(),
        p("Proposed schedule · 2 workstreams, Jan to Mar 2027"),
        p("02 Pricing", "Heading2"),
        tbl([["Line item", "Hours", "Not to exceed"], ["Forecast model", "80", "$16,000"], ["Report", "40", "$8,000"],
             ["Total", "120", "$24,000"]], [5359, 2000, 2000]),
        p("Open items before sending (internal, remove before sending)", "Heading2"),
        li("Confirm the bank feed owner."),
        p("Notes", "Heading3"),
        p("Should not appear."),
        p("Signatures", "Heading2"),
        tbl([["Northwind Traders", "Landslide Logic, LLC"], ["Signature: ______________", "Signature: ______________"],
             ["Name: ______________", "Name: Jordan Lee"]], [4680, 4680]),
    ])
    doc = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document %s><w:body>%s'
           '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>'
           '</w:body></w:document>') % (W, body)
    rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>'
            '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/></Relationships>')
    ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
          '<Default Extension="png" ContentType="image/png"/>'
          '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
          '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
          '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>')
    root_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                 '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", ct)
        z.writestr("_rels/.rels", root_rels)
        z.writestr("word/document.xml", doc)
        z.writestr("word/_rels/document.xml.rels", rels)
        z.writestr("word/styles.xml", (FIX / "styles.xml").read_text())
        z.writestr("word/numbering.xml", (FIX / "numbering.xml").read_text())
        z.writestr("word/media/image1.png", (SKILL / "assets/orange.png").read_bytes())


def main():
    work = Path(tempfile.mkdtemp(prefix="ll-doc-to-word-"))
    src = work / "export.docx"
    make_fixture(src)
    cover = work / "cover.json"
    cover.write_text(json.dumps({
        "eyebrow": "Statement of Work", "title": "Weekly cash flow forecast", "title_accent": "cash flow forecast",
        "milestones": [{"date": "Jan 4", "label": "Work starts"}, {"date": "Mar 1", "label": "Forecast live", "highlight": True}]}))
    pdf = shutil.which("soffice") or Path("/Applications/LibreOffice.app/Contents/MacOS/soffice").exists()
    cmd = [sys.executable, str(SKILL / "scripts/brand_docx.py"), str(src), "--cover", str(cover), "--out-dir", str(work / "out"),
           "--name", "Northwind - Cash Flow SOW", "--drop-heading", "Open items"] + ([] if pdf else ["--no-pdf"])
    res = subprocess.run(cmd, capture_output=True, text=True)
    assert res.returncode == 0, res.stderr
    out = json.loads(res.stdout.strip().splitlines()[-1])

    z = zipfile.ZipFile(out["docx"])
    for n in z.namelist():
        if n.endswith(".xml") or n.endswith(".rels"):
            minidom.parseString(z.read(n))  # every part is well-formed
    doc = z.read("word/document.xml").decode()
    styles = z.read("word/styles.xml").decode()
    checks = {
        "cover title": "cash flow forecast" in doc and "Weekly " in doc,
        "cover fields from the details table": "Northwind Traders" in doc and "LL-SOW-20261204-002" in doc,
        "milestones": "Forecast live" in doc,
        "first heading moved to the cover": "Statement of Work: Northwind Cash Flow Forecast" not in doc,
        "byline removed": "Dec 4, 2026</w:t>" not in doc and "@Jordan" not in doc,
        "internal section dropped": "Confirm the bank feed owner" not in doc and "Should not appear" not in doc,
        "dropped section reported": out["dropped_sections"] == ["Open items before sending (internal, remove before sending)"],
        "header and footer parts": "word/ll-header1.xml" in z.namelist() and "word/ll-footer2.xml" in z.namelist(),
        "different first page": "<w:titlePg/>" in doc,
        "brand fonts": "Crimson Pro" in styles and "Public Sans" in styles,
        "dark table header": 'w:fill="2A2A2A"' in doc,
        "total row": 'w:fill="EBEAE4"' in doc,
        "numbers right-aligned": '<w:jc w:val="right"/>' in doc,
        "caption under the image": 'w:val="Caption"' in doc,
        "wide image shrunk to the text width": 'cx="9144000"' not in doc.split("Weekly")[-1],
        "logo embedded": "word/media/ll-logo.png" in z.namelist(),
        "no block art on the cover": not any("cover-art" in n for n in z.namelist()),
        "signature block not bolded like a label table": "<w:b/>" not in doc.split("Name: ______________")[0].rsplit("<w:tr", 1)[-1],
        "pdf": (out["pdf"] and Path(out["pdf"]).stat().st_size > 10000) if pdf else True,
    }
    # Claude Design pages in front of the document, in one PDF
    if pdf:
        sys.path.insert(0, str(SKILL / "scripts"))
        from design_pages import find_browser
        front = None
        if find_browser():
            res = subprocess.run([sys.executable, str(SKILL / "scripts/design_pages.py"), str(Path(__file__).parent / "fixtures/claude-design"),
                                  "--out", str(work / "design.pdf")], capture_output=True, text=True)
            assert res.returncode == 0, res.stderr
            d = json.loads(res.stdout.strip().splitlines()[-1])
            over = {p["file"]: p["overflow_px"] for p in d["pages"]}
            checks["design pages rendered"] = pages(work / "design.pdf") == 2
            checks["design page overflow caught"] = over.get("Summary.dc.html") == 0 and (over.get("Too-long.dc.html") or 0) > 100
            front = work / "design.pdf"
        else:
            print("no Chrome/Edge/Chromium: design page rendering not tested")
            front = Path(out["pdf"])
        res = subprocess.run(cmd + ["--front-pdf", str(front), "--package-name", "Northwind - package"], capture_output=True, text=True)
        assert res.returncode == 0, res.stderr
        pk = json.loads(res.stdout.strip().splitlines()[-1])["package"]
        if pk:
            checks["combined PDF has the front pages first"] = pages(pk) == pages(front) + pages(out["pdf"])
        else:
            print("no PDF joining tool: combined PDF not tested")

    failed = [k for k, ok in checks.items() if not ok]
    for k, ok in checks.items():
        print(("ok    " if ok else "FAIL  ") + k)
    print("warnings:", out["warnings"])
    if failed:
        sys.exit("failed: " + ", ".join(failed))
    print("all good:", out["docx"], out["pdf"] or "(no LibreOffice, PDF skipped)")


if __name__ == "__main__":
    main()
