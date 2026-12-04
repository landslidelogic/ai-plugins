#!/usr/bin/env python3
"""Turn a Word file (for example a Claude Doc exported to Word) into a Landslide Logic
branded Word file with a cover page, plus a PDF when LibreOffice is available.

Standard library only, so it runs anywhere Python 3.8+ does.

    python3 brand_docx.py INPUT.docx [--cover cover.json] [--no-cover]
                          [--out-dir DIR] [--name NAME] [--no-pdf] [--install-fonts]
                          [--front-pdf PAGES.pdf] [--back-pdf PAGES.pdf] [--package-name NAME]

--front-pdf / --back-pdf also write a combined PDF (for example Claude Design proposal pages
followed by the branded SOW); the document's own PDF is kept as well.

Prints a JSON summary (output paths and warnings) as the last line of output.
See ../SKILL.md for the cover.json fields.
"""
import argparse, html, json, os, platform, re, shutil, subprocess, sys, tempfile, zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
ASSETS = HERE.parent / "assets"

# ---- brand ------------------------------------------------------------------------------
SERIF, SANS, MONO = "Crimson Pro", "Public Sans", "Public Sans"
ORANGE, ORANGE_DARK = "EA580C", "C2410C"
INK, INK2, BODY, MUTED = "1A1A1A", "2A2A2A", "333333", "6B6B66"
BORDER, HAIR, ZEBRA, TOTAL, CODE_BG = "D4D4D0", "E5E5E0", "FAFAF7", "EBEAE4", "F0EFEA"

# ---- page (twips: 1in = 1440) ------------------------------------------------------------
PAGE_W, PAGE_H = 12240, 15840
MARGIN_LR, MARGIN_T, MARGIN_B = 1368, 1296, 1224
HEADER_D, FOOTER_D = 576, 504
CONTENT_W = PAGE_W - 2 * MARGIN_LR          # 9504 twips = 6.6in
EMU_PER_TWIP = 635
CONTENT_W_EMU = CONTENT_W * EMU_PER_TWIP
LOGO_RATIO = 460 / 340                       # assets/logo.png width / height

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
}
NS_DECL = " ".join(f'xmlns:{k}="{v}"' for k, v in NS.items())
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
RT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"

warnings = []
dropped = []


def esc(s):
    return html.escape(str(s), quote=True)


# ---- tiny XML helpers (regex based, on WordprocessingML as written by Word and Claude) ------

ORDER = {
    "rPr": "rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint "
           "noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u "
           "effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath".split(),
    "pPr": "pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers "
           "pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE "
           "autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents "
           "suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle "
           "rPr sectPr pPrChange".split(),
    "tcPr": "cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection tcFitText "
            "vAlign hideMark".split(),
    "trPr": "cnfStyle divId gridBefore gridAfter wBefore wAfter cantSplit trHeight tblHeader "
            "tblCellSpacing jc hidden".split(),
    "tblPr": "tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW jc "
             "tblCellSpacing tblInd tblBorders shd tblLayout tblCellMar tblLook tblCaption "
             "tblDescription".split(),
}


def children(inner):
    """Split the inside of an element into top-level child elements [(tag, xml)]."""
    out, i = [], 0
    while True:
        m = re.compile(r"<w:([A-Za-z]+)\b[^>]*?(/?)>").search(inner, i)
        if not m:
            return out
        tag = m.group(1)
        if m.group(2) == "/":
            out.append((tag, m.group(0)))
            i = m.end()
            continue
        depth, j = 1, m.end()
        pat = re.compile(r"<(/?)w:%s\b[^>]*?(/?)>" % tag)
        while depth:
            n = pat.search(inner, j)
            if not n:
                raise ValueError("unbalanced <w:%s>" % tag)
            if n.group(1):
                depth -= 1
            elif not n.group(2):
                depth += 1
            j = n.end()
        out.append((tag, inner[m.start():j]))
        i = j


def merge_props(kind, existing, overrides, drop=()):
    """Return a <w:kind> element: existing children, minus `drop` and overridden tags, plus
    `overrides` ({tag: xml}), in schema order."""
    inner = ""
    if existing:
        m = re.match(r"<w:%s\b[^>]*>(.*)</w:%s>\s*$" % (kind, kind), existing, re.S)
        inner = m.group(1) if m else ""
    kids = {}
    for tag, xml in children(inner):
        if tag in drop or tag in overrides:
            continue
        kids.setdefault(tag, xml)
    kids.update({k: v for k, v in overrides.items() if v})
    order = ORDER[kind]
    rank = {t: n for n, t in enumerate(order)}
    body = "".join(kids[t] for t in sorted(kids, key=lambda t: rank.get(t, len(order))))
    return "<w:%s>%s</w:%s>" % (kind, body, kind) if body else ""


def get_child(xml, kind):
    """First direct <w:kind> child of the element `xml` (e.g. the pPr of a paragraph)."""
    m = re.match(r"<w:\w+\b[^>]*>(.*)$", xml, re.S)
    for tag, x in children(m.group(1) if m else ""):
        if tag == kind:
            return x
    return ""


def set_child(xml, kind, new):
    """Replace (or insert as first child) the <w:kind> child of element `xml`."""
    old = get_child(xml, kind)
    if old:
        return xml.replace(old, new, 1)
    m = re.match(r"(<w:\w+\b[^>]*>)", xml)
    return m.group(1) + new + xml[m.end():]


def text_of(xml):
    return html.unescape("".join(re.findall(r"<w:t(?:\s[^>]*)?>([^<]*)</w:t>", xml)))


def runs(xml):
    return re.findall(r"<w:r\b(?:\s[^>]*)?>.*?</w:r>", xml, re.S)


def restyle_runs(xml, overrides, drop=()):
    def fix(m):
        r = m.group(0)
        new = merge_props("rPr", get_child(r, "rPr"), overrides, drop)
        old = get_child(r, "rPr")
        if old:
            return r.replace(old, new, 1)
        return re.sub(r"^(<w:r\b[^>]*>)", lambda k: k.group(1) + new, r, count=1)
    return re.sub(r"<w:r\b(?:\s[^>]*)?>.*?</w:r>", fix, xml, flags=re.S)


def restyle_paras(xml, overrides, drop=()):
    def fix(m):
        p = m.group(0)
        old = get_child(p, "pPr")
        new = merge_props("pPr", old, overrides, drop)
        if old:
            return p.replace(old, new, 1)
        return re.sub(r"^(<w:p\b[^>]*>)", lambda k: k.group(1) + new, p, count=1)
    return re.sub(r"<w:p\b(?:\s[^>]*)?>.*?</w:p>", fix, xml, flags=re.S)


def blocks(body):
    """Top-level body blocks: [('p'|'tbl'|'sectPr'|'other', xml)]."""
    out, i = [], 0
    pat = re.compile(r"<w:(p|tbl|sectPr|sdt|bookmarkStart|bookmarkEnd)\b[^>]*?(/?)>")
    while True:
        m = pat.search(body, i)
        if not m:
            return out
        tag = m.group(1)
        if m.group(2) == "/":
            out.append(("other", m.group(0)))
            i = m.end()
            continue
        depth, j = 1, m.end()
        inner = re.compile(r"<(/?)w:%s\b[^>]*?(/?)>" % tag)
        while depth:
            n = inner.search(body, j)
            if n.group(1):
                depth -= 1
            elif not n.group(2):
                depth += 1
            j = n.end()
        out.append((tag if tag in ("p", "tbl", "sectPr") else "other", body[m.start():j]))
        i = j


def style_of(p):
    m = re.search(r'<w:pStyle w:val="([^"]+)"', get_child(p, "pPr"))
    return m.group(1) if m else ""


# ---- builders ----------------------------------------------------------------------------

def rpr(font=None, size=None, color=None, bold=False, italic=False, caps=False, track=None, shade=None):
    x = ""
    if font:
        x += '<w:rFonts w:ascii="%s" w:hAnsi="%s" w:cs="%s" w:eastAsia="%s"/>' % ((font,) * 4)
    if bold:
        x += "<w:b/><w:bCs/>"
    if italic:
        x += "<w:i/><w:iCs/>"
    if caps:
        x += "<w:caps/>"
    if color:
        x += '<w:color w:val="%s"/>' % color
    if track is not None:
        x += '<w:spacing w:val="%d"/>' % track
    if size:
        x += '<w:sz w:val="%d"/><w:szCs w:val="%d"/>' % (size * 2, size * 2)
    if shade:
        x += '<w:shd w:val="clear" w:color="auto" w:fill="%s"/>' % shade
    return "<w:rPr>%s</w:rPr>" % x


def run(text, **kw):
    return '<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>' % (rpr(**kw), esc(text))


def para(content, before=0, after=0, line=None, jc=None, bdr="", ind=""):
    """A paragraph; bdr = <w:pBdr> children, ind = <w:ind .../> (kept in schema order)."""
    sp = '<w:spacing w:before="%d" w:after="%d"%s/>' % (
        before, after, ' w:line="%d" w:lineRule="auto"' % line if line else "")
    return "<w:p><w:pPr>%s%s%s%s</w:pPr>%s</w:p>" % (
        "<w:pBdr>%s</w:pBdr>" % bdr if bdr else "", sp, ind, '<w:jc w:val="%s"/>' % jc if jc else "", content)


def picture(rid, pid, cx, cy, name, anchor=None, z=1, behind=True):
    graphic = (
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        '<pic:pic><pic:nvPicPr><pic:cNvPr id="%d" name="%s"/><pic:cNvPicPr/></pic:nvPicPr>'
        '<pic:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
        '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>'
    ) % (pid, name, rid, cx, cy)
    if anchor:
        x, y = anchor
        d = ('<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="%d" '
             'behindDoc="%d" locked="1" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>'
             '<wp:positionH relativeFrom="page"><wp:posOffset>%d</wp:posOffset></wp:positionH>'
             '<wp:positionV relativeFrom="page"><wp:posOffset>%d</wp:posOffset></wp:positionV>'
             '<wp:extent cx="%d" cy="%d"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>'
             '<wp:docPr id="%d" name="%s"/><wp:cNvGraphicFramePr/>%s</wp:anchor>'
             ) % (z, 1 if behind else 0, x, y, cx, cy, pid, name, graphic)
    else:
        d = ('<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="%d" cy="%d"/>'
             '<wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="%d" name="%s"/>'
             '<wp:cNvGraphicFramePr/>%s</wp:inline>') % (cx, cy, pid, name, graphic)
    return "<w:r><w:drawing>%s</w:drawing></w:r>" % d


def table(rows_xml, widths, borders="none", layout_extra="", indent=0):
    nil = "".join('<w:%s w:val="nil"/>' % s for s in ("top", "left", "bottom", "right", "insideH", "insideV"))
    grid = "".join('<w:gridCol w:w="%d"/>' % w for w in widths)
    return ('<w:tbl><w:tblPr>%s<w:tblW w:w="%d" w:type="dxa"/><w:tblInd w:w="%d" w:type="dxa"/>'
            '<w:tblBorders>%s</w:tblBorders><w:tblLayout w:type="fixed"/>'
            '<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/>'
            '<w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>'
            '<w:tblLook w:val="0000" w:firstRow="0" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" '
            'w:noHBand="1" w:noVBand="1"/></w:tblPr><w:tblGrid>%s</w:tblGrid>%s</w:tbl>'
            ) % (layout_extra, sum(widths), indent, nil if borders == "none" else borders, grid, rows_xml)


def cell(content, width, valign="top", borders="", margins=""):
    return ('<w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/>%s%s<w:vAlign w:val="%s"/></w:tcPr>%s</w:tc>'
            ) % (width, "<w:tcBorders>%s</w:tcBorders>" % borders if borders else "",
                 "<w:tcMar>%s</w:tcMar>" % margins if margins else "", valign, content or para(""))


def row(cells_xml, height=None, rule="exact"):
    tr = '<w:trPr><w:cantSplit/><w:trHeight w:val="%d" w:hRule="%s"/></w:trPr>' % (height, rule) if height else "<w:trPr><w:cantSplit/></w:trPr>"
    return "<w:tr>%s%s</w:tr>" % (tr, cells_xml)


# ---- styles -------------------------------------------------------------------------------

def pstyle(sid, name, ppr="", rp="", based="Normal", nxt="Normal", extra=""):
    return ('<w:style w:type="paragraph" w:styleId="%s"><w:name w:val="%s"/>%s%s<w:qFormat/>%s'
            '<w:pPr>%s</w:pPr><w:rPr>%s</w:rPr></w:style>') % (
        sid, name, '<w:basedOn w:val="%s"/>' % based if based else "",
        '<w:next w:val="%s"/>' % nxt if nxt else "", extra, ppr, rp)


def fonts(f):
    return '<w:rFonts w:ascii="%s" w:hAnsi="%s" w:cs="%s" w:eastAsia="%s"/>' % ((f,) * 4)


def sz(pt):
    return '<w:sz w:val="%d"/><w:szCs w:val="%d"/>' % (pt * 2, pt * 2)


STYLES = {
    "Normal": '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>',
    "Heading1": pstyle("Heading1", "heading 1",
                       '<w:keepNext/><w:spacing w:before="0" w:after="200" w:line="228" w:lineRule="auto"/><w:outlineLvl w:val="0"/>',
                       fonts(SERIF) + '<w:b/><w:bCs/><w:color w:val="%s"/><w:spacing w:val="-13"/>%s' % (INK, sz(26))),
    "Heading2": pstyle("Heading2", "heading 2",
                       '<w:keepNext/><w:keepLines/><w:spacing w:before="440" w:after="140" w:line="240" w:lineRule="auto"/><w:outlineLvl w:val="1"/>',
                       fonts(SERIF) + '<w:b/><w:bCs/><w:color w:val="%s"/><w:spacing w:val="-9"/>%s' % (INK, sz(18))),
    "Heading3": pstyle("Heading3", "heading 3",
                       '<w:keepNext/><w:keepLines/><w:spacing w:before="280" w:after="80"/><w:outlineLvl w:val="2"/>',
                       fonts(SANS) + '<w:b/><w:bCs/><w:caps/><w:color w:val="%s"/><w:spacing w:val="16"/>%s' % (ORANGE_DARK, sz(9))),
    "Heading4": pstyle("Heading4", "heading 4",
                       '<w:keepNext/><w:spacing w:before="220" w:after="60"/><w:outlineLvl w:val="3"/>',
                       fonts(SANS) + '<w:b/><w:bCs/><w:color w:val="%s"/>%s' % (INK, sz(10))),
    "Heading5": pstyle("Heading5", "heading 5", '<w:keepNext/><w:spacing w:before="200" w:after="40"/><w:outlineLvl w:val="4"/>',
                       '<w:b/><w:bCs/>' + sz(10)),
    "Heading6": pstyle("Heading6", "heading 6", '<w:keepNext/><w:spacing w:before="200" w:after="40"/><w:outlineLvl w:val="5"/>',
                       '<w:i/><w:iCs/>' + sz(10)),
    "Title": pstyle("Title", "Title", '<w:spacing w:before="0" w:after="200" w:line="228" w:lineRule="auto"/>',
                    fonts(SERIF) + '<w:b/><w:bCs/><w:color w:val="%s"/><w:spacing w:val="-17"/>%s' % (INK, sz(34))),
    "Subtitle": pstyle("Subtitle", "Subtitle", '<w:spacing w:before="0" w:after="200"/>',
                       '<w:color w:val="%s"/>%s' % (BODY, sz(13))),
    "Quote": pstyle("Quote", "Quote",
                    '<w:pBdr><w:left w:val="single" w:sz="18" w:space="10" w:color="%s"/></w:pBdr><w:spacing w:before="120" w:after="160"/><w:ind w:left="240" w:right="480"/>' % ORANGE,
                    '<w:color w:val="%s"/>%s' % (BODY, sz(11))),
    "Code": pstyle("Code", "Code", '<w:shd w:val="clear" w:color="auto" w:fill="%s"/><w:spacing w:before="60" w:after="60" w:line="240" w:lineRule="auto"/>' % CODE_BG,
                   fonts(MONO) + sz(8.5)),
    "CodeChar": ('<w:style w:type="character" w:styleId="CodeChar"><w:name w:val="Code Char"/>'
                 '<w:rPr>%s<w:color w:val="%s"/><w:sz w:val="18"/><w:szCs w:val="18"/>'
                 '<w:shd w:val="clear" w:color="auto" w:fill="%s"/></w:rPr></w:style>') % (fonts(MONO), INK2, CODE_BG),
    "ListParagraph": pstyle("ListParagraph", "List Paragraph", '<w:spacing w:before="0" w:after="70"/><w:ind w:left="720"/><w:contextualSpacing/>', ""),
    "Hyperlink": ('<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/>'
                  '<w:rPr><w:color w:val="%s"/><w:u w:val="single"/></w:rPr></w:style>') % ORANGE_DARK,
    "Caption": pstyle("Caption", "caption", '<w:spacing w:before="60" w:after="240"/>',
                      '<w:i/><w:iCs/><w:color w:val="%s"/>%s' % (MUTED, sz(8))),
    "Header": pstyle("Header", "header", '<w:spacing w:before="0" w:after="0"/>', '<w:color w:val="%s"/>%s' % (MUTED, sz(8)), nxt=""),
    "Footer": pstyle("Footer", "footer", '<w:spacing w:before="0" w:after="0"/>', '<w:color w:val="%s"/>%s' % (MUTED, sz(8)), nxt=""),
    "TableGrid": ('<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/>'
                  '<w:basedOn w:val="TableNormal"/><w:pPr><w:spacing w:before="0" w:after="0" w:line="252" w:lineRule="auto"/></w:pPr>'
                  '<w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="%s"/>'
                  '<w:left w:val="nil"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="%s"/><w:right w:val="nil"/>'
                  '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="%s"/><w:insideV w:val="nil"/></w:tblBorders>'
                  '<w:tblCellMar><w:top w:w="70" w:type="dxa"/><w:left w:w="115" w:type="dxa"/>'
                  '<w:bottom w:w="70" w:type="dxa"/><w:right w:w="115" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>'
                  ) % (BORDER, BORDER, HAIR),
}
DOC_DEFAULTS = ('<w:docDefaults><w:rPrDefault><w:rPr>%s<w:color w:val="%s"/>%s<w:lang w:val="en-US"/></w:rPr></w:rPrDefault>'
                '<w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="140" w:line="322" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>'
                ) % (fonts(SANS), INK, sz(10))


def brand_styles(xml):
    xml = re.sub(r"<w:docDefaults>.*?</w:docDefaults>", DOC_DEFAULTS, xml, count=1, flags=re.S)
    if "<w:docDefaults>" not in xml:
        xml = re.sub(r"(<w:styles\b[^>]*>)", lambda m: m.group(1) + DOC_DEFAULTS, xml, count=1)
    xml = re.sub(r"<w:latentStyles\b.*?</w:latentStyles>", "", xml, flags=re.S)
    for sid, new in STYLES.items():
        pat = re.compile(r'<w:style\b[^>]*w:styleId="%s"[^>]*>.*?</w:style>' % sid, re.S)
        if pat.search(xml):
            xml = pat.sub(lambda m: new, xml, count=1)
        else:
            xml = xml.replace("</w:styles>", new + "</w:styles>")
    if 'w:styleId="TableNormal"' not in xml:
        xml = xml.replace("</w:styles>", '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style></w:styles>')
    # theme fonts in other styles would override ours: point them at the brand fonts
    xml = re.sub(r'w:(ascii|hAnsi|cs|eastAsia)Theme="[^"]*"', "", xml)
    return xml


def brand_numbering(xml):
    """Orange bullets."""
    def fix(m):
        lvl = m.group(0)
        if '<w:numFmt w:val="bullet"/>' not in lvl:
            return lvl
        new = merge_props("rPr", get_child(lvl, "rPr"), {"color": '<w:color w:val="%s"/>' % ORANGE})
        old = get_child(lvl, "rPr")
        return lvl.replace(old, new, 1) if old else lvl.replace("</w:lvl>", new + "</w:lvl>")
    return re.sub(r"<w:lvl\b[^>]*>.*?</w:lvl>", fix, xml, flags=re.S)


# ---- body: tables ------------------------------------------------------------------------

NUM = re.compile(r"^\(?[~≈<>]?\s?[\$€£]?\s?-?[\d,]+(\.\d+)?\s?(%|k|m|hrs?|hours|h|x)?\)?$|^[–—-]$", re.I)


def table_cells(row_xml):
    return re.findall(r"<w:tc\b.*?</w:tc>", row_xml, re.S)


def brand_table(tbl):
    rows = re.findall(r"<w:tr\b.*?</w:tr>", tbl, re.S)
    if not rows or "<w:tbl>" in tbl[5:] or "<w:tbl " in tbl[5:]:
        return tbl  # leave nested tables alone
    grid = [int(w) for w in re.findall(r'<w:gridCol w:w="(\d+)"', tbl)]
    scale = CONTENT_W / sum(grid) if grid and sum(grid) else 1
    ncol = len(grid)
    header = "<w:tblHeader/>" in rows[0] or 'w:fill="F2F2F2"' in rows[0]
    body_rows = rows[1:] if header else rows
    # numeric columns, right aligned
    numeric = []
    for c in range(ncol):
        vals = []
        for r in body_rows:
            cs = table_cells(r)
            if c < len(cs):
                t = text_of(cs[c]).strip()
                if t and not re.match(r"^(total|subtotal)\b", t, re.I):
                    vals.append(t)
        numeric.append(bool(vals) and all(NUM.match(v) for v in vals))
    # a two-column label/value table gets its labels bolded; a form such as a signature block
    # (blank lines to fill in) has two equal columns and is left even
    form = any(re.search(r"_{4,}", text_of(r)) for r in body_rows)
    keyval = ncol == 2 and not numeric[1] and not form

    tblpr = ('<w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="%d" w:type="dxa"/>'
             '<w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="%s"/><w:left w:val="nil"/>'
             '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="%s"/><w:right w:val="nil"/>'
             '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="%s"/><w:insideV w:val="nil"/></w:tblBorders>'
             '<w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="70" w:type="dxa"/><w:left w:w="115" w:type="dxa"/>'
             '<w:bottom w:w="70" w:type="dxa"/><w:right w:w="115" w:type="dxa"/></w:tblCellMar>'
             '<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr>'
             ) % (CONTENT_W, BORDER, BORDER, HAIR)
    newgrid = [int(round(w * scale)) for w in grid]
    if newgrid:
        newgrid[-1] += CONTENT_W - sum(newgrid)
    out_rows = []
    for i, r in enumerate(rows):
        is_head = header and i == 0
        first = text_of(table_cells(r)[0]).strip() if table_cells(r) else ""
        is_total = bool(re.match(r"^(total|subtotal|grand total)\b", first, re.I))
        trpr = merge_props("trPr", get_child(r, "trPr"),
                           {"cantSplit": "<w:cantSplit/>", "tblHeader": "<w:tblHeader/>" if is_head else ""})
        r2 = set_child(r, "trPr", trpr) if trpr else r
        new_cells = []
        col = 0
        for c in table_cells(r2):
            span = re.search(r'<w:gridSpan w:val="(\d+)"', c)
            span = int(span.group(1)) if span else 1
            width = sum(newgrid[col:col + span]) if newgrid else 0
            if is_head:
                fill = INK2
            elif is_total:
                fill = TOTAL
            elif (i - (1 if header else 0)) % 2 == 1:
                fill = ZEBRA
            else:
                fill = ""
            tcpr = merge_props("tcPr", get_child(c, "tcPr"), {
                "tcW": '<w:tcW w:w="%d" w:type="dxa"/>' % width if width else "",
                "shd": '<w:shd w:val="clear" w:color="auto" w:fill="%s"/>' % fill if fill else "",
                "vAlign": '<w:vAlign w:val="%s"/>' % ("bottom" if is_head else "top"),
            }, drop=("shd",))
            c2 = set_child(c, "tcPr", tcpr)
            right = col < len(numeric) and numeric[col]
            c2 = restyle_paras(c2, {
                "spacing": '<w:spacing w:before="0" w:after="30" w:line="252" w:lineRule="auto"/>',
                "jc": '<w:jc w:val="right"/>' if right else "",
            }, drop=("jc",) if not right else ())
            if is_head:
                c2 = restyle_runs(c2, {"b": "<w:b/>", "bCs": "<w:bCs/>", "caps": "<w:caps/>",
                                       "color": '<w:color w:val="FFFFFF"/>', "spacing": '<w:spacing w:val="10"/>',
                                       "sz": '<w:sz w:val="15"/>', "szCs": '<w:szCs w:val="15"/>'})
            else:
                ov = {"sz": '<w:sz w:val="18"/>', "szCs": '<w:szCs w:val="18"/>'}
                if is_total or (keyval and col == 0):
                    ov.update({"b": "<w:b/>", "bCs": "<w:bCs/>"})
                c2 = restyle_runs(c2, ov)
            new_cells.append(c2)
            col += span
        for old, new in zip(table_cells(r2), new_cells):
            r2 = r2.replace(old, new, 1)
        out_rows.append(r2)
    head = tblpr + "<w:tblGrid>%s</w:tblGrid>" % "".join('<w:gridCol w:w="%d"/>' % w for w in newgrid)
    return "<w:tbl>" + head + "".join(out_rows) + "</w:tbl>"


# ---- cover -------------------------------------------------------------------------------

def infer_cover(title, summary, tables):
    """Best-effort cover fields from the document itself (cover.json overrides these)."""
    cover = {"title": title or "", "summary": summary or ""}
    for t in tables:
        rows = re.findall(r"<w:tr\b.*?</w:tr>", t, re.S)
        pairs = []
        for r in rows:
            cs = table_cells(r)
            if len(cs) == 2:
                pairs.append((text_of(cs[0]).strip(), text_of(cs[1]).strip()))
        if len(pairs) < 3:
            continue
        kv = {k.lower(): v for k, v in pairs}
        def pick(*names):
            for n in names:
                for k, v in kv.items():
                    if k == n or k.startswith(n):
                        return v
            return ""
        cover.setdefault("prepared_for", pick("prepared for", "client", "customer"))
        cover.setdefault("prepared_by", pick("prepared by", "author"))
        num = next((v for k, v in kv.items() if "number" in k or k in ("id", "reference", "ref")), "")
        cover.setdefault("doc_id", num)
        details = []
        date = pick("proposal date", "date", "issued")
        if date:
            details.append({"label": "Date", "value": date, "note": ("Valid through " + pick("valid through", "valid until")) if pick("valid through", "valid until") else ""})
        start = pick("term", "target start", "start")
        if start:
            details.append({"label": "Start" if "term" not in kv else "Term", "value": start})
        cover["details"] = details
        break
    return cover


def build_cover(c, rid_logo, rid_rule):
    W = CONTENT_W
    out = []
    # logo row
    logo_h = int(0.34 * 914400)
    logo = picture(rid_logo, 9101, int(logo_h * LOGO_RATIO), logo_h, "Landslide Logic")
    top = para(logo + run("  Landslide Logic", font=SERIF, size=20, bold=True, color=INK, track=-10), line=240)

    # title block
    rule = para(picture(rid_rule, 9102, int(0.75 * 914400), int(0.045 * 914400), "rule"), before=2000, after=260)
    eyebrow = para(run(c.get("eyebrow", ""), size=10.5, bold=True, caps=True, color=ORANGE_DARK, track=30), after=220) if c.get("eyebrow") else ""
    title, accent = c.get("title", ""), c.get("title_accent", "")
    if accent and accent in title:
        a, b = title.split(accent, 1)
        tr = (run(a, font=SERIF, size=46, bold=True, color=INK, track=-23) if a else "") + \
             run(accent, font=SERIF, size=46, bold=True, color=ORANGE, track=-23) + \
             (run(b, font=SERIF, size=46, bold=True, color=INK, track=-23) if b else "")
    else:
        tr = run(title, font=SERIF, size=46, bold=True, color=INK, track=-23)
    title_p = para(tr, after=300, line=216)
    summary = para(run(c.get("summary", ""), size=12.5, color=BODY), after=0, line=372,
                   ind='<w:ind w:right="1700"/>') if c.get("summary") else ""

    # milestones
    ms = c.get("milestones") or []
    miles = ""
    if ms:
        n = len(ms)
        cw = [W // n] * n
        cw[-1] += W - sum(cw)
        rail = '<w:bottom w:val="single" w:sz="8" w:space="4" w:color="%s"/>' % BORDER
        cells = ""
        for m, w in zip(ms, cw):
            dot = para(run("●", size=13, color=ORANGE if m.get("highlight") else INK2), line=240,
                       bdr=rail)
            d = para(run(m.get("date", ""), size=9, bold=True, caps=True, color=ORANGE_DARK, track=12), before=120, after=40)
            l = para(run(m.get("label", ""), size=10, color=BODY), line=260, ind='<w:ind w:right="200"/>')
            cells += cell(dot + d + l, w)
        miles = para("", before=560, after=0, line=240) + table(row(cells), cw)

    # details grid, pinned to the bottom of the cover
    items = []
    if c.get("prepared_for"):
        items.append({"label": "Prepared for", "value": c["prepared_for"], "bold": True})
    if c.get("prepared_by"):
        items.append({"label": "Prepared by", "value": c["prepared_by"], "note": c.get("prepared_by_note", ""), "bold": True})
    items += c.get("details") or []
    grid_rows = ""
    half = W // 2
    for k in range(0, len(items), 2):
        pair = items[k:k + 2]
        cs = ""
        for it in pair + [{}] * (2 - len(pair)):
            if not it:
                cs += cell(para(""), half)
                continue
            body = para(run(it["label"], size=8.5, bold=True, caps=True, color=MUTED, track=16), after=60)
            body += para(run(it.get("value", ""), size=11.5, bold=bool(it.get("bold")), color=INK), after=0, line=264)
            if it.get("note"):
                body += para(run(it["note"], size=10, color=MUTED), after=0, line=264)
            cs += cell(body, half, margins='<w:bottom w:w="260" w:type="dxa"/><w:right w:w="300" w:type="dxa"/>')
        grid_rows += row(cs)
    top_line = '<w:top w:val="single" w:sz="4" w:space="0" w:color="%s"/>' % BORDER
    details = (para("", after=0, bdr=top_line.replace("w:top", "w:bottom")) + para("", after=120) +
               table(grid_rows, [half, W - half]) + para("", after=0, line=120)) if grid_rows else ""

    upper = top + rule + eyebrow + title_p + summary + miles + para("", after=0)  # a cell must end in a paragraph
    page = table(row(cell(upper, W), height=9500) + row(cell(details, W, "bottom"), height=3150),
                 [W])
    out.append(page)
    return "".join(out)


# ---- header / footer parts ---------------------------------------------------------------

def hdr_ftr(kind, content):
    tag = "hdr" if kind == "header" else "ftr"
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:%s %s>%s</w:%s>') % (tag, NS_DECL, content, tag)


def tabbed(left, right, style, border=None):
    bd = ""
    if border:
        bd = '<w:pBdr><w:%s w:val="single" w:sz="4" w:space="6" w:color="%s"/></w:pBdr>' % (border, BORDER)
    return ('<w:p><w:pPr><w:pStyle w:val="%s"/>%s<w:tabs><w:tab w:val="right" w:pos="%d"/></w:tabs></w:pPr>'
            '%s<w:r><w:tab/></w:r>%s</w:p>') % (style, bd, CONTENT_W, left, right)


def field(instr, **kw):
    return '<w:fldSimple w:instr=" %s ">%s</w:fldSimple>' % (instr, run("1", **kw))


# ---- PDF ---------------------------------------------------------------------------------

def find_soffice():
    for c in ("soffice", "libreoffice"):
        p = shutil.which(c)
        if p:
            return p
    for p in ("/Applications/LibreOffice.app/Contents/MacOS/soffice", "/usr/lib/libreoffice/program/soffice",
              "/opt/libreoffice/program/soffice", r"C:\Program Files\LibreOffice\program\soffice.exe"):
        if os.path.exists(p):
            return p
    return None


def fonts_installed():
    names = {f.name for f in (ASSETS / "fonts").glob("*.ttf")}
    dirs = [Path.home() / "Library/Fonts", Path("/Library/Fonts"), Path.home() / ".fonts",
            Path.home() / ".local/share/fonts", Path("/usr/share/fonts"), Path("/usr/local/share/fonts"),
            Path(os.environ.get("WINDIR", "C:/Windows")) / "Fonts",
            Path(os.environ.get("LOCALAPPDATA", "")) / "Microsoft/Windows/Fonts"]
    found = set()
    for d in dirs:
        if d.is_dir():
            for f in d.rglob("*.ttf"):
                found.add(f.name)
    if shutil.which("fc-list"):
        out = subprocess.run(["fc-list", ":", "family"], capture_output=True, text=True).stdout
        if "Crimson Pro" in out and "Public Sans" in out:
            return True
    return names <= found


def install_fonts():
    system = platform.system()
    if system == "Darwin":
        dest = Path.home() / "Library/Fonts"
    elif system == "Windows":
        dest = Path(os.environ["LOCALAPPDATA"]) / "Microsoft/Windows/Fonts"
    else:
        dest = Path.home() / ".local/share/fonts/landslide"
    dest.mkdir(parents=True, exist_ok=True)
    for f in (ASSETS / "fonts").glob("*.ttf"):
        shutil.copy2(f, dest / f.name)
    if shutil.which("fc-cache"):
        subprocess.run(["fc-cache", "-f", str(dest)], capture_output=True)
    if system == "Windows":
        warnings.append("Fonts copied to %s; Windows may also need them registered (double-click each .ttf > Install)." % dest)
    return str(dest)


def to_pdf(docx, out_dir):
    soffice = find_soffice()
    if not soffice:
        warnings.append("LibreOffice isn't available, so no PDF was made. Open the Word file and use File > Save as PDF.")
        return None
    profile = tempfile.mkdtemp(prefix="ll-lo-")
    fdir = Path(profile) / "user" / "fonts"
    fdir.mkdir(parents=True)
    for f in (ASSETS / "fonts").glob("*.ttf"):
        shutil.copy2(f, fdir / f.name)
    try:
        cmd = [soffice, "-env:UserInstallation=" + Path(profile).as_uri(), "--headless", "--norestore",
               "--convert-to", "pdf", "--outdir", str(out_dir), str(docx)]
        res = subprocess.run(cmd, capture_output=True, text=True, timeout=240)
    finally:
        shutil.rmtree(profile, ignore_errors=True)
    pdf = Path(out_dir) / (Path(docx).stem + ".pdf")
    if not pdf.exists():
        warnings.append("LibreOffice didn't produce a PDF: " + (res.stderr or res.stdout).strip()[:300])
        return None
    return pdf


def merge_pdfs(parts, out):
    """Join PDFs in order with whatever tool is at hand: pdfunite, qpdf, pypdf or Ghostscript."""
    parts = [str(p) for p in parts]
    if shutil.which("pdfunite"):
        res = subprocess.run(["pdfunite", *parts, str(out)], capture_output=True, text=True)
        if res.returncode == 0:
            return Path(out)
    if shutil.which("qpdf"):
        res = subprocess.run(["qpdf", "--empty", "--pages", *parts, "--", str(out)], capture_output=True, text=True)
        if res.returncode in (0, 3):
            return Path(out)
    try:
        from pypdf import PdfWriter
        w = PdfWriter()
        for p in parts:
            w.append(p)
        with open(out, "wb") as f:
            w.write(f)
        return Path(out)
    except ImportError:
        pass
    gs = shutil.which("gs") or shutil.which("gswin64c")
    if gs:
        res = subprocess.run([gs, "-q", "-dNOPAUSE", "-dBATCH", "-sDEVICE=pdfwrite", "-sOutputFile=" + str(out), *parts],
                             capture_output=True, text=True)
        if res.returncode == 0:
            return Path(out)
    warnings.append("No PDF joining tool found (pdfunite, qpdf, pypdf or Ghostscript), so the added pages weren't "
                    "joined. `pip install pypdf` and run again, or join the PDFs by hand.")
    return None


# ---- main --------------------------------------------------------------------------------

def brand(src, dst, cover_cfg, use_cover, drop_headings=()):
    zin = zipfile.ZipFile(src)
    files = {n: zin.read(n) for n in zin.namelist()}
    doc = files["word/document.xml"].decode("utf8")
    rels_name = "word/_rels/document.xml.rels"
    rels = files.get(rels_name, ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="%s"></Relationships>' % REL_NS).encode()).decode("utf8")
    ctypes = files["[Content_Types].xml"].decode("utf8")

    # namespaces the new parts use
    root = re.search(r"<w:document\b[^>]*>", doc).group(0)
    add = "".join(' xmlns:%s="%s"' % (k, v) for k, v in NS.items() if "xmlns:%s=" % k not in root)
    doc = doc.replace(root, root[:-1] + add + ">", 1)

    body_m = re.search(r"<w:body>(.*)</w:body>", doc, re.S)
    bl = blocks(body_m.group(1))

    # claude.ai links → plain text
    claude_rids = set(re.findall(r'Id="(rId\d+)"[^>]*Target="https?://claude\.ai[^"]*"', rels)) | \
                  set(re.findall(r'Target="https?://claude\.ai[^"]*"[^>]*Id="(rId\d+)"', rels))

    # leave out sections the caller names (a heading and everything until the next heading at its level or above)
    if drop_headings:
        kept, skip_level = [], None
        for kind, x in bl:
            lvl = None
            if kind == "p":
                m = re.match(r"Heading(\d)$", style_of(x))
                lvl = int(m.group(1)) if m else None
            if skip_level is not None:
                if lvl is not None and lvl <= skip_level:
                    skip_level = None
                elif kind != "sectPr":
                    continue
            if lvl is not None and any(text_of(x).strip().lower().startswith(h.lower()) for h in drop_headings):
                skip_level = lvl
                dropped.append(text_of(x).strip())
                continue
            kept.append((kind, x))
        bl = kept
        missing = [h for h in drop_headings if not any(d.lower().startswith(h.lower()) for d in dropped)]
        if missing:
            warnings.append("No heading starts with: " + ", ".join(missing))

    title = summary = ""
    out, tables = [], []
    sect = ""
    seen_title = removed_byline = False
    prev_image = False
    for kind, x in bl:
        if kind == "sectPr":
            sect = x
            continue
        if kind == "tbl":
            tables.append(x)
            out.append(brand_table(x))
            prev_image = False
            continue
        if kind != "p":
            out.append(x)
            continue
        t = text_of(x).strip()
        st = style_of(x)
        if not seen_title and st in ("Heading1", "Title") and t:
            seen_title, title = True, t
            if use_cover:
                continue
        if seen_title and not removed_byline and not summary and t and re.fullmatch(
                r"(?:[A-Z][a-z]{2,8}\.? \d{1,2}, \d{4})?(?:\s*·\s*)?(?:@[^·@]+(?:\s*·\s*)?)*", t) and ("@" in t or re.match(r"[A-Z][a-z]{2,8}\.? \d", t)):
            removed_byline = True
            continue
        if seen_title and not summary and t and st in ("", "Normal", "Subtitle"):
            summary = t
        # unwrap claude.ai hyperlinks
        for rid in claude_rids:
            x = re.sub(r'<w:hyperlink\b[^>]*r:id="%s"[^>]*>(.*?)</w:hyperlink>' % rid, r"\1", x, flags=re.S)
        # "@Name" mentions → "Name"
        x = re.sub(r'(<w:t(?:\s[^>]*)?>)@(?=[A-Z])', r"\1", x)
        has_image = "<w:drawing>" in x or "<w:pict>" in x
        if has_image:
            # keep pictures within the text width
            def fit(m):
                d = m.group(0)
                e = re.search(r'<wp:extent cx="(\d+)" cy="(\d+)"/>', d)
                if not e or int(e.group(1)) <= CONTENT_W_EMU:
                    return d
                cx, cy = int(e.group(1)), int(e.group(2))
                ny = int(cy * CONTENT_W_EMU / cx)
                d = d.replace('cx="%d" cy="%d"' % (cx, cy), 'cx="%d" cy="%d"' % (CONTENT_W_EMU, ny))
                return d
            x = re.sub(r"<w:drawing>.*?</w:drawing>", fit, x, flags=re.S)
            x = restyle_paras(x, {"keepNext": "<w:keepNext/>", "spacing": '<w:spacing w:before="120" w:after="40"/>'})
        elif prev_image and t and len(t) < 240 and st in ("", "Normal"):
            x = restyle_paras(x, {"pStyle": '<w:pStyle w:val="Caption"/>'})
        prev_image = has_image and not t
        out.append(x)

    if re.search(r"claude\.ai", "".join(out)):
        warnings.append("The text still mentions claude.ai somewhere; check it reads well for the client.")

    # cover fields
    cover = infer_cover(title, summary, tables)
    for k, v in (cover_cfg or {}).items():
        cover[k] = v
    for k in ("prepared_for", "doc_id"):
        cover.setdefault(k, "")
    conf = cover.get("confidential_line") or ("Confidential · Prepared for %s" % cover["prepared_for"] if cover.get("prepared_for") else "Confidential")
    header_title = cover.get("header_title") or cover.get("title") or title
    contact = cover.get("contact_line", "Landslide Logic · Cincinnati, OH · landslidelogic.com")

    # media + relationships
    def next_rid(r):
        ids = [int(i) for i in re.findall(r'Id="rId(\d+)"', r)]
        return "rId%d" % (max(ids + [0]) + 1)
    files["word/media/ll-logo.png"] = (ASSETS / "logo.png").read_bytes()
    files["word/media/ll-orange.png"] = (ASSETS / "orange.png").read_bytes()

    def add_rel(r, typ, target):
        rid = next_rid(r)
        return r.replace("</Relationships>", '<Relationship Id="%s" Type="%s%s" Target="%s"/></Relationships>' % (rid, RT, typ, target)), rid

    rels, rid_logo = add_rel(rels, "image", "media/ll-logo.png")
    rels, rid_orange = add_rel(rels, "image", "media/ll-orange.png")  # the short orange rule on the cover

    # header/footer parts
    def part_rels(entries):
        return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="%s">%s</Relationships>'
                % (REL_NS, "".join('<Relationship Id="%s" Type="%simage" Target="%s"/>' % e for e in entries)))

    logo_h = int(0.19 * 914400)
    hdr_left = picture("rIdL", 9201, int(logo_h * LOGO_RATIO), logo_h, "Landslide Logic") + \
        run("  Landslide Logic", font=SERIF, size=11, bold=True, color=INK)
    hdr_default = hdr_ftr("header", tabbed(hdr_left, run(header_title, size=8, color=MUTED), "Header", "bottom") + para("", after=0))
    ftr_default = hdr_ftr("footer", tabbed(run(conf, size=8, color=MUTED),
                                           field("PAGE", size=8, color=MUTED) + run(" / ", size=8, color=MUTED) + field("NUMPAGES", size=8, color=MUTED),
                                           "Footer", "top"))
    files["word/ll-header1.xml"] = hdr_default.encode()
    files["word/_rels/ll-header1.xml.rels"] = part_rels([("rIdL", RT, "media/ll-logo.png")]).encode()
    files["word/ll-footer1.xml"] = ftr_default.encode()
    hdr_type = "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"
    ftr_type = "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"
    overrides = [("/word/ll-header1.xml", hdr_type), ("/word/ll-footer1.xml", ftr_type)]
    rels, rid_h1 = add_rel(rels, "header", "ll-header1.xml")
    rels, rid_f1 = add_rel(rels, "footer", "ll-footer1.xml")
    first_refs = ""
    if use_cover:
        files["word/media/ll-ground.png"] = (ASSETS / "ground.png").read_bytes()
        files["word/media/ll-cover-art.png"] = (ASSETS / "cover-art.png").read_bytes()
        pw, ph = PAGE_W * EMU_PER_TWIP, PAGE_H * EMU_PER_TWIP
        art_w = int(4.0 * 914400)
        art_h = int(art_w * 288 / 480)
        ground = picture("rIdG", 9202, pw, ph, "ground", anchor=(0, 0), z=1)
        art = picture("rIdA", 9203, art_w, art_h, "cover art", anchor=(pw - art_w, 0), z=3, behind=False)
        files["word/ll-header2.xml"] = hdr_ftr("header", "<w:p><w:pPr><w:pStyle w:val=\"Header\"/></w:pPr>%s%s</w:p>" % (ground, art)).encode()
        files["word/_rels/ll-header2.xml.rels"] = part_rels([("rIdG", RT, "media/ll-ground.png"), ("rIdA", RT, "media/ll-cover-art.png")]).encode()
        right = cover["doc_id"] + " · landslidelogic.com" if cover.get("doc_id") else contact
        files["word/ll-footer2.xml"] = hdr_ftr("footer", tabbed(run(conf, size=8.5, color=MUTED), run(right, size=8.5, color=MUTED), "Footer", "top")).encode()
        overrides += [("/word/ll-header2.xml", hdr_type), ("/word/ll-footer2.xml", ftr_type)]
        rels, rid_h2 = add_rel(rels, "header", "ll-header2.xml")
        rels, rid_f2 = add_rel(rels, "footer", "ll-footer2.xml")
        first_refs = '<w:headerReference w:type="first" r:id="%s"/><w:footerReference w:type="first" r:id="%s"/>' % (rid_h2, rid_f2)

    for name, typ in overrides:
        if name not in ctypes:
            ctypes = ctypes.replace("</Types>", '<Override PartName="%s" ContentType="%s"/></Types>' % (name, typ))
    if 'Extension="png"' not in ctypes:
        ctypes = ctypes.replace("</Types>", '<Default Extension="png" ContentType="image/png"/></Types>')

    sect_new = ('<w:sectPr><w:headerReference w:type="default" r:id="%s"/><w:footerReference w:type="default" r:id="%s"/>%s'
                '<w:pgSz w:w="%d" w:h="%d"/><w:pgMar w:top="%d" w:right="%d" w:bottom="%d" w:left="%d" w:header="%d" w:footer="%d" w:gutter="0"/>'
                '%s</w:sectPr>') % (rid_h1, rid_f1, first_refs, PAGE_W, PAGE_H, MARGIN_T, MARGIN_LR, MARGIN_B, MARGIN_LR,
                                    HEADER_D, FOOTER_D, "<w:titlePg/>" if use_cover else "")

    body = "".join(out)
    if use_cover:
        cover_xml = build_cover(cover, rid_logo, rid_orange)
        # the first body block starts page 2
        first = re.match(r"<w:p\b", body)
        if first:
            body = restyle_paras(body[:body.index("</w:p>") + 6], {"pageBreakBefore": "<w:pageBreakBefore/>"}) + body[body.index("</w:p>") + 6:]
        else:
            body = '<w:p><w:pPr><w:pageBreakBefore/><w:spacing w:before="0" w:after="0"/></w:pPr></w:p>' + body
        body = cover_xml + body
    doc = doc[:body_m.start(1)] + body + sect_new + doc[body_m.end(1):]

    files["word/document.xml"] = doc.encode("utf8")
    files[rels_name] = rels.encode("utf8")
    files["[Content_Types].xml"] = ctypes.encode("utf8")
    files["word/styles.xml"] = brand_styles(files["word/styles.xml"].decode("utf8")).encode("utf8")
    if "word/numbering.xml" in files:
        files["word/numbering.xml"] = brand_numbering(files["word/numbering.xml"].decode("utf8")).encode("utf8")
    if "docProps/core.xml" in files:
        core = files["docProps/core.xml"].decode("utf8")
        t = esc(cover.get("title") or title)
        core = re.sub(r"<dc:title>.*?</dc:title>|<dc:title/>", "<dc:title>%s</dc:title>" % t, core) if re.search(r"<dc:title", core) else core.replace("</cp:coreProperties>", "<dc:title>%s</dc:title></cp:coreProperties>" % t)
        if "<dc:creator" in core:
            core = re.sub(r"<dc:creator>.*?</dc:creator>|<dc:creator/>", "<dc:creator>Landslide Logic</dc:creator>", core)
        else:
            core = core.replace("</cp:coreProperties>", "<dc:creator>Landslide Logic</dc:creator></cp:coreProperties>")
        files["docProps/core.xml"] = core.encode("utf8")

    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as z:
        order = ["[Content_Types].xml"] + [n for n in files if n != "[Content_Types].xml"]
        for n in order:
            z.writestr(n, files[n])
    return cover


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("input")
    ap.add_argument("--cover", help="JSON file with cover fields (see SKILL.md)")
    ap.add_argument("--no-cover", action="store_true")
    ap.add_argument("--out-dir", default=None, help="default: next to the input")
    ap.add_argument("--name", default=None, help="output file name without extension")
    ap.add_argument("--no-pdf", action="store_true")
    ap.add_argument("--drop-heading", action="append", default=[], metavar="TEXT",
                    help="leave out the section under a heading starting with TEXT (repeatable), e.g. internal notes")
    ap.add_argument("--install-fonts", action="store_true", help="copy the brand fonts into the user's font folder first")
    ap.add_argument("--front-pdf", action="append", default=[], metavar="PDF",
                    help="pages to put before the document in a combined PDF, e.g. proposal pages from Claude Design (repeatable)")
    ap.add_argument("--back-pdf", action="append", default=[], metavar="PDF",
                    help="pages to put after the document in the combined PDF (repeatable)")
    ap.add_argument("--package-name", default=None, help="combined PDF name without extension (default: NAME - package)")
    a = ap.parse_args()

    src = Path(a.input)
    out_dir = Path(a.out_dir) if a.out_dir else src.parent
    out_dir.mkdir(parents=True, exist_ok=True)
    name = a.name or src.stem
    name = re.sub(r'[\\/:*?"<>|]+', "-", name).strip() or "document"
    dst = out_dir / (name + ".docx")
    if dst.resolve() == src.resolve():
        dst = out_dir / (name + " (branded).docx")
    cfg = json.loads(Path(a.cover).read_text()) if a.cover else {}

    if a.install_fonts:
        install_fonts()
    cover = brand(src, dst, cfg, not a.no_cover, a.drop_heading)
    pdf = None
    if not a.no_pdf:
        pdf = to_pdf(dst, out_dir)
    package = None
    if a.front_pdf or a.back_pdf:
        extra = [Path(p) for p in a.front_pdf + a.back_pdf]
        missing = [str(p) for p in extra if not p.is_file()]
        if missing:
            warnings.append("Not found, so no combined PDF: " + ", ".join(missing))
        elif not pdf:
            warnings.append("No PDF of the document, so the added pages weren't combined with it.")
        else:
            pname = re.sub(r'[\\/:*?"<>|]+', "-", a.package_name or name + " - package").strip()
            package = merge_pdfs([Path(p) for p in a.front_pdf] + [pdf] + [Path(p) for p in a.back_pdf],
                                 out_dir / (pname + ".pdf"))
    if not fonts_installed():
        warnings.append("Crimson Pro and Public Sans aren't installed on this machine. The PDF has them built in, "
                        "but Word will show substitutes until they're installed (--install-fonts, or the .ttf files in assets/fonts).")
    print(json.dumps({"docx": str(dst), "pdf": str(pdf) if pdf else None, "package": str(package) if package else None,
                      "cover": cover if not a.no_cover else None, "dropped_sections": dropped,
                      "warnings": warnings}, ensure_ascii=False))


if __name__ == "__main__":
    main()
