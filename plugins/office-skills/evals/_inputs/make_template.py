# /// script
# requires-python = ">=3.10"
# dependencies = ["python-docx>=1.1,<2", "lxml>=5,<7"]
# ///
"""make_template.py OUT.docx [--modern] [--field-toc] - build a synthetic "corporate" Word template for tests and evals.

Structure (what real corporate templates usually have, with no real data):
  cover   : placeholders DOCUMENT TITLE / Document subtitle / Author Name / Version 0.0, a DATE field
  TOC     : "Contents" + a Word TOC content control (\\o "1-3", hyperlinked entries, styles TOC 1-3)
  body    : sample Heading 1/2, a paragraph and a styled table (to be replaced by the Markdown body)
  footer  : "Page N of M" (PAGE / NUMPAGES fields), header with the company name
  back    : a back cover after the last page break
--modern: like a current Microsoft 365 template - Aptos body, Aptos Display headings, numbered
headings (1, 1.1, 1.1.1), cover title in Cambria, code in Consolas.
--field-toc: the shape of many corporate templates that trips simple tools - the TOC is a bare
field in the body (no content control) with \\o "2-3" and Heading 1 listed only through \\t, closed
in an empty TOC paragraph of its own, followed by guidance for authors; Normal has an exact line
height (crops inline pictures); the footer has a TIME field; the template has an author.
"""
import sys
from copy import deepcopy

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_BREAK, WD_LINE_SPACING
from docx.oxml import parse_xml
from docx.shared import Pt, RGBColor

W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'


def field_runs(instr, cached):
    return (f'<w:r {W}><w:fldChar w:fldCharType="begin"/></w:r>'
            f'<w:r {W}><w:instrText xml:space="preserve"> {instr} </w:instrText></w:r>'
            f'<w:r {W}><w:fldChar w:fldCharType="separate"/></w:r>'
            f'<w:r {W}><w:t>{cached}</w:t></w:r>'
            f'<w:r {W}><w:fldChar w:fldCharType="end"/></w:r>')


def add_field(par, instr, cached):
    for x in parse_xml(f'<w:p {W}>{field_runs(instr, cached)}</w:p>'):
        par._p.append(deepcopy(x))


def modernize(doc):
    st = doc.styles
    ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

    def font(style, name):
        rpr = style.element.get_or_add_rPr()
        rf = rpr.find(ns + "rFonts")
        if rf is None:
            rf = rpr.makeelement(ns + "rFonts", {}); rpr.insert(0, rf)
        for k in list(rf.attrib):
            del rf.attrib[k]
        for k in ("ascii", "hAnsi", "cs", "eastAsia"):
            rf.set(ns + k, name)
    font(st["Normal"], "Aptos")
    for n in ("Heading 1", "Heading 2", "Heading 3", "Title"):
        font(st[n], "Aptos Display")
    # multilevel list linked to Heading 1-3
    numbering = doc.part.numbering_part.element
    lvls = "".join(
        f'<w:lvl w:ilvl="{i}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading{i + 1}"/>'
        f'<w:lvlText w:val="{".".join(f"%{k + 1}" for k in range(i + 1))}"/><w:lvlJc w:val="left"/>'
        f'<w:pPr><w:ind w:left="{432 * (i + 1)}" w:hanging="{432 * (i + 1)}"/></w:pPr></w:lvl>' for i in range(3))
    numbering.insert(0, parse_xml(f'<w:abstractNum {W} w:abstractNumId="90"><w:multiLevelType w:val="multilevel"/>{lvls}</w:abstractNum>'))
    numbering.append(parse_xml(f'<w:num {W} w:numId="90"><w:abstractNumId w:val="90"/></w:num>'))
    for i in range(3):
        ppr = st[f"Heading {i + 1}"].element.get_or_add_pPr()
        # schema order: pStyle, keepNext, keepLines, pageBreakBefore, framePr, widowControl, numPr, ...
        before = [c for c in ppr if c.tag.split("}")[1] in ("pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl")]
        ppr.insert(ppr.index(before[-1]) + 1 if before else 0,
                   parse_xml(f'<w:numPr {W}><w:ilvl w:val="{i}"/><w:numId w:val="90"/></w:numPr>'))
    code = st.add_style("Source Code", WD_STYLE_TYPE.PARAGRAPH)
    font(code, "Consolas")


def main(out, modern=False, field_toc=False):
    doc = Document()
    st = doc.styles
    if modern:
        modernize(doc)
    if field_toc:
        pf = st["Normal"].paragraph_format
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY; pf.line_spacing = Pt(14)
    for lvl in (1, 2, 3):
        name = f"toc {lvl}"
        s = st[name] if name in [x.name for x in st] else st.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        s.base_style = st["Normal"]
        s.paragraph_format.left_indent = Pt(12 * (lvl - 1))
    tbl_style = st["Light Grid Accent 1"] if "Light Grid Accent 1" in [x.name for x in st] else st["Table Grid"]

    # header / footer
    sec = doc.sections[0]
    sec.header.paragraphs[0].text = "Example Corp"
    fp = sec.footer.paragraphs[0]
    fp.add_run("Page ")
    add_field(fp, "PAGE", "1")
    fp.add_run(" of ")
    add_field(fp, "NUMPAGES", "1")
    if field_toc:
        fp.add_run("    ")
        add_field(fp, 'TIME \\@ "dd.MM.yyyy"', "01.01.2000")

    # cover
    t = doc.add_paragraph()
    r = t.add_run("DOCUMENT TITLE"); r.bold = True
    if modern:
        r.font.name = "Cambria"; r.font.size = Pt(28); r.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
    doc.add_paragraph().add_run("Document subtitle").font.size = Pt(16)
    doc.add_paragraph("Author Name")
    doc.add_paragraph("Version 0.0")
    d = doc.add_paragraph()
    add_field(d, 'DATE \\@ "d MMMM yyyy"', "1 January 2000")
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    # TOC content control
    entries = [(1, "Introduction", "3", "_Toc000000001"), (2, "Scope", "3", "_Toc000000002"),
               (1, "Details", "4", "_Toc000000003")]
    ids = {lvl: st[f"toc {lvl}"].style_id for lvl in (1, 2, 3)}
    paras = []
    for i, (lvl, text, page, anchor) in enumerate(entries):
        opener = (f'<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                  f'<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText></w:r>'
                  f'<w:r><w:fldChar w:fldCharType="separate"/></w:r>') if i == 0 else ""
        closer = '<w:r><w:fldChar w:fldCharType="end"/></w:r>' if i == len(entries) - 1 else ""
        paras.append(
            f'<w:p><w:pPr><w:pStyle w:val="{ids[lvl]}"/><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9020"/></w:tabs></w:pPr>'
            f'{opener}<w:hyperlink w:anchor="{anchor}" w:history="1">'
            f'<w:r><w:t>{text}</w:t></w:r><w:r><w:tab/></w:r>'
            f'<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGEREF {anchor} \\h </w:instrText></w:r>'
            f'<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>{page}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'
            f'</w:hyperlink>{closer}</w:p>')
    body = doc.element.body
    if field_toc:
        # bare field: \o "2-3" + Heading 1 through \t; the last entry does not close the field,
        # an empty TOC 1 paragraph does; then a note for authors
        paras = [x.replace('TOC \\o "1-3" \\h \\z \\u', 'TOC \\o "2-3" \\h \\z \\t "Heading 1,1"')
                 .replace('<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>', '</w:p>') if k == len(paras) - 1
                 else x.replace('TOC \\o "1-3" \\h \\z \\u', 'TOC \\o "2-3" \\h \\z \\t "Heading 1,1"')
                 for k, x in enumerate(paras)]
        paras.append(f'<w:p><w:pPr><w:pStyle w:val="{ids[1]}"/></w:pPr><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>')
        head = '<w:p><w:r><w:t>Contents</w:t></w:r></w:p>'
        note = '<w:p><w:r><w:t>Update this table when the document is finished: right-click it, Update field.</w:t></w:r></w:p>'
        for x in [head] + paras + [note]:
            body.insert(len(body) - 1, parse_xml(x.replace("<w:p>", f"<w:p {W}>", 1)))
    else:
        sdt = parse_xml(
            f'<w:sdt {W}><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Table of Contents"/><w:docPartUnique/>'
            f'</w:docPartObj></w:sdtPr><w:sdtContent><w:p><w:r><w:t>Contents</w:t></w:r></w:p>{"".join(paras)}'
            f'</w:sdtContent></w:sdt>')
        body.insert(len(body) - 1, sdt)  # before the final sectPr
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    # sample body
    def heading(text, lvl, n):   # with the _Toc bookmark the TOC entry points to, as Word writes it
        p = doc.add_heading(text, lvl)
        p._p.insert(1, parse_xml(f'<w:bookmarkStart {W} w:id="{n}" w:name="_Toc00000000{n}"/>'))
        p._p.append(parse_xml(f'<w:bookmarkEnd {W} w:id="{n}"/>'))

    heading("Introduction", 1, 1)
    heading("Scope", 2, 2)
    doc.add_paragraph("Sample body text. It is replaced by the Markdown content.")
    tb = doc.add_table(rows=2, cols=2)
    tb.style = tbl_style
    for c, v in zip(tb.rows[0].cells + tb.rows[1].cells, ("Column A", "Column B", "1", "2")):
        c.text = v
    heading("Details", 1, 3)
    doc.add_paragraph("More sample text.")

    # back cover
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    doc.add_paragraph("Example Corp - www.example.com")
    doc.core_properties.author = "Template Author" if field_toc else ""
    doc.core_properties.last_modified_by = "Template Author" if field_toc else ""
    doc.core_properties.title = ""
    doc.save(out)
    print(out)


if __name__ == "__main__":
    args = [a for a in sys.argv[1:] if a not in ("--modern", "--field-toc")]
    if len(args) != 1:
        sys.exit(__doc__)
    main(args[0], modern="--modern" in sys.argv, field_toc="--field-toc" in sys.argv)
