"""Bring the coursework .docx structure to GOST 7.32 layout.

python-docx cannot set what this task needs through the MCP tools alone:
section geometry, page numbering, TOC tab leaders, table paragraphs; so this
script edits the document XML directly with python-docx (lxml) and reports the
result. Run from the workspace:

    uv run --no-project --with python-docx python .tools/gost_fix.py <docx>
"""
import sys
from copy import deepcopy

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Cm, Twips, RGBColor

DOCX = sys.argv[1] if len(sys.argv) > 1 else r"C:\Users\Ivan\Desktop\LETI\тэд\Курсовая_ТЭД.docx"

FONT = "Times New Roman"
TEXT_WIDTH_CM = 16.5  # 210mm - 30 - 15

doc = Document(DOCX)


def set_run_font(run, size=14, bold=None, name=FONT):
    run.font.name = name
    run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(attr), name)
    # Cyrillic must not fall back to another font
    rfonts.set(qn("w:hint"), "eastAsia")


def set_paragraph_format(p, first_line_cm=1.25, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                         space_after=0, space_before=0):
    pf = p.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    pf.line_spacing = 1.5
    pf.space_after = Pt(space_after)
    pf.space_before = Pt(space_before)
    p.alignment = align
    ppr = p._element.get_or_add_pPr()
    ind = ppr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        ppr.append(ind)
    if first_line_cm:
        ind.set(qn("w:firstLine"), str(int(first_line_cm * 567)))
    else:
        ind.set(qn("w:firstLine"), "0")
    # Word "justify" must not stretch one-word lines
    if align == WD_ALIGN_PARAGRAPH.JUSTIFY:
        jc = ppr.find(qn("w:jc"))
        if jc is not None:
            jc.set(qn("w:val"), "both")


def set_pg_num_type(section, fmt="decimal", start=None):
    sect_pr = section._sectPr
    for tag in ("w:pgNumType",):
        existing = sect_pr.find(qn(tag))
        if existing is not None:
            sect_pr.remove(existing)
    pg = OxmlElement("w:pgNumType")
    pg.set(qn("w:fmt"), fmt)
    if start is not None:
        pg.set(qn("w:start"), str(start))
    # pgNumType must precede w:cols
    cols = sect_pr.find(qn("w:cols"))
    if cols is not None:
        cols.addprevious(pg)
    else:
        sect_pr.append(pg)


def add_page_field(paragraph):
    run = paragraph.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    placeholder = OxmlElement("w:t")
    placeholder.text = "2"
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._element.append(fld_begin)
    run._element.append(instr)
    run._element.append(fld_sep)
    run._element.append(placeholder)
    run._element.append(fld_end)
    set_run_font(run)


def add_toc_field(paragraph):
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = r' TOC \o "1-2" \h \z \u '
    sep = OxmlElement("w:fldChar")
    sep.set(qn("w:fldCharType"), "separate")
    text = OxmlElement("w:t")
    text.text = "Для обновления содержания нажмите F9 или Ctrl+A, затем F9."
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    for el in (begin, instr, sep, text, end):
        run._element.append(el)
    set_run_font(run)


# ---------------------------------------------------------------- sections ---
# Section 1: title page, no page number, no gutter.
sec1 = doc.sections[0]
sec1.page_width = Cm(21)
sec1.page_height = Cm(29.7)
sec1.left_margin = Cm(3)
sec1.right_margin = Cm(1.5)
sec1.top_margin = Cm(2)
sec1.bottom_margin = Cm(2)
sec1.different_first_page_header_footer = False
set_pg_num_type(sec1, "decimal", start=1)

# Section 2: main text, page numbers start at 2 (title page counts as page 1).
anchor = doc.paragraphs  # find the first blank paragraph after the title page
body_start = None
for p in doc.paragraphs:
    if p.text.strip() == "СОДЕРЖАНИЕ":
        body_start = p
        break
if body_start is None:
    raise SystemExit("СОДЕРЖАНИЕ not found")

sec2 = doc.add_section(WD_SECTION.NEW_PAGE)
sec2.page_width = Cm(21)
sec2.page_height = Cm(29.7)
sec2.left_margin = Cm(3)
sec2.right_margin = Cm(1.5)
sec2.top_margin = Cm(2)
sec2.bottom_margin = Cm(2)
set_pg_num_type(sec2, "decimal", start=2)

# The section break paragraph must sit right before СОДЕРЖАНИЕ: move the new
# sectPr out of an empty paragraph that doc.add_section created at the end.
sect_break_p = body_start._element.getprevious()
if sect_break_p is None or sect_break_p.tag != qn("w:p"):
    raise SystemExit("unexpected layout: no paragraph before СОДЕРЖАНИЕ")
# add_section appended a new sectPr to the body; the paragraph before
# СОДЕРЖАНИЕ is the old empty paragraph — put the *first* section's sectPr there.
final_sect = doc.sections[-1]._sectPr  # belongs to body level now
body = doc.element.body
# first section props currently live in the body-level sectPr of the last
# paragraph? Pull the sectPr created by add_section and attach it before СОДЕРЖАНИЕ
new_sect_pr = body.find(qn("w:sectPr"))
if new_sect_pr is None:
    raise SystemExit("section break missing")
body.remove(new_sect_pr)
ppr = sect_break_p.get_or_add_pPr()
ppr.append(new_sect_pr)

# Section 1 (title) keeps its properties inside that paragraph; section 2 uses
# the body-level sectPr. Re-apply geometry to both.
for s in doc.sections:
    s.page_width = Cm(21)
    s.page_height = Cm(29.7)
    s.left_margin = Cm(3)
    s.right_margin = Cm(1.5)
    s.top_margin = Cm(2)
    s.bottom_margin = Cm(2)
set_pg_num_type(doc.sections[0], "decimal", start=1)
set_pg_num_type(doc.sections[1], "decimal", start=2)

# Page number in the footer of section 2, centred, Times New Roman 14.
footer = doc.sections[1].footer
footer.is_linked_to_previous = False
fp = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
fp.text = ""
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_page_field(fp)
for r in fp.runs:
    set_run_font(r)

# ------------------------------------------------------------ paragraphs ----
title_idx = [i for i, p in enumerate(doc.paragraphs) if p.text.strip() == "СОДЕРЖАНИЕ"][0]
paras = doc.paragraphs

for i, p in enumerate(paras):
    text = p.text.strip()
    style = p.style.name
    if not text and not p.runs:
        # keep page breaks, drop nothing
        continue
    if i < title_idx:
        # Title page: centred single-spaced, no first-line indent.
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for r in p.runs:
            set_run_font(r, bold=(r.bold is True))
        pf = p.paragraph_format
        pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
        pf.space_after = Pt(0)
        pf.space_before = Pt(0)
        ppr = p._element.get_or_add_pPr()
        ind = ppr.find(qn("w:ind"))
        if ind is None:
            ind = OxmlElement("w:ind")
            ppr.append(ind)
        ind.set(qn("w:firstLine"), "0")
        continue
    if style == "Heading 1":
        # Chapter heading: new page, centred, bold caps, no indent.
        set_paragraph_format(p, first_line_cm=0, align=WD_ALIGN_PARAGRAPH.CENTER)
        p.paragraph_format.space_after = Pt(12)
        for r in p.runs:
            r.text = r.text.upper()
            set_run_font(r, bold=True)
    elif style == "Heading 2":
        set_paragraph_format(p, first_line_cm=1.25, align=WD_ALIGN_PARAGRAPH.JUSTIFY)
        for r in p.runs:
            set_run_font(r, bold=True)
    elif style == "List Paragraph":
        set_paragraph_format(p, first_line_cm=1.25, align=WD_ALIGN_PARAGRAPH.JUSTIFY)
        for r in p.runs:
            set_run_font(r)
    else:
        set_paragraph_format(p, first_line_cm=1.25, align=WD_ALIGN_PARAGRAPH.JUSTIFY)
        for r in p.runs:
            if r.font.name in ("Courier New",):
                r.font.size = Pt(12)
                continue
            set_run_font(r)

# ------------------------------------------------------------ table of contents ---
# Hand-written placeholder rows ("ВВЕДЕНИЕ … 4"): indent 0, right tab with dot
# leader at the text width, so page numbers line up after F9 updates the TOC.
for p in doc.paragraphs:
    if "…" in p.text:
        pf = p.paragraph_format
        pf.tab_stops.clear_all()
        pf.tab_stops.add_tab_stop(Cm(TEXT_WIDTH_CM), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        ppr = p._element.get_or_add_pPr()
        ind = ppr.find(qn("w:ind"))
        if ind is not None:
            ind.set(qn("w:firstLine"), "0")

# ------------------------------------------------------- caption paragraphs ---
for p in doc.paragraphs:
    t = p.text.strip()
    if t.startswith("Таблица ") and " — " in t:
        # Caption above the table: no indent, aligned to the left text edge.
        set_paragraph_format(p, first_line_cm=0, align=WD_ALIGN_PARAGRAPH.LEFT)

# ------------------------------------------------------- heading typography ---
# GOST: headings are bold black Times New Roman; Word's template Headings are
# blue Calibri Light, so every heading paragraph gets explicit run/colour
# formatting. Heading style colours are overridden in styles.xml as well.
for style_name in ("Heading 1", "Heading 2", "Heading 3", "Title"):
    try:
        st = doc.styles[style_name]
    except KeyError:
        continue
    st.font.name = FONT
    st.font.size = Pt(14)
    st.font.bold = True
    st.font.color.rgb = RGBColor(0, 0, 0)
    st.font.italic = False
    rpr = st.element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rf.set(qn(attr), FONT)

for p in doc.paragraphs:
    if p.style.name.startswith("Heading") or p.style.name == "Title":
        # running text under the heading style must not carry a page break
        pf = p.paragraph_format
        pf.page_break_before = False
        # separate from the preceding table without a blank line
        pf.space_before = Pt(12)
        pf.keep_with_next = True
        for r in p.runs:
            set_run_font(r, bold=True)
            r.font.color.rgb = RGBColor(0, 0, 0)
            r.font.italic = False

# --------------------------------------------------------------- lists -----
# GOST lists: dash markers, right-aligned hanging indent, text at 1.25 cm
# (same as the paragraph first-line indent) so list text aligns with body text.
for p in doc.paragraphs:
    if p.style.name == "List Paragraph" and p.text.strip():
        label = p.text.strip()
        ppr = p._element.get_or_add_pPr()
        numpr = ppr.find(qn("w:numPr"))
        if numpr is not None:
            ppr.remove(numpr)
        for r in list(p.runs):
            r._element.getparent().remove(r._element)
        set_paragraph_format(p, first_line_cm=0, align=WD_ALIGN_PARAGRAPH.JUSTIFY)
        pf = p.paragraph_format
        pf.left_indent = Cm(1.25)
        pf.first_line_indent = Cm(-0.5)
        pf.tab_stops.add_tab_stop(Cm(1.25), WD_TAB_ALIGNMENT.LEFT)
        run = p.add_run("\u2013\t" + label)
        set_run_font(run)

# ----------------------------------------------------------------- save -----
doc.save(DOCX)
print("saved:", DOCX)
print("sections:", len(doc.sections))
print("paragraphs:", len(doc.paragraphs), "tables:", len(doc.tables))

# ---------------------------------------------------------------- tables ----
for table in doc.tables:
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True
    for ri, row in enumerate(table.rows):
        # repeat header row on every page
        if ri == 0:
            tr_pr = row._tr.get_or_add_trPr()
            hdr = OxmlElement("w:tblHeader")
            tr_pr.append(hdr)
        for cell in row.cells:
            for p in cell.paragraphs:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                pf = p.paragraph_format
                pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
                pf.space_after = Pt(0)
                ppr = p._element.get_or_add_pPr()
                ind = ppr.find(qn("w:ind"))
                if ind is None:
                    ind = OxmlElement("w:ind")
                    ppr.append(ind)
                ind.set(qn("w:firstLine"), "0")
                for r in p.runs:
                    set_run_font(r, size=12)

doc.save(DOCX)
print("saved:", DOCX)
print("sections:", len(doc.sections))
print("paragraphs:", len(doc.paragraphs), "tables:", len(doc.tables))
