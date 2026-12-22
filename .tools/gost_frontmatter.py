"""Rebuild the coursework front matter to follow Комов_КурсТЭД.docx up to (not
including) section "1 Электрический расчёт и моделирование в TXLine и AWR".

Kept from the current ГЛАВА structure: the ГОСТ markup helpers of gost_fix.py
(Times New Roman 14, 1.5 spacing, margins, page numbers, heading styles).

Content written here uses only:
  - the example structure (Комов_КурсТЭД.docx): blocks, formulas numbering, refs;
  - task data of variant 6 from "Курсовая Список заданий_4104.doc";
  - quoted statements from "Проектирование_МУ_СВЧ_на_отрезках_1.doc".
Text that cannot be derived from those files is marked [уточнить ...] so it is
never presented as fact. Run: python gost_frontmatter.py <output.docx>
"""
import sys

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Cm, RGBColor

OUT = sys.argv[1] if len(sys.argv) > 1 else r"C:\Users\Ivan\Desktop\LETI\тэд\Курсовая_ТЭД.docx"
FONT = "Times New Roman"
TEXT_WIDTH_CM = 16.5

# --------------------------------------------------------------- helpers ---


def set_run(run, size=14, bold=False, name=FONT):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = RGBColor(0, 0, 0)
    rpr = run._element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rf.set(qn(a), name)


def fmt(p, first_line_cm=0.0, align=WD_ALIGN_PARAGRAPH.JUSTIFY, spacing=1.5,
        before=0, after=0):
    pf = p.paragraph_format
    pf.line_spacing_rule = (WD_LINE_SPACING.ONE_POINT_FIVE if spacing == 1.5
                            else WD_LINE_SPACING.SINGLE)
    pf.line_spacing = spacing
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    p.alignment = align
    ppr = p._element.get_or_add_pPr()
    ind = ppr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        ppr.append(ind)
    ind.set(qn("w:firstLine"), str(int(first_line_cm * 567)))
    return p


def add_par(doc, text="", first_line_cm=1.25, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
            bold=False, size=14, spacing=1.5, before=0, after=0):
    p = doc.add_paragraph()
    fmt(p, first_line_cm=first_line_cm, align=align, spacing=spacing,
        before=before, after=after)
    if text:
        set_run(p.add_run(text), size=size, bold=bold)
    return p


def add_heading(doc, text, level):
    p = doc.add_paragraph(style=f"Heading {level}")
    fmt(p, first_line_cm=0.0,
        align=WD_ALIGN_PARAGRAPH.CENTER if level == 1 else WD_ALIGN_PARAGRAPH.JUSTIFY,
        before=12 if level == 2 else 0, after=12 if level == 1 else 0)
    p.paragraph_format.keep_with_next = True
    set_run(p.add_run(text.upper() if level == 1 else text), bold=True)
    return p


def add_formula_placeholder(doc, number):
    p = doc.add_paragraph()
    fmt(p, first_line_cm=0.0, align=WD_ALIGN_PARAGRAPH.LEFT)
    p.paragraph_format.tab_stops.clear_all()
    p.paragraph_format.tab_stops.add_tab_stop(Cm(TEXT_WIDTH_CM / 2))
    p.paragraph_format.tab_stops.add_tab_stop(Cm(TEXT_WIDTH_CM), WD_TAB_ALIGNMENT.RIGHT)
    set_run(p.add_run("[формула]\t"))
    set_run(p.add_run(f"({number})"))
    return p


def add_caption(doc, text):
    return add_par(doc, text, first_line_cm=0.0, align=WD_ALIGN_PARAGRAPH.LEFT)


def set_cell(cell, text, bold=False, size=12):
    cell.text = ""
    p = cell.paragraphs[0]
    fmt(p, first_line_cm=0.0, align=WD_ALIGN_PARAGRAPH.LEFT, spacing=1.0)
    if text:
        set_run(p.add_run(text), size=size, bold=bold)


def add_table(doc, rows):
    t = doc.add_table(rows=len(rows), cols=len(rows[0]))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, row in enumerate(rows):
        for j, val in enumerate(row):
            set_cell(t.rows[i].cells[j], val, bold=(i == 0))
    return t


def page_field(paragraph):
    run = paragraph.add_run()
    for tag, attr in (("w:fldChar", "begin"),):
        el = OxmlElement(tag)
        el.set(qn("w:fldCharType"), attr)
        run._element.append(el)
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    run._element.append(instr)
    sep = OxmlElement("w:fldChar")
    sep.set(qn("w:fldCharType"), "separate")
    run._element.append(sep)
    t = OxmlElement("w:t")
    t.text = "2"
    run._element.append(t)
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._element.append(end)
    set_run(run)


def set_pg_num_type(section, start):
    sect_pr = section._sectPr
    old = sect_pr.find(qn("w:pgNumType"))
    if old is not None:
        sect_pr.remove(old)
    pg = OxmlElement("w:pgNumType")
    pg.set(qn("w:fmt"), "decimal")
    pg.set(qn("w:start"), str(start))
    cols = sect_pr.find(qn("w:cols"))
    (cols.addprevious(pg) if cols is not None else sect_pr.append(pg))


def geometry(section):
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.left_margin = Cm(3)
    section.right_margin = Cm(1.5)
    section.top_margin = Cm(2)
    section.bottom_margin = Cm(2)


# ------------------------------------------------------------------ build ---
doc = Document()
geometry(doc.sections[0])
set_pg_num_type(doc.sections[0], 1)

# --- title page ---------------------------------------------------------------
add_par(doc, "МИНОБРНАУКИ РОССИИ", 0, WD_ALIGN_PARAGRAPH.CENTER, bold=True, spacing=1.0)
add_par(doc, "Санкт-Петербургский государственный", 0, WD_ALIGN_PARAGRAPH.CENTER, spacing=1.0)
add_par(doc, "электротехнический университет", 0, WD_ALIGN_PARAGRAPH.CENTER, spacing=1.0)
add_par(doc, "«ЛЭТИ» им. В.И. Ульянова (Ленина)", 0, WD_ALIGN_PARAGRAPH.CENTER, spacing=1.0)
add_par(doc, "Кафедра ТОР", 0, WD_ALIGN_PARAGRAPH.CENTER, spacing=1.0)
for _ in range(6):
    add_par(doc, " ", 0, WD_ALIGN_PARAGRAPH.CENTER, spacing=1.0)
add_par(doc, "Курсовая РАБОТА", 0, WD_ALIGN_PARAGRAPH.CENTER, bold=True, spacing=1.0)
add_par(doc, "по дисциплине «Техническая электродинамика»", 0,
        WD_ALIGN_PARAGRAPH.CENTER, spacing=1.0)
add_par(doc, "Тема: Разработка полоскового делителя мощности", 0,
        WD_ALIGN_PARAGRAPH.CENTER, spacing=1.0)
for _ in range(6):
    add_par(doc, " ", 0, WD_ALIGN_PARAGRAPH.CENTER, spacing=1.0)
t = doc.add_table(rows=2, cols=3)
t.alignment = WD_TABLE_ALIGNMENT.CENTER
for i, (a, b) in enumerate((("Студент гр. 4104", "Ландарев И. И."),
                            ("Преподаватель", "[уточнить ФИО преподавателя]"))):
    set_cell(t.rows[i].cells[0], a)
    set_cell(t.rows[i].cells[2], b)
for _ in range(6):
    add_par(doc, " ", 0, WD_ALIGN_PARAGRAPH.CENTER, spacing=1.0)
add_par(doc, "Санкт-Петербург", 0, WD_ALIGN_PARAGRAPH.CENTER, spacing=1.0)
add_par(doc, "2026", 0, WD_ALIGN_PARAGRAPH.CENTER, spacing=1.0)

# --- задание ------------------------------------------------------------------
doc.add_page_break()
add_par(doc, "ЗАДАНИЕ", 0, WD_ALIGN_PARAGRAPH.CENTER, bold=True)
add_par(doc, "на курсовую работу", 0, WD_ALIGN_PARAGRAPH.CENTER)
add_par(doc, "")
add_table(doc, [
    ["Студент Ландарев И. И.", "Студент Ландарев И. И.", "Студент Ландарев И. И."],
    ["Группа 4104", "Группа 4104", "Группа 4104"],
    ["Тема работы: Разработка полоскового делителя мощности",
     "Тема работы: Разработка полоскового делителя мощности",
     "Тема работы: Разработка полоскового делителя мощности"],
    ["Исходные данные варианта 6 [1]. Z₀ = 50 Ом. Таблица 1 – Исходные данные",
     "Исходные данные варианта 6 [1]. Z₀ = 50 Ом. Таблица 1 – Исходные данные",
     "Исходные данные варианта 6 [1]. Z₀ = 50 Ом. Таблица 1 – Исходные данные"],
    ["Содержание пояснительной записки. Расчёт линий в TXLine, схемное "
     "моделирование в AWR, [дальнейшие этапы — уточнить]",
     "Содержание пояснительной записки. Расчёт линий в TXLine, схемное "
     "моделирование в AWR, [дальнейшие этапы — уточнить]",
     "Содержание пояснительной записки. Расчёт линий в TXLine, схемное "
     "моделирование в AWR, [дальнейшие этапы — уточнить]"],
    ["Частотный анализ. Диапазон [уточнить] ГГц. [уточнить количество расчётных точек AWR]",
     "Частотный анализ. Диапазон [уточнить] ГГц. [уточнить количество расчётных точек AWR]",
     "Частотный анализ. Диапазон [уточнить] ГГц. [уточнить количество расчётных точек AWR]"],
    ["Студент", "", "Ландарев И. И."],
    ["Преподаватель", "", "[уточнить ФИО преподавателя]"],
])
add_par(doc, "")
add_caption(doc, "Таблица 1 – Исходные данные (вариант 6)")
add_table(doc, [
    ["Параметр", "Обозначение", "Значение"],
    ["Тип делителя", "ДУ", "делитель Уилкинсона"],
    ["Центральная частота", "f₀", "5,5 ГГц"],
    ["Относительная диэлектрическая проницаемость подложки", "ε", "6"],
    ["Тангенс угла диэлектрических потерь", "tan δ", "5·10⁻³"],
    ["Требуемые уровни |S21|, |S31|, |S41|, |S51|, |S61|", "", "−9, −9, −9, −9, −3 дБ"],
    ["Входное сопротивление", "Z₀", "50 Ом"],
    ["Толщина подложки", "", "оптимизируется в процессе проектирования"],
])

# --- аннотация, summary -------------------------------------------------------
doc.add_page_break()
add_par(doc, "Аннотация", 0, WD_ALIGN_PARAGRAPH.CENTER, bold=True)
add_par(doc, "[Аннотация заполняется после выполнения расчётов и моделирования.]")
add_par(doc, "")
add_par(doc, "Summary", 0, WD_ALIGN_PARAGRAPH.CENTER, bold=True)
add_par(doc, "[Summary is written after the calculations and simulations are completed.]")

# --- основная часть: новый раздел (с него пойдёт нумерация с 2) -------------
main = doc.add_section(WD_SECTION.NEW_PAGE)
geometry(main)
set_pg_num_type(main, 2)
footer = main.footer
footer.is_linked_to_previous = False
fp = footer.paragraphs[0]
fp.text = ""
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
page_field(fp)

# --- содержание ---------------------------------------------------------------
add_heading(doc, "содержание", 1)
for line, page in (("Введение", "4"),
                   ("1 Электрический расчёт и моделирование в TXLine и AWR", "5"),
                   ("2 Электродинамическое моделирование [инструмент — уточнить]", "?"),
                   ("3 Конструирование [инструмент — уточнить]", "?"),
                   ("Заключение", "?"),
                   ("Список использованных источников", "?")):
    p = add_par(doc, f"{line} … {page}", 0, WD_ALIGN_PARAGRAPH.LEFT)
    p.paragraph_format.tab_stops.clear_all()
    p.paragraph_format.tab_stops.add_tab_stop(Cm(TEXT_WIDTH_CM), WD_TAB_ALIGNMENT.RIGHT,
                                              WD_TAB_LEADER.DOTS)

# --- введение -----------------------------------------------------------------
p = add_heading(doc, "введение", 1)
p.paragraph_format.page_break_before = True
add_par(doc,
        "По заданию [1] разрабатывается полосковый делитель мощности — делитель "
        "Уилкинсона (ДУ) на центральную частоту 5,5 ГГц с относительной "
        "диэлектрической проницаемостью подложки ε = 6 и тангенсом угла потерь "
        "tan δ = 5·10⁻³; входное сопротивление Z₀ = 50 Ом.")
add_par(doc,
        "Цель работы — рассчитать микрополосковый делитель, оценить его передачу и "
        "согласование, затем разработать конструкцию. Анализ проводится на "
        "схемотехническом и электродинамическом уровне [1].")
add_par(doc,
        "Требуемые уровни коэффициентов передачи на выходах в задании указаны как "
        "|S21|, |S31|, |S41|, |S51|, |S61| = −9, −9, −9, −9, −3 дБ. ДУ делит входную "
        "мощность на два выхода, поэтому соответствие этих значений схеме делителя "
        "требует уточнения у руководителя до начала расчёта [уточнить].")
add_par(doc, "Задачи работы:")
for item in ("рассчитать электрические параметры и геометрию микрополосковых "
             "отрезков делителя;",
             "выполнить схемотехническое моделирование и проверить уровни передачи "
             "и согласование;",
             "выполнить электродинамическое моделирование топологии;",
             "сформулировать выводы по результатам работы."):
    p = add_par(doc, f"– {item}", 0)
    p.paragraph_format.left_indent = Cm(1.25)
    p.paragraph_format.first_line_indent = Cm(-0.5)

# --- список источников (нумерация как в ссылках текста) ----------------------
doc.add_page_break()
add_heading(doc, "список использованных источников", 1)
sources = [
    "Задание к курсовому проекту по теоретической электродинамике «Разработка "
    "полоскового делителя мощности». Группа 4104. Вариант 6.",
    "Расчёт полосковых направленных ответвителей. Методические указания к курсовой "
    "работе / сост. Ю. С. Дмитриев. Л. : ЛЭТИ, 1982. 35 с.",
    "Методические указания для расчёта мостовых устройств СВЧ. Файл "
    "«Проектирование_МУ_СВЧ_на_отрезках_1.doc».",
]
for i, s in enumerate(sources, 1):
    add_par(doc, f"{i} {s}", 0, WD_ALIGN_PARAGRAPH.JUSTIFY)

# --- heading styles in ГОСТ form ---------------------------------------------
for name in ("Heading 1", "Heading 2"):
    st = doc.styles[name]
    st.font.name = FONT
    st.font.size = Pt(14)
    st.font.bold = True
    st.font.color.rgb = RGBColor(0, 0, 0)
    rpr = st.element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rf.set(qn(a), FONT)

doc.save(OUT)
print("saved:", OUT)
print("paragraphs:", len(doc.paragraphs), "tables:", len(doc.tables),
      "sections:", len(doc.sections))
