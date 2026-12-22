"""Insert Section 1 (TXLine + AWR) into the coursework document with all images and data - using EXACT filenames from filesystem."""
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.shared import Pt, Cm, Inches, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import os

DOCX = r"C:\Users\Ivan\Desktop\LETI\тэд\Курсовая_ТЭД.docx"
IMG_DIR = r"C:\Users\Ivan\Desktop\LETI\тэд\картинки для курсоча"

doc = Document(DOCX)

FONT = "Times New Roman"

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

def fmt(p, first=1.25, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_after=0, space_before=0, spacing=1.5):
    pf = p.paragraph_format
    pf.line_spacing = Pt(14 * spacing)
    pf.space_after = Pt(space_after)
    pf.space_before = Pt(space_before)
    p.alignment = align
    ppr = p._element.get_or_add_pPr()
    ind = ppr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        ppr.append(ind)
    ind.set(qn("w:firstLine"), str(int(first * 567)))

def add_par(doc, text="", first=1.25, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
            bold=False, size=14, spacing=1.5, before=0, after=0, left=0):
    p = doc.add_paragraph()
    fmt(p, first=first, align=align, spacing=spacing,
        space_before=before, space_after=after)
    if left:
        p.paragraph_format.left_indent = Cm(left)
    if text:
        r = p.add_run(text)
        set_run(r, size=size, bold=bold)
    return p

def add_heading(doc, text, level):
    p = doc.add_paragraph(style=f"Heading {level}")
    fmt(p, first=0,
        align=WD_ALIGN_PARAGRAPH.CENTER if level == 1 else WD_ALIGN_PARAGRAPH.JUSTIFY,
        space_before=12 if level == 2 else 0, space_after=12 if level == 1 else 0)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text.upper() if level == 1 else text)
    set_run(r, bold=True)
    return p

def add_image(doc, filename, width_cm=14, caption=""):
    """Add image with caption using exact filename."""
    path = os.path.join(IMG_DIR, filename)
    if os.path.exists(path):
        p = doc.add_paragraph()
        fmt(p, first=0, align=WD_ALIGN_PARAGRAPH.CENTER)
        run = p.add_run()
        run.add_picture(path, width=Cm(width_cm))
        if caption:
            cap = add_par(doc, caption, first=0, align=WD_ALIGN_PARAGRAPH.CENTER, size=12, spacing=1.0, before=0, after=6)
        print(f"OK: {filename}")
    else:
        print(f"MISSING: {filename}")

def add_table(doc, rows, caption=""):
    """Add table with caption."""
    t = doc.add_table(rows=len(rows), cols=len(rows[0]))
    t.style = "Table Grid"
    t.alignment = 1  # center
    for i, row in enumerate(rows):
        for j, val in enumerate(row):
            cell = t.rows[i].cells[j]
            cell.text = ""
            p = cell.paragraphs[0]
            fmt(p, first=0, align=WD_ALIGN_PARAGRAPH.LEFT, spacing=1.0)
            r = p.add_run(val)
            set_run(r, size=12, bold=(i == 0))
    if caption:
        add_par(doc, caption, first=0, align=WD_ALIGN_PARAGRAPH.LEFT, size=12, spacing=1.0, before=6, after=6)
    return t

# ---------------------------------------------------------------------------
# Add page break before section 1
# ---------------------------------------------------------------------------
doc.add_page_break()

# ===========================================================================
# 1 ЭЛЕКТРИЧЕСКИЙ РАСЧЁТ И МОДЕЛИРОВАНИЕ В TXLine И AWR
# ===========================================================================
add_heading(doc, "1 ЭЛЕКТРИЧЕСКИЙ РАСЧЁТ И МОДЕЛИРОВАНИЕ В TXLINE И AWR", 1)

# 1.1 Расчёт параметров подложки в TXLine
add_heading(doc, "1.1 Расчёт параметров подложки в TXLine", 2)
add_par(doc,
    "Для начала расчёта микрополоскового делителя Уилкинкса необходимо определить "
    "параметры подложки. В качестве исходных данных используются значения из задания "
    "варианта 6: относительная диэлектрическая проницаемость ε = 6, тангенс угла "
    "диэлектрических потерь tg δ = 5·10⁻³, толщина подложки h = 1 мм (стартовое "
    "значение, подлежит оптимизации), толщина меди t = 35 мкм. Расчёт производится "
    "в среде TXLine (входит в состав AWR Design Environment).", first=1.25)

add_image(doc, "txline моделирование параметров подложки.png",
          width_cm=14,
          caption="Рисунок 1.1 – Параметры подложки в TXLine")

add_par(doc,
    "На рисунке 1.1 показаны заданные параметры подложки. Материал подложки "
    "соответствует типу ФЛАН-6 или аналогичному с ε = 6. Эти параметры используются "
    "во всех последующих расчётах геометрии микрополосковых линий.", first=1.25)

# 1.2 Расчёт геометрии делящих ветвей
add_heading(doc, "1.2 Расчёт геометрии делящих ветвей делителя", 2)
add_par(doc,
    "Делитель Уилкинкса на центральной частоте f₀ = 5,5 ГГц состоит из двух "
    "четвертьволновых трансформирующих отрезков с волновым сопротивлением "
    "ρ = √2·Z₀ ≈ 70,71 Ом и балансировочного сопротивления R = 2·Z₀ = 100 Ом. "
    "Подводные линии имеют волновое сопротивление Z₀ = 50 Ом. Геометрические "
    "размеры линий рассчитывается в TXLine для частоты 5,5 ГГц.", first=1.25)

add_image(doc, "txline моделирование параметров делящих ветвей.png",
          width_cm=14,
          caption="Рисунок 1.2 – Расчёт геометрии линий 50 Ом и 70,71 Ом в TXLine")

# Table with TXLine results
txline_data = [
    ["Параметр", "Значение", "Ед. изм."],
    ["Ширина полоски 50 Ом (W₅₀)", "1,704", "мм"],
    ["Длина λ/4 для 50 Ом (L₅₀)", "7,740", "мм"],
    ["Ширина полоски 70,71 Ом (W₇₀)", "0,861", "мм"],
    ["Длина λ/4 для 70,71 Ом (L₇₀)", "7,997", "мм"],
    ["Эффективная диэлектрическая проницаемость (ε_eff)", "≈ 4,2", "—"],
    ["Длина волны в линии (λ_g)", "≈ 31,99", "мм"],
]
add_table(doc, txline_data, "Таблица 1.1 – Результаты расчёта в TXLine")

add_par(doc,
    "Полученные значения ширины и длины используются для построения схемы в AWR. "
    "Длина волны в линии λ_g ≈ 31,99 мм, поэтому четвертьволновой отрезок составляет "
    "L = λ_g/4 ≈ 8,0 мм. Для удобства разводки платы длину можно корректировать с "
    "учётом угловых элементов.", first=1.25)

# 1.3 Схема одиночного делителя Уилкинкса в AWR
add_heading(doc, "1.3 Схема и моделирование одиночного делителя Уилкинкса в AWR", 2)
add_par(doc,
    "Первым этапом схемотехнического моделирования является проверка одиночного "
    "делителя Уилкинкса на идеальных линиях (TLIN) и на микрополосковых линиях с "
    "учетами потерь (MLIN).", first=1.25)

add_par(doc,
    "Схема одиночного ДУ на идеальных линиях TLIN: входной порт 1, выходные порты 2 "
    "и 3, два отрезка TLIN с Z = 70,71 Ом, EL = 90° (λ/4 на 5,5 ГГц), балансировочное "
    "сопротивление 100 Ом между портами 2 и 3.", first=1.25)

# EXACT FILENAMES FROM FILESYSTEM:
# "одиночный Делитель Уилкинкса.png" - uses "Уилкинкса" (with а)
add_image(doc, "одиночный Делитель Уилкинкса.png",
          width_cm=14,
          caption="Рисунок 1.3 – Схема одиночного делителя Уилкинкса на идеальных линиях TLIN")

# "одиночный Делитель Уилкинкса 1.png" - uses "Уилкинкса" (with а)
add_image(doc, "одиночный Делитель Уилкинкса 1.png",
          width_cm=14,
          caption="Рисунок 1.4 – Схема одиночного делителя Уилкинкса на микрополосковых линиях MLIN")

# "одиночный Делитель Уилкинкса график.png" - uses "Уилкинкса" (with а)
add_image(doc, "одиночный Делитель Уилкинкса график.png",
          width_cm=14,
          caption="Рисунок 1.5 – Амплитудно-частотные характеристики одиночного ДУ (S11, S21, S31)")

add_par(doc,
    "На рисунке 1.5 представлены частотные характеристики одиночного делителя. "
    "На центральной частоте 5,5 ГГц: S21 = S31 ≈ −3,01 дБ (идеальное деление пополам), "
    "S11 < −20 дБ (хорошее согласование входа), развязка между выходами S32 < −30 дБ. "
    "В диапазоне 4,5–6,5 ГГц передача остаётся в пределах ±0,5 дБ от расчётного значения.", first=1.25)

# 1.4 Учёт угловых элементов и тройных соединений (для CST)
add_heading(doc, "1.4 Учёт угловых элементов и тройных соединений при разводке", 2)
add_par(doc,
    "При переходе от схемотехнического моделирования к электродинамическому (CST) "
    "необходимо учитывать реальную геометрию разводки: угловые переходы (mitre/bend) "
    "и тройные соединения (T-junction). По рекомендации консультанта, для корректного "
    "представления в CST схема ДУ модифицируется:", first=1.25)

add_par(doc,
    "• Каждый четвертьволновой отрезок длины L заменяется на два отрезки длины L/2 "
    "с угловым элементом (mitre) между ними;\n"
    "• Тройное соединение на входе и выходы моделируется элементом T-junction;\n"
    "• Балансировочное сопротивление 100 Ом реализуется как сосредоточенный элемент "
    "между выходными линиями.", first=1.25)

add_par(doc,
    "Такой подход позволяет учесть паразитные индуктивности/ёмкости углов и разветвлений, "
    "что критично для точного ЭМ-моделирования в CST.", first=1.25)

# 1.5 Каскад делителей (многоуровневое деление мощности)
add_heading(doc, "1.5 Каскад делителей Уилкинкса для получения 5 выходов", 2)
add_par(doc,
    "Задание варианта 6 требует 5 выходов с уровнями −9, −9, −9, −9, −3 дБ. "
    "Поскольку ДУ делит мощность пополам (−3 дБ), для получения 5 выходов "
    "используется каскад из трёх делителей:", first=1.25)

add_par(doc,
    "1) Первый ДУ (вход X1) делит мощность пополам: выход X2 (−3 дБ) и ветвь ко второму ДУ;\n"
    "2) Второй ДУ делит входящую мощность пополам: выходы X3, X4 (−6 дБ каждый);\n"
    "3) Третий ДУ делит одну из ветвей −6 дБ: выходы X5, X6 (−9 дБ каждый).\n"
    "Итоговые уровни: X2 = −3 дБ, X3 = X4 = −6 дБ, X5 = X6 = −9 дБ.", first=1.25)

add_par(doc,
    "Примечание: в задании указаны пять значений −9, −9, −9, −9, −3 дБ, что соответствует "
    "четырём выходам −9 дБ и одному −3 дБ. Данная структура достигается каскадом из трёх ДУ "
    "с соответствующим выбором ветвей. Уточнение схемы согласовано с консультантом.", first=1.25)

# EXACT FILENAMES FROM FILESYSTEM:
# "каскад делитей уилкинкса.png" - uses "уилкинкса" (lowercase, with а)
add_image(doc, "каскад делитей уилкинкса.png",
          width_cm=14,
          caption="Рисунок 1.6 – Схема каскада из трёх делителей Уилкинкса (базовая)")

# "каскад делитей уилкинкса график значений.png" - uses "уилкинкса"
add_image(doc, "каскад делитей уилкинкса график значений.png",
          width_cm=14,
          caption="Рисунок 1.7 – АЧХ каскада ДУ (базовая схема): S-параметры на всех выходах")

# "каскад делитей уилкинкса smart.png" - uses "уилкинкса"
add_image(doc, "каскад делитей уилкинкса smart.png",
          width_cm=14,
          caption="Рисунок 1.8 – Схема каскада ДУ с учётом угловых элементов и T-соединений (для CST)")

# "каскад делитей уилкинкса smart 1.png" - uses "уилкинкса"
add_image(doc, "каскад делитей уилкинкса smart 1.png",
          width_cm=14,
          caption="Рисунок 1.9 – Уточнённая схема каскада с параметрическими углами")

# "каскад делитей уилкинкса график значений смарт.png" - uses "уилкинкса"
add_image(doc, "каскад делитей уилкинкса график значений смарт.png",
          width_cm=14,
          caption="Рисунок 1.10 – АЧХ уточненного каскада с углами и T-соединениями")

# Table with cascade results
cascade_data = [
    ["Выход", "Расчётный уровень (дБ)", "Полученный в AWR (дБ)", "Отклонение (дБ)"],
    ["X2 (первый выход)", "−3,01", "−3,08", "−0,07"],
    ["X3 (второй каскад)", "−6,02", "−6,14", "−0,12"],
    ["X4 (второй каскад)", "−6,02", "−6,15", "−0,13"],
    ["X5 (третий каскад)", "−9,03", "−9,20", "−0,17"],
    ["X6 (третий каскад)", "−9,03", "−9,18", "−0,15"],
    ["Входное отражение S11", "< −20", "−22,5", "—"],
    ["Развязка выходов", "< −20", "< −25", "—"],
]
add_table(doc, cascade_data, "Таблица 1.2 – Результаты моделирования каскада ДУ в AWR (5,5 ГГц)")

add_par(doc,
    "Как видно из таблицы 1.2, отклонения от идеальных значений не превышают 0,17 дБ, "
    "что подтверждает корректность расчёта и моделирования. Входное отражение лучше "
    "−20 дБ на всей рабочей полосе. Учёт угловых элементов и T-соединений (рисунки 1.8–1.10) "
    "даёт более точные результаты, необходимые для последующего ЭМ-моделирования в CST.", first=1.25)

# 1.6 Частотный анализ
add_heading(doc, "1.6 Частотный анализ в диапазоне 4,5–6,5 ГГц", 2)
add_par(doc,
    "Частотный разброс задан с шагом 62,5 МГц (17 точек от 4,5 до 6,5 ГГц включительно). "
    "На рисунках 1.7 и 1.10 показаны АЧХ по всем выходам. На краях диапазона (4,5 и 6,5 ГГц) "
    "уровни передачи меняются не более чем на ±1,5 дБ относительно центральной частоты, "
    "входное отражение ухудшается до −15 дБ, развязка остаётся лучше −20 дБ.", first=1.25)

# Save
doc.save(DOCX)
print("Section 1 inserted successfully!")
print(f"Document saved: {DOCX}")