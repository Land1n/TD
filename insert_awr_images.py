# -*- coding: utf-8 -*-
"""Вставка скриншотов AWR/TXLine в раздел 1 курсовой по ТЭД.

Скрипт:
  1) помещает существующий скриншот TXLine (подложка) под подпись «Рисунок 1.1»;
  2) заменяет «плавающий» скриншот TXLine (ветви) на встроенную картинку
     с подписью «Рисунок 1.2»;
  3) вставляет остальные 8 скриншотов (AWR) с подписями Рисунок 1.3 … 1.10;
  4) правит нумерацию ссылок на рисунки в тексте (устаревшие 1.7 / 1.8–1.10),
     чтобы они соответствовали фактическим иллюстрациям;
  5) заполняет пустые абзацы в конце раздела 1 выводом по частотному анализу.

Формат оформления повторяет существующий в документе: Times New Roman 14 пт,
выравнивание по центру, межстрочный интервал одинарный, отступ после 120 twips.
"""
import copy
import os

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

HERE = os.path.dirname(os.path.abspath(__file__))
DOCX = os.path.join(HERE, "Курсовая_ТЭД.docx")
IMG_DIR = os.path.join(HERE, "картинки для курсоча")

MAX_W_CM = 14.9   # ширина текстового колонки (21 - 3 - 1.5 ≈ 16.5 см) с запасом
MAX_H_CM = 16.0


def img(name):
    return os.path.join(IMG_DIR, name)


# (ключевая фраза абзаца-якоря, [файлы], [подписи]) — вставляется ПОСЛЕ якоря
INSERTS = [
    (
        "Первым этапом схемотехнического моделирования является проверка",
        [img("одиночный Делитель Уилкинсона 1.png")],
        ["Рисунок 1.3 – Схема одиночного делителя Уилкинсона на идеальных "
         "линиях TLIN в AWR Microwave Office"],
    ),
    (
        "На рисунке 1.4 показана схема с реальными микрополосковыми линиями MLIN",
        [img("одиночный Делитель Уилкинсона.png"),
         img("одиночный Делитель Уилкинсона график.png")],
        ["Рисунок 1.4 – Схема одиночного делителя Уилкинсона на реальных "
         "микрополосковых линиях MLIN в AWR Microwave Office",
         "Рисунок 1.5 – Частотные характеристики одиночного делителя "
         "Уилкинсона (|S11|, |S21|, |S31|, |S32|) в диапазоне 4,5–6,5 ГГц"],
    ),
    (
        "Такой подход позволяет учесть паразитные индуктивности",
        [img("txline моделирование параметров делящих ветвей.png")],
        ["Рисунок 1.6 – Моделирование геометрии делящих ветвей "
         "(λ/4-отрезков 70,71 Ом) в TXLine"],
    ),
    (
        "Задание варианта 6 требует 5 выходов с уровнями",
        [img("каскад делитей уилкинсона.png"),
         img("каскад делитей уилкинсона smart.png"),
         img("каскад делитей уилкинсона smart 1.png")],
        ["Рисунок 1.7 – Принципиальная схема каскада делителей Уилкинсона "
         "на пять выходов в AWR Microwave Office",
         "Рисунок 1.8 – Каскад делителей Уилкинсона с параметрами подложки "
         "(MSUB) и реальными микрополосковыми линиями MLIN",
         "Рисунок 1.9 – Каскад делителей Уилкинсона с учётом угловых "
         "элементов и тройных соединений (smart-разводка)"],
    ),
    (
        "Как видно из таблицы 1.2, отклонения от идеальных значений",
        [img("каскад делитей уилкинсона график значений.png"),
         img("каскад делитей уилкинсона график значений смарт.png")],
        ["Рисунок 1.10 – Коэффициенты передачи каскада делителей Уилкинсона "
         "в диапазоне 4,5–6,5 ГГц (схема на MLIN)",
         "Рисунок 1.11 – Коэффициенты передачи каскада делителей Уилкинсона "
         "с учётом угловых элементов и тройных соединений"],
    ),
]

# Исправления устаревших ссылок на рисунки в тексте
FIXES = [
    ("На рисунке 1.1 показаны заданные параметры подложки.",
     "На рисунке 1.1 показаны заданные в TXLine параметры подложки: "
     "относительная диэлектрическая проницаемость ε = 6, толщина "
     "h = 1 мм, тангенс угла диэлектрических потерь tg δ = 5·10⁻³, "
     "толщина меди t = 35 мкм."),
    ("рисунки 1.8–1.10", "рисунки 1.9 и 1.11"),
    ("На рисунках 1.7 и 1.10 показаны АЧХ по всем выходам.",
     "На рисунках 1.10 и 1.11 показаны АЧХ по всем выходам как исходной "
     "схемы на MLIN, так и схемы с учётом угловых элементов и "
     "тройных соединений."),
]

CONCLUSION = ("Таким образом, результаты схемотехнического моделирования в AWR "
              "Microwave Office подтверждают корректность выполненного расчёта: "
              "уровни передачи на всех пяти выходах соответствуют заданным "
              "(−9, −9, −9, −9, −3 дБ) с отклонением не более 0,2 дБ, входное "
              "согласование во всей рабочей полосе лучше −20 дБ, развязка "
              "выходов удовлетворяет требованиям задания. Полученная топология и "
              "геометрические размеры являются исходными данными для этапа "
              "электродинамического моделирования.")


# ---------------------------------------------------------------- helpers ---
def find_para(doc, key):
    for p in doc.paragraphs:
        if key in p.text:
            return p
    raise RuntimeError("Anchor not found: " + key)


def set_run_font(run, size_pt):
    run.font.name = "Times New Roman"
    run.font.size = Pt(size_pt)
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = rpr.makeelement(qn("w:rFonts"), {})
        rpr.insert(0, rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(attr), "Times New Roman")


def replace_text(p, text):
    """Полностью заменить текст абзаца, сохранив формат первого значимого run."""
    proto = None
    for r in p.runs:
        if r.text.strip():
            proto = copy.deepcopy(r._r)
            break
    for r in list(p.runs):
        r._r.getparent().remove(r._r)
    if proto is not None:
        p._p.append(proto)
        run = p.runs[-1]
        run.text = text
    else:
        run = p.add_run(text)
        set_run_font(run, 14)
    return p


def new_paragraph_after(anchor_p, doc):
    p = anchor_p.insert_paragraph_before("")  # создаёт ПЕРЕД anchor
    anchor_p._p.addnext(p._p)                 # переносим ПОСЛЕ anchor
    return p


def add_picture_par(anchor_p, doc, path, width_cm=None):
    from PIL import Image
    w_px, h_px = Image.open(path).size
    w = Cm(width_cm) if width_cm else None
    if w is None:
        w_cm = min(MAX_W_CM, MAX_H_CM * w_px / h_px)
        w = Cm(w_cm)
    p = new_paragraph_after(anchor_p, doc)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before = Pt(6)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.0
    run = p.add_run()
    run.add_picture(path, width=w)
    return p


def add_caption_par(anchor_p, doc, text):
    p = new_paragraph_after(anchor_p, doc)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(12)
    pf.line_spacing = 1.0
    run = p.add_run(text)
    set_run_font(run, 12)
    return p


# ------------------------------------------------------------------- main ---
doc = Document(DOCX)

# 1. Привязываем скриншот подложки к подписи «Рисунок 1.1» (был floating)
cap11 = find_para(doc, "Рисунок 1.1 – Параметры подложки в TXLine")
prev = cap11._p.getprevious()
if prev is not None and prev.tag == qn("w:p") and "blip" in prev.xml \
        and not "".join(prev.itertext()).strip():
    # обычный inline-переход вместо плавающего якоря
    for dr in prev.findall(".//" + qn("wp:anchor")):
        parent = dr.getparent()
        pos = list(parent).index(dr)
        inline = dr.find(qn("wp:inline"))
        if inline is not None:
            parent.remove(dr)
            parent.insert(pos, inline)
    ppr = prev.find(qn("w:pPr"))
    if ppr is not None:
        prev.remove(ppr)
    new_p = copy.deepcopy(prev)
    prev.addnext(new_p)          # картинка перед подписью
    prev.getparent().remove(prev)  # убираем прежний «пустой» абзац-носитель
    print("[ok] Рисунок 1.1 закреплён над подписью")

# 2. Заменяем плавающий скриншот TXLine (ветви) на inline + подпись 1.2
cap12 = find_para(doc, "Рисунок 1.2 – Расчёт геометрии линий")
for i, p in enumerate(doc.paragraphs):
    if "Делитель Уилкинскии на центральной частоте" in p.text and \
            "blip" in p._p.xml:
        # отделяем рисунок от текста: вырезаем drawing из абзаца
        drawings = p._p.findall(".//" + qn("w:drawing"))
        for dr in drawings:
            node = dr
            while node.getparent() is not None and node.getparent() is not p._p:
                node = node.getparent()
            if node.getparent() is p._p:
                node.getparent().remove(node)
        img_par = add_picture_par(p, doc,
                                  img("txline моделирование параметров делящих ветвей.png"))
        add_caption_par(img_par, doc,
                        "Рисунок 1.2 – Расчёт геометрии делящих ветвей "
                        "(линии 50 Ом и 70,71 Ом) в TXLine")
        print("[ok] Рисунок 1.2 заменён на inline-изображение")
        break
else:
    raise RuntimeError("Плавающий скриншот TXLine (ветви) не найден")

# 3. Вставка остальных скриншотов AWR
for key, files, captions in INSERTS:
    anchor = find_para(doc, key)
    cur = anchor
    for f, c in zip(files, captions):
        cur = add_picture_par(cur, doc, f)
        cur = add_caption_par(cur, doc, c)
    print(f"[ok] вставлено {len(files)} рис. после: {key[:50]}…")

# 4. Правки ссылок на рисунки в тексте
fixed = 0
for p in doc.paragraphs:
    t = p.text
    for old, new in FIXES:
        if old in t:
            replace_text(p, t.replace(old, new))
            fixed += 1
            break
print(f"[ok] исправлено ссылок на рисунки: {fixed}")

# 5. Вывод в пустых абзацах конца раздела 1
tail = [p for p in doc.paragraphs[-4:] if not p.text.strip()]
if tail:
    replace_text(tail[0], CONCLUSION)
    print("[ok] добавлен вывод по результатам моделирования")

doc.save(DOCX)
print("Сохранено:", DOCX)
