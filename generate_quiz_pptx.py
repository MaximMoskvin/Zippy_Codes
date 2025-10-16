import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from pptx.oxml.xmlchemy import OxmlElement
from pptx.oxml.ns import qn
from pptx.opc.constants import RELATIONSHIP_TYPE as RT

# -----------------------------
# Data: 5 categories x 5 values
# -----------------------------
CATEGORIES = [
    (
        "Айтишные мемы",
        [
            (200, "Как называется баг, который исчезает, когда начинаешь его показывать?", "Гейзенбаг (Heisenbug)"),
            (400, "Как называют код, который работает, но страшно трогать?", "Legacy / костыльный код"),
            (600, "Фраза про баги: 'Это не баг, это ...'", "...фича!"),
            (800, "Слово для 'быстро починил без глубокого анализа'", "Хотфикс (hotfix)"),
            (1000, "'Сломалось только у заказчика' — как это часто называют?", "Работает у меня / works on my machine"),
        ],
    ),
    (
        "ИИ и будущее",
        [
            (200, "Как расшифровывается GPT в ChatGPT?", "Generative Pre-trained Transformer"),
            (400, "Что делает 'обучение с подкреплением' (RL)?", "Обучает агента действовать, максимизируя вознаграждение"),
            (600, "Как называется процесс удаления персональных данных из датасета?", "Анонимизация / деперсонализация"),
            (800, "Модель, которая создает изображения по тексту?", "Диффузионная модель (например, Stable Diffusion)"),
            (1000, "Термин для 'галлюцинаций' моделей ИИ?", "Конфабуляция / Hallucination"),
        ],
    ),
    (
        "История IT",
        [
            (200, "Кто создал первый веб-браузер и WWW?", "Тим Бернерс-Ли"),
            (400, "Язык, на котором писали Unix?", "C"),
            (600, "Как называлась первая версия ОС от Microsoft для ПК?", "MS-DOS"),
            (800, "Имя первой программистки в истории?", "Ада Лавлейс"),
            (1000, "Год появления языка Java (релиз 1.0)?", "1996"),
        ],
    ),
    (
        "Базовые понятия",
        [
            (200, "Что означает 'HTTP'?", "HyperText Transfer Protocol"),
            (400, "Операция Git для фиксации изменений?", "commit"),
            (600, "Структура данных 'первым пришёл — последним вышел'?", "Стек (LIFO)"),
            (800, "Сложность бинарного поиска по времени?", "O(log n)"),
            (1000, "Протокол для безопасного шифрованного доступа к серверу?", "SSH"),
        ],
    ),
    (
        "Код и логика",
        [
            (200, "В Python: что выведет print(2 * '3')?", "33"),
            (400, "Как называется ошибка, когда цикл никогда не заканчивается?", "Бесконечный цикл"),
            (600, "Что хранит переменная 'i' в цикле for i in range(3)?", "Значения 0, 1, 2 по очереди"),
            (800, "Как называют функцию, вызывающую саму себя?", "Рекурсивная функция"),
            (1000, "Минимум каких двух структур достаточно для Тьюринг-полноты?", "Условие и цикл/память (ветвление и повторение)"),
        ],
    ),
]

TITLE = "Квиз для первокурсников — IT/Программирование"
SUBTITLE = "Формат как 'Свояк': где-то посмеяться, где-то подумать"
OUTPUT = os.path.join("/workspace", "quiz_freshmen_it_2025.pptx")

# -----------------------------
# Helpers for layout and links
# -----------------------------

def add_internal_hyperlink(run, target_slide):
    """Attach an internal slide hyperlink to a text run."""
    r_id = run.part.relate_to(target_slide.part, RT.SLIDE)
    hlink_click = OxmlElement("a:hlinkClick")
    hlink_click.set(qn("r:id"), r_id)
    run._r.append(hlink_click)


def create_prs():
    prs = Presentation()
    # Title slide
    title_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(title_layout)
    slide.shapes.title.text = TITLE
    slide.placeholders[1].text = SUBTITLE + "\nСтарт: нажмите 'Перейти к табло'"

    # Button to jump to board will be added once board exists
    return prs


def add_board_slide(prs):
    blank = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank)

    # Header
    left = Inches(0.3)
    top = Inches(0.2)
    width = Inches(12.7)
    height = Inches(0.7)
    hdr = slide.shapes.add_textbox(left, top, width, height)
    hdr_tf = hdr.text_frame
    hdr_tf.clear()
    p = hdr_tf.paragraphs[0]
    run = p.add_run()
    run.text = "Табло"
    p.alignment = PP_ALIGN.CENTER
    run.font.size = Pt(36)
    run.font.bold = True
    run.font.color.rgb = RGBColor(255, 255, 255)
    hdr.fill.solid()
    hdr.fill.fore_color.rgb = RGBColor(60, 60, 90)

    # Grid params
    cols = len(CATEGORIES)
    rows = 5
    margin_left = Inches(0.3)
    margin_top = Inches(1.2)
    cell_w = Inches(2.4)
    cell_h = Inches(1.1)
    gap = Inches(0.08)

    # Category headers
    cat_shapes = []
    for c, (cat_name, _) in enumerate(CATEGORIES):
        x = margin_left + c * (cell_w + gap)
        y = margin_top
        box = slide.shapes.add_textbox(x, y, cell_w, cell_h)
        tf = box.text_frame
        tf.clear()
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = cat_name
        r.font.size = Pt(18)
        r.font.bold = True
        r.font.color.rgb = RGBColor(255, 255, 255)
        box.fill.solid()
        box.fill.fore_color.rgb = RGBColor(90, 70, 150)
        cat_shapes.append(box)

    # Value tiles (placeholders, links will be attached later)
    tile_shapes = []
    for r in range(rows):
        row_shapes = []
        for c in range(cols):
            x = margin_left + c * (cell_w + gap)
            y = margin_top + (r + 1) * (cell_h + gap)
            box = slide.shapes.add_textbox(x, y, cell_w, cell_h)
            tf = box.text_frame
            tf.clear()
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            run = p.add_run()
            value = CATEGORIES[c][1][r][0]
            run.text = str(value)
            run.font.size = Pt(28)
            run.font.bold = True
            run.font.color.rgb = RGBColor(255, 215, 0)
            box.fill.solid()
            box.fill.fore_color.rgb = RGBColor(20, 50, 120)
            row_shapes.append((box, run))
        tile_shapes.append(row_shapes)

    return slide, tile_shapes


def add_question_slide(prs, category, value, question_text):
    blank = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank)

    # Title
    title = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(12.5), Inches(0.8))
    tf = title.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = f"{category} — {value}"
    r.font.size = Pt(28)
    r.font.bold = True
    title.fill.solid()
    title.fill.fore_color.rgb = RGBColor(60, 60, 90)

    # Question
    qbox = slide.shapes.add_textbox(Inches(0.8), Inches(1.5), Inches(11.5), Inches(3.5))
    qtf = qbox.text_frame
    qtf.word_wrap = True
    qtf.clear()
    p2 = qtf.paragraphs[0]
    p2.alignment = PP_ALIGN.CENTER
    r2 = p2.add_run()
    r2.text = question_text
    r2.font.size = Pt(30)

    # Button to answer (link later)
    btn = slide.shapes.add_textbox(Inches(4.5), Inches(5.3), Inches(4), Inches(0.9))
    btf = btn.text_frame
    btf.clear()
    bp = btf.paragraphs[0]
    bp.alignment = PP_ALIGN.CENTER
    br = bp.add_run()
    br.text = "Показать ответ"
    br.font.size = Pt(20)
    br.font.bold = True
    btn.fill.solid()
    btn.fill.fore_color.rgb = RGBColor(0, 140, 100)

    return slide, br


def add_answer_slide(prs, category, value, answer_text):
    blank = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank)

    # Title
    title = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(12.5), Inches(0.8))
    tf = title.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = f"{category} — {value}: ответ"
    r.font.size = Pt(28)
    r.font.bold = True
    title.fill.solid()
    title.fill.fore_color.rgb = RGBColor(60, 60, 90)

    # Answer
    abox = slide.shapes.add_textbox(Inches(0.8), Inches(1.8), Inches(11.5), Inches(3.5))
    atf = abox.text_frame
    atf.word_wrap = True
    atf.clear()
    p2 = atf.paragraphs[0]
    p2.alignment = PP_ALIGN.CENTER
    r2 = p2.add_run()
    r2.text = answer_text
    r2.font.size = Pt(36)
    r2.font.bold = True
    r2.font.color.rgb = RGBColor(255, 255, 255)
    abox.fill.solid()
    abox.fill.fore_color.rgb = RGBColor(120, 30, 30)

    # Back to board (link later)
    btn = slide.shapes.add_textbox(Inches(4.5), Inches(5.3), Inches(4), Inches(0.9))
    btf = btn.text_frame
    btf.clear()
    bp = btf.paragraphs[0]
    bp.alignment = PP_ALIGN.CENTER
    br = bp.add_run()
    br.text = "Назад к табло"
    br.font.size = Pt(20)
    br.font.bold = True
    btn.fill.solid()
    btn.fill.fore_color.rgb = RGBColor(0, 110, 180)

    return slide, br


def build():
    prs = create_prs()

    # Board slide first so we can link 'Back' buttons later
    board_slide, board_tiles = add_board_slide(prs)

    # Prepare storage for links
    q_slides = []
    a_slides = []

    for c_index, (cat_name, q_list) in enumerate(CATEGORIES):
        col_q = []
        col_a = []
        for r_index, (value, q_text, a_text) in enumerate(q_list):
            q_slide, q_btn_run = add_question_slide(prs, cat_name, value, q_text)
            a_slide, a_btn_run = add_answer_slide(prs, cat_name, value, a_text)
            # Link Q -> A will be set now
            add_internal_hyperlink(q_btn_run, a_slide)
            col_q.append((q_slide, q_btn_run))
            col_a.append((a_slide, a_btn_run))
        q_slides.append(col_q)
        a_slides.append(col_a)

    # Link board tiles to question slides, and answers back to board
    for c_index in range(len(CATEGORIES)):
        for r_index in range(5):
            q_slide, _ = q_slides[c_index][r_index]
            a_slide, a_btn_run = a_slides[c_index][r_index]

            tile_shape, tile_run = board_tiles[r_index][c_index]
            add_internal_hyperlink(tile_run, q_slide)
            add_internal_hyperlink(a_btn_run, board_slide)

    # Add button from title to board
    title_slide = prs.slides[0]
    btn = title_slide.shapes.add_textbox(Inches(4.5), Inches(4.5), Inches(4), Inches(0.9))
    tf = btn.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = "Перейти к табло"
    r.font.size = Pt(20)
    r.font.bold = True
    btn.fill.solid()
    btn.fill.fore_color.rgb = RGBColor(0, 110, 180)
    add_internal_hyperlink(r, board_slide)

    prs.save(OUTPUT)
    return OUTPUT


if __name__ == "__main__":
    out = build()
    print(out)
