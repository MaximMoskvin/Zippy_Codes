#!/usr/bin/env python3
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE

# ---------- Data ----------
categories = [
    {
        "name": "Нейрокотики",
        "qa": [
            (200, "Что означает аббревиатура LLM?", "Large Language Model — большая языковая модель."),
            (400, "Как называется подстройка готовой модели на своих данных?", "Fine-tuning — дообучение."),
            (600, "Чем supervised отличается от unsupervised обучения?", "Supervised — есть размеченные ответы; unsupervised — поиск структуры без меток."),
            (800, "Что такое overfitting и один способ борьбы?", "Переобучение. Борются регуляризацией/больше данных/early stopping/dropout/кросс-валидацией."),
            (1000, "Метод ответов на основе своих документов без дообучения модели?", "RAG — Retrieval-Augmented Generation."),
        ],
    },
    {
        "name": "Git, но по‑людски",
        "qa": [
            (200, "Команда инициализации репозитория", "git init"),
            (400, "Добавить все изменения в индекс", "git add ."),
            (600, "Короткая история коммитов одной строкой", "git log --oneline"),
            (800, "Переименовать последний коммит", "git commit --amend -m \"<новое сообщение>\""),
            (1000, "Взять один конкретный коммит из другой ветки", "git cherry-pick <hash>"),
        ],
    },
    {
        "name": "Мемы и боли",
        "qa": [
            (200, "Дополните мем: It works on my ...", "...machine"),
            (400, "Как называется объяснение бага резиновой утке?", "Rubber duck debugging"),
            (600, "Что такое yak shaving?", "Увязание в мелочах вместо основной задачи"),
            (800, "Что такое bus factor?", "Число людей, чья потеря остановит проект"),
            (1000, "XKCD 936 про пароли советует?", "Длинная фраза-пароль лучше сложного короткого: correct horse battery staple"),
        ],
    },
    {
        "name": "Базовая база",
        "qa": [
            (200, "Что такое переменная?", "Именованное хранилище значения в памяти"),
            (400, "JS: чем === отличается от ==?", "=== — строгое сравнение без приведения типов; == — с приведением"),
            (600, "Массив vs словарь/объект?", "Массив — по индексам; словарь — по ключам (ассоциативное хранилище)"),
            (800, "Сложность бинарного поиска?", "O(log n)"),
            (1000, "Что такое рекурсия и базовый случай?", "Функция вызывает себя; базовый — условие остановки"),
        ],
    },
    {
        "name": "Веб на проде",
        "qa": [
            (200, "HTTP и назначение метода GET?", "Протокол веба; GET — запросить ресурс без изменений"),
            (400, "Коды 404 и 500 — это?", "404 Not Found; 500 Internal Server Error"),
            (600, "Что такое cookie?", "Небольшие данные в браузере для сессий/настроек; отправляются с запросами"),
            (800, "Что такое REST?", "Архитектурный стиль: ресурсы, методы HTTP, статусы, без состояния"),
            (1000, "За что отвечает DNS?", "Преобразует доменные имена в IP-адреса"),
        ],
    },
]

POINTS = [200, 400, 600, 800, 1000]

# ---------- Helpers ----------

def add_textbox(slide, left, top, width, height, text, font_size=24, bold=False, color=RGBColor(255,255,255), align=PP_ALIGN.CENTER):
    box = slide.shapes.add_textbox(left, top, width, height)
    p = box.text_frame
    p.clear()
    run = p.paragraphs[0].add_run()
    run.text = text
    font = run.font
    font.size = Pt(font_size)
    font.bold = bold
    font.color.rgb = color
    p.paragraphs[0].alignment = align
    return box


def add_button(slide, left, top, width, height, text, fill_rgb=(49, 91, 183), font_size=28, name=None):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    fill = shape.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(*fill_rgb)
    line = shape.line
    line.color.rgb = RGBColor(255, 255, 255)
    line.width = Pt(2)
    shape.text_frame.text = text
    tf = shape.text_frame
    tf.paragraphs[0].alignment = PP_ALIGN.CENTER
    font = tf.paragraphs[0].runs[0].font
    font.size = Pt(font_size)
    font.bold = True
    font.color.rgb = RGBColor(255, 255, 255)
    if name:
        shape.name = name
    return shape

# ---------- Build presentation ----------
prs = Presentation()
prs.core_properties.title = "Квиз: Свояк для первокурсников"

# Theme colors
bg_color = RGBColor(22, 24, 35)
cell_color = (65, 105, 225)
cat_color = (85, 85, 85)
accent_color = RGBColor(255, 170, 0)

# Slide 1: Board
slide_layout = prs.slide_layouts[6]  # blank
board = prs.slides.add_slide(slide_layout)
# background rectangle
background = board.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), prs.slide_width, prs.slide_height)
background.fill.solid()
background.fill.fore_color.rgb = bg_color
background.line.fill.background()

# Title
add_textbox(board, Inches(0.4), Inches(0.2), prs.slide_width - Inches(0.8), Inches(0.6),
            "Свояк: программирование с мемами и ИИ", font_size=36, bold=True, color=accent_color)

# Grid sizes
margin_left = Inches(0.4)
margin_top = Inches(1.1)
cat_col_w = Inches(3.0)
cell_w = (prs.slide_width - margin_left - Inches(0.4) - cat_col_w) / 5
row_h = Inches(1.1)

# Category labels column
for i, cat in enumerate(categories):
    top = margin_top + row_h * i
    shape = add_button(board, margin_left, top, cat_col_w, row_h, cat["name"], fill_rgb=(60,60,60), font_size=22)
    shape.name = f"cat_{i+1}"

# Price buttons and create Q/A slides
cell_buttons = []

# Pre-create a list to hold created slides for linking
question_slides = []
answer_slides = []

for col, cat in enumerate(categories):
    for row, (points, question, answer) in enumerate(cat["qa"]):
        # Create question slide
        q = prs.slides.add_slide(slide_layout)
        # background
        bg = q.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), prs.slide_width, prs.slide_height)
        bg.fill.solid(); bg.fill.fore_color.rgb = bg_color
        bg.line.fill.background()
        add_textbox(q, Inches(0.6), Inches(0.3), prs.slide_width - Inches(1.2), Inches(0.6),
                    f"{cat['name']} — {points}", font_size=34, bold=True, color=accent_color)
        add_textbox(q, Inches(0.8), Inches(1.2), prs.slide_width - Inches(1.6), prs.slide_height - Inches(2.6),
                    question, font_size=30, bold=False, color=RGBColor(255,255,255), align=PP_ALIGN.LEFT)
        # Answer button
        ans_btn = add_button(q, Inches(5.5), prs.slide_height - Inches(1.4), Inches(3.2), Inches(0.8), "Показать ответ →", fill_rgb=(30,144,255), font_size=24)

        # Create answer slide
        a = prs.slides.add_slide(slide_layout)
        bg2 = a.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), prs.slide_width, prs.slide_height)
        bg2.fill.solid(); bg2.fill.fore_color.rgb = bg_color
        bg2.line.fill.background()
        add_textbox(a, Inches(0.6), Inches(0.3), prs.slide_width - Inches(1.2), Inches(0.6),
                    f"Ответ — {cat['name']} {points}", font_size=34, bold=True, color=accent_color)
        add_textbox(a, Inches(0.8), Inches(1.2), prs.slide_width - Inches(1.6), prs.slide_height - Inches(2.6),
                    answer, font_size=32, bold=False, color=RGBColor(200,255,200), align=PP_ALIGN.LEFT)
        back_btn = add_button(a, Inches(0.8), prs.slide_height - Inches(1.4), Inches(3.4), Inches(0.8), "← Назад к доске", fill_rgb=(46,139,87), font_size=24)
        back_btn.click_action.target_slide = board

        # Link Q->A
        ans_btn.click_action.target_slide = a

        # Add a button to board
        left = margin_left + cat_col_w + cell_w * col
        top = margin_top + row_h * row
        btn_name = f"cell_{col+1}_{row+1}"
        btn = add_button(board, left + Inches(0.05), top + Inches(0.05), cell_w - Inches(0.1), row_h - Inches(0.1), str(points), fill_rgb=cell_color, font_size=28, name=btn_name)
        btn.click_action.target_slide = q

        cell_buttons.append(btn)
        question_slides.append(q)
        answer_slides.append(a)

# Legend/instructions on board
legend_text = (
    "Клик по цене → вопрос → ответ → назад к доске.\n"
    "Как помечать отыгранные: в режиме показа нажмите Ctrl+P (Pen) и зачеркните/закрасьте ячейку."
)
add_textbox(board, Inches(0.4), prs.slide_height - Inches(1.2), prs.slide_width - Inches(0.8), Inches(0.9), legend_text, font_size=16, color=RGBColor(220,220,220), align=PP_ALIGN.LEFT)

prs.save("quiz_swoyak_students.pptx")
print("Generated quiz_swoyak_students.pptx with", len(question_slides), "questions.")
