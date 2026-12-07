from pathlib import Path

from PIL import Image
import qrcode
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.styles import ParagraphStyle
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas
from reportlab.platypus import Paragraph


ROOT = Path(__file__).resolve().parent
ASSETS = ROOT / "presentation-assets"
OUT_PPTX = ROOT / "Currency_Converter_Presentation.pptx"
OUT_PDF = ROOT / "Currency_Converter_Presentation.pdf"
LOGO = ASSETS / "ala-too-logo.png"
APP_SCREENSHOT = ASSETS / "app-preview-current.png"
FIGMA_SCREENSHOT = ASSETS / "figma-board.png"
FIGMA_QR = ASSETS / "figma-design-qr.png"

STUDENT = "Arsen Nurel"
STUDENT_RU = "Арсен Нурэль"
GROUP = "CSC 25 A"
PROJECT = "Currency Converter with API Integration"
FIGMA_URL = (
    "https://www.figma.com/design/enClz9oYhv8setShc4rDNy/"
    "Currency-Converter--Community/?node-id=0-1&t=VN7JViFq8UNVXMVu-0"
)
LIVE_WEBSITE_URL = None
REPOSITORY_URL = None
API_URL = "https://open.er-api.com/v6/latest/INR"

SLIDE_W, SLIDE_H = 13.333, 7.5
BG = "111821"
PANEL = "1B2631"
PANEL_ALT = "222F3B"
WHITE = "F3F1ED"
MUTED = "A8B1B9"
PURPLE = "9B61B6"
GOLD = "E6DC9E"
LINE = "394550"
FONT = "Arial"
CODE_FONT = "Consolas"


def rgb(hex_color):
    value = hex_color.lstrip("#")
    return RGBColor(int(value[:2], 16), int(value[2:4], 16), int(value[4:6], 16))


def add_box(slide, x, y, width, height, fill, rounded=True, line=None):
    kind = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(
        kind, Inches(x), Inches(y), Inches(width), Inches(height)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb(fill)
    shape.line.color.rgb = rgb(line or fill)
    return shape


def add_text(
    slide,
    text,
    x,
    y,
    width,
    height,
    size=12,
    color=WHITE,
    bold=False,
    font=FONT,
    align=PP_ALIGN.LEFT,
    valign=MSO_ANCHOR.TOP,
):
    shape = slide.shapes.add_textbox(
        Inches(x), Inches(y), Inches(width), Inches(height)
    )
    frame = shape.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.margin_left = Inches(0.02)
    frame.margin_right = Inches(0.02)
    frame.margin_top = Inches(0.01)
    frame.margin_bottom = Inches(0.01)
    frame.vertical_anchor = valign
    paragraph = frame.paragraphs[0]
    paragraph.alignment = align
    paragraph.space_before = Pt(0)
    paragraph.space_after = Pt(0)
    run = paragraph.add_run()
    run.text = text
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = rgb(color)
    return shape


def add_picture(slide, path, x, y, max_width, max_height):
    with Image.open(path) as image:
        image_width, image_height = image.size
    scale = min(max_width / image_width, max_height / image_height)
    width, height = image_width * scale, image_height * scale
    return slide.shapes.add_picture(
        str(path),
        Inches(x + (max_width - width) / 2),
        Inches(y + (max_height - height) / 2),
        width=Inches(width),
        height=Inches(height),
    )


def add_footer(slide, page, section):
    add_text(slide, section.upper(), 0.62, 7.08, 10.8, 0.18, 8, MUTED, True)
    add_text(slide, f"{page:02d} / 07", 11.85, 7.04, 0.85, 0.23, 9, MUTED, align=PP_ALIGN.RIGHT)


def new_slide(prs, page, section, title, subtitle):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = rgb(BG)
    add_text(slide, f"{page:02d}", 0.62, 0.42, 0.45, 0.28, 12, PURPLE, True)
    add_text(slide, title, 1.15, 0.36, 11.5, 0.43, 23, WHITE, True)
    add_text(slide, subtitle, 1.17, 0.86, 11.4, 0.3, 10, MUTED)
    add_footer(slide, page, section)
    return slide


def pptx_background(slide):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = rgb(BG)


def build_pptx():
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)

    # 1. Title
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    pptx_background(slide)
    add_box(slide, 0, 0, 0.11, SLIDE_H, PURPLE, False)
    add_text(slide, "ALA-TOO UNIVERSITY  ·  STUDENT PROJECT", 0.78, 0.72, 7.4, 0.3, 10, MUTED, True)
    add_picture(slide, LOGO, 10.7, 0.56, 1.2, 1.2)
    add_text(slide, PROJECT, 0.78, 1.85, 8.6, 1.35, 29, WHITE, True)
    add_text(slide, "Конвертер валют с подключением API", 0.82, 3.42, 8.8, 0.4, 18, MUTED)
    add_box(slide, 0.82, 4.12, 7.25, 0.025, PURPLE, False)
    add_text(slide, "Student / Студент", 0.82, 4.47, 2.5, 0.24, 10, MUTED)
    add_text(slide, f"{STUDENT}  /  {STUDENT_RU}", 0.82, 4.78, 4.5, 0.38, 16, WHITE, True)
    add_text(slide, "Group / Группа", 5.0, 4.47, 2.2, 0.24, 10, MUTED)
    add_text(slide, GROUP, 5.0, 4.78, 2.4, 0.38, 16, WHITE, True)
    add_box(slide, 8.45, 4.08, 4.05, 1.5, PANEL, True)
    add_text(slide, "₹  →  $", 8.85, 4.3, 3.2, 0.65, 34, GOLD, True, align=PP_ALIGN.CENTER)
    add_text(slide, "One amount, two currencies.", 8.75, 5.02, 3.45, 0.26, 11, WHITE, align=PP_ALIGN.CENTER)
    add_text(slide, "Project presentation  /  Защита проекта", 0.82, 6.72, 8.7, 0.22, 10, MUTED)
    add_text(slide, "01 / 07", 11.85, 7.04, 0.85, 0.23, 9, MUTED, align=PP_ALIGN.RIGHT)

    # 2. Overview
    slide = new_slide(prs, 2, "Presentation map", "Overview / Содержание", "A short guide to all seven sections.")
    sections = [
        ("01", "Title", "Project and student"),
        ("02", "Overview", "Presentation map"),
        ("03", "Project description", "Idea, need and goals"),
        ("04", "Project design", "Screens, colors and UI"),
        ("05", "Development", "Code, API and data flow"),
        ("06", "Server & deployment", "Hosting and sources"),
        ("07", "Live website", "Website QR / link"),
    ]
    for index, (number, title, description) in enumerate(sections):
        y = 1.42 + index * 0.72
        add_box(slide, 0.72, y, 11.88, 0.58, PANEL if index % 2 == 0 else BG, True, PANEL)
        add_text(slide, number, 0.95, y + 0.16, 0.46, 0.2, 11, PURPLE, True)
        add_text(slide, title, 1.65, y + 0.12, 3.2, 0.28, 14, WHITE, True)
        add_text(slide, description, 5.1, y + 0.16, 6.7, 0.22, 11, MUTED)

    # 3. Description
    slide = new_slide(
        prs, 3, "Project description", "Project description / Описание проекта",
        "A web app that converts an entered amount using a current exchange-rate API."
    )
    cards = [
        ("IDEA / ИДЕЯ", "Choose two currencies and convert an amount.", "Выбрать две валюты и пересчитать сумму."),
        ("WHY IT MATTERS / ЗАЧЕМ", "Rates change. A quick conversion is useful for everyday comparisons.", "Курсы меняются. Быстрый пересчёт помогает сравнить суммы."),
        ("GOAL / ЦЕЛЬ", "Build a responsive converter and practise JavaScript, Fetch and JSON.", "Создать адаптивный конвертер и практиковать JavaScript, Fetch и JSON."),
    ]
    for index, (heading, english, russian) in enumerate(cards):
        x = 0.72 + index * 4.03
        add_box(slide, x, 1.52, 3.78, 2.3, PANEL, True)
        add_text(slide, heading, x + 0.22, 1.78, 3.3, 0.27, 9, PURPLE, True)
        add_text(slide, english, x + 0.22, 2.22, 3.3, 0.68, 13, WHITE, True)
        add_text(slide, russian, x + 0.22, 3.05, 3.3, 0.57, 9, MUTED)
    add_text(slide, "KEYWORDS / КЛЮЧЕВЫЕ СЛОВА", 0.76, 4.17, 4.5, 0.22, 10, MUTED, True)
    keyword_x = 0.76
    for label, width in [("HTML", 0.9), ("CSS", 0.8), ("JavaScript", 1.38), ("Fetch API", 1.2), ("JSON", 0.95), ("localStorage", 1.55)]:
        add_box(slide, keyword_x, 4.52, width, 0.34, PANEL_ALT, True)
        add_text(slide, label, keyword_x + 0.06, 4.575, width - 0.12, 0.19, 9, WHITE, align=PP_ALIGN.CENTER)
        keyword_x += width + 0.15
    add_box(slide, 0.72, 5.23, 11.88, 1.08, PANEL_ALT, True)
    add_text(slide, "RELEVANCE / АКТУАЛЬНОСТЬ", 0.98, 5.48, 2.5, 0.24, 9, PURPLE, True)
    add_text(slide, "Shows how a public API can turn live data into a useful result.", 3.55, 5.4, 8.65, 0.28, 12, WHITE, True)
    add_text(slide, "Показывает, как получить данные из API и применить их на практике.", 3.55, 5.82, 8.65, 0.23, 9, MUTED)

    # 4. Design and real screenshots
    slide = new_slide(
        prs, 4, "Project design", "Project design / Дизайн проекта",
        "The current app and the supplied Figma board show the converter layout."
    )
    add_box(slide, 0.65, 1.32, 5.8, 3.12, PANEL, True)
    add_picture(slide, APP_SCREENSHOT, 0.82, 1.48, 5.46, 2.64)
    add_text(slide, "APP SCREENSHOT · API ERROR STATE / СНИМОК С ОШИБКОЙ API", 0.83, 4.18, 5.3, 0.18, 8, MUTED, True)
    add_box(slide, 6.63, 1.32, 6.0, 3.12, PANEL, True)
    add_picture(slide, FIGMA_SCREENSHOT, 6.8, 1.49, 5.66, 2.62)
    add_text(slide, "FIGMA BOARD / МАКЕТ", 6.82, 4.18, 5.4, 0.18, 8, MUTED, True)
    add_box(slide, 0.72, 4.75, 6.15, 1.32, PANEL_ALT, True)
    add_text(slide, "UI LOGIC / ЛОГИКА", 0.98, 4.98, 2.1, 0.22, 9, PURPLE, True)
    add_text(slide, "Amount → FROM / TO → swap → exchange result", 0.98, 5.32, 5.6, 0.24, 11, WHITE, True)
    add_text(slide, "Сумма → выбор валют → обмен → результат", 0.98, 5.7, 5.6, 0.2, 9, MUTED)
    add_box(slide, 7.08, 4.75, 2.28, 1.32, PANEL_ALT, True)
    add_picture(slide, FIGMA_QR, 7.69, 4.84, 0.92, 0.92)
    add_text(slide, "FIGMA QR", 7.35, 5.82, 1.75, 0.16, 8, WHITE, True, align=PP_ALIGN.CENTER)
    add_box(slide, 9.55, 4.75, 3.08, 1.32, PANEL_ALT, True)
    add_text(slide, "COLORS / ЦВЕТА", 9.8, 4.98, 2.55, 0.2, 9, PURPLE, True)
    for index, (name, color) in enumerate([("Purple", "3D005B"), ("Gold", "E6DC9E"), ("White", "FFFFFF")]):
        x = 9.82 + index * 0.91
        add_box(slide, x, 5.32, 0.25, 0.25, color, True)
        add_text(slide, name, x + 0.31, 5.36, 0.57, 0.16, 7, WHITE)
    add_text(slide, "Figma URL was supplied; access returned 404 during link check.", 0.78, 6.45, 11.8, 0.2, 8, MUTED)

    # 5. Development
    slide = new_slide(
        prs, 5, "Development stages", "Development / Разработка",
        "HTML, CSS and JavaScript. No build system or API key is required."
    )
    add_box(slide, 0.68, 1.38, 6.0, 4.22, PANEL, True)
    add_text(slide, "REAL CODE / ФРАГМЕНТ ИЗ script.js", 0.96, 1.64, 5.35, 0.22, 9, PURPLE, True)
    code = (
        "const res = await fetch(\n"
        "  `https://open.er-api.com/v6/latest/${from}`\n"
        ");\n"
        "const data = await res.json();\n"
        "const total = amount * rate;"
    )
    add_text(slide, code, 0.98, 2.08, 5.38, 2.5, 11, WHITE, font=CODE_FONT)
    add_text(slide, "Request base currency → read JSON → multiply amount by rate.", 0.98, 4.95, 5.35, 0.42, 10, MUTED)
    add_box(slide, 6.92, 1.38, 5.7, 2.28, PANEL, True)
    add_text(slide, "TECHNOLOGIES / ТЕХНОЛОГИИ", 7.2, 1.63, 5.1, 0.22, 9, PURPLE, True)
    add_text(slide, "HTML5 · CSS3 · JavaScript · Fetch API", 7.2, 2.03, 5.1, 0.34, 13, WHITE, True)
    add_text(slide, "JSON · async/await · DOM · localStorage", 7.2, 2.53, 5.1, 0.28, 10, MUTED)
    add_text(slide, "API: GET /v6/latest/{FROM}; response includes rates.", 7.2, 3.04, 5.1, 0.32, 9, WHITE)
    add_box(slide, 6.92, 3.92, 5.7, 1.68, PANEL_ALT, True)
    add_text(slide, "APP FLOW / СТРУКТУРА", 7.2, 4.16, 5.1, 0.2, 9, PURPLE, True)
    flow = [("index.html", 7.18), ("script.js", 8.57), ("Exchange API", 9.96), ("result", 11.35)]
    for label, x in flow:
        width = 1.22 if label != "Exchange API" else 1.25
        add_box(slide, x, 4.62, width, 0.42, PANEL, True, LINE)
        add_text(slide, label, x + 0.03, 4.74, width - 0.06, 0.18, 8, WHITE, align=PP_ALIGN.CENTER)
    add_text(slide, "Validation, error messages and saved rates support the user when requests fail.", 0.78, 6.1, 11.5, 0.3, 10, WHITE)
    add_text(slide, "Проверка суммы, обработка ошибок и сохранённый курс помогают при сбое API.", 0.78, 6.48, 11.5, 0.23, 9, MUTED)

    # 6. Server, deployment, sources
    slide = new_slide(
        prs, 6, "Server and deployment", "Server & deployment / Сервер и запуск",
        "This is a static front end. There is no custom server or database."
    )
    items = [
        ("SERVER / СЕРВЕР", "The page runs in a browser. VS Code Live Server is optional for local development.", "Страница работает в браузере. Live Server — необязательный инструмент для локального запуска."),
        ("EXCHANGE API / API", "Open ER API returns rates as JSON. It uses a public endpoint and needs no API key.", "Open ER API возвращает JSON с курсами. Публичный endpoint не требует ключа."),
        ("DEPLOYMENT / ПУБЛИКАЦИЯ", "No live website URL or hosting setup is included in the project folder.", "Адрес сайта и конфигурация хостинга в папке проекта отсутствуют."),
    ]
    for index, (heading, english, russian) in enumerate(items):
        x = 0.72 + index * 4.03
        add_box(slide, x, 1.55, 3.78, 2.47, PANEL, True)
        add_text(slide, heading, x + 0.22, 1.83, 3.3, 0.24, 9, PURPLE, True)
        add_text(slide, english, x + 0.22, 2.25, 3.3, 0.75, 11, WHITE, True)
        add_text(slide, russian, x + 0.22, 3.1, 3.3, 0.66, 8, MUTED)
    add_box(slide, 0.72, 4.42, 11.88, 1.63, PANEL_ALT, True)
    add_text(slide, "SOURCES & ACCESS / ИСТОЧНИКИ И ДОСТУП", 0.98, 4.67, 5.5, 0.22, 9, PURPLE, True)
    api_source = add_text(slide, f"API example: {API_URL}  ·  No API key  ·  No custom back end", 0.98, 5.05, 10.9, 0.24, 9, WHITE)
    api_source.text_frame.paragraphs[0].runs[0].hyperlink.address = API_URL
    add_text(slide, "README repository link returned 404. Public source link not confirmed.", 0.98, 5.45, 10.9, 0.22, 9, MUTED)
    add_text(slide, "Ссылка GitHub из README вернула 404. Публичный репозиторий не подтверждён.", 0.98, 5.79, 10.9, 0.2, 8, MUTED)

    # 7. Website QR
    subtitle = "Scan the QR code to open the live website." if LIVE_WEBSITE_URL else "No live website URL was supplied."
    slide = new_slide(prs, 7, "Live website", "Live website / Сайт проекта", subtitle)
    add_text(slide, PROJECT, 1.15, 1.55, 11.0, 0.62, 23, WHITE, True, align=PP_ALIGN.CENTER)
    add_box(slide, 4.92, 2.35, 3.5, 3.5, PANEL, True, LINE)
    if LIVE_WEBSITE_URL:
        website_qr = qrcode.make(LIVE_WEBSITE_URL)
        website_qr.save(ASSETS / "live-website-qr.png")
        add_picture(slide, ASSETS / "live-website-qr.png", 5.26, 2.68, 2.82, 2.82)
        add_text(slide, LIVE_WEBSITE_URL, 1.8, 6.18, 9.7, 0.45, 10, WHITE, align=PP_ALIGN.CENTER)
    else:
        add_box(slide, 5.26, 2.68, 2.82, 2.82, BG, False, LINE)
        add_text(slide, "WEBSITE QR", 5.58, 3.55, 2.18, 0.34, 14, MUTED, True, align=PP_ALIGN.CENTER)
        add_text(slide, "PLACEHOLDER", 5.58, 4.02, 2.18, 0.25, 10, PURPLE, True, align=PP_ALIGN.CENTER)
        add_text(slide, "Add a deployed website URL to build_currency_presentation.py and regenerate.", 1.8, 6.18, 9.7, 0.45, 10, WHITE, align=PP_ALIGN.CENTER)
    add_text(slide, "Публичный адрес сайта не предоставлен — QR-код появится после публикации.", 1.8, 6.63, 9.7, 0.22, 9, MUTED, align=PP_ALIGN.CENTER)
    add_footer(slide, 7, "Live website")

    prs.save(OUT_PPTX)


def pdf_hex(value):
    return colors.HexColor("#" + value)


def pdf_background(pdf):
    pdf.setFillColor(pdf_hex(BG))
    pdf.rect(0, 0, SLIDE_W * 72, SLIDE_H * 72, fill=1, stroke=0)


def pdf_box(pdf, x, y, width, height, fill, rounded=True, stroke=None):
    pdf.setFillColor(pdf_hex(fill))
    pdf.setStrokeColor(pdf_hex(stroke or fill))
    px, py = x * 72, SLIDE_H * 72 - (y + height) * 72
    if rounded:
        pdf.roundRect(px, py, width * 72, height * 72, 0.12 * 72, fill=1, stroke=1)
    else:
        pdf.rect(px, py, width * 72, height * 72, fill=1, stroke=1)


def pdf_text(
    pdf,
    text,
    x,
    y,
    width,
    height,
    size=12,
    color=WHITE,
    bold=False,
    align=TA_LEFT,
    font=None,
    leading=None,
):
    font_name = font or ("DeckArial-Bold" if bold else "DeckArial")
    style = ParagraphStyle(
        name="slide",
        fontName=font_name,
        fontSize=size,
        leading=leading or size * 1.25,
        textColor=pdf_hex(color),
        alignment=align,
        spaceAfter=0,
        spaceBefore=0,
        splitLongWords=0,
    )
    paragraph = Paragraph(text.replace("\n", "<br/>"), style)
    _, text_height = paragraph.wrap(width * 72, height * 72)
    paragraph.drawOn(pdf, x * 72, SLIDE_H * 72 - y * 72 - text_height)


def pdf_picture(pdf, path, x, y, max_width, max_height):
    with Image.open(path) as image:
        image_width, image_height = image.size
    scale = min(max_width * 72 / image_width, max_height * 72 / image_height)
    width, height = image_width * scale, image_height * scale
    pdf.drawImage(
        str(path),
        x * 72 + (max_width * 72 - width) / 2,
        SLIDE_H * 72 - (y * 72 + (max_height * 72 + height) / 2),
        width=width,
        height=height,
        preserveAspectRatio=True,
        mask="auto",
    )


def pdf_footer(pdf, page, section):
    pdf_text(pdf, section.upper(), 0.62, 7.08, 10.8, 0.18, 8, MUTED, True)
    pdf_text(pdf, f"{page:02d} / 07", 11.85, 7.04, 0.85, 0.23, 9, MUTED)


def pdf_header(pdf, page, section, title, subtitle):
    pdf_text(pdf, f"{page:02d}", 0.62, 0.42, 0.45, 0.28, 12, PURPLE, True)
    pdf_text(pdf, title, 1.15, 0.36, 11.5, 0.43, 23, WHITE, True)
    pdf_text(pdf, subtitle, 1.17, 0.86, 11.4, 0.3, 10, MUTED)
    pdf_footer(pdf, page, section)


def register_pdf_fonts():
    pdfmetrics.registerFont(TTFont("DeckArial", r"C:\Windows\Fonts\arial.ttf"))
    pdfmetrics.registerFont(TTFont("DeckArial-Bold", r"C:\Windows\Fonts\arialbd.ttf"))
    pdfmetrics.registerFont(TTFont("DeckCode", r"C:\Windows\Fonts\consola.ttf"))


def build_pdf():
    register_pdf_fonts()
    pdf = canvas.Canvas(
        str(OUT_PDF),
        pagesize=(SLIDE_W * 72, SLIDE_H * 72),
        pageCompression=1,
    )
    pdf.setTitle(PROJECT)
    pdf.setAuthor(STUDENT)

    # 1. Title
    pdf_background(pdf)
    pdf.setFillColor(pdf_hex(PURPLE))
    pdf.rect(0, 0, 0.11 * 72, SLIDE_H * 72, fill=1, stroke=0)
    pdf_text(pdf, "ALA-TOO UNIVERSITY  ·  STUDENT PROJECT", 0.78, 0.72, 7.4, 0.3, 10, MUTED, True)
    pdf_picture(pdf, LOGO, 10.7, 0.56, 1.2, 1.2)
    pdf_text(pdf, PROJECT, 0.78, 1.85, 8.6, 1.35, 29, WHITE, True, leading=36)
    pdf_text(pdf, "Конвертер валют с подключением API", 0.82, 3.42, 8.8, 0.4, 18, MUTED)
    pdf_box(pdf, 0.82, 4.12, 7.25, 0.025, PURPLE, False)
    pdf_text(pdf, "Student / Студент", 0.82, 4.47, 2.5, 0.24, 10, MUTED)
    pdf_text(pdf, f"{STUDENT}  /  {STUDENT_RU}", 0.82, 4.78, 4.5, 0.38, 16, WHITE, True)
    pdf_text(pdf, "Group / Группа", 5.0, 4.47, 2.2, 0.24, 10, MUTED)
    pdf_text(pdf, GROUP, 5.0, 4.78, 2.4, 0.38, 16, WHITE, True)
    pdf_box(pdf, 8.45, 4.08, 4.05, 1.5, PANEL)
    pdf_text(pdf, "₹  →  $", 8.85, 4.3, 3.2, 0.65, 34, GOLD, True, align=TA_CENTER)
    pdf_text(pdf, "One amount, two currencies.", 8.75, 5.02, 3.45, 0.26, 11, WHITE, align=TA_CENTER)
    pdf_text(pdf, "Project presentation  /  Защита проекта", 0.82, 6.72, 8.7, 0.22, 10, MUTED)
    pdf_text(pdf, "01 / 07", 11.85, 7.04, 0.85, 0.23, 9, MUTED)
    pdf.showPage()

    # 2. Overview
    pdf_background(pdf)
    pdf_header(pdf, 2, "Presentation map", "Overview / Содержание", "A short guide to all seven sections.")
    for index, (number, title, description) in enumerate([
        ("01", "Title", "Project and student"),
        ("02", "Overview", "Presentation map"),
        ("03", "Project description", "Idea, need and goals"),
        ("04", "Project design", "Screens, colors and UI"),
        ("05", "Development", "Code, API and data flow"),
        ("06", "Server & deployment", "Hosting and sources"),
        ("07", "Live website", "Website QR / link"),
    ]):
        y = 1.42 + index * 0.72
        pdf_box(pdf, 0.72, y, 11.88, 0.58, PANEL if index % 2 == 0 else BG, True, PANEL)
        pdf_text(pdf, number, 0.95, y + 0.16, 0.46, 0.2, 11, PURPLE, True)
        pdf_text(pdf, title, 1.65, y + 0.12, 3.2, 0.28, 14, WHITE, True)
        pdf_text(pdf, description, 5.1, y + 0.16, 6.7, 0.22, 11, MUTED)
    pdf.showPage()

    # 3. Description
    pdf_background(pdf)
    pdf_header(
        pdf, 3, "Project description", "Project description / Описание проекта",
        "A web app that converts an entered amount using a current exchange-rate API."
    )
    for index, (heading, english, russian) in enumerate([
        ("IDEA / ИДЕЯ", "Choose two currencies and convert an amount.", "Выбрать две валюты и пересчитать сумму."),
        ("WHY IT MATTERS / ЗАЧЕМ", "Rates change. A quick conversion is useful for everyday comparisons.", "Курсы меняются. Быстрый пересчёт помогает сравнить суммы."),
        ("GOAL / ЦЕЛЬ", "Build a responsive converter and practise JavaScript, Fetch and JSON.", "Создать адаптивный конвертер и практиковать JavaScript, Fetch и JSON."),
    ]):
        x = 0.72 + index * 4.03
        pdf_box(pdf, x, 1.52, 3.78, 2.3, PANEL)
        pdf_text(pdf, heading, x + 0.22, 1.78, 3.3, 0.27, 9, PURPLE, True)
        pdf_text(pdf, english, x + 0.22, 2.22, 3.3, 0.68, 13, WHITE, True, leading=16)
        pdf_text(pdf, russian, x + 0.22, 3.05, 3.3, 0.57, 9, MUTED, leading=11)
    pdf_text(pdf, "KEYWORDS / КЛЮЧЕВЫЕ СЛОВА", 0.76, 4.17, 4.5, 0.22, 10, MUTED, True)
    keyword_x = 0.76
    for label, width in [("HTML", 0.9), ("CSS", 0.8), ("JavaScript", 1.38), ("Fetch API", 1.2), ("JSON", 0.95), ("localStorage", 1.55)]:
        pdf_box(pdf, keyword_x, 4.52, width, 0.34, PANEL_ALT)
        pdf_text(pdf, label, keyword_x + 0.06, 4.575, width - 0.12, 0.19, 9, WHITE, align=TA_CENTER)
        keyword_x += width + 0.15
    pdf_box(pdf, 0.72, 5.23, 11.88, 1.08, PANEL_ALT)
    pdf_text(pdf, "RELEVANCE / АКТУАЛЬНОСТЬ", 0.98, 5.48, 2.5, 0.24, 9, PURPLE, True)
    pdf_text(pdf, "Shows how a public API can turn live data into a useful result.", 3.55, 5.4, 8.65, 0.28, 12, WHITE, True)
    pdf_text(pdf, "Показывает, как получить данные из API и применить их на практике.", 3.55, 5.82, 8.65, 0.23, 9, MUTED)
    pdf.showPage()

    # 4. Design and screens
    pdf_background(pdf)
    pdf_header(
        pdf, 4, "Project design", "Project design / Дизайн проекта",
        "The current app and the supplied Figma board show the converter layout."
    )
    pdf_box(pdf, 0.65, 1.32, 5.8, 3.12, PANEL)
    pdf_picture(pdf, APP_SCREENSHOT, 0.82, 1.48, 5.46, 2.64)
    pdf_text(pdf, "APP SCREENSHOT · API ERROR STATE / СНИМОК С ОШИБКОЙ API", 0.83, 4.18, 5.3, 0.18, 8, MUTED, True)
    pdf_box(pdf, 6.63, 1.32, 6.0, 3.12, PANEL)
    pdf_picture(pdf, FIGMA_SCREENSHOT, 6.8, 1.49, 5.66, 2.62)
    pdf_text(pdf, "FIGMA BOARD / МАКЕТ", 6.82, 4.18, 5.4, 0.18, 8, MUTED, True)
    pdf_box(pdf, 0.72, 4.75, 6.15, 1.32, PANEL_ALT)
    pdf_text(pdf, "UI LOGIC / ЛОГИКА", 0.98, 4.98, 2.1, 0.22, 9, PURPLE, True)
    pdf_text(pdf, "Amount → FROM / TO → swap → exchange result", 0.98, 5.32, 5.6, 0.24, 11, WHITE, True)
    pdf_text(pdf, "Сумма → выбор валют → обмен → результат", 0.98, 5.7, 5.6, 0.2, 9, MUTED)
    pdf_box(pdf, 7.08, 4.75, 2.28, 1.32, PANEL_ALT)
    pdf_picture(pdf, FIGMA_QR, 7.69, 4.84, 0.92, 0.92)
    pdf_text(pdf, "FIGMA QR", 7.35, 5.82, 1.75, 0.16, 8, WHITE, True, align=TA_CENTER)
    pdf.linkURL(
        FIGMA_URL,
        (7.69 * 72, SLIDE_H * 72 - 5.76 * 72, 8.61 * 72, SLIDE_H * 72 - 4.84 * 72),
        relative=0,
        thickness=0,
    )
    pdf_box(pdf, 9.55, 4.75, 3.08, 1.32, PANEL_ALT)
    pdf_text(pdf, "COLORS / ЦВЕТА", 9.8, 4.98, 2.55, 0.2, 9, PURPLE, True)
    for index, (name, color) in enumerate([("Purple", "3D005B"), ("Gold", "E6DC9E"), ("White", "FFFFFF")]):
        x = 9.82 + index * 0.91
        pdf_box(pdf, x, 5.32, 0.25, 0.25, color)
        pdf_text(pdf, name, x + 0.31, 5.36, 0.57, 0.16, 7, WHITE)
    pdf_text(pdf, "Figma URL was supplied; access returned 404 during link check.", 0.78, 6.45, 11.8, 0.2, 8, MUTED)
    pdf.showPage()

    # 5. Development
    pdf_background(pdf)
    pdf_header(
        pdf, 5, "Development stages", "Development / Разработка",
        "HTML, CSS and JavaScript. No build system or API key is required."
    )
    pdf_box(pdf, 0.68, 1.38, 6.0, 4.22, PANEL)
    pdf_text(pdf, "REAL CODE / ФРАГМЕНТ ИЗ script.js", 0.96, 1.64, 5.35, 0.22, 9, PURPLE, True)
    code = (
        "const res = await fetch(\n"
        "  `https://open.er-api.com/v6/latest/${from}`\n"
        ");\n"
        "const data = await res.json();\n"
        "const total = amount * rate;"
    )
    pdf_text(pdf, code, 0.98, 2.08, 5.38, 2.5, 11, WHITE, font="DeckCode", leading=15)
    pdf_text(pdf, "Request base currency → read JSON → multiply amount by rate.", 0.98, 4.95, 5.35, 0.42, 10, MUTED)
    pdf_box(pdf, 6.92, 1.38, 5.7, 2.28, PANEL)
    pdf_text(pdf, "TECHNOLOGIES / ТЕХНОЛОГИИ", 7.2, 1.63, 5.1, 0.22, 9, PURPLE, True)
    pdf_text(pdf, "HTML5 · CSS3 · JavaScript · Fetch API", 7.2, 2.03, 5.1, 0.34, 13, WHITE, True)
    pdf_text(pdf, "JSON · async/await · DOM · localStorage", 7.2, 2.53, 5.1, 0.28, 10, MUTED)
    pdf_text(pdf, "API: GET /v6/latest/{FROM}; response includes rates.", 7.2, 3.04, 5.1, 0.32, 9, WHITE)
    pdf_box(pdf, 6.92, 3.92, 5.7, 1.68, PANEL_ALT)
    pdf_text(pdf, "APP FLOW / СТРУКТУРА", 7.2, 4.16, 5.1, 0.2, 9, PURPLE, True)
    for label, x, width in [("index.html", 7.18, 1.22), ("script.js", 8.57, 1.22), ("Exchange API", 9.96, 1.25), ("result", 11.35, 1.22)]:
        pdf_box(pdf, x, 4.62, width, 0.42, PANEL, True, LINE)
        pdf_text(pdf, label, x + 0.03, 4.74, width - 0.06, 0.18, 8, WHITE, align=TA_CENTER)
    pdf_text(pdf, "Validation, error messages and saved rates support the user when requests fail.", 0.78, 6.1, 11.5, 0.3, 10, WHITE)
    pdf_text(pdf, "Проверка суммы, обработка ошибок и сохранённый курс помогают при сбое API.", 0.78, 6.48, 11.5, 0.23, 9, MUTED)
    pdf.showPage()

    # 6. Server and deployment
    pdf_background(pdf)
    pdf_header(
        pdf, 6, "Server and deployment", "Server & deployment / Сервер и запуск",
        "This is a static front end. There is no custom server or database."
    )
    for index, (heading, english, russian) in enumerate([
        ("SERVER / СЕРВЕР", "The page runs in a browser. VS Code Live Server is optional for local development.", "Страница работает в браузере. Live Server — необязательный инструмент для локального запуска."),
        ("EXCHANGE API / API", "Open ER API returns rates as JSON. It uses a public endpoint and needs no API key.", "Open ER API возвращает JSON с курсами. Публичный endpoint не требует ключа."),
        ("DEPLOYMENT / ПУБЛИКАЦИЯ", "No live website URL or hosting setup is included in the project folder.", "Адрес сайта и конфигурация хостинга в папке проекта отсутствуют."),
    ]):
        x = 0.72 + index * 4.03
        pdf_box(pdf, x, 1.55, 3.78, 2.47, PANEL)
        pdf_text(pdf, heading, x + 0.22, 1.83, 3.3, 0.24, 9, PURPLE, True)
        pdf_text(pdf, english, x + 0.22, 2.25, 3.3, 0.75, 11, WHITE, True, leading=14)
        pdf_text(pdf, russian, x + 0.22, 3.1, 3.3, 0.66, 8, MUTED, leading=10)
    pdf_box(pdf, 0.72, 4.42, 11.88, 1.63, PANEL_ALT)
    pdf_text(pdf, "SOURCES & ACCESS / ИСТОЧНИКИ И ДОСТУП", 0.98, 4.67, 5.5, 0.22, 9, PURPLE, True)
    pdf_text(pdf, f"API example: {API_URL}  ·  No API key  ·  No custom back end", 0.98, 5.05, 10.9, 0.24, 9, WHITE)
    pdf.linkURL(
        API_URL,
        (0.98 * 72, SLIDE_H * 72 - 5.29 * 72, 10.6 * 72, SLIDE_H * 72 - 5.05 * 72),
        relative=0,
        thickness=0,
    )
    pdf_text(pdf, "README repository link returned 404. Public source link not confirmed.", 0.98, 5.45, 10.9, 0.22, 9, MUTED)
    pdf_text(pdf, "Ссылка GitHub из README вернула 404. Публичный репозиторий не подтверждён.", 0.98, 5.79, 10.9, 0.2, 8, MUTED)
    pdf.showPage()

    # 7. Website QR
    pdf_background(pdf)
    subtitle = "Scan the QR code to open the live website." if LIVE_WEBSITE_URL else "No live website URL was supplied."
    pdf_header(pdf, 7, "Live website", "Live website / Сайт проекта", subtitle)
    pdf_text(pdf, PROJECT, 1.15, 1.55, 11.0, 0.62, 23, WHITE, True, align=TA_CENTER)
    pdf_box(pdf, 4.92, 2.35, 3.5, 3.5, PANEL)
    if LIVE_WEBSITE_URL:
        pdf_picture(pdf, ASSETS / "live-website-qr.png", 5.26, 2.68, 2.82, 2.82)
        pdf_text(pdf, LIVE_WEBSITE_URL, 1.8, 6.18, 9.7, 0.45, 10, WHITE, align=TA_CENTER)
    else:
        pdf_box(pdf, 5.26, 2.68, 2.82, 2.82, BG, False, LINE)
        pdf_text(pdf, "WEBSITE QR", 5.58, 3.55, 2.18, 0.34, 14, MUTED, True, align=TA_CENTER)
        pdf_text(pdf, "PLACEHOLDER", 5.58, 4.02, 2.18, 0.25, 10, PURPLE, True, align=TA_CENTER)
        pdf_text(pdf, "Add a deployed website URL to build_currency_presentation.py and regenerate.", 1.8, 6.18, 9.7, 0.45, 10, WHITE, align=TA_CENTER)
    pdf_text(pdf, "Публичный адрес сайта не предоставлен — QR-код появится после публикации.", 1.8, 6.63, 9.7, 0.22, 9, MUTED, align=TA_CENTER)
    pdf.showPage()
    pdf.save()


def main():
    for asset in (LOGO, APP_SCREENSHOT, FIGMA_SCREENSHOT):
        if not asset.is_file():
            raise FileNotFoundError(f"Presentation asset is missing: {asset}")
    ASSETS.mkdir(exist_ok=True)
    qrcode.make(FIGMA_URL).save(FIGMA_QR)
    build_pptx()
    build_pdf()
    print(f"Created {OUT_PPTX}")
    print(f"Created {OUT_PDF}")


if __name__ == "__main__":
    main()
