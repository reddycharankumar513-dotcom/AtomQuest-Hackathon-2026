from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


OUT_DIR = Path(__file__).resolve().parent
DOCX_PATH = OUT_DIR / "AI_Weather_Forecasting_Project_Document.docx"
DIAGRAM_PATH = OUT_DIR / "weather_ai_architecture.png"


BLUE = RGBColor(46, 116, 181)
DARK_BLUE = RGBColor(31, 77, 120)
TEXT = RGBColor(25, 25, 25)
MUTED = RGBColor(90, 90, 90)
LIGHT_BLUE = "E8EEF5"
LIGHT_GRAY = "F2F4F7"


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_cell_text(cell, text, bold=False, color=TEXT):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    run = p.add_run(text)
    run.bold = bold
    run.font.name = "Calibri"
    run.font.size = Pt(10.5)
    run.font.color.rgb = color
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def add_hyperlink(paragraph, text, url):
    part = paragraph.part
    r_id = part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.append(color)
    r_pr.append(underline)
    new_run.append(r_pr)
    text_el = OxmlElement("w:t")
    text_el.text = text
    new_run.append(text_el)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def style_doc(doc):
    section = doc.sections[0]
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)
    section.header_distance = Inches(0.492)
    section.footer_distance = Inches(0.492)

    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(11)
    normal.font.color.rgb = TEXT
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.10

    title = styles["Title"]
    title.font.name = "Calibri"
    title.font.size = Pt(24)
    title.font.bold = True
    title.font.color.rgb = RGBColor(0, 0, 0)
    title.paragraph_format.space_after = Pt(4)

    for style_name, size, color, before, after in [
        ("Heading 1", 16, BLUE, 16, 8),
        ("Heading 2", 13, BLUE, 12, 6),
        ("Heading 3", 12, DARK_BLUE, 8, 4),
    ]:
        style = styles[style_name]
        style.font.name = "Calibri"
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = color
        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(after)


def add_footer(doc):
    footer = doc.sections[0].footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = p.add_run("AI Weather Forecasting Project")
    run.font.size = Pt(9)
    run.font.color.rgb = MUTED


def add_para(doc, text, style=None, bold_prefix=None):
    p = doc.add_paragraph(style=style)
    if bold_prefix and text.startswith(bold_prefix):
        r = p.add_run(bold_prefix)
        r.bold = True
        r.font.color.rgb = TEXT
        p.add_run(text[len(bold_prefix):])
    else:
        p.add_run(text)
    return p


def add_bullets(doc, items):
    for item in items:
        p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.space_after = Pt(4)
        p.add_run(item)


def make_architecture_diagram(path):
    img = Image.new("RGB", (1400, 780), "white")
    draw = ImageDraw.Draw(img)
    try:
        font_title = ImageFont.truetype("arial.ttf", 34)
        font_box = ImageFont.truetype("arial.ttf", 23)
        font_small = ImageFont.truetype("arial.ttf", 18)
    except OSError:
        font_title = font_box = font_small = ImageFont.load_default()

    draw.text((50, 35), "AI Weather Forecasting Architecture", fill=(20, 45, 75), font=font_title)

    boxes = [
        ("User\nWeb / Mobile App", 60, 170, 250, 330, "#D9EAF7"),
        ("Frontend\nReact / HTML UI", 330, 170, 540, 330, "#E8EEF5"),
        ("Backend API\nFlask / FastAPI", 620, 170, 830, 330, "#EAF4E2"),
        ("Weather Data\nAPI + Sensors", 1010, 90, 1240, 235, "#FFF3D6"),
        ("AI Model\nForecast + Alerts", 1010, 300, 1240, 455, "#FDE2E2"),
        ("Database\nForecast History", 620, 455, 830, 610, "#EFE7F7"),
        ("Output\n5-day forecast,\nrisk alerts, charts", 1010, 545, 1240, 700, "#E5F5EF"),
    ]

    for label, x1, y1, x2, y2, fill in boxes:
        draw.rounded_rectangle((x1, y1, x2, y2), radius=18, fill=fill, outline=(105, 125, 145), width=3)
        lines = label.split("\n")
        total_h = len(lines) * 28
        y = y1 + ((y2 - y1) - total_h) / 2
        for line in lines:
            bbox = draw.textbbox((0, 0), line, font=font_box)
            draw.text((x1 + ((x2 - x1) - (bbox[2] - bbox[0])) / 2, y), line, fill=(25, 35, 45), font=font_box)
            y += 28

    arrows = [
        ((250, 250), (330, 250)),
        ((540, 250), (620, 250)),
        ((830, 220), (1010, 165)),
        ((830, 285), (1010, 375)),
        ((725, 330), (725, 455)),
        ((830, 530), (1010, 620)),
        ((1125, 455), (1125, 545)),
        ((1010, 620), (850, 270)),
    ]
    for start, end in arrows:
        draw.line((start, end), fill=(55, 80, 110), width=4)
        ex, ey = end
        sx, sy = start
        if abs(ex - sx) >= abs(ey - sy):
            pts = [(ex, ey), (ex - 14 if ex > sx else ex + 14, ey - 9), (ex - 14 if ex > sx else ex + 14, ey + 9)]
        else:
            pts = [(ex, ey), (ex - 9, ey - 14 if ey > sy else ey + 14), (ex + 9, ey - 14 if ey > sy else ey + 14)]
        draw.polygon(pts, fill=(55, 80, 110))

    draw.text((55, 715), "Flow: user request -> frontend -> backend -> live weather data + AI model -> forecast response -> app dashboard",
              fill=(70, 70, 70), font=font_small)
    img.save(path)


def build_doc():
    make_architecture_diagram(DIAGRAM_PATH)
    doc = Document()
    style_doc(doc)
    add_footer(doc)

    p = doc.add_paragraph(style="Title")
    p.add_run("AI Weather Forecasting Project")
    subtitle = doc.add_paragraph()
    subtitle.paragraph_format.space_after = Pt(14)
    r = subtitle.add_run("Problem Statement and Proposed Solution Document")
    r.font.size = Pt(13)
    r.font.color.rgb = MUTED

    meta = doc.add_table(rows=3, cols=2)
    meta.alignment = WD_TABLE_ALIGNMENT.LEFT
    meta.autofit = False
    widths = [Inches(1.65), Inches(4.85)]
    rows = [
        ("Project Name", "AI Weather Forecasting System"),
        ("Working Link", "Replace with deployed app URL, e.g., https://your-username.github.io/ai-weather-forecasting"),
        ("Source Code Repository", "Replace with repository URL, e.g., https://github.com/your-username/ai-weather-forecasting"),
    ]
    for row, (label, value) in zip(meta.rows, rows):
        for idx, cell in enumerate(row.cells):
            cell.width = widths[idx]
            set_cell_shading(cell, LIGHT_GRAY if idx == 0 else "FFFFFF")
        set_cell_text(row.cells[0], label, bold=True)
        set_cell_text(row.cells[1], value)

    doc.add_heading("1. Problem Statement", level=1)
    add_para(
        doc,
        "Weather conditions change continuously and affect daily travel, farming, logistics, disaster preparedness, and public safety. Traditional forecasting applications often show raw weather values but do not provide personalized, AI-assisted interpretation such as risk alerts, trend explanation, or practical recommendations.",
    )
    add_para(
        doc,
        "The goal of this project is to develop an AI-based weather forecasting system that collects live weather data, analyzes historical and real-time patterns, predicts upcoming conditions, and presents clear forecasts through a simple web or mobile interface.",
    )

    doc.add_heading("2. Proposed Solution", level=1)
    add_para(
        doc,
        "The proposed solution is an AI Weather Forecasting System that combines a weather data API, a backend service, an AI/ML prediction model, and a user-facing dashboard. Users enter a city or allow location access, and the system returns current weather, multi-day forecasts, temperature trends, humidity, wind conditions, rainfall probability, and AI-generated alerts.",
    )
    add_bullets(
        doc,
        [
            "Fetch real-time weather data from a public weather API.",
            "Preprocess weather attributes such as temperature, humidity, pressure, rainfall, wind speed, and cloud cover.",
            "Use an AI/ML model to improve forecast interpretation and generate alert categories.",
            "Display forecasts, charts, and recommendations in a clean user dashboard.",
            "Store recent searches and forecast history for analysis and future improvements.",
        ],
    )

    doc.add_heading("3. Key Features", level=1)
    features = doc.add_table(rows=1, cols=3)
    features.alignment = WD_TABLE_ALIGNMENT.CENTER
    features.autofit = False
    header = features.rows[0].cells
    for i, label in enumerate(["Feature", "Description", "Expected Output"]):
        set_cell_shading(header[i], LIGHT_BLUE)
        set_cell_text(header[i], label, bold=True, color=DARK_BLUE)
    feature_rows = [
        ("Location Search", "User searches by city or uses current location.", "Current weather and forecast view."),
        ("AI Forecasting", "Model analyzes weather variables and patterns.", "Predicted temperature, rain chance, and risk level."),
        ("Alert System", "Rules and AI classify risky conditions.", "Heat, rain, storm, or wind warning messages."),
        ("Dashboard", "Frontend visualizes forecasts and trends.", "Charts, cards, icons, and daily summary."),
        ("History Storage", "Backend stores recent forecasts and searches.", "Reusable data for analytics and model improvement."),
    ]
    for row_data in feature_rows:
        row = features.add_row().cells
        for cell, value in zip(row, row_data):
            set_cell_text(cell, value)

    doc.add_heading("4. Technology Stack", level=1)
    add_bullets(
        doc,
        [
            "Frontend: HTML, CSS, JavaScript, React, or similar web framework.",
            "Backend: Python Flask or FastAPI for API endpoints and model integration.",
            "AI/ML: scikit-learn, TensorFlow, PyTorch, or a time-series forecasting model.",
            "Data Source: OpenWeatherMap, WeatherAPI, or another public weather API.",
            "Database: SQLite, PostgreSQL, MongoDB, or Firebase for forecast history.",
            "Deployment: GitHub Pages, Render, Vercel, Netlify, Railway, or similar hosting.",
        ],
    )

    doc.add_heading("5. Architecture Diagram", level=1)
    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.add_run().add_picture(str(DIAGRAM_PATH), width=Inches(6.45))
    caption = doc.add_paragraph()
    caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cr = caption.add_run("Figure 1. High-level architecture of the AI weather forecasting system.")
    cr.italic = True
    cr.font.size = Pt(9)
    cr.font.color.rgb = MUTED

    doc.add_heading("6. System Workflow", level=1)
    workflow = [
        "User opens the weather forecasting application and enters a city name or shares location.",
        "Frontend sends the location request to the backend API.",
        "Backend fetches live weather data from an external weather provider.",
        "Preprocessing logic cleans and formats the weather attributes.",
        "AI model predicts or classifies forecast conditions and risk levels.",
        "Backend returns the forecast response to the frontend.",
        "Dashboard displays forecast cards, trend charts, and weather alerts.",
    ]
    for item in workflow:
        p = doc.add_paragraph(style="List Number")
        p.paragraph_format.space_after = Pt(4)
        p.add_run(item)

    doc.add_heading("7. Project Links", level=1)
    add_para(doc, "Replace the placeholders below after deployment and repository creation.")
    for label, url in [
        ("Working Link: ", "https://your-username.github.io/ai-weather-forecasting"),
        ("Source Code Repository: ", "https://github.com/your-username/ai-weather-forecasting"),
    ]:
        p = doc.add_paragraph()
        r = p.add_run(label)
        r.bold = True
        add_hyperlink(p, url, url)

    doc.add_heading("8. Expected Outcome", level=1)
    add_para(
        doc,
        "The final project will provide users with an easy-to-use AI-powered weather forecasting application. It will improve the usefulness of weather data by presenting forecasts, trends, alerts, and practical recommendations in one interface.",
    )

    doc.add_heading("9. Conclusion", level=1)
    add_para(
        doc,
        "This project demonstrates how artificial intelligence can enhance weather forecasting by combining live data, predictive analysis, and a user-friendly interface. The system can be extended with more advanced models, regional datasets, voice support, and disaster alert integrations.",
    )

    doc.save(DOCX_PATH)


if __name__ == "__main__":
    build_doc()
    print(DOCX_PATH)
