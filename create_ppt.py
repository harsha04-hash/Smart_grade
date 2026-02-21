"""
Script to generate a 12-slide PowerPoint presentation for SmartGrade project.
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
import os

# ── Colour palette ──────────────────────────────────────────────────────────
DARK_BG      = RGBColor(0x1E, 0x29, 0x3B)   # dark navy
ACCENT_BLUE  = RGBColor(0x38, 0xBD, 0xF8)   # bright blue
ACCENT_GREEN = RGBColor(0x4A, 0xDE, 0x80)   # green
ACCENT_PURPLE= RGBColor(0xA7, 0x8B, 0xFA)   # purple
ACCENT_ORANGE= RGBColor(0xFB, 0x92, 0x3C)   # orange
WHITE        = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_GRAY   = RGBColor(0xCB, 0xD5, 0xE1)
MID_GRAY     = RGBColor(0x94, 0xA3, 0xB8)
CARD_BG      = RGBColor(0x2D, 0x3A, 0x4F)

prs = Presentation()
prs.slide_width  = Inches(13.333)
prs.slide_height = Inches(7.5)
SLIDE_W = prs.slide_width
SLIDE_H = prs.slide_height


# ── Helper functions ─────────────────────────────────────────────────────────

def add_solid_bg(slide, color=DARK_BG):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_shape(slide, left, top, width, height, fill_color=None, border_color=None):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color or CARD_BG
    if border_color:
        shape.line.color.rgb = border_color
        shape.line.width = Pt(1.5)
    else:
        shape.line.fill.background()
    return shape


def add_text_box(slide, left, top, width, height, text, font_size=18,
                 color=WHITE, bold=False, alignment=PP_ALIGN.LEFT, font_name="Calibri"):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = alignment
    return txBox


def add_bullet_list(slide, left, top, width, height, items, font_size=16,
                    color=LIGHT_GRAY, bullet_color=ACCENT_BLUE):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = item
        p.font.size = Pt(font_size)
        p.font.color.rgb = color
        p.font.name = "Calibri"
        p.space_after = Pt(8)
        p.level = 0
    return txBox


def add_accent_bar(slide, left, top, width, height, color=ACCENT_BLUE):
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    bar.fill.solid()
    bar.fill.fore_color.rgb = color
    bar.line.fill.background()
    return bar


def add_icon_circle(slide, left, top, size, color, label, label_size=20):
    shape = slide.shapes.add_shape(MSO_SHAPE.OVAL, left, top, size, size)
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    tf = shape.text_frame
    tf.word_wrap = False
    p = tf.paragraphs[0]
    p.text = label
    p.font.size = Pt(label_size)
    p.font.color.rgb = WHITE
    p.font.bold = True
    p.alignment = PP_ALIGN.CENTER
    tf.paragraphs[0].space_before = Pt(0)
    return shape


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 1 — Title Slide
# ══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
add_solid_bg(slide)

# Accent bar at top
add_accent_bar(slide, Inches(0), Inches(0), SLIDE_W, Inches(0.08), ACCENT_BLUE)

# Title
add_text_box(slide, Inches(1.5), Inches(1.8), Inches(10), Inches(1.2),
             "SmartGrade", font_size=54, bold=True, color=WHITE, alignment=PP_ALIGN.CENTER)

# Subtitle
add_text_box(slide, Inches(2), Inches(3.0), Inches(9), Inches(0.8),
             "AI-Powered Exam Evaluation & Intelligent Tutoring System",
             font_size=26, color=ACCENT_BLUE, alignment=PP_ALIGN.CENTER)

# Description
add_text_box(slide, Inches(2.5), Inches(4.2), Inches(8), Inches(1),
             "A full-stack application leveraging OCR, Large Language Models,\nand Retrieval-Augmented Generation for automated grading & learning.",
             font_size=16, color=LIGHT_GRAY, alignment=PP_ALIGN.CENTER)

# Tech badges
badges = ["FastAPI", "React", "MongoDB", "Gemini AI", "ChromaDB"]
start_x = 3.2
for i, badge in enumerate(badges):
    bx = Inches(start_x + i * 1.5)
    s = add_shape(slide, bx, Inches(5.6), Inches(1.3), Inches(0.45), CARD_BG, ACCENT_BLUE)
    tf = s.text_frame
    tf.paragraphs[0].text = badge
    tf.paragraphs[0].font.size = Pt(12)
    tf.paragraphs[0].font.color.rgb = ACCENT_BLUE
    tf.paragraphs[0].font.bold = True
    tf.paragraphs[0].alignment = PP_ALIGN.CENTER

# Bottom bar
add_accent_bar(slide, Inches(0), Inches(7.42), SLIDE_W, Inches(0.08), ACCENT_BLUE)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 2 — Problem Statement
# ══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_solid_bg(slide)
add_accent_bar(slide, Inches(0), Inches(0), SLIDE_W, Inches(0.06), ACCENT_ORANGE)

add_text_box(slide, Inches(0.8), Inches(0.4), Inches(10), Inches(0.7),
             "Problem Statement", font_size=36, bold=True, color=WHITE)
add_accent_bar(slide, Inches(0.8), Inches(1.1), Inches(1.5), Inches(0.06), ACCENT_ORANGE)

problems = [
    ("Manual Grading is Time-Consuming", "Teachers spend countless hours evaluating answer sheets manually, reducing time available for actual teaching."),
    ("Inconsistent Evaluation", "Subjective grading leads to inconsistencies across evaluators and even within the same evaluator over time."),
    ("Delayed Feedback", "Students receive results days or weeks later, missing the optimal window for learning from mistakes."),
    ("No Personalized Guidance", "Students lack access to instant, context-aware help to understand why they lost marks."),
]

for i, (title, desc) in enumerate(problems):
    col = i % 2
    row = i // 2
    lx = Inches(0.8 + col * 6.0)
    ly = Inches(1.6 + row * 2.7)
    card = add_shape(slide, lx, ly, Inches(5.5), Inches(2.2), CARD_BG)
    # Number circle
    add_icon_circle(slide, lx + Inches(0.3), ly + Inches(0.35), Inches(0.6), ACCENT_ORANGE, str(i+1), 22)
    add_text_box(slide, lx + Inches(1.1), ly + Inches(0.3), Inches(4), Inches(0.5),
                 title, font_size=20, bold=True, color=WHITE)
    add_text_box(slide, lx + Inches(1.1), ly + Inches(0.9), Inches(4), Inches(1.1),
                 desc, font_size=14, color=LIGHT_GRAY)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 3 — Solution Overview
# ══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_solid_bg(slide)
add_accent_bar(slide, Inches(0), Inches(0), SLIDE_W, Inches(0.06), ACCENT_GREEN)

add_text_box(slide, Inches(0.8), Inches(0.4), Inches(10), Inches(0.7),
             "Our Solution — SmartGrade", font_size=36, bold=True, color=WHITE)
add_accent_bar(slide, Inches(0.8), Inches(1.1), Inches(1.5), Inches(0.06), ACCENT_GREEN)

solutions = [
    ("Automated OCR", "Google Gemini Vision extracts handwritten/typed text from uploaded answer sheets with high accuracy."),
    ("AI-Powered Grading", "Gemini 2.0 compares student answers against answer keys, assigns marks, and generates detailed feedback."),
    ("RAG-Based Tutoring", "ChromaDB stores exam context enabling a personalized AI chatbot that helps students learn from mistakes."),
    ("Instant Results", "End-to-end pipeline delivers graded results with question-wise breakdown within seconds of upload."),
]

for i, (title, desc) in enumerate(solutions):
    lx = Inches(0.5 + i * 3.1)
    ly = Inches(1.8)
    card = add_shape(slide, lx, ly, Inches(2.8), Inches(4.8), CARD_BG, ACCENT_GREEN)
    add_icon_circle(slide, lx + Inches(0.9), ly + Inches(0.4), Inches(0.9), ACCENT_GREEN, str(i+1), 26)
    add_text_box(slide, lx + Inches(0.2), ly + Inches(1.6), Inches(2.4), Inches(0.6),
                 title, font_size=18, bold=True, color=WHITE, alignment=PP_ALIGN.CENTER)
    add_text_box(slide, lx + Inches(0.2), ly + Inches(2.3), Inches(2.4), Inches(2.2),
                 desc, font_size=14, color=LIGHT_GRAY, alignment=PP_ALIGN.CENTER)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 4 — Technology Stack
# ══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_solid_bg(slide)
add_accent_bar(slide, Inches(0), Inches(0), SLIDE_W, Inches(0.06), ACCENT_PURPLE)

add_text_box(slide, Inches(0.8), Inches(0.4), Inches(10), Inches(0.7),
             "Technology Stack", font_size=36, bold=True, color=WHITE)
add_accent_bar(slide, Inches(0.8), Inches(1.1), Inches(1.5), Inches(0.06), ACCENT_PURPLE)

# Backend card
card = add_shape(slide, Inches(0.8), Inches(1.6), Inches(5.5), Inches(5.2), CARD_BG)
add_text_box(slide, Inches(1.0), Inches(1.7), Inches(3), Inches(0.5),
             "Backend", font_size=24, bold=True, color=ACCENT_BLUE)
backend_items = [
    "FastAPI — High-performance async Python framework",
    "MongoDB + Motor — NoSQL database with async driver",
    "GridFS — Large file (PDF/image) storage",
    "Google Gemini 2.0 — OCR, grading & chat AI",
    "ChromaDB — Vector database for RAG",
    "JWT + bcrypt — Authentication & security",
    "Pydantic — Request/response validation",
]
add_bullet_list(slide, Inches(1.2), Inches(2.3), Inches(4.8), Inches(4.2),
                backend_items, font_size=15, color=LIGHT_GRAY)

# Frontend card
card = add_shape(slide, Inches(7.0), Inches(1.6), Inches(5.5), Inches(5.2), CARD_BG)
add_text_box(slide, Inches(7.2), Inches(1.7), Inches(3), Inches(0.5),
             "Frontend", font_size=24, bold=True, color=ACCENT_GREEN)
frontend_items = [
    "React 18 — Component-based UI with Hooks",
    "Vite — Lightning-fast build toolchain",
    "Tailwind CSS — Utility-first styling",
    "React Router v6 — Client-side routing",
    "Axios — HTTP client with interceptors",
    "Recharts — Data visualization & analytics",
    "Context API — Global state management",
]
add_bullet_list(slide, Inches(7.4), Inches(2.3), Inches(4.8), Inches(4.2),
                frontend_items, font_size=15, color=LIGHT_GRAY)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 5 — System Architecture
# ══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_solid_bg(slide)
add_accent_bar(slide, Inches(0), Inches(0), SLIDE_W, Inches(0.06), ACCENT_BLUE)

add_text_box(slide, Inches(0.8), Inches(0.4), Inches(10), Inches(0.7),
             "System Architecture", font_size=36, bold=True, color=WHITE)
add_accent_bar(slide, Inches(0.8), Inches(1.1), Inches(1.5), Inches(0.06), ACCENT_BLUE)

# Architecture layers
layers = [
    ("Frontend Layer", "React + Vite + Tailwind CSS", ACCENT_BLUE, Inches(1.8)),
    ("API Gateway", "FastAPI REST Endpoints + JWT Auth", ACCENT_GREEN, Inches(2.8)),
    ("Service Layer", "OCR Service  |  LLM Service  |  RAG Service  |  DB Service", ACCENT_PURPLE, Inches(3.8)),
    ("Data Layer", "MongoDB + GridFS  |  ChromaDB Vector DB", ACCENT_ORANGE, Inches(4.8)),
    ("AI / External", "Google Gemini 2.0 API  |  Google Cloud Vision", RGBColor(0xF4, 0x72, 0xB6), Inches(5.8)),
]

for title, desc, color, top in layers:
    card = add_shape(slide, Inches(1.5), top, Inches(10.3), Inches(0.85), CARD_BG, color)
    add_accent_bar(slide, Inches(1.5), top, Inches(0.12), Inches(0.85), color)
    add_text_box(slide, Inches(1.8), top + Inches(0.05), Inches(3), Inches(0.4),
                 title, font_size=18, bold=True, color=color)
    add_text_box(slide, Inches(1.8), top + Inches(0.42), Inches(9.5), Inches(0.4),
                 desc, font_size=14, color=LIGHT_GRAY)

# Arrows between layers
for i in range(len(layers) - 1):
    top_y = layers[i][3] + Inches(0.85)
    arrow = slide.shapes.add_shape(MSO_SHAPE.DOWN_ARROW, Inches(6.5), top_y, Inches(0.35), Inches(0.35))
    arrow.fill.solid()
    arrow.fill.fore_color.rgb = MID_GRAY
    arrow.line.fill.background()


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 6 — AI Processing Pipeline
# ══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_solid_bg(slide)
add_accent_bar(slide, Inches(0), Inches(0), SLIDE_W, Inches(0.06), ACCENT_GREEN)

add_text_box(slide, Inches(0.8), Inches(0.4), Inches(10), Inches(0.7),
             "AI Processing Pipeline", font_size=36, bold=True, color=WHITE)
add_accent_bar(slide, Inches(0.8), Inches(1.1), Inches(1.5), Inches(0.06), ACCENT_GREEN)

pipeline_steps = [
    ("1", "Upload", "Teacher uploads\nPDF / Image", ACCENT_BLUE),
    ("2", "OCR", "Gemini Vision\nextracts text", ACCENT_GREEN),
    ("3", "Grade", "AI compares with\nanswer key", ACCENT_PURPLE),
    ("4", "Index", "RAG stores context\nin ChromaDB", ACCENT_ORANGE),
    ("5", "Results", "Student views\nscores & feedback", RGBColor(0xF4, 0x72, 0xB6)),
]

for i, (num, title, desc, color) in enumerate(pipeline_steps):
    lx = Inches(0.6 + i * 2.55)
    ly = Inches(2.2)
    # Card
    card = add_shape(slide, lx, ly, Inches(2.2), Inches(3.5), CARD_BG, color)
    # Number
    add_icon_circle(slide, lx + Inches(0.65), ly + Inches(0.3), Inches(0.8), color, num, 28)
    # Title
    add_text_box(slide, lx + Inches(0.1), ly + Inches(1.3), Inches(2.0), Inches(0.5),
                 title, font_size=20, bold=True, color=color, alignment=PP_ALIGN.CENTER)
    # Desc
    add_text_box(slide, lx + Inches(0.1), ly + Inches(1.9), Inches(2.0), Inches(1.2),
                 desc, font_size=14, color=LIGHT_GRAY, alignment=PP_ALIGN.CENTER)

    # Arrow between cards
    if i < len(pipeline_steps) - 1:
        arrow = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW,
                                       lx + Inches(2.2), ly + Inches(1.5), Inches(0.35), Inches(0.35))
        arrow.fill.solid()
        arrow.fill.fore_color.rgb = MID_GRAY
        arrow.line.fill.background()

# Bottom note
add_text_box(slide, Inches(1), Inches(6.2), Inches(11), Inches(0.5),
             "Entire pipeline executes automatically in seconds — no manual intervention required.",
             font_size=15, color=MID_GRAY, alignment=PP_ALIGN.CENTER)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 7 — Teacher Module
# ══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_solid_bg(slide)
add_accent_bar(slide, Inches(0), Inches(0), SLIDE_W, Inches(0.06), ACCENT_BLUE)

add_text_box(slide, Inches(0.8), Inches(0.4), Inches(10), Inches(0.7),
             "Teacher Module", font_size=36, bold=True, color=WHITE)
add_accent_bar(slide, Inches(0.8), Inches(1.1), Inches(1.5), Inches(0.06), ACCENT_BLUE)

teacher_features = [
    ("Create Exams", [
        "Define subject, topic & class",
        "Set total marks allocation",
        "Enter detailed answer keys",
        "Rich text model answers",
    ]),
    ("Upload & Process", [
        "Upload PDF or image files",
        "Automatic OCR text extraction",
        "AI-powered answer grading",
        "Real-time processing status",
    ]),
    ("Manage Students", [
        "View students by class",
        "Track submission status",
        "Review individual results",
        "Monitor class performance",
    ]),
]

for i, (title, items) in enumerate(teacher_features):
    lx = Inches(0.6 + i * 4.1)
    ly = Inches(1.6)
    card = add_shape(slide, lx, ly, Inches(3.8), Inches(5.0), CARD_BG, ACCENT_BLUE)
    add_text_box(slide, lx + Inches(0.3), ly + Inches(0.3), Inches(3.2), Inches(0.5),
                 title, font_size=22, bold=True, color=ACCENT_BLUE)
    add_accent_bar(slide, lx + Inches(0.3), ly + Inches(0.85), Inches(2), Inches(0.04), ACCENT_BLUE)
    for j, item in enumerate(items):
        add_text_box(slide, lx + Inches(0.5), ly + Inches(1.2 + j * 0.75), Inches(3.0), Inches(0.6),
                     f"▸  {item}", font_size=15, color=LIGHT_GRAY)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 8 — Student Module
# ══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_solid_bg(slide)
add_accent_bar(slide, Inches(0), Inches(0), SLIDE_W, Inches(0.06), ACCENT_GREEN)

add_text_box(slide, Inches(0.8), Inches(0.4), Inches(10), Inches(0.7),
             "Student Module", font_size=36, bold=True, color=WHITE)
add_accent_bar(slide, Inches(0.8), Inches(1.1), Inches(1.5), Inches(0.06), ACCENT_GREEN)

student_features = [
    ("Dashboard", [
        "Exam list with status badges",
        "Performance statistics overview",
        "Grade distribution charts",
        "Average score tracking",
    ]),
    ("Result Analysis", [
        "Overall score & letter grade",
        "AI-generated feedback",
        "Question-by-question breakdown",
        "Model answer comparison",
    ]),
    ("AI Tutor Chatbot", [
        "Context-aware RAG responses",
        "Ask 'Why did I lose marks?'",
        "Personalized study guidance",
        "Chat history persistence",
    ]),
]

for i, (title, items) in enumerate(student_features):
    lx = Inches(0.6 + i * 4.1)
    ly = Inches(1.6)
    card = add_shape(slide, lx, ly, Inches(3.8), Inches(5.0), CARD_BG, ACCENT_GREEN)
    add_text_box(slide, lx + Inches(0.3), ly + Inches(0.3), Inches(3.2), Inches(0.5),
                 title, font_size=22, bold=True, color=ACCENT_GREEN)
    add_accent_bar(slide, lx + Inches(0.3), ly + Inches(0.85), Inches(2), Inches(0.04), ACCENT_GREEN)
    for j, item in enumerate(items):
        add_text_box(slide, lx + Inches(0.5), ly + Inches(1.2 + j * 0.75), Inches(3.0), Inches(0.6),
                     f"▸  {item}", font_size=15, color=LIGHT_GRAY)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 9 — Data Models
# ══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_solid_bg(slide)
add_accent_bar(slide, Inches(0), Inches(0), SLIDE_W, Inches(0.06), ACCENT_PURPLE)

add_text_box(slide, Inches(0.8), Inches(0.4), Inches(10), Inches(0.7),
             "Data Models", font_size=36, bold=True, color=WHITE)
add_accent_bar(slide, Inches(0.8), Inches(1.1), Inches(1.5), Inches(0.06), ACCENT_PURPLE)

models = [
    ("User", "id, email, full_name\nrole (teacher / student)\nclass_name, password_hash\ncreated_at", ACCENT_BLUE),
    ("Exam", "id, subject, topic\nclass_name, answer_key\ntotal_marks\nteacher_id, created_at", ACCENT_GREEN),
    ("Submission", "id, exam_id, student_id\nocr_text, score, grade\nfeedback, corrections[]\nfile_id (GridFS)", ACCENT_PURPLE),
    ("Chat", "ChatMessage: role, content\nChatRequest: exam_id,\n  question, history[]\nChatResponse: answer, sources[]", ACCENT_ORANGE),
]

for i, (name, fields, color) in enumerate(models):
    lx = Inches(0.5 + i * 3.15)
    ly = Inches(1.7)
    card = add_shape(slide, lx, ly, Inches(2.9), Inches(4.8), CARD_BG, color)
    add_icon_circle(slide, lx + Inches(0.95), ly + Inches(0.3), Inches(0.9), color, name[0], 28)
    add_text_box(slide, lx + Inches(0.2), ly + Inches(1.4), Inches(2.5), Inches(0.5),
                 name, font_size=22, bold=True, color=color, alignment=PP_ALIGN.CENTER)
    add_accent_bar(slide, lx + Inches(0.5), ly + Inches(1.95), Inches(1.9), Inches(0.04), color)
    add_text_box(slide, lx + Inches(0.3), ly + Inches(2.2), Inches(2.5), Inches(2.4),
                 fields, font_size=13, color=LIGHT_GRAY, alignment=PP_ALIGN.LEFT)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 10 — Security & Authentication
# ══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_solid_bg(slide)
add_accent_bar(slide, Inches(0), Inches(0), SLIDE_W, Inches(0.06), ACCENT_ORANGE)

add_text_box(slide, Inches(0.8), Inches(0.4), Inches(10), Inches(0.7),
             "Security & Authentication", font_size=36, bold=True, color=WHITE)
add_accent_bar(slide, Inches(0.8), Inches(1.1), Inches(1.5), Inches(0.06), ACCENT_ORANGE)

sec_items = [
    ("Password Security", "bcrypt hashing with salt rounds — passwords never stored in plain text.", ACCENT_BLUE),
    ("JWT Authentication", "Stateless token-based auth with configurable expiry and HS256 signing.", ACCENT_GREEN),
    ("Role-Based Access", "Separate Teacher and Student roles with protected route middleware.", ACCENT_PURPLE),
    ("CORS Protection", "Configured cross-origin resource sharing for frontend-backend security.", ACCENT_ORANGE),
    ("Input Validation", "Pydantic models validate all requests; prevents injection attacks.", RGBColor(0xF4, 0x72, 0xB6)),
    ("Environment Config", "Secrets stored in .env files — never hardcoded in source code.", ACCENT_BLUE),
]

for i, (title, desc, color) in enumerate(sec_items):
    col = i % 2
    row = i // 2
    lx = Inches(0.8 + col * 6.2)
    ly = Inches(1.6 + row * 1.8)
    card = add_shape(slide, lx, ly, Inches(5.7), Inches(1.5), CARD_BG)
    add_accent_bar(slide, lx, ly, Inches(0.1), Inches(1.5), color)
    add_text_box(slide, lx + Inches(0.3), ly + Inches(0.15), Inches(5), Inches(0.4),
                 title, font_size=18, bold=True, color=color)
    add_text_box(slide, lx + Inches(0.3), ly + Inches(0.6), Inches(5), Inches(0.8),
                 desc, font_size=14, color=LIGHT_GRAY)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 11 — Key Highlights & Metrics
# ══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_solid_bg(slide)
add_accent_bar(slide, Inches(0), Inches(0), SLIDE_W, Inches(0.06), ACCENT_BLUE)

add_text_box(slide, Inches(0.8), Inches(0.4), Inches(10), Inches(0.7),
             "Key Highlights", font_size=36, bold=True, color=WHITE)
add_accent_bar(slide, Inches(0.8), Inches(1.1), Inches(1.5), Inches(0.06), ACCENT_BLUE)

metrics = [
    ("3,500+", "Lines of Code", ACCENT_BLUE),
    ("35+", "Files Created", ACCENT_GREEN),
    ("10+", "Technologies", ACCENT_PURPLE),
    ("20+", "Features", ACCENT_ORANGE),
]

for i, (value, label, color) in enumerate(metrics):
    lx = Inches(0.8 + i * 3.1)
    ly = Inches(1.8)
    card = add_shape(slide, lx, ly, Inches(2.7), Inches(2.0), CARD_BG, color)
    add_text_box(slide, lx + Inches(0.1), ly + Inches(0.3), Inches(2.5), Inches(0.8),
                 value, font_size=38, bold=True, color=color, alignment=PP_ALIGN.CENTER)
    add_text_box(slide, lx + Inches(0.1), ly + Inches(1.2), Inches(2.5), Inches(0.5),
                 label, font_size=16, color=LIGHT_GRAY, alignment=PP_ALIGN.CENTER)

# Highlights list
highlights = [
    "Full-stack development with modern frameworks (FastAPI + React)",
    "AI/ML integration — OCR, LLM grading, RAG retrieval pipeline",
    "Async architecture throughout backend for high performance",
    "Production-ready security: JWT, bcrypt, RBAC, input validation",
    "Responsive UI with analytics dashboards and real-time chat",
    "Modular, extensible codebase following best practices",
]

card = add_shape(slide, Inches(0.8), Inches(4.2), Inches(11.7), Inches(2.8), CARD_BG)
for j, item in enumerate(highlights):
    col = j % 2
    row = j // 2
    add_text_box(slide, Inches(1.1 + col * 5.9), Inches(4.4 + row * 0.75), Inches(5.5), Inches(0.6),
                 f"✓  {item}", font_size=14, color=LIGHT_GRAY)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 12 — Thank You / Q&A
# ══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_solid_bg(slide)
add_accent_bar(slide, Inches(0), Inches(0), SLIDE_W, Inches(0.08), ACCENT_BLUE)

add_text_box(slide, Inches(1.5), Inches(2.0), Inches(10), Inches(1.2),
             "Thank You!", font_size=54, bold=True, color=WHITE, alignment=PP_ALIGN.CENTER)

add_text_box(slide, Inches(2), Inches(3.3), Inches(9), Inches(0.8),
             "Questions & Discussion", font_size=28, color=ACCENT_BLUE, alignment=PP_ALIGN.CENTER)

# Divider
add_accent_bar(slide, Inches(5.5), Inches(4.3), Inches(2.3), Inches(0.05), ACCENT_BLUE)

add_text_box(slide, Inches(2), Inches(4.8), Inches(9), Inches(0.6),
             "SmartGrade — AI-Powered Exam Evaluation & Intelligent Tutoring System",
             font_size=16, color=MID_GRAY, alignment=PP_ALIGN.CENTER)

# Tech summary badges at bottom
tech_list = ["FastAPI", "React", "MongoDB", "Gemini AI", "ChromaDB", "JWT", "Tailwind CSS"]
start_x = 2.0
for i, t in enumerate(tech_list):
    bx = Inches(start_x + i * 1.4)
    s = add_shape(slide, bx, Inches(5.8), Inches(1.2), Inches(0.42), CARD_BG, ACCENT_BLUE)
    tf = s.text_frame
    tf.paragraphs[0].text = t
    tf.paragraphs[0].font.size = Pt(11)
    tf.paragraphs[0].font.color.rgb = ACCENT_BLUE
    tf.paragraphs[0].font.bold = True
    tf.paragraphs[0].alignment = PP_ALIGN.CENTER

add_accent_bar(slide, Inches(0), Inches(7.42), SLIDE_W, Inches(0.08), ACCENT_BLUE)


# ══════════════════════════════════════════════════════════════════════════════
# Save
# ══════════════════════════════════════════════════════════════════════════════
output_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "SmartGrade_Presentation.pptx")
prs.save(output_path)
print(f"Presentation saved to: {output_path}")
print(f"Total slides: {len(prs.slides)}")
