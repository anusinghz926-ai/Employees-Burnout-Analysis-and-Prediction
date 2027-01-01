"""
Fill the OFFICIAL 10-slide VOIS/AICTE DIY Project PPTX template directly in place,
preserving original backgrounds, waves, hexagons, illustrations, layouts, and slide numbers.
Also exports a matching 10-slide ReportLab PDF preview for easy review.

Configurable submission constants at the top:
- STUDENT_NAME: replace "[Student Name]" with exact AICTE-registered name
- GITHUB_REPO_URL: replace placeholder once pushed to GitHub
- CERT_IMAGE_PATH: path to PNG/JPG of VOIS Portal AIML Completion Certificate (Slide 9)
"""

import json
from pathlib import Path
from typing import Any
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
from reportlab.lib import colors
from reportlab.lib.pagesizes import landscape
from reportlab.lib.units import inch
from reportlab.pdfgen import canvas

BASE_DIR = Path(__file__).resolve().parent.parent
TEMPLATE_PPTX = BASE_DIR / "docs" / "DIY_Project_Template_10_Slides.pptx"
OUT_PPTX = BASE_DIR / "docs" / "Employees_Burnout_Analysis_and_Prediction_Submission.pptx"
OUT_PDF = BASE_DIR / "docs" / "Employees_Burnout_Analysis_and_Prediction_Submission.pdf"

PLOTS_DIR = BASE_DIR / "ml" / "plots"
SHOTS_DIR = BASE_DIR / "screenshots"
ARTIFACTS_DIR = BASE_DIR / "ml" / "artifacts"

# ---- Update these constants before final submission ----
PROJECT_TITLE = "Employees Burnout Analysis & Prediction"
PROJECT_SUBTITLE = "DIY PROJECT-4  •  Artificial Intelligence  •  BurnoutGuard AI"
PROGRAM_LINE = "VOIS For Tech / AICTE-TIRTC  •  Annual Review (01/01/2027)"
STUDENT_NAME = "[Student Name]"
DEMO_URL = "http://127.0.0.1:8000/"
GITHUB_REPO_URL = "[Add GitHub repository URL after push]"
CERT_IMAGE_PATH: Path | None = None
# ---------------------------------------------------------

NAVY = RGBColor(0x0F, 0x29, 0x4A)
BLUE = RGBColor(0x16, 0x6F, 0xA8)
TEAL = RGBColor(0x10, 0x9E, 0x8A)
GREEN = RGBColor(0x2E, 0x9E, 0x5B)
SKY = RGBColor(0x38, 0xB6, 0xE6)
SLATE = RGBColor(0x33, 0x41, 0x55)
MUTED = RGBColor(0x64, 0x74, 0x8B)
LIGHT_BG = RGBColor(0xF8, 0xFA, 0xFC)
SOFT_BLUE = RGBColor(0xEC, 0xF5, 0xFC)
SOFT_TEAL = RGBColor(0xEA, 0xF9, 0xF5)
BORDER = RGBColor(0xCB, 0xD5, 0xE1)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
CORAL = RGBColor(0xC2, 0x41, 0x0C)

C_NAVY = colors.HexColor("#0F294A")
C_BLUE = colors.HexColor("#166FA8")
C_TEAL = colors.HexColor("#109E8A")
C_GREEN = colors.HexColor("#2E9E5B")
C_SKY = colors.HexColor("#38B6E6")
C_SLATE = colors.HexColor("#334155")
C_MUTED = colors.HexColor("#64748B")
C_LIGHT = colors.HexColor("#F8FAFC")
C_SOFT_BLUE = colors.HexColor("#ECF5FC")
C_SOFT_TEAL = colors.HexColor("#EAF9F5")
C_BORDER = colors.HexColor("#CBD5E1")
C_CORAL = colors.HexColor("#C2410C")

FONT = "Segoe UI"


def set_fill(fill: Any, color: RGBColor) -> None:
    fill.solid()
    setattr(fill.fore_color, "rgb", color)


def set_line(line: Any, color: RGBColor, width_pt: float = 0.9) -> None:
    setattr(line.color, "rgb", color)
    line.width = Pt(width_pt)


def clear_text(shape: Any) -> None:
    tf = shape.text_frame
    tf.clear()


def remove_shape(shape: Any) -> None:
    elem = shape._element
    parent = elem.getparent()
    if parent is not None:
        parent.remove(elem)


def iter_shapes(slide: Any) -> list[Any]:
    return list(slide.shapes)


def set_shape_box(shape: Any, x: float, y: float, w: float, h: float) -> None:
    shape.left = Inches(x)
    shape.top = Inches(y)
    shape.width = Inches(w)
    shape.height = Inches(h)


def add_rect(
    slide: Any,
    x: float,
    y: float,
    w: float,
    h: float,
    fill_color: RGBColor = WHITE,
    border_color: RGBColor | None = BORDER,
    border_pt: float = 0.9,
    rounded: bool = True,
) -> Any:
    st = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(st, Inches(x), Inches(y), Inches(w), Inches(h))
    if rounded:
        sh.adjustments[0] = 0.04
    set_fill(sh.fill, fill_color)
    if border_color is None:
        sh.line.fill.background()
    else:
        set_line(sh.line, border_color, border_pt)
    return sh


def add_textbox(
    slide: Any,
    x: float,
    y: float,
    w: float,
    h: float,
    text: str = "",
    size: float = 12,
    bold: bool = False,
    color: RGBColor = SLATE,
    align: PP_ALIGN = PP_ALIGN.LEFT,
) -> Any:
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.06)
    tf.margin_right = Inches(0.06)
    tf.margin_top = Inches(0.04)
    tf.margin_bottom = Inches(0.04)
    if text:
        p = tf.paragraphs[0]
        p.alignment = align
        r = p.add_run()
        r.text = text
        r.font.name = FONT
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.color.rgb = color
    return tb


def add_bullets(
    slide: Any,
    x: float,
    y: float,
    w: float,
    h: float,
    items: list[str],
    size: float = 10.5,
    color: RGBColor = SLATE,
    space_after: float = 4.5,
) -> Any:
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.05)
    tf.margin_right = Inches(0.05)
    tf.margin_top = Inches(0.03)
    tf.margin_bottom = Inches(0.03)
    for idx, item in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after)
        r = p.add_run()
        r.text = f"•  {item}"
        r.font.name = FONT
        r.font.size = Pt(size)
        r.font.color.rgb = color
    return tb


def add_image_fit(slide: Any, img_path: Path, x: float, y: float, max_w: float, max_h: float) -> Any:
    with Image.open(img_path) as im:
        iw, ih = im.size
    ratio = min(max_w / iw, max_h / ih)
    w = iw * ratio
    h = ih * ratio
    cx = x + (max_w - w) / 2
    cy = y + (max_h - h) / 2
    return slide.shapes.add_picture(str(img_path), Inches(cx), Inches(cy), width=Inches(w), height=Inches(h))


def update_demo_link(slide: Any, label: str, url: str) -> None:
    """Replace the template's broken 'abc' Demo Link hyperlink cleanly."""
    stale_rids = [
        rid for rid, rel in slide.part.rels.items()
        if "hyperlink" in str(rel.reltype).lower() and rel.target_ref == "abc"
    ]
    for rid in stale_rids:
        slide.part.drop_rel(rid)
    for sh in iter_shapes(slide):
        if sh.has_text_frame and "Demo Link" in sh.text_frame.text:
            set_shape_box(sh, 0.55, 6.24, 9.75, 0.48)
            tf = sh.text_frame
            tf.clear()
            tf.word_wrap = True
            p = tf.paragraphs[0]
            r1 = p.add_run()
            r1.text = label
            r1.font.name = FONT
            r1.font.size = Pt(11)
            r1.font.bold = True
            r1.font.color.rgb = BLUE
            r1.hyperlink.address = url

            r2 = p.add_run()
            r2.text = f"    |    GitHub: {GITHUB_REPO_URL}"
            r2.font.name = FONT
            r2.font.size = Pt(10.5)
            r2.font.color.rgb = SLATE
            return


def build_pptx(eda: dict[str, Any], metrics: dict[str, Any]) -> None:
    prs = Presentation(str(TEMPLATE_PPTX))
    prs.core_properties.title = f"{PROJECT_TITLE} — DIY PROJECT-4"
    prs.core_properties.author = STUDENT_NAME
    prs.core_properties.subject = "VOIS For Tech / AICTE-TIRTC Artificial Intelligence Project"

    best = metrics["best_metrics"]
    results = metrics["models"]
    corr = eda["correlations"]
    wfh = eda["by_wfh"]
    tstats = eda["target_stats"]
    miss = eda["missing"]

    # ==================== SLIDE 1: TITLE ====================
    s1 = prs.slides[0]
    for sh in iter_shapes(s1):
        if sh.name == "Title 3":
            set_shape_box(sh, 6.05, 2.00, 4.45, 0.65)
            tf = sh.text_frame
            tf.clear()
            p = tf.paragraphs[0]
            r = p.add_run()
            r.text = "Project Title -"
            r.font.name = FONT
            r.font.size = Pt(28)
            r.font.bold = True
            r.font.color.rgb = NAVY
        elif sh.name == "Text Placeholder 1" and sh.has_text_frame and "Student Name" in sh.text_frame.text:
            set_shape_box(sh, 6.05, 4.70, 4.45, 1.05)
            tf = sh.text_frame
            tf.clear()
            tf.word_wrap = True
            p = tf.paragraphs[0]
            r = p.add_run()
            r.text = f"Presented by: {STUDENT_NAME}"
            r.font.name = FONT
            r.font.size = Pt(16)
            r.font.bold = True
            r.font.color.rgb = NAVY
            p2 = tf.add_paragraph()
            p2.space_before = Pt(4)
            r2 = p2.add_run()
            r2.text = PROGRAM_LINE
            r2.font.name = FONT
            r2.font.size = Pt(11)
            r2.font.color.rgb = SLATE
        elif sh.name == "Text Placeholder 1" and sh.has_text_frame and not sh.text_frame.text.strip():
            set_shape_box(sh, 6.05, 2.68, 4.50, 1.85)
            tf = sh.text_frame
            tf.clear()
            tf.word_wrap = True
            p = tf.paragraphs[0]
            r = p.add_run()
            r.text = PROJECT_TITLE
            r.font.name = FONT
            r.font.size = Pt(26)
            r.font.bold = True
            r.font.color.rgb = BLUE
            p2 = tf.add_paragraph()
            p2.space_before = Pt(8)
            r2 = p2.add_run()
            r2.text = PROJECT_SUBTITLE
            r2.font.name = FONT
            r2.font.size = Pt(12)
            r2.font.bold = True
            r2.font.color.rgb = TEAL
            p3 = tf.add_paragraph()
            p3.space_before = Pt(6)
            r3 = p3.add_run()
            r3.text = (
                f"22,750 Records  •  {best['model']}  •  "
                f"Test R² = {best['test_r2']:.4f}  •  RMSE = {best['test_rmse']:.4f}"
            )
            r3.font.name = FONT
            r3.font.size = Pt(10.5)
            r3.font.color.rgb = SLATE

    # ==================== SLIDE 2: PROBLEM STATEMENT ====================
    s2 = prs.slides[1]
    for sh in iter_shapes(s2):
        if sh.name == "Text Placeholder 1":
            remove_shape(sh)
        elif sh.name == "Title 3":
            set_shape_box(sh, 0.72, 0.48, 8.00, 0.72)
            tf = sh.text_frame
            tf.clear()
            p = tf.paragraphs[0]
            r = p.add_run()
            r.text = "PROBLEM STATEMENT"
            r.font.name = FONT
            r.font.size = Pt(30)
            r.font.bold = True
            r.font.color.rgb = NAVY

    add_rect(s2, 0.72, 1.38, 7.65, 1.95, SOFT_BLUE, SKY, 1.0)
    add_textbox(s2, 0.90, 1.48, 7.25, 0.34, "The Silent Workforce Burnout Crisis", 14, True, NAVY)
    add_bullets(
        s2, 0.90, 1.84, 7.30, 1.38,
        [
            "Burnout escalates gradually through chronic over-allocation and mental fatigue, often noticed only after productivity drops or attrition occurs.",
            "Manual periodic surveys are slow, subjective, and cannot continuously flag emerging high-risk employees for preventive wellness support.",
            "Organizations need an automated, interpretable ML tool connecting daily work indicators to quantified burnout risk (0.00–1.00).",
        ],
        size=10.5,
        space_after=4.5,
    )

    add_rect(s2, 0.72, 3.50, 7.65, 1.92, LIGHT_BG, BORDER, 0.9)
    add_textbox(s2, 0.90, 3.60, 7.25, 0.34, "Data & Modeling Challenges Addressed", 14, True, BLUE)
    add_bullets(
        s2, 0.90, 3.96, 7.30, 1.35,
        [
            f"Real missing values audited in 22,750 rows: Resource Allocation ({miss['Resource Allocation']['count']:,}), Mental Fatigue Score ({miss['Mental Fatigue Score']['count']:,}), Burn Rate ({miss['Burn Rate']['count']:,}).",
            "Strong non-linear interactions exist across Mental Fatigue Score, daily hours allocated, designation level, and WFH setup availability.",
            "Goal: Build a leak-free regression pipeline, 5-fold CV benchmark, Django web app, batch CSV scorer, and REST API with actionable recommendations.",
        ],
        size=10.5,
        space_after=4.5,
    )

    kpis = [
        (f"{tstats['mean']:.3f}", "Mean Burn Rate", BLUE),
        (f"{wfh['No']:.3f}", "No-WFH Avg Burnout", CORAL),
        (f"{wfh['Yes']:.3f}", "WFH Avg Burnout", TEAL),
    ]
    for i, (val, lbl, col) in enumerate(kpis):
        kx = 0.72 + i * 2.60
        add_rect(s2, kx, 5.62, 2.42, 0.98, WHITE, col, 1.4)
        add_textbox(s2, kx + 0.1, 5.72, 2.22, 0.44, val, 22, True, col, PP_ALIGN.CENTER)
        add_textbox(s2, kx + 0.1, 6.18, 2.22, 0.30, lbl, 10, True, SLATE, PP_ALIGN.CENTER)

    # ==================== SLIDE 3: PROJECT DESCRIPTION ====================
    s3 = prs.slides[2]
    for sh in iter_shapes(s3):
        if sh.name == "Title 2":
            set_shape_box(sh, 0.72, 0.48, 8.80, 0.70)
            tf = sh.text_frame
            tf.clear()
            p = tf.paragraphs[0]
            r = p.add_run()
            r.text = "Project Description"
            r.font.name = FONT
            r.font.size = Pt(30)
            r.font.bold = True
            r.font.color.rgb = NAVY

    add_rect(s3, 0.72, 1.32, 9.55, 1.05, SOFT_BLUE, SKY, 0.9)
    add_textbox(
        s3, 0.90, 1.44, 9.20, 0.82,
        "Employees Burnout Analysis & Prediction (BurnoutGuard AI) is an end-to-end Machine Learning and Django web application "
        "developed for VOIS For Tech DIY PROJECT-4. Using 22,750 employee records, it automates data auditing, feature engineering, "
        "5-fold cross-validated model selection, real-time burnout prediction, batch CSV risk scoring, and factor-specific wellness recommendations.",
        size=11.3,
        color=SLATE,
    )

    steps = [
        ("1. Ingestion", "Extracted 22,750\nExcel rows; dropped\n1,124 blank targets.", BLUE),
        ("2. Preprocessing", "Median/mode impute,\nStandardScaler & OHE\nin sklearn Pipeline.", TEAL),
        ("3. Feature Eng.", "Tenure Days, Join\nMonth/Quarter, Fatigue/\nHour & Workload Index.", GREEN),
        ("4. ML Training", f"5-fold CV across 5\nmodels; best R² =\n{best['test_r2']:.4f}.", NAVY),
        ("5. Django App", "Dashboard, Live Form,\nBatch CSV, SQLite logs\n& JSON REST API.", SKY),
    ]
    for i, (st_title, st_body, col) in enumerate(steps):
        sx = 0.72 + i * 1.94
        add_rect(s3, sx, 2.60, 1.80, 1.65, WHITE, col, 1.3)
        bar = add_rect(s3, sx, 2.60, 1.80, 0.38, col, None, 0.0, False)
        add_textbox(s3, sx + 0.06, 2.64, 1.68, 0.30, st_title, 10.5, True, WHITE, PP_ALIGN.CENTER)
        _ = bar
        add_textbox(s3, sx + 0.08, 3.08, 1.64, 1.05, st_body, 9.7, False, SLATE, PP_ALIGN.CENTER)

    add_rect(s3, 0.72, 4.52, 4.65, 2.02, LIGHT_BG, BORDER, 0.9)
    add_textbox(s3, 0.90, 4.64, 4.30, 0.32, "Dataset & Modeling Rigor", 12.5, True, NAVY)
    add_bullets(
        s3, 0.90, 5.00, 4.30, 1.45,
        [
            "80/20 split: 17,300 training / 4,326 unseen test records.",
            "Zero data leakage: all transformers fit inside sklearn Pipeline.",
            "Out-of-box risk tiers: Low (0–0.30), Moderate (0.31–0.55), High (0.56–0.75), Critical (0.76–1.00).",
        ],
        size=10,
        space_after=4,
    )

    add_rect(s3, 5.62, 4.52, 4.65, 2.02, SOFT_TEAL, TEAL, 0.9)
    add_textbox(s3, 5.80, 4.64, 4.30, 0.32, "Delivered Web Application Routes", 12.5, True, NAVY)
    add_bullets(
        s3, 5.80, 5.00, 4.30, 1.45,
        [
            "/  — Executive analytics dashboard & model leaderboard.",
            "/predict/  — Interactive predictor with SQLite log history.",
            "/batch/  — Bulk CSV risk scorer & scored CSV download.",
            "/insights/  &  POST /api/predict/  — Charts & REST API.",
        ],
        size=10,
        space_after=4,
    )

    # ==================== SLIDE 4: WHO ARE THE END USERS? ====================
    s4 = prs.slides[3]
    for sh in iter_shapes(s4):
        if sh.name == "Text Placeholder 1":
            remove_shape(sh)
        elif sh.name == "Title 3":
            set_shape_box(sh, 0.72, 0.55, 9.20, 0.72)
            tf = sh.text_frame
            tf.clear()
            p = tf.paragraphs[0]
            r = p.add_run()
            r.text = "WHO ARE THE END USERS?"
            r.font.name = FONT
            r.font.size = Pt(30)
            r.font.bold = True
            r.font.color.rgb = NAVY

    users = [
        (
            "HR & People Operations",
            BLUE,
            [
                "Monitor organization-wide burnout risk distributions continuously.",
                "Design proactive mental health, leave, and workload relief policies.",
                "Audit quarterly workforce cohorts via Batch CSV Scoring.",
            ],
        ),
        (
            "Team Managers & Leads",
            TEAL,
            [
                "Spot over-allocated team members before exhaustion escalates.",
                "Rebalance daily hours and deliverables across designation levels.",
                "Quantify the measurable stress reduction from WFH flexibility.",
            ],
        ),
        (
            "Individual Employees",
            GREEN,
            [
                "Run private self-assessments in the interactive Live Predictor.",
                "Receive transparent risk tiers (Low / Moderate / High / Critical).",
                "Act on tailored, factor-specific wellness recommendations.",
            ],
        ),
        (
            "Wellness Coordinators & Academia",
            NAVY,
            [
                "Prioritize outreach to High and Critical risk employee cohorts.",
                "Integrate predictions via JSON REST API (POST /api/predict/).",
                "Architecture adapts directly to student burnout monitoring.",
            ],
        ),
    ]
    for idx, (u_title, u_col, u_bullets) in enumerate(users):
        col_i = idx % 2
        row_i = idx // 2
        ux = 0.72 + col_i * 4.88
        uy = 1.62 + row_i * 2.42
        add_rect(s4, ux, uy, 4.62, 2.15, WHITE, u_col, 1.3)
        add_rect(s4, ux, uy, 4.62, 0.44, u_col, None, 0.0, False)
        add_textbox(s4, ux + 0.16, uy + 0.07, 4.30, 0.30, u_title, 12.5, True, WHITE)
        add_bullets(s4, ux + 0.14, uy + 0.56, 4.34, 1.48, u_bullets, size=10.3, space_after=5.5)

    # ==================== SLIDE 5: TECHNOLOGY USED ====================
    s5 = prs.slides[4]
    for sh in iter_shapes(s5):
        if sh.name == "Text Placeholder 6":
            remove_shape(sh)
        elif sh.name == "Title 8":
            set_shape_box(sh, 0.72, 0.45, 7.50, 0.72)
            tf = sh.text_frame
            tf.clear()
            p = tf.paragraphs[0]
            r = p.add_run()
            r.text = "Technology Used"
            r.font.name = FONT
            r.font.size = Pt(30)
            r.font.bold = True
            r.font.color.rgb = NAVY

    stacks = [
        (
            "Machine Learning & Data",
            BLUE,
            [
                "Python 3.14 — core runtime & typing",
                "Pandas 3.1 & NumPy 2.6 — wrangling",
                "scikit-learn 1.10 — Pipelines & KFold CV",
                "joblib 1.6 — serialized model bundle",
            ],
        ),
        (
            "Web Application & API",
            TEAL,
            [
                "Django 6.0 — MVC backend & routing",
                "SQLite ORM — live prediction history",
                "HTML5 & CSS3 — responsive light UI",
                "REST JSON API — POST /api/predict/",
            ],
        ),
        (
            "Analytics & Reporting",
            GREEN,
            [
                "Matplotlib 3.11 — EDA & model plots",
                "Pillow & Pygments — code screenshots",
                "python-pptx — official template fill",
                "ReportLab 5.2 — PDF preview export",
            ],
        ),
    ]
    for i, (st_title, st_col, st_items) in enumerate(stacks):
        tx = 0.72 + i * 3.24
        add_rect(s5, tx, 1.48, 3.04, 2.38, WHITE, st_col, 1.2)
        add_rect(s5, tx, 1.48, 3.04, 0.42, st_col, None, 0.0, False)
        add_textbox(s5, tx + 0.12, 1.54, 2.80, 0.30, st_title, 11.5, True, WHITE, PP_ALIGN.CENTER)
        add_bullets(s5, tx + 0.10, 2.02, 2.84, 1.72, st_items, size=10.1, space_after=6)

    # Bottom section shifted right (x >= 2.25) to clear the boy-with-pencil illustration (x=0.06..1.95)
    add_rect(s5, 2.25, 4.18, 8.00, 1.12, SOFT_BLUE, SKY, 1.1)
    add_textbox(s5, 2.42, 4.28, 7.65, 0.30, "END-TO-END SYSTEM ARCHITECTURE", 11.5, True, NAVY)
    add_textbox(
        s5, 2.42, 4.65, 7.65, 0.48,
        "Excel Dataset (22,750 rows)  →  CSV & EDA  →  Feature Eng. + sklearn Pipeline  →  "
        "5-Fold CV Model  →  Django Web App & REST API",
        size=10.4,
        bold=True,
        color=BLUE,
    )

    add_rect(s5, 2.25, 5.48, 8.00, 1.05, LIGHT_BG, BORDER, 0.9)
    add_textbox(s5, 2.42, 5.58, 7.65, 0.28, "Code Quality & Version Control", 11.2, True, NAVY)
    add_textbox(
        s5, 2.42, 5.90, 7.65, 0.46,
        "Pyrefly static type checking (0 errors verified)  •  Git & GitHub repository  •  "
        "Reproducible scripts for ML training, screenshots & submission PPTX generation.",
        size=10,
        color=SLATE,
    )

    # ==================== SLIDE 6: RESULTS (CODE SCREENSHOTS + DEMO LINK) ====================
    s6 = prs.slides[5]
    for sh in iter_shapes(s6):
        if sh.name == "Title 3" and sh.has_text_frame and "RESULTS" in sh.text_frame.text:
            set_shape_box(sh, 0.62, 0.34, 4.20, 0.62)
            tf = sh.text_frame
            tf.clear()
            p = tf.paragraphs[0]
            r = p.add_run()
            r.text = "RESULTS"
            r.font.name = FONT
            r.font.size = Pt(28)
            r.font.bold = True
            r.font.color.rgb = NAVY
        elif sh.name == "Text Placeholder 1":
            set_shape_box(sh, 0.62, 0.92, 9.75, 0.36)
            tf = sh.text_frame
            tf.clear()
            p = tf.paragraphs[0]
            r = p.add_run()
            r.text = (
                f"Source Code Screenshots  •  Best Model: {best['model']}  |  "
                f"Test R² = {best['test_r2']:.4f}  |  RMSE = {best['test_rmse']:.4f}  |  MAE = {best['test_mae']:.4f}"
            )
            r.font.name = FONT
            r.font.size = Pt(11)
            r.font.bold = True
            r.font.color.rgb = TEAL

    code_cards = [
        ("ml/train_pipeline.py — Feature Engineering", SHOTS_DIR / "code_ml_pipeline.png", 0.58, 1.38),
        ("ml/train_pipeline.py — 5-Fold CV Training Loop", SHOTS_DIR / "code_model_training.png", 5.45, 1.38),
        ("predictor/ml_service.py — Live Inference Service", SHOTS_DIR / "code_django_predictor.png", 0.58, 3.80),
        ("predictor/views.py — Django App Views & Logging", SHOTS_DIR / "code_django_views.png", 5.45, 3.80),
    ]
    for cap, path, cx, cy in code_cards:
        add_rect(s6, cx, cy, 4.70, 2.30, LIGHT_BG, BORDER, 0.8)
        add_textbox(s6, cx + 0.08, cy + 0.03, 4.54, 0.26, cap, 8.8, True, NAVY)
        add_image_fit(s6, path, cx + 0.06, cy + 0.30, 4.58, 1.94)

    update_demo_link(s6, f"Demo Link: {DEMO_URL}", DEMO_URL)

    # ==================== SLIDE 7: EDA & DATASET INSIGHTS ====================
    s7 = prs.slides[6]
    for sh in list(s7.shapes):
        remove_shape(sh)

    add_textbox(s7, 0.62, 0.36, 9.50, 0.58, "RESULTS — Exploratory Data Analysis & Insights", 24, True, NAVY)
    add_rect(s7, 0.62, 1.06, 3.92, 2.60, SOFT_BLUE, SKY, 1.0)
    add_textbox(s7, 0.78, 1.16, 3.60, 0.30, "Key Dataset Findings (n = 22,750)", 11.8, True, NAVY)
    add_bullets(
        s7, 0.76, 1.50, 3.64, 2.08,
        [
            f"Clean labeled rows: {eda['clean_rows']:,} ({eda['dropped_target_missing']:,} blank targets dropped).",
            f"Missing features imputed in-pipeline: Fatigue ({miss['Mental Fatigue Score']['count']:,}, {miss['Mental Fatigue Score']['pct']}%), Allocation ({miss['Resource Allocation']['count']:,}, {miss['Resource Allocation']['pct']}%).",
            f"Top correlations: Mental Fatigue ({corr['Mental Fatigue Score']:.4f}), Resource Allocation ({corr['Resource Allocation']:.4f}), Designation ({corr['Designation']:.4f}).",
            f"WFH setup lowers avg burnout from {wfh['No']:.3f} to {wfh['Yes']:.3f}.",
        ],
        size=9.5,
        space_after=4,
    )

    add_rect(s7, 0.62, 3.82, 3.92, 2.86, WHITE, BORDER, 0.9)
    add_textbox(s7, 0.72, 3.86, 3.72, 0.24, "Feature Correlation Matrix", 9, True, NAVY)
    add_image_fit(s7, PLOTS_DIR / "eda_correlation.png", 0.68, 4.10, 3.80, 2.52)

    add_rect(s7, 4.72, 1.06, 5.58, 2.74, WHITE, BORDER, 0.9)
    add_textbox(s7, 4.84, 1.10, 5.34, 0.24, "Burn Rate Distribution & Missing Values Audit", 9.2, True, NAVY)
    add_image_fit(s7, PLOTS_DIR / "eda_distribution_missing.png", 4.80, 1.34, 5.42, 2.40)

    add_rect(s7, 4.72, 3.94, 5.58, 2.74, WHITE, BORDER, 0.9)
    add_textbox(s7, 4.84, 3.98, 5.34, 0.24, "Burn Rate by WFH Setup, Gender & Designation", 9.2, True, NAVY)
    add_image_fit(s7, PLOTS_DIR / "eda_factors.png", 4.80, 4.22, 5.42, 2.40)

    # ==================== SLIDE 8: MODEL BENCHMARK & DIAGNOSTICS ====================
    s8 = prs.slides[7]
    for sh in list(s8.shapes):
        remove_shape(sh)

    add_textbox(s8, 0.62, 0.36, 9.50, 0.58, "RESULTS — 5-Model Benchmark & Evaluation", 24, True, NAVY)

    # Compact benchmark table
    table_shape = s8.shapes.add_table(len(results) + 1, 5, Inches(0.62), Inches(1.10), Inches(5.12), Inches(2.26))
    tbl = table_shape.table
    headers = ["Model", "CV RMSE", "RMSE", "MAE", "R²"]
    col_widths = [1.96, 0.80, 0.78, 0.78, 0.80]
    for c_idx, (h_txt, cw) in enumerate(zip(headers, col_widths)):
        tbl.columns[c_idx].width = Inches(cw)
        cell = tbl.cell(0, c_idx)
        set_fill(cell.fill, NAVY)
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT if c_idx == 0 else PP_ALIGN.CENTER
        r = p.add_run()
        r.text = h_txt
        r.font.name = FONT
        r.font.size = Pt(9.2)
        r.font.bold = True
        r.font.color.rgb = WHITE

    for r_idx, row in enumerate(results, start=1):
        is_best = r_idx == 1
        vals = [
            f"{row['model']} ★" if is_best else row["model"],
            f"{row['cv_rmse']:.4f}",
            f"{row['test_rmse']:.4f}",
            f"{row['test_mae']:.4f}",
            f"{row['test_r2']:.4f}",
        ]
        for c_idx, v in enumerate(vals):
            cell = tbl.cell(r_idx, c_idx)
            set_fill(cell.fill, SOFT_TEAL if is_best else (LIGHT_BG if r_idx % 2 == 0 else WHITE))
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if c_idx == 0 else PP_ALIGN.CENTER
            r = p.add_run()
            r.text = v
            r.font.name = FONT
            r.font.size = Pt(8.8)
            r.font.bold = is_best
            r.font.color.rgb = NAVY if is_best else SLATE

    add_textbox(
        s8, 0.62, 3.42, 5.12, 0.30,
        f"★ Selected: {best['model']} explains {best['test_r2'] * 100:.2f}% of Burn Rate variance on unseen test data.",
        size=8.6,
        bold=True,
        color=TEAL,
    )

    add_rect(s8, 5.90, 1.06, 4.42, 2.66, WHITE, BORDER, 0.9)
    add_textbox(s8, 6.00, 1.10, 4.22, 0.24, "Model Comparison (RMSE & R²)", 9, True, NAVY)
    add_image_fit(s8, PLOTS_DIR / "model_comparison.png", 5.96, 1.34, 4.30, 2.32)

    add_rect(s8, 0.62, 3.86, 4.78, 2.82, WHITE, BORDER, 0.9)
    add_textbox(s8, 0.72, 3.90, 4.58, 0.24, "Actual vs Predicted & Residual Distribution", 9, True, NAVY)
    add_image_fit(s8, PLOTS_DIR / "actual_vs_predicted.png", 0.68, 4.14, 4.66, 2.48)

    add_rect(s8, 5.54, 3.86, 4.78, 2.82, WHITE, BORDER, 0.9)
    add_textbox(s8, 5.64, 3.90, 4.58, 0.24, "Permutation Feature Importance", 9, True, NAVY)
    add_image_fit(s8, PLOTS_DIR / "feature_importance.png", 5.60, 4.14, 4.66, 2.48)

    # ==================== SLIDE 9: VOIS AIML COMPLETION CERTIFICATE ====================
    s9 = prs.slides[8]
    for sh in iter_shapes(s9):
        if sh.name == "Title 3" and sh.has_text_frame and "certificate" in sh.text_frame.text.lower():
            set_shape_box(sh, 0.62, 0.42, 9.65, 0.78)
            tf = sh.text_frame
            tf.clear()
            tf.word_wrap = True
            p = tf.paragraphs[0]
            r = p.add_run()
            r.text = "Upload one completion certificate of AIML Completed On VOIS Portal"
            r.font.name = FONT
            r.font.size = Pt(21)
            r.font.bold = True
            r.font.color.rgb = NAVY
        elif sh.name == "Text Placeholder 1":
            remove_shape(sh)

    if CERT_IMAGE_PATH is not None and CERT_IMAGE_PATH.exists():
        add_rect(s9, 0.75, 1.38, 9.20, 4.68, WHITE, TEAL, 1.4)
        add_image_fit(s9, CERT_IMAGE_PATH, 0.85, 1.48, 9.00, 4.48)
    else:
        cert_box = add_rect(s9, 0.78, 1.48, 9.15, 4.46, LIGHT_BG, BLUE, 1.6)
        cert_box.line.dash_style = 4  # dashed border
        add_textbox(
            s9, 1.20, 2.75, 8.30, 0.55,
            "[Insert Your VOIS Portal AIML Completion Certificate Here]",
            size=19,
            bold=True,
            color=BLUE,
            align=PP_ALIGN.CENTER,
        )
        add_textbox(
            s9, 1.40, 3.45, 7.90, 0.90,
            "Download your AIML course completion certificate (PNG / JPG) from\n"
            "https://voisfortech.com/category-details/354 and insert it into this frame,\n"
            "or set CERT_IMAGE_PATH in scripts/fill_official_template.py and re-run.",
            size=12,
            color=SLATE,
            align=PP_ALIGN.CENTER,
        )

    update_demo_link(s9, f"Demo Link: {DEMO_URL}", DEMO_URL)

    # ==================== SLIDE 10: THANK YOU ====================
    s10 = prs.slides[9]
    for sh in iter_shapes(s10):
        if sh.name == "Title 1":
            set_shape_box(sh, 0.65, 1.15, 9.60, 0.95)
            tf = sh.text_frame
            tf.clear()
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            r = p.add_run()
            r.text = "Thank You"
            r.font.name = FONT
            r.font.size = Pt(42)
            r.font.bold = True
            r.font.color.rgb = NAVY
        elif sh.has_text_frame and sh.text_frame.text.strip() == ".":
            clear_text(sh)

    add_rect(s10, 1.70, 2.55, 7.50, 2.85, SOFT_BLUE, SKY, 1.2)
    add_textbox(s10, 1.95, 2.78, 7.00, 0.45, PROJECT_TITLE, 20, True, BLUE, PP_ALIGN.CENTER)
    add_textbox(s10, 1.95, 3.28, 7.00, 0.34, PROJECT_SUBTITLE, 12, True, TEAL, PP_ALIGN.CENTER)
    add_textbox(
        s10, 1.95, 3.74, 7.00, 0.65,
        f"Future Scope: Real-time HRIS integration, SHAP explainability, and direct student burnout adaptation.\n"
        f"Questions & Discussion  •  Presented by: {STUDENT_NAME}",
        size=10.8,
        color=SLATE,
        align=PP_ALIGN.CENTER,
    )
    add_textbox(
        s10, 1.95, 4.55, 7.00, 0.45,
        f"Live Demo: {DEMO_URL}    |    GitHub: {GITHUB_REPO_URL}",
        size=10.5,
        bold=True,
        color=NAVY,
        align=PP_ALIGN.CENTER,
    )

    OUT_PPTX.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(OUT_PPTX))
    print(f"Saved official 10-slide PPTX: {OUT_PPTX}")

    # Quick automated geometry sanity check
    sw = float(prs.slide_width.inches) if prs.slide_width is not None else 13.333
    sh_in = float(prs.slide_height.inches) if prs.slide_height is not None else 7.5
    warnings = 0
    for s_idx, sl in enumerate(prs.slides, 1):
        for sh in sl.shapes:
            right = (sh.left + sh.width) / 914400
            bottom = (sh.top + sh.height) / 914400
            if right > sw + 0.05 or bottom > sh_in + 0.05:
                print(f"WARN S{s_idx} {sh.name} out of bounds: r={right:.2f} b={bottom:.2f}")
                warnings += 1
    print(f"Layout bounds check complete ({len(prs.slides)} slides, {warnings} warnings).")


def draw_pdf_bg(c: canvas.Canvas, page_no: int, w: float, h: float) -> None:
    c.setFillColor(colors.white)
    c.rect(0, 0, w, h, stroke=0, fill=1)
    # Right decorative wave polygons matching official template palette
    c.setFillColor(colors.HexColor("#CBE8F6"))
    p1 = c.beginPath()
    p1.moveTo(w * 0.78, h)
    p1.lineTo(w, h)
    p1.lineTo(w, 0)
    p1.lineTo(w * 0.74, 0)
    p1.lineTo(w * 0.85, h * 0.48)
    p1.close()
    c.drawPath(p1, stroke=0, fill=1)
    c.setFillColor(colors.HexColor("#2294C9"))
    p2 = c.beginPath()
    p2.moveTo(w * 0.86, h)
    p2.lineTo(w, h)
    p2.lineTo(w, 0)
    p2.lineTo(w * 0.80, 0)
    p2.lineTo(w * 0.90, h * 0.42)
    p2.close()
    c.drawPath(p2, stroke=0, fill=1)
    c.setFillColor(colors.HexColor("#104E82"))
    p3 = c.beginPath()
    p3.moveTo(w * 0.93, h)
    p3.lineTo(w, h)
    p3.lineTo(w, h * 0.25)
    p3.lineTo(w * 0.95, h * 0.55)
    p3.close()
    c.drawPath(p3, stroke=0, fill=1)
    c.setFont("Helvetica", 8)
    c.setFillColor(C_MUTED)
    c.drawString(0.55 * inch, 0.26 * inch, f"01/01/2027  |  Annual Review  |  DIY PROJECT-4")
    c.setFillColor(colors.white)
    c.drawRightString(w - 0.55 * inch, 0.26 * inch, f"{page_no} / 10")


def pdf_fit_image(c: canvas.Canvas, path: Path, x: float, y: float, max_w: float, max_h: float) -> None:
    with Image.open(path) as im:
        iw, ih = im.size
    r = min(max_w / iw, max_h / ih)
    dw, dh = iw * r, ih * r
    c.drawImage(str(path), x + (max_w - dw) / 2, y + (max_h - dh) / 2, dw, dh)


def pdf_card(
    c: canvas.Canvas, x: float, y: float, w: float, h: float,
    fill: Any = colors.white, stroke: Any = C_BORDER, lw: float = 0.8
) -> None:
    c.setFillColor(fill)
    c.setStrokeColor(stroke)
    c.setLineWidth(lw)
    c.roundRect(x, y, w, h, 6, stroke=1, fill=1)


def pdf_wrap(c: canvas.Canvas, text: str, x: float, y: float, max_w: float, font: str, size: float, lead: float) -> float:
    c.setFont(font, size)
    words = text.split()
    line = ""
    cy = y
    for word in words:
        cand = f"{line} {word}".strip()
        if c.stringWidth(cand, font, size) <= max_w:
            line = cand
        else:
            c.drawString(x, cy, line)
            cy -= lead
            line = word
    if line:
        c.drawString(x, cy, line)
        cy -= lead
    return cy


def build_pdf(eda: dict[str, Any], metrics: dict[str, Any]) -> None:
    w, h = landscape((7.5 * inch, 13.333 * inch))
    c = canvas.Canvas(str(OUT_PDF), pagesize=(w, h))
    best = metrics["best_metrics"]
    results = metrics["models"]
    corr = eda["correlations"]
    wfh = eda["by_wfh"]
    tstats = eda["target_stats"]
    miss = eda["missing"]

    # Page 1: Title
    draw_pdf_bg(c, 1, w, h)
    for hx, hy, rad, col in [(2.1, 4.9, 0.85, "#59C3EE"), (2.9, 5.7, 0.42, "#24875D"), (4.7, 5.0, 1.05, "#38CFA2"), (4.3, 1.8, 0.45, "#42A544")]:
        c.setFillColor(colors.HexColor(col))
        c.circle(hx * inch, hy * inch, rad * inch, stroke=0, fill=1)
    c.setFillColor(C_NAVY)
    c.setFont("Helvetica-Bold", 24)
    c.drawString(6.1 * inch, 5.0 * inch, "Project Title -")
    c.setFillColor(C_BLUE)
    c.setFont("Helvetica-Bold", 24)
    pdf_wrap(c, PROJECT_TITLE, 6.1 * inch, 4.45 * inch, 4.3 * inch, "Helvetica-Bold", 24, 29)
    c.setFillColor(C_TEAL)
    c.setFont("Helvetica-Bold", 11.5)
    c.drawString(6.1 * inch, 3.55 * inch, PROJECT_SUBTITLE)
    c.setFillColor(C_SLATE)
    c.setFont("Helvetica", 10.5)
    c.drawString(6.1 * inch, 3.22 * inch, f"22,750 Records  •  {best['model']}  •  Test R² = {best['test_r2']:.4f}")
    c.setFillColor(C_NAVY)
    c.setFont("Helvetica-Bold", 15)
    c.drawString(6.1 * inch, 2.35 * inch, f"Presented by: {STUDENT_NAME}")
    c.setFillColor(C_MUTED)
    c.setFont("Helvetica", 10.5)
    c.drawString(6.1 * inch, 2.02 * inch, PROGRAM_LINE)
    c.showPage()

    # Page 2: Problem Statement
    draw_pdf_bg(c, 2, w, h)
    c.setFillColor(C_NAVY)
    c.setFont("Helvetica-Bold", 26)
    c.drawString(0.7 * inch, 6.6 * inch, "PROBLEM STATEMENT")
    pdf_card(c, 0.7 * inch, 4.2 * inch, 9.2 * inch, 2.0 * inch, C_SOFT_BLUE, C_SKY, 1.0)
    c.setFillColor(C_NAVY)
    c.setFont("Helvetica-Bold", 13.5)
    c.drawString(0.95 * inch, 5.82 * inch, "The Silent Workforce Burnout Crisis")
    cy = 5.48 * inch
    for line in [
        "•  Burnout escalates gradually through chronic over-allocation and mental fatigue before attrition occurs.",
        "•  Manual periodic surveys are slow, subjective, and fail to flag emerging high-risk employees early.",
        "•  Organizations need an automated ML tool linking daily indicators to quantified burnout risk (0.00–1.00).",
    ]:
        c.setFillColor(C_SLATE)
        cy = pdf_wrap(c, line, 0.95 * inch, cy, 8.7 * inch, "Helvetica", 11, 18) - 4
    pdf_card(c, 0.7 * inch, 1.95 * inch, 9.2 * inch, 1.95 * inch, C_LIGHT, C_BORDER, 0.9)
    c.setFillColor(C_BLUE)
    c.setFont("Helvetica-Bold", 13.5)
    c.drawString(0.95 * inch, 3.52 * inch, "Data & Modeling Challenges Addressed")
    cy = 3.18 * inch
    for line in [
        f"•  Missing values in 22,750 rows: Allocation ({miss['Resource Allocation']['count']:,}), Mental Fatigue ({miss['Mental Fatigue Score']['count']:,}), Burn Rate ({miss['Burn Rate']['count']:,}).",
        "•  Non-linear interactions across fatigue, daily hours, designation level, and WFH availability.",
        "•  Goal: Leak-free sklearn Pipeline, 5-fold CV benchmark, Django web app, batch CSV scorer & REST API.",
    ]:
        c.setFillColor(C_SLATE)
        cy = pdf_wrap(c, line, 0.95 * inch, cy, 8.7 * inch, "Helvetica", 11, 18) - 4
    for i, (val, lbl, col) in enumerate([(f"{tstats['mean']:.3f}", "Mean Burn Rate", C_BLUE), (f"{wfh['No']:.3f}", "No-WFH Avg", C_CORAL), (f"{wfh['Yes']:.3f}", "WFH Avg", C_TEAL)]):
        kx = (0.7 + i * 3.15) * inch
        pdf_card(c, kx, 0.85 * inch, 2.85 * inch, 0.88 * inch, colors.white, col, 1.2)
        c.setFillColor(col)
        c.setFont("Helvetica-Bold", 20)
        c.drawCentredString(kx + 1.425 * inch, 1.32 * inch, val)
        c.setFillColor(C_SLATE)
        c.setFont("Helvetica-Bold", 9.5)
        c.drawCentredString(kx + 1.425 * inch, 1.00 * inch, lbl)
    c.showPage()

    # Page 3: Project Description
    draw_pdf_bg(c, 3, w, h)
    c.setFillColor(C_NAVY)
    c.setFont("Helvetica-Bold", 26)
    c.drawString(0.7 * inch, 6.6 * inch, "Project Description")
    pdf_card(c, 0.7 * inch, 5.25 * inch, 9.5 * inch, 1.05 * inch, C_SOFT_BLUE, C_SKY, 0.9)
    c.setFillColor(C_SLATE)
    pdf_wrap(
        c,
        "Employees Burnout Analysis & Prediction (BurnoutGuard AI) is an end-to-end ML and Django web application "
        "built for VOIS For Tech DIY PROJECT-4. Using 22,750 employee records, it delivers automated EDA, leak-free "
        "feature engineering, 5-fold CV benchmarking, live predictions, batch CSV scoring, and wellness guidance.",
        0.92 * inch, 5.98 * inch, 9.05 * inch, "Helvetica", 11.2, 16,
    )
    steps = [
        ("1. Ingestion", "22,750 Excel rows;\n1,124 blank targets\ndropped.", C_BLUE),
        ("2. Preprocess", "Median/mode impute,\nScaler & OHE in\nsklearn Pipeline.", C_TEAL),
        ("3. Features", "Tenure, Month/Qtr,\nFatigue/Hr & Work-\nload Index.", C_GREEN),
        ("4. ML Train", f"5-fold CV on 5\nmodels; best R² =\n{best['test_r2']:.4f}.", C_NAVY),
        ("5. Web App", "Dashboard, Predict,\nBatch CSV, SQLite\n& REST API.", C_SKY),
    ]
    for i, (t, b, col) in enumerate(steps):
        sx = (0.7 + i * 1.93) * inch
        pdf_card(c, sx, 3.2 * inch, 1.78 * inch, 1.75 * inch, colors.white, col, 1.2)
        c.setFillColor(col)
        c.rect(sx, 4.55 * inch, 1.78 * inch, 0.40 * inch, stroke=0, fill=1)
        c.setFillColor(colors.white)
        c.setFont("Helvetica-Bold", 10.5)
        c.drawCentredString(sx + 0.89 * inch, 4.69 * inch, t)
        c.setFillColor(C_SLATE)
        c.setFont("Helvetica", 9.6)
        for li, ln in enumerate(b.split("\n")):
            c.drawCentredString(sx + 0.89 * inch, (4.12 - li * 0.25) * inch, ln)
    pdf_card(c, 0.7 * inch, 0.9 * inch, 4.6 * inch, 2.0 * inch, C_LIGHT, C_BORDER, 0.9)
    c.setFillColor(C_NAVY)
    c.setFont("Helvetica-Bold", 12)
    c.drawString(0.9 * inch, 2.55 * inch, "Dataset & Modeling Rigor")
    for li, ln in enumerate(["•  80/20 split: 17,300 train / 4,326 test records", "•  Zero leakage: Pipeline wraps all transforms", "•  4 Risk Tiers: Low / Moderate / High / Critical"]):
        c.setFillColor(C_SLATE)
        c.setFont("Helvetica", 10)
        c.drawString(0.9 * inch, (2.15 - li * 0.34) * inch, ln)
    pdf_card(c, 5.6 * inch, 0.9 * inch, 4.6 * inch, 2.0 * inch, C_SOFT_TEAL, C_TEAL, 0.9)
    c.setFillColor(C_NAVY)
    c.setFont("Helvetica-Bold", 12)
    c.drawString(5.8 * inch, 2.55 * inch, "Web Application Routes")
    for li, ln in enumerate(["•  /  — Dashboard & model leaderboard", "•  /predict/  — Live predictor + SQLite logs", "•  /batch/  — Bulk CSV scorer & download", "•  /insights/ & POST /api/predict/"]):
        c.setFillColor(C_SLATE)
        c.setFont("Helvetica", 10)
        c.drawString(5.8 * inch, (2.18 - li * 0.30) * inch, ln)
    c.showPage()

    # Page 4: End Users
    draw_pdf_bg(c, 4, w, h)
    c.setFillColor(C_NAVY)
    c.setFont("Helvetica-Bold", 26)
    c.drawString(0.7 * inch, 6.6 * inch, "WHO ARE THE END USERS?")
    users = [
        ("HR & People Operations", C_BLUE, ["Monitor org-wide burnout risk distributions.", "Plan mental health & workload relief policies.", "Track cohorts via Batch CSV Scoring."]),
        ("Team Managers & Leads", C_TEAL, ["Identify over-allocated teams early.", "Rebalance hours across designation levels.", "Quantify WFH stress reduction impact."]),
        ("Individual Employees", C_GREEN, ["Run private Live Predictor self-checks.", "Get Low / Moderate / High / Critical tiers.", "Receive tailored wellness recommendations."]),
        ("Wellness Coordinators & Academia", C_NAVY, ["Triage High & Critical risk cohorts.", "Integrate via POST /api/predict/ JSON API.", "Framework adapts to student burnout."]),
    ]
    for idx, (ut, uc, ub) in enumerate(users):
        ux = (0.7 + (idx % 2) * 4.88) * inch
        uy = (3.75 - (idx // 2) * 2.55) * inch
        pdf_card(c, ux, uy, 4.62 * inch, 2.2 * inch, colors.white, uc, 1.2)
        c.setFillColor(uc)
        c.rect(ux, uy + 1.76 * inch, 4.62 * inch, 0.44 * inch, stroke=0, fill=1)
        c.setFillColor(colors.white)
        c.setFont("Helvetica-Bold", 12)
        c.drawString(ux + 0.16 * inch, uy + 1.92 * inch, ut)
        for li, ln in enumerate(ub):
            c.setFillColor(C_SLATE)
            c.setFont("Helvetica", 10.2)
            c.drawString(ux + 0.16 * inch, uy + (1.35 - li * 0.40) * inch, f"•  {ln}")
    c.showPage()

    # Page 5: Technology Used
    draw_pdf_bg(c, 5, w, h)
    c.setFillColor(C_NAVY)
    c.setFont("Helvetica-Bold", 26)
    c.drawString(0.7 * inch, 6.6 * inch, "Technology Used")
    stacks = [
        ("ML & Data", C_BLUE, ["Python 3.14", "Pandas 3.1 & NumPy 2.6", "scikit-learn 1.10 (KFold)", "joblib 1.6"]),
        ("Web & API", C_TEAL, ["Django 6.0 MVC", "SQLite ORM Logs", "HTML5 / CSS3 UI", "REST JSON API"]),
        ("Analytics & Docs", C_GREEN, ["Matplotlib 3.11", "Pillow & Pygments", "python-pptx (template)", "ReportLab 5.2 PDF"]),
    ]
    for i, (st, sc, si) in enumerate(stacks):
        tx = (0.7 + i * 3.24) * inch
        pdf_card(c, tx, 3.65 * inch, 3.04 * inch, 2.4 * inch, colors.white, sc, 1.2)
        c.setFillColor(sc)
        c.rect(tx, 5.63 * inch, 3.04 * inch, 0.42 * inch, stroke=0, fill=1)
        c.setFillColor(colors.white)
        c.setFont("Helvetica-Bold", 11.5)
        c.drawCentredString(tx + 1.52 * inch, 5.78 * inch, st)
        for li, ln in enumerate(si):
            c.setFillColor(C_SLATE)
            c.setFont("Helvetica", 10.5)
            c.drawString(tx + 0.2 * inch, (5.20 - li * 0.38) * inch, f"•  {ln}")
    pdf_card(c, 0.7 * inch, 2.05 * inch, 9.52 * inch, 1.15 * inch, C_SOFT_BLUE, C_SKY, 1.0)
    c.setFillColor(C_NAVY)
    c.setFont("Helvetica-Bold", 11.5)
    c.drawString(0.92 * inch, 2.86 * inch, "END-TO-END SYSTEM ARCHITECTURE")
    c.setFillColor(C_BLUE)
    c.setFont("Helvetica-Bold", 10.8)
    c.drawString(0.92 * inch, 2.42 * inch, "Excel (22,750 rows)  →  CSV & EDA  →  Feature Eng. + Pipeline  →  5-Fold CV Model  →  Django App & API")
    pdf_card(c, 0.7 * inch, 0.9 * inch, 9.52 * inch, 0.92 * inch, C_LIGHT, C_BORDER, 0.9)
    c.setFillColor(C_NAVY)
    c.setFont("Helvetica-Bold", 11)
    c.drawString(0.92 * inch, 1.50 * inch, "Code Quality & Version Control")
    c.setFillColor(C_SLATE)
    c.setFont("Helvetica", 10)
    c.drawString(0.92 * inch, 1.14 * inch, "Pyrefly static type checking (0 errors)  •  Git & GitHub repo  •  Reproducible ML & presentation scripts")
    c.showPage()

    # Page 6: Results - Code Screenshots
    draw_pdf_bg(c, 6, w, h)
    c.setFillColor(C_NAVY)
    c.setFont("Helvetica-Bold", 26)
    c.drawString(0.6 * inch, 6.7 * inch, "RESULTS")
    c.setFillColor(C_TEAL)
    c.setFont("Helvetica-Bold", 10.8)
    c.drawString(0.6 * inch, 6.32 * inch, f"Source Code Screenshots  •  Best: {best['model']}  |  Test R² = {best['test_r2']:.4f}  |  RMSE = {best['test_rmse']:.4f}  |  MAE = {best['test_mae']:.4f}")
    cards = [
        ("ml/train_pipeline.py — Feature Engineering", SHOTS_DIR / "code_ml_pipeline.png", 0.58, 3.80),
        ("ml/train_pipeline.py — 5-Fold CV Training Loop", SHOTS_DIR / "code_model_training.png", 5.45, 3.80),
        ("predictor/ml_service.py — Live Inference Service", SHOTS_DIR / "code_django_predictor.png", 0.58, 1.32),
        ("predictor/views.py — Django App Views & Logging", SHOTS_DIR / "code_django_views.png", 5.45, 1.32),
    ]
    for cap, path, cx, cy in cards:
        pdf_card(c, cx * inch, cy * inch, 4.70 * inch, 2.30 * inch, C_LIGHT, C_BORDER, 0.8)
        c.setFillColor(C_NAVY)
        c.setFont("Helvetica-Bold", 8.8)
        c.drawString((cx + 0.1) * inch, (cy + 2.06) * inch, cap)
        pdf_fit_image(c, path, (cx + 0.06) * inch, (cy + 0.06) * inch, 4.58 * inch, 1.94 * inch)
    c.setFillColor(C_BLUE)
    c.setFont("Helvetica-Bold", 10.5)
    c.drawString(0.6 * inch, 0.82 * inch, f"Demo Link: {DEMO_URL}    |    GitHub: {GITHUB_REPO_URL}")
    c.showPage()

    # Page 7: EDA
    draw_pdf_bg(c, 7, w, h)
    c.setFillColor(C_NAVY)
    c.setFont("Helvetica-Bold", 22)
    c.drawString(0.6 * inch, 6.72 * inch, "RESULTS — Exploratory Data Analysis & Insights")
    pdf_card(c, 0.6 * inch, 3.85 * inch, 3.92 * inch, 2.60 * inch, C_SOFT_BLUE, C_SKY, 0.9)
    c.setFillColor(C_NAVY)
    c.setFont("Helvetica-Bold", 11)
    c.drawString(0.76 * inch, 6.18 * inch, "Key Dataset Findings (n = 22,750)")
    cy = 5.86 * inch
    for line in [
        f"•  Clean rows: {eda['clean_rows']:,} ({eda['dropped_target_missing']:,} blank targets dropped).",
        f"•  Imputed: Fatigue ({miss['Mental Fatigue Score']['count']:,}), Allocation ({miss['Resource Allocation']['count']:,}).",
        f"•  Corr: Fatigue {corr['Mental Fatigue Score']:.4f}, Hours {corr['Resource Allocation']:.4f}, Desig. {corr['Designation']:.4f}.",
        f"•  WFH avg: {wfh['Yes']:.3f} vs No-WFH: {wfh['No']:.3f}.",
    ]:
        c.setFillColor(C_SLATE)
        cy = pdf_wrap(c, line, 0.76 * inch, cy, 3.60 * inch, "Helvetica", 9.3, 14) - 4
    pdf_card(c, 0.6 * inch, 0.82 * inch, 3.92 * inch, 2.86 * inch, colors.white, C_BORDER, 0.8)
    c.setFillColor(C_NAVY)
    c.setFont("Helvetica-Bold", 9)
    c.drawString(0.72 * inch, 3.46 * inch, "Feature Correlation Matrix")
    pdf_fit_image(c, PLOTS_DIR / "eda_correlation.png", 0.68 * inch, 0.88 * inch, 3.76 * inch, 2.50 * inch)
    pdf_card(c, 4.72 * inch, 3.72 * inch, 5.58 * inch, 2.74 * inch, colors.white, C_BORDER, 0.8)
    c.setFillColor(C_NAVY)
    c.setFont("Helvetica-Bold", 9)
    c.drawString(4.84 * inch, 6.24 * inch, "Burn Rate Distribution & Missing Values Audit")
    pdf_fit_image(c, PLOTS_DIR / "eda_distribution_missing.png", 4.80 * inch, 3.78 * inch, 5.42 * inch, 2.38 * inch)
    pdf_card(c, 4.72 * inch, 0.82 * inch, 5.58 * inch, 2.74 * inch, colors.white, C_BORDER, 0.8)
    c.setFillColor(C_NAVY)
    c.setFont("Helvetica-Bold", 9)
    c.drawString(4.84 * inch, 3.34 * inch, "Burn Rate by WFH Setup, Gender & Designation")
    pdf_fit_image(c, PLOTS_DIR / "eda_factors.png", 4.80 * inch, 0.88 * inch, 5.42 * inch, 2.38 * inch)
    c.showPage()

    # Page 8: Model Benchmark
    draw_pdf_bg(c, 8, w, h)
    c.setFillColor(C_NAVY)
    c.setFont("Helvetica-Bold", 22)
    c.drawString(0.6 * inch, 6.72 * inch, "RESULTS — 5-Model Benchmark & Evaluation")
    pdf_card(c, 0.6 * inch, 4.18 * inch, 5.12 * inch, 2.26 * inch, colors.white, C_BORDER, 0.9)
    c.setFillColor(C_NAVY)
    c.rect(0.6 * inch, 6.06 * inch, 5.12 * inch, 0.38 * inch, stroke=0, fill=1)
    xs = [0.70, 2.66, 3.46, 4.24, 5.02]
    for hx, ht in zip(xs, ["Model", "CV RMSE", "RMSE", "MAE", "R²"]):
        c.setFillColor(colors.white)
        c.setFont("Helvetica-Bold", 9)
        c.drawString(hx * inch, 6.19 * inch, ht)
    for ri, row in enumerate(results):
        ry = 5.68 - ri * 0.36
        if ri == 0:
            c.setFillColor(C_SOFT_TEAL)
            c.rect(0.6 * inch, (ry - 0.10) * inch, 5.12 * inch, 0.36 * inch, stroke=0, fill=1)
        c.setFillColor(C_NAVY if ri == 0 else C_SLATE)
        c.setFont("Helvetica-Bold" if ri == 0 else "Helvetica", 8.8)
        label = f"{row['model']} *" if ri == 0 else row["model"]
        for hx, val in zip(xs, [label, f"{row['cv_rmse']:.4f}", f"{row['test_rmse']:.4f}", f"{row['test_mae']:.4f}", f"{row['test_r2']:.4f}"]):
            c.drawString(hx * inch, ry * inch, val)
    c.setFillColor(C_TEAL)
    c.setFont("Helvetica-Bold", 8.6)
    c.drawString(0.6 * inch, 3.92 * inch, f"* Selected: {best['model']} explains {best['test_r2'] * 100:.2f}% of Burn Rate variance.")
    pdf_card(c, 5.90 * inch, 3.78 * inch, 4.42 * inch, 2.66 * inch, colors.white, C_BORDER, 0.8)
    c.setFillColor(C_NAVY)
    c.setFont("Helvetica-Bold", 9)
    c.drawString(6.02 * inch, 6.22 * inch, "Model Comparison (RMSE & R²)")
    pdf_fit_image(c, PLOTS_DIR / "model_comparison.png", 5.96 * inch, 3.84 * inch, 4.30 * inch, 2.30 * inch)
    pdf_card(c, 0.6 * inch, 0.82 * inch, 4.78 * inch, 2.82 * inch, colors.white, C_BORDER, 0.8)
    c.setFillColor(C_NAVY)
    c.setFont("Helvetica-Bold", 9)
    c.drawString(0.72 * inch, 3.42 * inch, "Actual vs Predicted & Residuals")
    pdf_fit_image(c, PLOTS_DIR / "actual_vs_predicted.png", 0.68 * inch, 0.88 * inch, 4.62 * inch, 2.46 * inch)
    pdf_card(c, 5.54 * inch, 0.82 * inch, 4.78 * inch, 2.82 * inch, colors.white, C_BORDER, 0.8)
    c.setFillColor(C_NAVY)
    c.setFont("Helvetica-Bold", 9)
    c.drawString(5.66 * inch, 3.42 * inch, "Permutation Feature Importance")
    pdf_fit_image(c, PLOTS_DIR / "feature_importance.png", 5.60 * inch, 0.88 * inch, 4.66 * inch, 2.46 * inch)
    c.showPage()

    # Page 9: Certificate Placeholder
    draw_pdf_bg(c, 9, w, h)
    c.setFillColor(C_NAVY)
    c.setFont("Helvetica-Bold", 20)
    c.drawString(0.65 * inch, 6.62 * inch, "Upload one completion certificate of AIML Completed On VOIS Portal")
    if CERT_IMAGE_PATH is not None and CERT_IMAGE_PATH.exists():
        pdf_card(c, 0.78 * inch, 1.55 * inch, 9.15 * inch, 4.50 * inch, colors.white, C_TEAL, 1.4)
        pdf_fit_image(c, CERT_IMAGE_PATH, 0.88 * inch, 1.65 * inch, 8.95 * inch, 4.30 * inch)
    else:
        c.saveState()
        c.setDash(6, 4)
        pdf_card(c, 0.78 * inch, 1.55 * inch, 9.15 * inch, 4.50 * inch, C_LIGHT, C_BLUE, 1.5)
        c.restoreState()
        c.setFillColor(C_BLUE)
        c.setFont("Helvetica-Bold", 17)
        c.drawCentredString(5.35 * inch, 4.10 * inch, "[Insert Your VOIS Portal AIML Completion Certificate Here]")
        c.setFillColor(C_SLATE)
        c.setFont("Helvetica", 11)
        c.drawCentredString(5.35 * inch, 3.55 * inch, "Download your completion certificate (PNG / JPG) from https://voisfortech.com/category-details/354")
        c.drawCentredString(5.35 * inch, 3.22 * inch, "and insert it here (or set CERT_IMAGE_PATH in scripts/fill_official_template.py and re-run).")
    c.setFillColor(C_BLUE)
    c.setFont("Helvetica-Bold", 10.5)
    c.drawString(0.65 * inch, 0.82 * inch, f"Demo Link: {DEMO_URL}    |    GitHub: {GITHUB_REPO_URL}")
    c.showPage()

    # Page 10: Thank You
    draw_pdf_bg(c, 10, w, h)
    c.setFillColor(C_NAVY)
    c.setFont("Helvetica-Bold", 40)
    c.drawCentredString(5.45 * inch, 5.55 * inch, "Thank You")
    pdf_card(c, 1.7 * inch, 2.0 * inch, 7.5 * inch, 2.9 * inch, C_SOFT_BLUE, C_SKY, 1.2)
    c.setFillColor(C_BLUE)
    c.setFont("Helvetica-Bold", 19)
    c.drawCentredString(5.45 * inch, 4.30 * inch, PROJECT_TITLE)
    c.setFillColor(C_TEAL)
    c.setFont("Helvetica-Bold", 11.5)
    c.drawCentredString(5.45 * inch, 3.88 * inch, PROJECT_SUBTITLE)
    c.setFillColor(C_SLATE)
    c.setFont("Helvetica", 10.5)
    c.drawCentredString(5.45 * inch, 3.38 * inch, "Future Scope: Real-time HRIS integration, SHAP explainability & student burnout adaptation.")
    c.drawCentredString(5.45 * inch, 3.05 * inch, f"Questions & Discussion  •  Presented by: {STUDENT_NAME}")
    c.setFillColor(C_NAVY)
    c.setFont("Helvetica-Bold", 10.2)
    c.drawCentredString(5.45 * inch, 2.45 * inch, f"Live Demo: {DEMO_URL}   |   GitHub: {GITHUB_REPO_URL}")
    c.showPage()

    c.save()
    print(f"Saved matching 10-slide PDF preview: {OUT_PDF}")


def main() -> None:
    eda = json.loads((ARTIFACTS_DIR / "eda_summary.json").read_text(encoding="utf-8"))
    metrics = json.loads((ARTIFACTS_DIR / "model_metrics.json").read_text(encoding="utf-8"))
    build_pptx(eda, metrics)
    build_pdf(eda, metrics)


if __name__ == "__main__":
    main()
