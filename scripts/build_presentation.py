"""
Generate the completed 7-slide Annual Review presentation in BOTH formats:
  1. docs/Annual_Review_Presentation.pptx (Editable PowerPoint, 16:9)
  2. docs/Annual_Review_Presentation.pdf  (Submission-ready PDF, 16:9)

Strictly follows every guideline in the attached Annual Review PDF template:
  Slide 1: Project Title + [Student Name] + Date (1/1/2027)
  Slide 2: Problem Statement
  Slide 3: Project Description
  Slide 4: Who Are The End Users?
  Slide 5: Technology Used
  Slide 6: Results (Metrics, Plots, Demo Link, Source Code Screenshots)
  Slide 7: Thank You
"""

import json
import math
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
from reportlab.lib.colors import HexColor, white
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas

BASE_DIR = Path(__file__).resolve().parent.parent
ARTIFACTS = BASE_DIR / "ml" / "artifacts"
PLOTS = BASE_DIR / "ml" / "plots"
SHOTS = BASE_DIR / "screenshots"
DOCS = BASE_DIR / "docs"
DOCS.mkdir(parents=True, exist_ok=True)

# Palette honoring the original Annual Review PDF template
C_NAVY = "#1E4D7B"
C_DARK = "#0F2942"
C_BLUE = "#1976D2"
C_SKY = "#4FC3F7"
C_SKY_SOFT = "#E3F5FD"
C_TEAL = "#26C69A"
C_TEAL_SOFT = "#E6F8F3"
C_GREEN = "#2E9E5B"
C_TEXT = "#1E293B"
C_MUTED = "#52647A"
C_CARD = "#F7FAFC"
C_BORDER = "#D4E1EE"
C_WHITE = "#FFFFFF"

STUDENT_NAME = "[Student Name]"
PROJECT_TITLE = "BurnoutGuard AI"
PROJECT_SUBTITLE = "Workforce Burnout Rate Prediction & Analytics System"
REVIEW_DATE = "1/1/2027"
DEMO_URL = "http://127.0.0.1:8000/"


def rgb(hex_str: str) -> RGBColor:
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def set_fill(shape, hex_col: str):
    """Apply solid fill color cleanly across python-pptx AutoShape objects."""
    fill = shape.fill
    fill.solid()
    setattr(fill.fore_color, "rgb", rgb(hex_col))


def set_line(shape, hex_col: str, width_pt: float = 1.0):
    """Apply solid line color cleanly across python-pptx AutoShape objects."""
    line = shape.line
    setattr(line.color, "rgb", rgb(hex_col))
    line.width = Pt(width_pt)


def fit_image_box(img_path: Path, box_w: float, box_h: float):
    """Return (draw_w, draw_h, offset_x, offset_y) preserving aspect ratio inside box."""
    with Image.open(img_path) as im:
        iw, ih = im.size
    ratio = min(box_w / iw, box_h / ih)
    dw, dh = iw * ratio, ih * ratio
    return dw, dh, (box_w - dw) / 2, (box_h - dh) / 2


def load_data():
    eda = json.loads((ARTIFACTS / "eda_summary.json").read_text(encoding="utf-8"))
    metrics = json.loads((ARTIFACTS / "model_metrics.json").read_text(encoding="utf-8"))
    return eda, metrics


# ---------------------------------------------------------------------------
# PowerPoint Generator (python-pptx)
# ---------------------------------------------------------------------------
def pptx_add_bg_accents(slide, slide_num: int):
    # Clean white background
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = rgb(C_WHITE)

    # Right geometric ribbon matching the template PDF style
    strips = [
        (11.95, -0.2, 1.8, 7.9, C_SKY, 0),
        (12.35, -0.2, 1.5, 7.9, C_BLUE, 0),
        (12.78, -0.2, 0.9, 7.9, C_NAVY, 0),
    ]
    for x, y, w, h, col, _ in strips:
        s = slide.shapes.add_shape(MSO_SHAPE.PARALLELOGRAM, Inches(x), Inches(y), Inches(w), Inches(h))
        s.fill.solid()
        s.fill.fore_color.rgb = rgb(col)
        s.line.fill.background()

    # Accent footer bar + date/slide number
    tb = slide.shapes.add_textbox(Inches(0.55), Inches(7.05), Inches(6.0), Inches(0.3))
    p = tb.text_frame.paragraphs[0]
    p.text = f"{REVIEW_DATE}   |   Annual Review   |   {PROJECT_TITLE}"
    p.font.size = Pt(10)
    p.font.color.rgb = rgb(C_MUTED)

    num_tb = slide.shapes.add_textbox(Inches(11.0), Inches(7.05), Inches(0.7), Inches(0.3))
    np_ = num_tb.text_frame.paragraphs[0]
    np_.text = str(slide_num)
    np_.alignment = PP_ALIGN.RIGHT
    np_.font.size = Pt(10)
    np_.font.bold = True
    np_.font.color.rgb = rgb(C_NAVY)


def pptx_add_hex(slide, x, y, size, hex_col):
    sh = slide.shapes.add_shape(MSO_SHAPE.HEXAGON, Inches(x), Inches(y), Inches(size), Inches(size * 0.87))
    sh.fill.solid()
    sh.fill.fore_color.rgb = rgb(hex_col)
    sh.line.fill.background()
    return sh


def pptx_add_header(slide, tag: str, title: str):
    tag_tb = slide.shapes.add_textbox(Inches(0.65), Inches(0.38), Inches(6.0), Inches(0.28))
    tp = tag_tb.text_frame.paragraphs[0]
    tp.text = tag.upper()
    tp.font.size = Pt(10)
    tp.font.bold = True
    tp.font.color.rgb = rgb(C_BLUE)

    t_tb = slide.shapes.add_textbox(Inches(0.65), Inches(0.62), Inches(10.8), Inches(0.55))
    p = t_tb.text_frame.paragraphs[0]
    p.text = title
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = rgb(C_DARK)

    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.65), Inches(1.22), Inches(1.35), Inches(0.06))
    bar.fill.solid()
    bar.fill.fore_color.rgb = rgb(C_TEAL)
    bar.line.fill.background()


def pptx_add_card(slide, x, y, w, h, title: str, body_lines: list[str], accent=C_BLUE, bg_col=C_CARD, title_size=14, body_size=12):
    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    card.adjustments[0] = 0.04
    card.fill.solid()
    card.fill.fore_color.rgb = rgb(bg_col)
    card.line.color.rgb = rgb(C_BORDER)
    card.line.width = Pt(1)

    stripe = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y + 0.14), Inches(0.08), Inches(h - 0.28))
    stripe.fill.solid()
    stripe.fill.fore_color.rgb = rgb(accent)
    stripe.line.fill.background()

    tb = slide.shapes.add_textbox(Inches(x + 0.22), Inches(y + 0.16), Inches(w - 0.36), Inches(h - 0.28))
    tf = tb.text_frame
    tf.word_wrap = True
    p0 = tf.paragraphs[0]
    p0.text = title
    p0.font.size = Pt(title_size)
    p0.font.bold = True
    p0.font.color.rgb = rgb(C_DARK)
    p0.space_after = Pt(6)

    for line in body_lines:
        p = tf.add_paragraph()
        p.text = f"•  {line}" if len(body_lines) > 1 or title else line
        p.font.size = Pt(body_size)
        p.font.color.rgb = rgb(C_TEXT)
        p.space_after = Pt(5)


def pptx_place_image(slide, path: Path, x, y, box_w, box_h, caption: str = ""):
    dw, dh, ox, oy = fit_image_box(path, box_w, box_h)
    slide.shapes.add_picture(str(path), Inches(x + ox), Inches(y + oy), width=Inches(dw), height=Inches(dh))
    if caption:
        ctb = slide.shapes.add_textbox(Inches(x), Inches(y + box_h + 0.02), Inches(box_w), Inches(0.24))
        cp = ctb.text_frame.paragraphs[0]
        cp.text = caption
        cp.alignment = PP_ALIGN.CENTER
        cp.font.size = Pt(9.5)
        cp.font.color.rgb = rgb(C_MUTED)


def build_pptx(eda: dict, metrics: dict):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    best = metrics["best_metrics"]
    best_name = metrics["best_model"]
    miss = eda["missing"]

    # ---- Slide 1: Project Title ----
    s1 = prs.slides.add_slide(blank)
    pptx_add_bg_accents(s1, 1)
    # Template-inspired hexagons on left
    pptx_add_hex(s1, 0.85, 1.45, 1.45, C_SKY)
    pptx_add_hex(s1, 1.98, 1.05, 0.72, C_GREEN)
    pptx_add_hex(s1, 2.75, 2.65, 1.15, C_TEAL)
    pptx_add_hex(s1, 1.35, 4.95, 0.88, C_GREEN)
    pptx_add_hex(s1, 3.35, 4.45, 0.56, C_NAVY)

    # Title block
    t1 = s1.shapes.add_textbox(Inches(4.75), Inches(2.05), Inches(6.9), Inches(0.6))
    p = t1.text_frame.paragraphs[0]
    p.text = "ANNUAL REVIEW PROJECT  •  1/1/2027"
    p.font.size = Pt(12)
    p.font.bold = True
    p.font.color.rgb = rgb(C_BLUE)

    t2 = s1.shapes.add_textbox(Inches(4.75), Inches(2.48), Inches(6.9), Inches(1.5))
    tf2 = t2.text_frame
    tf2.word_wrap = True
    p = tf2.paragraphs[0]
    p.text = f"Project Title — {PROJECT_TITLE}"
    p.font.size = Pt(36)
    p.font.bold = True
    p.font.color.rgb = rgb(C_DARK)
    p2 = tf2.add_paragraph()
    p2.text = PROJECT_SUBTITLE
    p2.font.size = Pt(20)
    p2.font.color.rgb = rgb(C_NAVY)
    p2.space_before = Pt(8)

    bar = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(4.75), Inches(4.25), Inches(2.2), Inches(0.07))
    set_fill(bar, C_TEAL)
    bar.line.fill.background()

    meta = s1.shapes.add_textbox(Inches(4.75), Inches(4.52), Inches(6.8), Inches(1.3))
    mtf = meta.text_frame
    mtf.word_wrap = True
    for txt, bold, col, sz in [
        (f"Presented by:  {STUDENT_NAME}", True, C_DARK, 18),
        (f"Dataset:  {eda['raw_rows']:,} Employee Burnout Records  |  Best Model:  {best_name} (R² = {best['test_r2']:.4f})", False, C_MUTED, 13),
        (f"Live Demo URL:  {DEMO_URL}", False, C_BLUE, 13),
    ]:
        mp = mtf.add_paragraph() if mtf.paragraphs[0].text else mtf.paragraphs[0]
        mp.text = txt
        mp.font.size = Pt(sz)
        mp.font.bold = bold
        mp.font.color.rgb = rgb(col)
        mp.space_after = Pt(6)

    # ---- Slide 2: Problem Statement ----
    s2 = prs.slides.add_slide(blank)
    pptx_add_bg_accents(s2, 2)
    pptx_add_header(s2, "Slide 2 • Understanding The Challenge", "PROBLEM STATEMENT")

    pptx_add_card(
        s2, 0.65, 1.58, 6.75, 2.25,
        "The Silent Burnout Crisis",
        [
            "Employee and learner burnout develops gradually through chronic overload and mental fatigue — rarely noticed until performance collapses or attrition happens.",
            "Manual quarterly surveys are slow, subjective, and fail to flag emerging high-risk individuals in time for preventive support.",
            "Organizations lack a transparent, data-driven early warning tool that links daily workload indicators to quantified burnout risk.",
        ],
        accent=C_BLUE, bg_col=C_CARD, title_size=15, body_size=12.5,
    )
    pptx_add_card(
        s2, 0.65, 4.05, 6.75, 2.45,
        "Data & Modeling Challenges Addressed",
        [
            f"Raw dataset ({eda['raw_rows']:,} records) contains real-world missing values: Resource Allocation ({miss['Resource Allocation']['count']:,}), Mental Fatigue Score ({miss['Mental Fatigue Score']['count']:,}), and Burn Rate target ({miss['Burn Rate']['count']:,}).",
            "Strong interaction effects exist between Mental Fatigue Score, daily hours allocated, role seniority, and WFH setup availability.",
            "Goal: Build an end-to-end, leak-free ML regression pipeline + live Django web application predicting Burn Rate (0.00–1.00) with actionable recommendations.",
        ],
        accent=C_TEAL, bg_col=C_TEAL_SOFT, title_size=15, body_size=12.5,
    )

    pptx_place_image(s2, PLOTS / "eda_distribution_missing.png", 7.62, 1.75, 4.15, 2.55, "Dataset Distribution & Missing Values")
    # Key KPI callout boxes below chart
    for idx, (lbl, val, col) in enumerate([
        ("Mean Burn Rate", f"{eda['target_stats']['mean']:.3f}", C_NAVY),
        ("No-WFH Avg", f"{eda['by_wfh']['No']:.3f}", C_BLUE),
        ("WFH Avg", f"{eda['by_wfh']['Yes']:.3f}", C_GREEN),
    ]):
        bx = 7.62 + idx * 1.41
        c = s2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(bx), Inches(4.65), Inches(1.32), Inches(1.35))
        set_fill(c, col)
        c.line.fill.background()
        tb = s2.shapes.add_textbox(Inches(bx + 0.08), Inches(4.92), Inches(1.16), Inches(0.85))
        tf = tb.text_frame
        tf.word_wrap = True
        p1 = tf.paragraphs[0]
        p1.text = val
        p1.alignment = PP_ALIGN.CENTER
        p1.font.size = Pt(22)
        p1.font.bold = True
        p1.font.color.rgb = rgb(C_WHITE)
        p2 = tf.add_paragraph()
        p2.text = lbl
        p2.alignment = PP_ALIGN.CENTER
        p2.font.size = Pt(10)
        p2.font.color.rgb = rgb(C_WHITE)

    # ---- Slide 3: Project Description ----
    s3 = prs.slides.add_slide(blank)
    pptx_add_bg_accents(s3, 3)
    pptx_add_header(s3, "Slide 3 • Solution Architecture", "Project Description")

    steps = [
        ("1. Data Ingestion", f"Parsed all {eda['raw_rows']:,} Excel rows into clean CSV; audited missingness & dropped {eda['dropped_target_missing']:,} unlabeled targets.", C_SKY),
        ("2. Preprocessing", "Leak-free ColumnTransformer with median/mode imputation, StandardScaler & One-Hot encoding inside sklearn Pipeline.", C_BLUE),
        ("3. Feature Eng.", "Created Tenure Days, Join Month/Quarter, Fatigue per Hour, Workload Index & Fatigue × Allocation.", C_NAVY),
        ("4. ML Training", f"Benchmarked 5 regressors via 5-fold CV; selected {best_name} (R² = {best['test_r2']:.4f}, RMSE = {best['test_rmse']:.4f}).", C_TEAL),
        ("5. Django Web App", "Interactive dashboard, live single-record predictor, batch CSV scoring + download, SQLite logs & REST API.", C_GREEN),
    ]
    for i, (st_title, st_body, st_col) in enumerate(steps):
        sx = 0.65 + i * 2.24
        card = s3.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(sx), Inches(1.62), Inches(2.08), Inches(2.05))
        set_fill(card, C_CARD)
        set_line(card, st_col, 2)

        top = s3.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(sx), Inches(1.62), Inches(2.08), Inches(0.42))
        set_fill(top, st_col)
        top.line.fill.background()
        tt = top.text_frame.paragraphs[0]
        tt.text = st_title
        tt.alignment = PP_ALIGN.CENTER
        tt.font.size = Pt(11.5)
        tt.font.bold = True
        tt.font.color.rgb = rgb(C_WHITE)

        btb = s3.shapes.add_textbox(Inches(sx + 0.12), Inches(2.18), Inches(1.84), Inches(1.38))
        btf = btb.text_frame
        btf.word_wrap = True
        bp = btf.paragraphs[0]
        bp.text = st_body
        bp.font.size = Pt(11)
        bp.font.color.rgb = rgb(C_TEXT)

    pptx_place_image(s3, PLOTS / "eda_factors.png", 0.65, 3.92, 6.75, 2.55, "Key Burnout Drivers: WFH Setup, Gender & Designation Level")
    pptx_place_image(s3, PLOTS / "eda_correlation.png", 7.62, 3.85, 4.10, 2.65, "Feature Correlation Matrix")

    # ---- Slide 4: Who Are The End Users? ----
    s4 = prs.slides.add_slide(blank)
    pptx_add_bg_accents(s4, 4)
    pptx_add_header(s4, "Slide 4 • Target Audience & Impact", "WHO ARE THE END USERS?")

    users = [
        ("HR & People Operations", [
            "Monitor organization-wide burnout risk distributions.",
            "Design proactive mental health & workload relief initiatives.",
            "Track quarterly progress via batch CSV scoring.",
        ], C_BLUE),
        ("Team Managers & Leads", [
            "Identify over-allocated teams before exhaustion escalates.",
            "Balance project assignments across designation levels.",
            "Evaluate impact of hybrid/WFH flexibility on team stress.",
        ], C_TEAL),
        ("Individual Employees", [
            "Run confidential self-assessments through the Live Predictor.",
            "Receive immediate risk tiers (Low / Moderate / High / Critical).",
            "Follow clear, factor-specific wellness recommendations.",
        ], C_GREEN),
        ("Wellness Coordinators & Academia", [
            "Prioritize counseling & outreach for High/Critical cohorts.",
            "Integrate prediction scores via the REST JSON API (/api/predict/).",
            "Same pipeline adapts directly to student burnout tracking.",
        ], C_NAVY),
    ]
    coords = [(0.65, 1.65), (6.30, 1.65), (0.65, 4.25), (6.30, 4.25)]
    for (title, bullets, col), (ux, uy) in zip(users, coords):
        pptx_add_card(s4, ux, uy, 5.40, 2.25, title, bullets, accent=col, bg_col=C_CARD, title_size=16, body_size=12.5)

    # ---- Slide 5: Technology Used ----
    s5 = prs.slides.add_slide(blank)
    pptx_add_bg_accents(s5, 5)
    pptx_add_header(s5, "Slide 5 • Engineering Stack", "Technology Used")

    stacks = [
        ("Machine Learning & Data", [
            "Python 3.14 — core language & pipeline automation",
            "Pandas 3.1 & NumPy 2.6 — cleaning, auditing & feature engineering",
            "scikit-learn 1.10 — ColumnTransformer, KFold CV, Linear, Ridge, Tree, Random Forest, HistGradientBoosting",
            "joblib — reproducible model bundle serialization",
        ], C_BLUE, C_SKY_SOFT),
        ("Web Application & API", [
            "Django 6.0 — MVC web backend, routing & security",
            "SQLite ORM — persists live prediction logs & history",
            "HTML5 & Modern CSS3 — responsive light-theme dashboard",
            "JSON REST API — POST /api/predict/ for integrations",
        ], C_TEAL, C_TEAL_SOFT),
        ("Analytics & Presentation", [
            "Matplotlib 3.11 — high-res EDA & model evaluation plots",
            "Pillow & Pygments — IDE-style source code screenshots",
            "python-pptx — editable 16:9 Annual Review deck",
            "ReportLab — submission-ready PDF report generation",
        ], C_GREEN, C_CARD),
    ]
    for i, (stitle, sitems, scol, sbg) in enumerate(stacks):
        pptx_add_card(s5, 0.65 + i * 3.78, 1.65, 3.55, 3.45, stitle, sitems, accent=scol, bg_col=sbg, title_size=15, body_size=12)

    # Architecture strip at bottom
    arch = s5.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.65), Inches(5.45), Inches(11.12), Inches(1.15))
    set_fill(arch, C_NAVY)
    arch.line.fill.background()
    atb = s5.shapes.add_textbox(Inches(0.95), Inches(5.65), Inches(10.5), Inches(0.8))
    atf = atb.text_frame
    atf.word_wrap = True
    ap1 = atf.paragraphs[0]
    ap1.text = "SYSTEM PIPELINE FLOW"
    ap1.alignment = PP_ALIGN.CENTER
    ap1.font.size = Pt(10)
    ap1.font.bold = True
    ap1.font.color.rgb = rgb(C_SKY)
    ap2 = atf.add_paragraph()
    ap2.text = "Excel Dataset (22,750 rows)   →   Clean CSV & EDA   →   Feature Eng. + sklearn Pipeline   →   5-Fold CV Model   →   Django Dashboard & API"
    ap2.alignment = PP_ALIGN.CENTER
    ap2.font.size = Pt(13)
    ap2.font.bold = True
    ap2.font.color.rgb = rgb(C_WHITE)
    ap2.space_before = Pt(6)

    # ---- Slide 6: RESULTS (Demo Link + Screenshots of Code + Plots) ----
    s6 = prs.slides.add_slide(blank)
    pptx_add_bg_accents(s6, 6)
    pptx_add_header(s6, "Slide 6 • Verification, Outputs & Code", "RESULTS")

    # Summary metrics bar
    demo_box = s6.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.65), Inches(1.42), Inches(11.12), Inches(0.62))
    set_fill(demo_box, C_SKY_SOFT)
    set_line(demo_box, C_BLUE, 1)
    dtb = s6.shapes.add_textbox(Inches(0.85), Inches(1.52), Inches(10.7), Inches(0.42))
    dp = dtb.text_frame.paragraphs[0]
    dp.text = (
        f"Best Model: {best_name}   |   Test R²: {best['test_r2']:.4f}   |   "
        f"Test RMSE: {best['test_rmse']:.4f}   |   Test MAE: {best['test_mae']:.4f}   |   "
        f"Live Demo Link: {DEMO_URL}"
    )
    dp.font.size = Pt(12)
    dp.font.bold = True
    dp.font.color.rgb = rgb(C_DARK)

    # Left: Charts
    pptx_place_image(s6, PLOTS / "model_comparison.png", 0.65, 2.20, 5.45, 2.12, "5-Model Benchmark Comparison (5-Fold CV)")
    pptx_place_image(s6, PLOTS / "actual_vs_predicted.png", 0.65, 4.62, 5.45, 2.10, "Actual vs Predicted & Residual Distribution")

    # Right: Real Code Screenshots
    pptx_place_image(s6, SHOTS / "code_ml_pipeline.png", 6.32, 2.20, 5.45, 2.12, "Code Screenshot 1: ml/train_pipeline.py (Feature Eng.)")
    pptx_place_image(s6, SHOTS / "code_django_predictor.png", 6.32, 4.62, 5.45, 2.10, "Code Screenshot 2: predictor/ml_service.py (Inference)")

    # ---- Slide 7: Thank You ----
    s7 = prs.slides.add_slide(blank)
    pptx_add_bg_accents(s7, 7)
    pptx_add_hex(s7, 0.85, 2.75, 0.95, C_SKY)
    pptx_add_hex(s7, 1.48, 3.62, 0.58, C_TEAL)
    pptx_add_hex(s7, 10.65, 1.65, 0.72, C_GREEN)
    pptx_add_hex(s7, 10.15, 4.95, 0.95, C_BLUE)

    ty = s7.shapes.add_textbox(Inches(2.1), Inches(2.15), Inches(8.6), Inches(1.2))
    tp = ty.text_frame.paragraphs[0]
    tp.text = "Thank You"
    tp.alignment = PP_ALIGN.CENTER
    tp.font.size = Pt(54)
    tp.font.bold = True
    tp.font.color.rgb = rgb(C_DARK)

    sub = s7.shapes.add_textbox(Inches(2.4), Inches(3.38), Inches(8.0), Inches(1.7))
    stf = sub.text_frame
    stf.word_wrap = True
    for txt, col, sz, bold in [
        (f"{PROJECT_TITLE}  —  {PROJECT_SUBTITLE}", C_NAVY, 18, True),
        ("Key Future Scope: Real-time HRIS integration, SHAP explainability per individual, and direct student burnout dataset adaptation.", C_MUTED, 13, False),
        (f"Questions & Discussion   |   Demo: {DEMO_URL}   |   {STUDENT_NAME}", C_BLUE, 13, True),
    ]:
        p = stf.add_paragraph() if stf.paragraphs[0].text else stf.paragraphs[0]
        p.text = txt
        p.alignment = PP_ALIGN.CENTER
        p.font.size = Pt(sz)
        p.font.bold = bold
        p.font.color.rgb = rgb(col)
        p.space_after = Pt(12)

    out_path = DOCS / "Annual_Review_Presentation.pptx"
    prs.save(str(out_path))
    print("Saved PPTX:", out_path)


# ---------------------------------------------------------------------------
# PDF Generator (ReportLab, exact 16:9 widescreen 960 x 540 pt)
# ---------------------------------------------------------------------------
PW, PH = 960, 540


def pdf_draw_hex(c: canvas.Canvas, cx: float, cy: float, r: float, hex_col: str):
    c.saveState()
    c.setFillColor(HexColor(hex_col))
    p = c.beginPath()
    for i in range(6):
        ang = math.radians(60 * i)
        px = cx + r * math.cos(ang)
        py = cy + r * math.sin(ang)
        if i == 0:
            p.moveTo(px, py)
        else:
            p.lineTo(px, py)
    p.close()
    c.drawPath(p, stroke=0, fill=1)
    c.restoreState()


def pdf_bg(c: canvas.Canvas, slide_num: int):
    c.setFillColor(white)
    c.rect(0, 0, PW, PH, stroke=0, fill=1)

    # Diagonal geometric ribbon on right edge
    ribbons = [
        (850, 960, C_SKY),
        (882, 960, C_BLUE),
        (916, 960, C_NAVY),
    ]
    for x0, x1, col in ribbons:
        c.saveState()
        c.setFillColor(HexColor(col))
        p = c.beginPath()
        p.moveTo(x0 + 28, 0)
        p.lineTo(x1, 0)
        p.lineTo(x1, PH)
        p.lineTo(x0 - 18, PH)
        p.close()
        c.drawPath(p, stroke=0, fill=1)
        c.restoreState()

    c.setFillColor(HexColor(C_MUTED))
    c.setFont("Helvetica", 8.5)
    c.drawString(38, 16, f"{REVIEW_DATE}   |   Annual Review   |   {PROJECT_TITLE}")
    c.setFillColor(HexColor(C_NAVY))
    c.setFont("Helvetica-Bold", 9)
    c.drawRightString(838, 16, str(slide_num))


def pdf_header(c: canvas.Canvas, tag: str, title: str):
    c.setFillColor(HexColor(C_BLUE))
    c.setFont("Helvetica-Bold", 8.5)
    c.drawString(46, PH - 36, tag.upper())
    c.setFillColor(HexColor(C_DARK))
    c.setFont("Helvetica-Bold", 22)
    c.drawString(46, PH - 64, title)
    c.setFillColor(HexColor(C_TEAL))
    c.rect(46, PH - 75, 96, 4, stroke=0, fill=1)


def pdf_wrap_text(c, text, x, y, max_w, font_name, font_size, leading, color):
    c.setFont(font_name, font_size)
    c.setFillColor(HexColor(color))
    words = text.split()
    line = ""
    cur_y = y
    for w in words:
        test = (line + " " + w).strip()
        if c.stringWidth(test, font_name, font_size) <= max_w:
            line = test
        else:
            c.drawString(x, cur_y, line)
            cur_y -= leading
            line = w
    if line:
        c.drawString(x, cur_y, line)
        cur_y -= leading
    return cur_y


def pdf_card(c, x, y_top, w, h, title, bullets, accent=C_BLUE, bg_col=C_CARD, body_size=9.5):
    y_bot = y_top - h
    c.setFillColor(HexColor(bg_col))
    c.setStrokeColor(HexColor(C_BORDER))
    c.setLineWidth(0.8)
    c.roundRect(x, y_bot, w, h, 8, stroke=1, fill=1)

    c.setFillColor(HexColor(accent))
    c.rect(x, y_bot + 10, 5, h - 20, stroke=0, fill=1)

    c.setFillColor(HexColor(C_DARK))
    c.setFont("Helvetica-Bold", 11.5)
    c.drawString(x + 16, y_top - 22, title)

    cur_y = y_top - 40
    for b in bullets:
        cur_y = pdf_wrap_text(c, f"•  {b}", x + 16, cur_y, w - 28, "Helvetica", body_size, body_size + 4.2, C_TEXT)
        cur_y -= 4


def pdf_place_image(c, path: Path, x, y_top, box_w, box_h, caption=""):
    dw, dh, ox, oy = fit_image_box(path, box_w, box_h)
    c.drawImage(ImageReader(str(path)), x + ox, y_top - box_h + oy, width=dw, height=dh)
    if caption:
        c.setFont("Helvetica", 7.8)
        c.setFillColor(HexColor(C_MUTED))
        c.drawCentredString(x + box_w / 2, y_top - box_h - 11, caption)


def build_pdf(eda: dict, metrics: dict):
    out_path = DOCS / "Annual_Review_Presentation.pdf"
    c = canvas.Canvas(str(out_path), pagesize=(PW, PH))
    c.setTitle(f"{PROJECT_TITLE} — Annual Review Presentation")

    best = metrics["best_metrics"]
    best_name = metrics["best_model"]
    miss = eda["missing"]

    # Slide 1
    pdf_bg(c, 1)
    pdf_draw_hex(c, 112, 392, 54, C_SKY)
    pdf_draw_hex(c, 178, 434, 28, C_GREEN)
    pdf_draw_hex(c, 224, 304, 44, C_TEAL)
    pdf_draw_hex(c, 128, 165, 34, C_GREEN)
    pdf_draw_hex(c, 260, 198, 22, C_NAVY)

    c.setFillColor(HexColor(C_BLUE))
    c.setFont("Helvetica-Bold", 10)
    c.drawString(342, 376, "ANNUAL REVIEW PROJECT  •  1/1/2027")
    c.setFillColor(HexColor(C_DARK))
    c.setFont("Helvetica-Bold", 28)
    c.drawString(342, 336, f"Project Title — {PROJECT_TITLE}")
    c.setFillColor(HexColor(C_NAVY))
    c.setFont("Helvetica", 15.5)
    c.drawString(342, 308, PROJECT_SUBTITLE)
    c.setFillColor(HexColor(C_TEAL))
    c.rect(342, 288, 160, 4.5, stroke=0, fill=1)

    c.setFillColor(HexColor(C_DARK))
    c.setFont("Helvetica-Bold", 14)
    c.drawString(342, 252, f"Presented by:  {STUDENT_NAME}")
    c.setFillColor(HexColor(C_MUTED))
    c.setFont("Helvetica", 10.5)
    c.drawString(342, 228, f"Dataset: {eda['raw_rows']:,} Workforce Burnout Records  |  Best Model: {best_name} (R² = {best['test_r2']:.4f})")
    c.setFillColor(HexColor(C_BLUE))
    c.setFont("Helvetica-Bold", 10.5)
    c.drawString(342, 206, f"Live Demo URL: {DEMO_URL}")
    c.showPage()

    # Slide 2: Problem Statement
    pdf_bg(c, 2)
    pdf_header(c, "Slide 2 • Understanding The Challenge", "PROBLEM STATEMENT")
    pdf_card(c, 46, 444, 482, 166, "The Silent Burnout Crisis", [
        "Burnout develops gradually through chronic overload and mental fatigue, often noticed only after performance drops or attrition occurs.",
        "Manual periodic surveys are slow, subjective, and fail to flag emerging high-risk individuals early enough for preventive support.",
        "Organizations need a transparent, automated ML system linking daily indicators to quantified burnout risk.",
    ], accent=C_BLUE, bg_col=C_CARD)
    pdf_card(c, 46, 260, 482, 184, "Data & Modeling Challenges Addressed", [
        f"Raw dataset ({eda['raw_rows']:,} rows) has real missing values: Resource Allocation ({miss['Resource Allocation']['count']:,}), Mental Fatigue Score ({miss['Mental Fatigue Score']['count']:,}), Burn Rate ({miss['Burn Rate']['count']:,}).",
        "Strong interactions exist between Mental Fatigue Score, daily hours allocated, designation, and WFH availability.",
        "Goal: Deliver a leak-free ML regression pipeline and Django web application predicting Burn Rate (0.00–1.00) with tailored recommendations.",
    ], accent=C_TEAL, bg_col=C_TEAL_SOFT)
    pdf_place_image(c, PLOTS / "eda_distribution_missing.png", 548, 440, 294, 182, "Burn Rate Distribution & Missing Values")
    for idx, (lbl, val, col) in enumerate([
        ("Mean Burn Rate", f"{eda['target_stats']['mean']:.3f}", C_NAVY),
        ("No-WFH Avg", f"{eda['by_wfh']['No']:.3f}", C_BLUE),
        ("WFH Avg", f"{eda['by_wfh']['Yes']:.3f}", C_GREEN),
    ]):
        bx = 548 + idx * 100
        c.setFillColor(HexColor(col))
        c.roundRect(bx, 118, 92, 92, 8, stroke=0, fill=1)
        c.setFillColor(white)
        c.setFont("Helvetica-Bold", 17)
        c.drawCentredString(bx + 46, 168, val)
        c.setFont("Helvetica", 8)
        c.drawCentredString(bx + 46, 142, lbl)
    c.showPage()

    # Slide 3: Project Description
    pdf_bg(c, 3)
    pdf_header(c, "Slide 3 • Solution Architecture", "Project Description")
    steps = [
        ("1. Data Ingestion", f"Parsed {eda['raw_rows']:,} Excel rows into clean CSV; dropped {eda['dropped_target_missing']:,} missing targets.", C_SKY),
        ("2. Preprocessing", "Median/mode imputation, StandardScaler & One-Hot encoding in sklearn Pipeline.", C_BLUE),
        ("3. Feature Eng.", "Tenure Days, Join Month/Quarter, Fatigue/Hour, Workload Index & interactions.", C_NAVY),
        ("4. ML Training", f"5-fold CV benchmark of 5 models; {best_name} best (R² = {best['test_r2']:.4f}).", C_TEAL),
        ("5. Django App", "Live predictor, batch CSV scoring, SQLite logs, REST API & recommendations.", C_GREEN),
    ]
    for i, (st_t, st_b, st_c) in enumerate(steps):
        sx = 46 + i * 161
        c.setFillColor(HexColor(C_CARD))
        c.setStrokeColor(HexColor(st_c))
        c.setLineWidth(1.5)
        c.roundRect(sx, 300, 150, 142, 7, stroke=1, fill=1)
        c.setFillColor(HexColor(st_c))
        c.rect(sx, 412, 150, 30, stroke=0, fill=1)
        c.setFillColor(white)
        c.setFont("Helvetica-Bold", 9.5)
        c.drawCentredString(sx + 75, 423, st_t)
        pdf_wrap_text(c, st_b, sx + 10, 392, 130, "Helvetica", 8.5, 12, C_TEXT)

    pdf_place_image(c, PLOTS / "eda_factors.png", 46, 274, 488, 198, "Key Burnout Drivers: WFH Setup, Gender & Designation")
    pdf_place_image(c, PLOTS / "eda_correlation.png", 550, 276, 290, 202, "Feature Correlation Matrix")
    c.showPage()

    # Slide 4: End Users
    pdf_bg(c, 4)
    pdf_header(c, "Slide 4 • Target Audience & Impact", "WHO ARE THE END USERS?")
    users = [
        ("HR & People Operations", [
            "Monitor organization-wide burnout risk distributions.",
            "Design proactive mental health & workload relief initiatives.",
            "Track quarterly cohorts via batch CSV scoring.",
        ], C_BLUE),
        ("Team Managers & Leads", [
            "Identify over-allocated teams before exhaustion escalates.",
            "Rebalance deliverables across designation levels.",
            "Quantify impact of hybrid/WFH flexibility on stress.",
        ], C_TEAL),
        ("Individual Employees", [
            "Run private self-assessments in the Live Predictor.",
            "Get clear risk tiers (Low / Moderate / High / Critical).",
            "Receive factor-specific wellness recommendations.",
        ], C_GREEN),
        ("Wellness Coordinators & Academia", [
            "Triage High and Critical risk groups for early outreach.",
            "Integrate via JSON REST API (POST /api/predict/).",
            "Framework adapts directly to student burnout monitoring.",
        ], C_NAVY),
    ]
    for (title, bullets, col), (ux, uy) in zip(users, [(46, 438), (452, 438), (46, 250), (452, 250)]):
        pdf_card(c, ux, uy, 390, 166, title, bullets, accent=col, bg_col=C_CARD, body_size=9.5)
    c.showPage()

    # Slide 5: Technology Used
    pdf_bg(c, 5)
    pdf_header(c, "Slide 5 • Engineering Stack", "Technology Used")
    stacks = [
        ("Machine Learning & Data", [
            "Python 3.14 — core language",
            "Pandas 3.1 & NumPy 2.6 — data wrangling",
            "scikit-learn 1.10 — Pipelines, KFold CV, 5 models",
            "joblib — serialized model bundle",
        ], C_BLUE, C_SKY_SOFT),
        ("Web Application & API", [
            "Django 6.0 — MVC backend & routing",
            "SQLite ORM — live prediction logs",
            "HTML5 & CSS3 — responsive UI",
            "REST JSON API — /api/predict/",
        ], C_TEAL, C_TEAL_SOFT),
        ("Analytics & Presentation", [
            "Matplotlib 3.11 — EDA & model charts",
            "Pillow & Pygments — code screenshots",
            "python-pptx — editable PPTX deck",
            "ReportLab — PDF presentation export",
        ], C_GREEN, C_CARD),
    ]
    for i, (st, si, sc, sbg) in enumerate(stacks):
        pdf_card(c, 46 + i * 270, 438, 254, 248, st, si, accent=sc, bg_col=sbg, body_size=9.5)

    c.setFillColor(HexColor(C_NAVY))
    c.roundRect(46, 76, 796, 78, 8, stroke=0, fill=1)
    c.setFillColor(HexColor(C_SKY))
    c.setFont("Helvetica-Bold", 8.5)
    c.drawCentredString(444, 130, "END-TO-END SYSTEM PIPELINE")
    c.setFillColor(white)
    c.setFont("Helvetica-Bold", 10.5)
    c.drawCentredString(444, 104, "Excel (22,750 rows)  →  Clean CSV & EDA  →  Feature Eng. + Pipeline  →  5-Fold CV Model  →  Django App & API")
    c.showPage()

    # Slide 6: RESULTS
    pdf_bg(c, 6)
    pdf_header(c, "Slide 6 • Verification, Outputs & Code", "RESULTS")
    c.setFillColor(HexColor(C_SKY_SOFT))
    c.setStrokeColor(HexColor(C_BLUE))
    c.roundRect(46, 418, 796, 36, 6, stroke=1, fill=1)
    c.setFillColor(HexColor(C_DARK))
    c.setFont("Helvetica-Bold", 9.5)
    c.drawCentredString(
        444, 432,
        f"Best Model: {best_name}   |   Test R²: {best['test_r2']:.4f}   |   Test RMSE: {best['test_rmse']:.4f}   |   MAE: {best['test_mae']:.4f}   |   Demo Link: {DEMO_URL}"
    )

    pdf_place_image(c, PLOTS / "model_comparison.png", 46, 404, 388, 162, "5-Model Benchmark Comparison (5-Fold CV)")
    pdf_place_image(c, PLOTS / "actual_vs_predicted.png", 46, 222, 388, 160, "Actual vs Predicted & Residual Error Distribution")
    pdf_place_image(c, SHOTS / "code_ml_pipeline.png", 454, 404, 388, 162, "Code Screenshot 1: ml/train_pipeline.py")
    pdf_place_image(c, SHOTS / "code_django_predictor.png", 454, 222, 388, 160, "Code Screenshot 2: predictor/ml_service.py")
    c.showPage()

    # Slide 7: Thank You
    pdf_bg(c, 7)
    pdf_draw_hex(c, 68, 360, 32, C_SKY)
    pdf_draw_hex(c, 102, 232, 22, C_TEAL)
    pdf_draw_hex(c, 782, 412, 26, C_GREEN)
    pdf_draw_hex(c, 756, 162, 34, C_BLUE)

    c.setFillColor(HexColor(C_DARK))
    c.setFont("Helvetica-Bold", 44)
    c.drawCentredString(430, 318, "Thank You")
    c.setFillColor(HexColor(C_NAVY))
    c.setFont("Helvetica-Bold", 15)
    c.drawCentredString(430, 276, f"{PROJECT_TITLE}  —  {PROJECT_SUBTITLE}")
    c.setFillColor(HexColor(C_MUTED))
    c.setFont("Helvetica", 10.5)
    c.drawCentredString(430, 240, "Future Scope: Real-time HRIS integration, SHAP explainability, and direct student burnout dataset adaptation.")
    c.setFillColor(HexColor(C_BLUE))
    c.setFont("Helvetica-Bold", 11)
    c.drawCentredString(430, 210, f"Questions & Discussion   |   Demo: {DEMO_URL}   |   {STUDENT_NAME}")
    c.showPage()

    c.save()
    print("Saved PDF:", out_path)


def main():
    eda, metrics = load_data()
    build_pptx(eda, metrics)
    build_pdf(eda, metrics)


if __name__ == "__main__":
    main()
