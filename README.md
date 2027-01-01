# Employees Burnout Analysis & Prediction (DIY PROJECT-4)

**Category:** Artificial Intelligence — VOIS For Tech / AICTE-TIRTC Internship  
**Project Title:** Employees Burnout Analysis & Prediction (`BurnoutGuard AI`)  
**Best Model:** `HistGradientBoostingRegressor` (5-Fold CV RMSE: `0.0599`, Test RMSE: `0.0589`, Test MAE: `0.0464`, **Test R²: `0.9091`**)

> **Dataset:** 22,750 employee burnout records (`Employee ID`, `Date of Joining`, `Gender`, `Company Type`, `WFH Setup Available`, `Designation`, `Resource Allocation`, `Mental Fatigue Score`, `Burn Rate`). All EDA, modeling, plots, and live predictions use this exact provided dataset.

## Key Results Summary

| Model | 5-Fold CV RMSE | Test RMSE | Test MAE | Test R² |
|---|---:|---:|---:|---:|
| **HistGradientBoosting (Selected)** | **0.0599** | **0.0589** | **0.0464** | **0.9091** |
| Random Forest | 0.0610 | 0.0596 | 0.0467 | 0.9067 |
| Decision Tree | 0.0628 | 0.0620 | 0.0483 | 0.8990 |
| Linear Regression | 0.0693 | 0.0680 | 0.0523 | 0.8786 |
| Ridge Regression | 0.0693 | 0.0680 | 0.0523 | 0.8786 |

### Key EDA Highlights
- Raw rows: `22,750` (`1,124` missing `Burn Rate` targets dropped; `21,626` labeled rows used for `17,300` train / `4,326` test split).
- Missing feature values imputed inside a leak-free `sklearn` `ColumnTransformer` + `Pipeline`: `Resource Allocation` (`1,381`, `6.07%`), `Mental Fatigue Score` (`2,117`, `9.31%`).
- Strongest correlations with `Burn Rate`: **Mental Fatigue Score (`0.9445`)**, **Resource Allocation (`0.8563`)**, **Designation (`0.7376`)**, **Tenure Days (`0.0014`)**.
- WFH Setup impact: No-WFH avg burnout = **`0.518`** vs WFH avg burnout = **`0.396`**.

## Project Structure

```text
Employees_Burnout_Analysis_and_Prediction/
├── data/
│   ├── burnout_dataset.csv                                    # 22,750-row provided dataset
│   └── sample_batch_input.csv                                 # 15-row unlabeled demo CSV
├── docs/
│   ├── DIY_Project_Template_10_Slides.pptx                    # Original official 10-slide template
│   ├── Project_Submission_Guidelines.docx                     # Official submission guidelines
│   ├── Employees_Burnout_Analysis_and_Prediction_Submission.pptx  # Filled 10-slide submission PPTX
│   ├── Employees_Burnout_Analysis_and_Prediction_Submission.pdf   # 10-slide PDF preview
│   └── Annual_Review_Presentation.{pptx,pdf}                  # Earlier 7-slide review deck
├── ml/
│   ├── train_pipeline.py                                      # EDA, cleaning, FE, 5-model CV & plots
│   ├── artifacts/                                             # best_burnout_model.joblib & JSON metrics
│   └── plots/                                                 # High-resolution Matplotlib charts
├── screenshots/                                               # Syntax-highlighted code screenshots
├── scripts/
│   ├── make_code_screenshots.py                               # Renders crisp PNG code cards
│   ├── fill_official_template.py                              # Fills official 10-slide PPTX + PDF
│   └── build_presentation.py                                  # Earlier 7-slide deck generator
├── config/                                                    # Django 6.0 settings & URLs
├── predictor/                                                 # Django app (Dashboard, Predict, Batch, API)
├── templates/ & static/                                       # Responsive web UI
├── manage.py
├── pyrefly.toml
└── requirements.txt
```

## Quick Start

1. **Install dependencies:**
   ```powershell
   pip install -r requirements.txt
   ```
2. **Run database migrations & start the Django web app:**
   ```powershell
   python manage.py migrate
   python manage.py runserver
   ```
3. **Open:** `http://127.0.0.1:8000/`
   - `/` — Analytics Dashboard & Model Leaderboard
   - `/predict/` — Live Burnout Predictor (logs saved to SQLite)
   - `/batch/` — Batch CSV Scoring & Scored CSV Export
   - `/insights/` — Full EDA Charts, Diagnostics & Code Screenshots
   - `/review/` — Annual Review Presentation View
   - `POST /api/predict/` — JSON REST API Endpoint
4. **Re-run ML pipeline (optional — artifacts included):**
   ```powershell
   python ml/train_pipeline.py
   ```
5. **Regenerate filled 10-slide submission PPTX & PDF:**
   ```powershell
   python scripts/fill_official_template.py
   ```
   To personalize `STUDENT_NAME`, `GITHUB_REPO_URL`, or attach `CERT_IMAGE_PATH` (Slide 9), update the constants at the top of `scripts/fill_official_template.py` and re-run.

## Submission Files Checklist
- **VOIS Portal (`DIY Project Submission`):** Upload `docs/Employees_Burnout_Analysis_and_Prediction_Submission.pptx` (`.pptx` only). Ensure 100% module & feedback completion on `https://voisfortech.com/category-details/354`.
- **Slide 9 Certificate:** Insert your VOIS Portal AIML Completion Certificate image before final upload.
- **Google Form:** Submit your verified AICTE Student ID, registered email, GitHub repository URL, and final `.pptx`.
