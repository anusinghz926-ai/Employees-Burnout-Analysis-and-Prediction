"""
ML Inference Service for BurnoutGuard AI.
Loads the trained scikit-learn pipeline once and serves real-time & batch predictions,
risk classifications, and evidence-based wellness recommendations.
"""
import json
from functools import lru_cache
from pathlib import Path

import joblib
import numpy as np
import pandas as pd
from django.conf import settings

from ml.train_pipeline import engineer_features

ARTIFACTS_DIR = Path(settings.ML_ARTIFACTS_DIR)
MODEL_PATH = ARTIFACTS_DIR / "best_burnout_model.joblib"
METRICS_PATH = ARTIFACTS_DIR / "model_metrics.json"
EDA_PATH = ARTIFACTS_DIR / "eda_summary.json"


@lru_cache(maxsize=1)
def load_model_bundle():
    return joblib.load(MODEL_PATH)


@lru_cache(maxsize=1)
def load_metrics():
    return json.loads(METRICS_PATH.read_text(encoding="utf-8"))


@lru_cache(maxsize=1)
def load_eda_summary():
    return json.loads(EDA_PATH.read_text(encoding="utf-8"))


def classify_risk(score: float) -> dict:
    if score <= 0.30:
        return {"tier": "Low", "color": "low", "summary": "Healthy sustainable workload balance."}
    if score <= 0.55:
        return {"tier": "Moderate", "color": "moderate", "summary": "Watch for rising fatigue or extended hours."}
    if score <= 0.75:
        return {"tier": "High", "color": "high", "summary": "Elevated burnout risk — proactive relief advised."}
    return {"tier": "Critical", "color": "critical", "summary": "Severe burnout risk — immediate intervention needed."}


def build_recommendations(record: dict, score: float) -> list[str]:
    tips = []
    fatigue = float(record.get("Mental Fatigue Score", 0))
    hours = float(record.get("Resource Allocation", 0))
    wfh = record.get("WFH Setup Available", "No")
    designation = int(record.get("Designation", 0))

    if fatigue >= 7.0:
        tips.append("Mental fatigue is critically high (≥ 7/10): schedule restorative breaks, cognitive offloading, and a confidential check-in.")
    elif fatigue >= 5.0:
        tips.append("Mental fatigue is trending upward: introduce focus blocks and limit back-to-back meetings.")

    if hours >= 7:
        tips.append(f"Daily allocation is heavy ({hours:.0f} hrs/day): rebalance deliverables or delegate lower-priority tasks.")
    elif hours >= 5:
        tips.append(f"Monitor workload ({hours:.0f} hrs/day) to prevent spillover into personal recovery hours.")

    if wfh == "No":
        tips.append("No WFH setup available: offering flexible hybrid days can measurably reduce daily commute stress and fatigue.")

    if designation >= 3 and score >= 0.56:
        tips.append("Senior role with high burnout signal: review decision-load, team bandwidth, and uninterrupted deep-work windows.")

    if not tips:
        tips.append("Maintain current pacing, regular recovery breaks, and periodic check-ins to sustain low burnout risk.")
    return tips


def predict_single(payload: dict) -> dict:
    bundle = load_model_bundle()
    pipeline = bundle["pipeline"]
    feature_cols = bundle["feature_cols"]

    df = pd.DataFrame([{
        "Date of Joining": payload.get("Date of Joining", "2008-06-15"),
        "Gender": payload.get("Gender", "Female"),
        "Company Type": payload.get("Company Type", "Service"),
        "WFH Setup Available": payload.get("WFH Setup Available", "Yes"),
        "Designation": int(payload.get("Designation", 2)),
        "Resource Allocation": float(payload.get("Resource Allocation", 4)),
        "Mental Fatigue Score": float(payload.get("Mental Fatigue Score", 5.0)),
    }])
    df_feat = engineer_features(df)
    pred = float(np.clip(pipeline.predict(df_feat[feature_cols])[0], 0.0, 1.0))
    risk = classify_risk(pred)

    return {
        "burn_rate": round(pred, 4),
        "burn_rate_pct": round(pred * 100, 1),
        "risk_tier": risk["tier"],
        "risk_color": risk["color"],
        "risk_summary": risk["summary"],
        "model_used": bundle["best_model_name"],
        "recommendations": build_recommendations(payload, pred),
        "engineered": {
            "tenure_days": int(df_feat["Tenure Days"].iloc[0]),
            "fatigue_per_hour": round(float(df_feat["Fatigue per Hour"].iloc[0]), 2),
            "workload_index": round(float(df_feat["Workload Index"].iloc[0]), 1),
        },
    }


def predict_batch_dataframe(raw_df: pd.DataFrame) -> pd.DataFrame:
    bundle = load_model_bundle()
    pipeline = bundle["pipeline"]
    feature_cols = bundle["feature_cols"]

    required = [
        "Date of Joining",
        "Gender",
        "Company Type",
        "WFH Setup Available",
        "Designation",
        "Resource Allocation",
        "Mental Fatigue Score",
    ]
    missing_cols = [c for c in required if c not in raw_df.columns]
    if missing_cols:
        raise ValueError(f"Missing required columns: {', '.join(missing_cols)}")

    df_feat = engineer_features(raw_df)
    preds = np.clip(pipeline.predict(df_feat[feature_cols]), 0.0, 1.0)

    out = raw_df.copy()
    out["Predicted Burn Rate"] = np.round(preds, 4)
    out["Risk Tier"] = [classify_risk(float(p))["tier"] for p in preds]
    return out
