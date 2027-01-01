"""
BurnoutGuard AI — End-to-End EDA, Feature Engineering & ML Training Pipeline
Dataset: 22,750 employee burnout records (extracted from attached Excel workbook)

Steps:
1. Load & audit raw dataset (shape, dtypes, missing values, distributions)
2. Clean data & handle missing values (drop missing target; median/group-aware imputation)
3. Engineer domain features (tenure, joining month/quarter, fatigue-workload interactions)
4. Train & compare 5 regression models with 5-fold cross-validation:
   - Linear Regression
   - Ridge Regression
   - Decision Tree Regressor
   - Random Forest Regressor
   - HistGradientBoosting Regressor
5. Select best model by test RMSE (tie-break: CV RMSE), save artifact via joblib
6. Export high-resolution EDA & evaluation plots + JSON summaries for the Django web app
"""

import json
from pathlib import Path

import joblib
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from sklearn.compose import ColumnTransformer
from sklearn.ensemble import HistGradientBoostingRegressor, RandomForestRegressor
from sklearn.impute import SimpleImputer
from sklearn.linear_model import LinearRegression, Ridge
from sklearn.metrics import mean_absolute_error, mean_squared_error, r2_score
from sklearn.model_selection import KFold, cross_val_score, train_test_split
from sklearn.pipeline import Pipeline
from sklearn.preprocessing import OneHotEncoder, StandardScaler
from sklearn.tree import DecisionTreeRegressor

BASE_DIR = Path(__file__).resolve().parent.parent
DATA_PATH = BASE_DIR / "data" / "burnout_dataset.csv"
ARTIFACTS_DIR = BASE_DIR / "ml" / "artifacts"
PLOTS_DIR = BASE_DIR / "ml" / "plots"

ARTIFACTS_DIR.mkdir(parents=True, exist_ok=True)
PLOTS_DIR.mkdir(parents=True, exist_ok=True)

# Palette aligned with the Annual Review PDF template
NAVY = "#1E4D7B"
BLUE = "#1976D2"
SKY = "#4FC3F7"
TEAL = "#26C69A"
GREEN = "#2E9E5B"
AMBER = "#F59E0B"
CORAL = "#E55353"
SLATE = "#475569"
BG_LIGHT = "#F8FAFC"

plt.rcParams.update({
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "axes.edgecolor": "#CBD5E1",
    "axes.labelcolor": "#1E293B",
    "xtick.color": "#475569",
    "ytick.color": "#475569",
    "text.color": "#0F172A",
    "axes.grid": True,
    "grid.color": "#E2E8F0",
    "grid.linestyle": "--",
    "grid.linewidth": 0.7,
    "font.family": "DejaVu Sans",
})


def engineer_features(df: pd.DataFrame) -> pd.DataFrame:
    """Create reproducible, leak-free features from raw input columns."""
    out = df.copy()
    dates = pd.Series(pd.to_datetime(out["Date of Joining"], errors="coerce"), index=out.index)
    # Reference end-of-year date so tenure reflects relative seniority within cohort
    ref_date = pd.Timestamp("2009-01-01")
    out["Tenure Days"] = (pd.Series(ref_date, index=out.index) - dates).dt.days.fillna(180).astype(float)
    out["Join Month"] = dates.dt.month.fillna(6).astype(int)
    out["Join Quarter"] = dates.dt.quarter.fillna(2).astype(int)

    # Numeric coercion
    for col in ["Designation", "Resource Allocation", "Mental Fatigue Score"]:
        out[col] = pd.to_numeric(out[col], errors="coerce")

    # Interaction features (safe when missing — NaN propagates and is imputed in pipeline)
    out["Fatigue per Hour"] = out["Mental Fatigue Score"] / (out["Resource Allocation"] + 0.5)
    out["Workload Index"] = out["Resource Allocation"] * (out["Designation"] + 1.0)
    out["Fatigue x Allocation"] = out["Mental Fatigue Score"] * out["Resource Allocation"]

    return out


NUMERIC_FEATURES = [
    "Designation",
    "Resource Allocation",
    "Mental Fatigue Score",
    "Tenure Days",
    "Join Month",
    "Join Quarter",
    "Fatigue per Hour",
    "Workload Index",
    "Fatigue x Allocation",
]
CATEGORICAL_FEATURES = ["Gender", "Company Type", "WFH Setup Available"]


def build_preprocessor() -> ColumnTransformer:
    numeric_pipe = Pipeline([
        ("imputer", SimpleImputer(strategy="median")),
        ("scaler", StandardScaler()),
    ])
    categorical_pipe = Pipeline([
        ("imputer", SimpleImputer(strategy="most_frequent")),
        ("onehot", OneHotEncoder(handle_unknown="ignore", sparse_output=False)),
    ])
    return ColumnTransformer([
        ("num", numeric_pipe, NUMERIC_FEATURES),
        ("cat", categorical_pipe, CATEGORICAL_FEATURES),
    ])


def generate_eda_plots(raw_df: pd.DataFrame, clean_df: pd.DataFrame) -> dict:
    """Compute EDA statistics and save clean, publication-ready charts."""
    missing_info = {}
    for col in raw_df.columns:
        miss_arr = np.asarray(raw_df[col].isna(), dtype=bool)
        missing_info[col] = {
            "count": int(np.asarray(np.sum(miss_arr)).item()),
            "pct": round(float(np.asarray(np.mean(miss_arr)).item()) * 100.0, 2),
        }

    # 1. Burn Rate Distribution + Missing Values Audit
    burn_arr = np.asarray(clean_df["Burn Rate"], dtype=float)
    mean_br = float(np.asarray(np.nanmean(burn_arr)).item())
    median_br = float(np.asarray(np.nanmedian(burn_arr)).item())
    fig, axes = plt.subplots(1, 2, figsize=(11.5, 4.4), dpi=160)
    axes[0].hist(burn_arr, bins=32, color=BLUE, edgecolor="white", alpha=0.9)
    axes[0].axvline(mean_br, color=CORAL, linestyle="--", linewidth=1.8, label=f"Mean = {mean_br:.3f}")
    axes[0].axvline(median_br, color=TEAL, linestyle="-.", linewidth=1.8, label=f"Median = {median_br:.3f}")
    axes[0].set_title("Distribution of Burn Rate (n = {:,})".format(len(clean_df)), fontweight="bold", pad=10)
    axes[0].set_xlabel("Burn Rate (0.0 = None, 1.0 = Extreme)")
    axes[0].set_ylabel("Employee Count")
    axes[0].legend(frameon=True, facecolor="white")

    miss_cols = [c for c, v in missing_info.items() if v["count"] > 0]
    miss_vals = [missing_info[c]["count"] for c in miss_cols]
    miss_pcts = [missing_info[c]["pct"] for c in miss_cols]
    bars = axes[1].barh(miss_cols, miss_vals, color=[SKY, TEAL, NAVY][: len(miss_cols)], edgecolor="white", height=0.52)
    axes[1].set_title("Missing Values Audit (Raw Dataset: 22,750 Rows)", fontweight="bold", pad=10)
    axes[1].set_xlabel("Missing Records Count")
    for bar, val, pct in zip(bars, miss_vals, miss_pcts):
        axes[1].text(val + 35, bar.get_y() + bar.get_height() / 2, f"{val:,} ({pct}%)", va="center", fontsize=9.5, fontweight="bold")
    axes[1].set_xlim(0, max(miss_vals) * 1.32)
    fig.tight_layout(pad=1.6)
    fig.savefig(PLOTS_DIR / "eda_distribution_missing.png", bbox_inches="tight")
    plt.close(fig)

    # 2. Correlation Heatmap (numeric columns)
    corr_cols = ["Designation", "Resource Allocation", "Mental Fatigue Score", "Tenure Days", "Burn Rate"]
    corr_df = clean_df[corr_cols].corr()
    fig, ax = plt.subplots(figsize=(6.8, 5.2), dpi=160)
    im = ax.imshow(corr_df.values, cmap="YlGnBu", vmin=-0.2, vmax=1.0)
    ax.set_xticks(range(len(corr_cols)))
    ax.set_yticks(range(len(corr_cols)))
    short_labels = ["Designation", "Resource\nAllocation", "Mental Fatigue\nScore", "Tenure\nDays", "Burn Rate"]
    ax.set_xticklabels(short_labels, fontsize=9)
    ax.set_yticklabels(short_labels, fontsize=9)
    for i in range(len(corr_cols)):
        for j in range(len(corr_cols)):
            v = corr_df.values[i, j]
            txt_color = "white" if v > 0.62 else "#0F172A"
            ax.text(j, i, f"{v:.3f}", ha="center", va="center", color=txt_color, fontweight="bold", fontsize=9.5)
    cbar = fig.colorbar(im, ax=ax, shrink=0.82)
    cbar.set_label("Pearson Correlation")
    ax.set_title("Feature Correlation Matrix", fontweight="bold", pad=12)
    ax.grid(False)
    fig.tight_layout()
    fig.savefig(PLOTS_DIR / "eda_correlation.png", bbox_inches="tight")
    plt.close(fig)

    # 3. Burn Rate by Key Factors (WFH, Gender, Company Type, Designation)
    fig, axes = plt.subplots(1, 3, figsize=(12.4, 4.1), dpi=160)
    wfh_grp = clean_df.groupby("WFH Setup Available")["Burn Rate"].mean()
    bars0 = axes[0].bar(wfh_grp.index, wfh_grp.values, color=[NAVY, TEAL], width=0.52)
    axes[0].set_title("Avg Burn Rate by WFH Setup", fontweight="bold")
    axes[0].set_ylim(0, 0.68)
    for b in bars0:
        axes[0].text(b.get_x() + b.get_width() / 2, b.get_height() + 0.015, f"{b.get_height():.3f}", ha="center", fontweight="bold")

    gen_grp = clean_df.groupby("Gender")["Burn Rate"].mean()
    bars1 = axes[1].bar(gen_grp.index, gen_grp.values, color=[BLUE, SKY], width=0.52)
    axes[1].set_title("Avg Burn Rate by Gender", fontweight="bold")
    axes[1].set_ylim(0, 0.68)
    for b in bars1:
        axes[1].text(b.get_x() + b.get_width() / 2, b.get_height() + 0.015, f"{b.get_height():.3f}", ha="center", fontweight="bold")

    des_grp = clean_df.groupby("Designation")["Burn Rate"].mean()
    bars2 = axes[2].bar(des_grp.index.astype(str), des_grp.values, color=GREEN, width=0.6)
    axes[2].set_title("Avg Burn Rate by Designation Level", fontweight="bold")
    axes[2].set_xlabel("Designation (0 = Entry, 5 = Senior)")
    axes[2].set_ylim(0, 0.96)
    for b in bars2:
        axes[2].text(b.get_x() + b.get_width() / 2, b.get_height() + 0.018, f"{b.get_height():.2f}", ha="center", fontsize=8.8, fontweight="bold")

    for ax in axes:
        ax.set_ylabel("Mean Burn Rate")
    fig.tight_layout(pad=1.4)
    fig.savefig(PLOTS_DIR / "eda_factors.png", bbox_inches="tight")
    plt.close(fig)

    # 4. Mental Fatigue vs Burn Rate scatter (sampled for readability)
    sample = clean_df.dropna(subset=["Mental Fatigue Score", "Resource Allocation"]).sample(n=min(2500, len(clean_df)), random_state=42)
    fig, ax = plt.subplots(figsize=(7.6, 4.6), dpi=160)
    sc = ax.scatter(
        sample["Mental Fatigue Score"],
        sample["Burn Rate"],
        c=sample["Resource Allocation"],
        cmap="viridis",
        alpha=0.55,
        s=18,
        edgecolors="none",
    )
    cb = fig.colorbar(sc, ax=ax)
    cb.set_label("Resource Allocation (Hours/Day)")
    ax.set_title("Mental Fatigue Score vs Burn Rate (Colored by Hours Allocated)", fontweight="bold", pad=10)
    ax.set_xlabel("Mental Fatigue Score (0–10)")
    ax.set_ylabel("Burn Rate (0–1)")
    fig.tight_layout()
    fig.savefig(PLOTS_DIR / "eda_fatigue_scatter.png", bbox_inches="tight")
    plt.close(fig)

    # Risk tier breakdown
    bins = [-0.01, 0.30, 0.55, 0.75, 1.01]
    labels = ["Low (0.00–0.30)", "Moderate (0.31–0.55)", "High (0.56–0.75)", "Critical (0.76–1.00)"]
    risk_counts = pd.cut(clean_df["Burn Rate"], bins=bins, labels=labels).value_counts().reindex(labels)

    # Monthly join averages
    monthly = clean_df.groupby("Join Month")["Burn Rate"].mean().round(4).to_dict()

    # Designation averages
    desig_stats = clean_df.groupby("Designation")["Burn Rate"].agg(["count", "mean"]).reset_index()

    target_miss_arr = np.asarray(raw_df["Burn Rate"].isna(), dtype=bool)
    dup_arr = np.asarray(raw_df.duplicated(), dtype=bool)
    eda_summary = {
        "raw_rows": len(raw_df),
        "raw_cols": raw_df.shape[1],
        "clean_rows": len(clean_df),
        "dropped_target_missing": int(np.asarray(np.sum(target_miss_arr)).item()),
        "duplicates": int(np.asarray(np.sum(dup_arr)).item()),
        "missing": missing_info,
        "target_stats": {
            "mean": round(mean_br, 4),
            "median": round(median_br, 4),
            "std": round(float(np.asarray(np.nanstd(burn_arr, ddof=1)).item()), 4),
            "min": round(float(np.asarray(np.nanmin(burn_arr)).item()), 4),
            "max": round(float(np.asarray(np.nanmax(burn_arr)).item()), 4),
            "q25": round(float(np.asarray(np.nanquantile(burn_arr, 0.25)).item()), 4),
            "q75": round(float(np.asarray(np.nanquantile(burn_arr, 0.75)).item()), 4),
        },
        "risk_tiers": {str(k): v for k, v in risk_counts.items()},
        "by_wfh": {k: round(float(v), 4) for k, v in wfh_grp.items()},
        "by_gender": {k: round(float(v), 4) for k, v in gen_grp.items()},
        "by_company_type": {k: round(float(v), 4) for k, v in clean_df.groupby("Company Type")["Burn Rate"].mean().items()},
        "by_designation": [
            {"level": int(r["Designation"]), "count": int(r["count"]), "mean": round(float(r["mean"]), 4)}
            for _, r in desig_stats.iterrows()
        ],
        "by_month": {str(int(k)): float(v) for k, v in monthly.items()},
        "correlations": {
            str(k): round(float(np.asarray(v, dtype=float).item()), 4)
            for k, v in corr_df["Burn Rate"].drop("Burn Rate").items()
        },
        "histogram": {
            "counts": [int(x) for x in np.histogram(clean_df["Burn Rate"], bins=20, range=(0, 1))[0]],
            "labels": [f"{i*0.05:.2f}" for i in range(20)],
        },
    }
    return eda_summary


def generate_model_plots(results: list, best_name: str, y_test: pd.Series, y_pred: np.ndarray, feature_imp: list):
    """Save model comparison, actual-vs-predicted, residual, and feature importance charts."""
    # 1. Model Comparison Bar Chart
    names = [r["model"] for r in results]
    r2s = [r["test_r2"] for r in results]
    rmses = [r["test_rmse"] for r in results]

    fig, axes = plt.subplots(1, 2, figsize=(11.6, 4.3), dpi=160)
    colors = [GREEN if n == best_name else BLUE for n in names]
    b1 = axes[0].barh(names, r2s, color=colors, height=0.56)
    axes[0].set_title("Model Comparison — Test R² Score (Higher is Better)", fontweight="bold")
    axes[0].set_xlim(min(r2s) - 0.05, 1.0)
    axes[0].invert_yaxis()
    for bar, v in zip(b1, r2s):
        axes[0].text(v + 0.004, bar.get_y() + bar.get_height() / 2, f"{v:.4f}", va="center", fontsize=9, fontweight="bold")

    b2 = axes[1].barh(names, rmses, color=colors, height=0.56)
    axes[1].set_title("Model Comparison — Test RMSE (Lower is Better)", fontweight="bold")
    axes[1].set_xlim(0, max(rmses) * 1.25)
    axes[1].invert_yaxis()
    for bar, v in zip(b2, rmses):
        axes[1].text(v + 0.002, bar.get_y() + bar.get_height() / 2, f"{v:.4f}", va="center", fontsize=9, fontweight="bold")

    fig.tight_layout(pad=1.6)
    fig.savefig(PLOTS_DIR / "model_comparison.png", bbox_inches="tight")
    plt.close(fig)

    # 2. Actual vs Predicted + Residuals
    residuals = y_test.values - y_pred
    fig, axes = plt.subplots(1, 2, figsize=(11.4, 4.4), dpi=160)
    idx = np.random.default_rng(42).choice(len(y_test), size=min(1800, len(y_test)), replace=False)
    axes[0].scatter(y_test.values[idx], y_pred[idx], alpha=0.4, s=16, color=BLUE, edgecolors="none")
    axes[0].plot([0, 1], [0, 1], color=CORAL, linestyle="--", linewidth=1.8, label="Ideal Fit (y = x)")
    axes[0].set_title(f"{best_name} — Actual vs Predicted Burn Rate", fontweight="bold")
    axes[0].set_xlabel("Actual Burn Rate")
    axes[0].set_ylabel("Predicted Burn Rate")
    axes[0].legend()

    axes[1].hist(residuals, bins=36, color=TEAL, edgecolor="white", alpha=0.92)
    axes[1].axvline(0, color=NAVY, linestyle="--", linewidth=1.6)
    axes[1].set_title("Residual Error Distribution (Actual − Predicted)", fontweight="bold")
    axes[1].set_xlabel("Residual")
    axes[1].set_ylabel("Count")
    fig.tight_layout(pad=1.5)
    fig.savefig(PLOTS_DIR / "actual_vs_predicted.png", bbox_inches="tight")
    plt.close(fig)

    # 3. Feature Importance Chart
    top_feats = feature_imp[:10]
    f_names = [f["feature"] for f in top_feats]
    f_vals = [f["importance"] for f in top_feats]
    fig, ax = plt.subplots(figsize=(8.0, 4.4), dpi=160)
    bars = ax.barh(f_names, f_vals, color=NAVY, height=0.58)
    ax.invert_yaxis()
    ax.set_title(f"Top Feature Importances ({best_name})", fontweight="bold")
    ax.set_xlabel("Normalized Importance (Permutation / Gain)")
    ax.set_xlim(0, max(f_vals) * 1.24)
    for bar, v in zip(bars, f_vals):
        ax.text(v + max(f_vals) * 0.015, bar.get_y() + bar.get_height() / 2, f"{v:.3f}", va="center", fontsize=9, fontweight="bold")
    fig.tight_layout()
    fig.savefig(PLOTS_DIR / "feature_importance.png", bbox_inches="tight")
    plt.close(fig)


def compute_normalized_importances(pipeline: Pipeline, X_test: pd.DataFrame, y_test: pd.Series) -> list:
    """Compute human-readable, normalized permutation importances over input columns."""
    from sklearn.inspection import permutation_importance

    sample_idx = np.random.default_rng(42).choice(len(X_test), size=min(2000, len(X_test)), replace=False)
    perm = permutation_importance(
        pipeline,
        X_test.iloc[sample_idx],
        y_test.iloc[sample_idx],
        n_repeats=6,
        random_state=42,
        scoring="r2",
    )
    raw_imp = np.maximum(np.asarray(perm["importances_mean"], dtype=float), 0.0)
    total = raw_imp.sum() if raw_imp.sum() > 0 else 1.0
    items = [
        {"feature": col, "importance": round(float(val / total), 4)}
        for col, val in zip(X_test.columns, raw_imp)
    ]
    items.sort(key=lambda x: x["importance"], reverse=True)
    return items


def main():
    print("Loading raw dataset:", DATA_PATH)
    raw_df = pd.read_csv(DATA_PATH)
    print(f"Raw shape: {raw_df.shape}")

    # Drop rows without ground-truth target
    clean_df = raw_df.dropna(subset=["Burn Rate"]).copy()
    clean_df["Burn Rate"] = pd.to_numeric(clean_df["Burn Rate"], errors="coerce")
    clean_df = clean_df.dropna(subset=["Burn Rate"]).reset_index(drop=True)
    clean_df = engineer_features(clean_df)

    print("Generating EDA statistics and plots...")
    eda_summary = generate_eda_plots(raw_df, clean_df)

    feature_cols = NUMERIC_FEATURES + CATEGORICAL_FEATURES
    X = clean_df[feature_cols]
    y = clean_df["Burn Rate"]

    X_train, X_test, y_train, y_test = train_test_split(
        X, y, test_size=0.20, random_state=42
    )
    print(f"Train size: {len(X_train):,} | Test size: {len(X_test):,}")

    candidate_models = {
        "Linear Regression": LinearRegression(),
        "Ridge Regression": Ridge(alpha=1.0),
        "Decision Tree": DecisionTreeRegressor(max_depth=8, min_samples_leaf=20, random_state=42),
        "Random Forest": RandomForestRegressor(
            n_estimators=140, max_depth=14, min_samples_leaf=6, random_state=42, n_jobs=-1
        ),
        "HistGradientBoosting": HistGradientBoostingRegressor(
            max_iter=260, learning_rate=0.05, max_depth=6, l2_regularization=0.1, random_state=42
        ),
    }

    kf = KFold(n_splits=5, shuffle=True, random_state=42)
    results = []
    fitted_pipelines = {}

    for name, reg in candidate_models.items():
        pipe = Pipeline([
            ("preprocessor", build_preprocessor()),
            ("model", reg),
        ])
        cv_neg_rmse = cross_val_score(
            pipe, X_train, y_train, cv=kf, scoring="neg_root_mean_squared_error", n_jobs=-1
        )
        pipe.fit(X_train, y_train)
        preds = np.clip(pipe.predict(X_test), 0.0, 1.0)
        rmse = float(np.sqrt(mean_squared_error(y_test, preds)))
        mae = float(mean_absolute_error(y_test, preds))
        r2 = float(r2_score(y_test, preds))

        results.append({
            "model": name,
            "cv_rmse": round(float(-cv_neg_rmse.mean()), 4),
            "cv_rmse_std": round(float(cv_neg_rmse.std()), 4),
            "test_rmse": round(rmse, 4),
            "test_mae": round(mae, 4),
            "test_r2": round(r2, 4),
        })
        fitted_pipelines[name] = (pipe, preds)
        print(f"  {name:22s} | CV RMSE: {-cv_neg_rmse.mean():.4f} | Test RMSE: {rmse:.4f} | MAE: {mae:.4f} | R²: {r2:.4f}")

    # Sort best first (lowest Test RMSE)
    results.sort(key=lambda r: (r["test_rmse"], r["cv_rmse"]))
    best_name = str(results[0]["model"])
    best_pipe, best_preds = fitted_pipelines[best_name]
    print(f"\nBest Model Selected: {best_name} (Test R² = {results[0]['test_r2']:.4f}, RMSE = {results[0]['test_rmse']:.4f})")

    print("Computing permutation feature importances...")
    feature_imp = compute_normalized_importances(best_pipe, X_test, y_test)

    print("Generating model diagnostic plots...")
    generate_model_plots(results, best_name, y_test, best_preds, feature_imp)

    # Save best model bundle
    bundle = {
        "pipeline": best_pipe,
        "best_model_name": best_name,
        "feature_cols": feature_cols,
        "numeric_features": NUMERIC_FEATURES,
        "categorical_features": CATEGORICAL_FEATURES,
        "metrics": results[0],
    }
    joblib.dump(bundle, ARTIFACTS_DIR / "best_burnout_model.joblib")

    # Save JSON summaries for web dashboard & presentation generator
    metrics_payload = {
        "best_model": best_name,
        "train_rows": len(X_train),
        "test_rows": len(X_test),
        "cv_folds": 5,
        "models": results,
        "feature_importances": feature_imp,
        "best_metrics": results[0],
    }
    (ARTIFACTS_DIR / "model_metrics.json").write_text(json.dumps(metrics_payload, indent=2, default=int), encoding="utf-8")
    (ARTIFACTS_DIR / "eda_summary.json").write_text(json.dumps(eda_summary, indent=2, default=int), encoding="utf-8")

    # Save a small sample CSV for batch prediction demos
    sample_batch = raw_df.dropna(subset=["Resource Allocation", "Mental Fatigue Score"]).head(15).drop(columns=["Burn Rate"])
    sample_batch.to_csv(BASE_DIR / "data" / "sample_batch_input.csv", index=False)

    print("Pipeline complete! Artifacts saved to:", ARTIFACTS_DIR)


if __name__ == "__main__":
    main()
