import io
import json
from datetime import date
from pathlib import Path

import numpy as np
import pandas as pd
from django.conf import settings
from django.http import FileResponse, Http404, HttpResponse, JsonResponse
from django.shortcuts import render
from django.views.decorators.csrf import csrf_exempt
from django.views.decorators.http import require_POST

from .ml_service import (
    load_eda_summary,
    load_metrics,
    load_model_bundle,
    predict_batch_dataframe,
    predict_single,
)
from .models import PredictionLog


def dashboard(request):
    eda = load_eda_summary()
    metrics = load_metrics()
    recent_logs = PredictionLog.objects.all()[:6]
    context = {
        "active_nav": "dashboard",
        "eda": eda,
        "metrics": metrics,
        "eda_json": json.dumps(eda),
        "metrics_json": json.dumps(metrics),
        "recent_logs": recent_logs,
        "high_critical_pct": round(
            (eda["risk_tiers"]["High (0.56–0.75)"] + eda["risk_tiers"]["Critical (0.76–1.00)"])
            / eda["clean_rows"]
            * 100,
            1,
        ),
    }
    return render(request, "dashboard.html", context)


def predict_view(request):
    result = None
    form_data = {
        "employee_label": "EMP-CHECK-01",
        "date_of_joining": "2008-06-15",
        "gender": "Female",
        "company_type": "Service",
        "wfh_setup_available": "No",
        "designation": 3,
        "resource_allocation": 6,
        "mental_fatigue_score": 6.8,
    }

    if request.method == "POST":
        try:
            form_data = {
                "employee_label": request.POST.get("employee_label", "Individual Check").strip() or "Individual Check",
                "date_of_joining": request.POST.get("date_of_joining", "2008-06-15"),
                "gender": request.POST.get("gender", "Female"),
                "company_type": request.POST.get("company_type", "Service"),
                "wfh_setup_available": request.POST.get("wfh_setup_available", "No"),
                "designation": int(request.POST.get("designation", 2)),
                "resource_allocation": float(request.POST.get("resource_allocation", 4)),
                "mental_fatigue_score": float(request.POST.get("mental_fatigue_score", 5.0)),
            }
            payload = {
                "Date of Joining": form_data["date_of_joining"],
                "Gender": form_data["gender"],
                "Company Type": form_data["company_type"],
                "WFH Setup Available": form_data["wfh_setup_available"],
                "Designation": form_data["designation"],
                "Resource Allocation": form_data["resource_allocation"],
                "Mental Fatigue Score": form_data["mental_fatigue_score"],
            }
            result = predict_single(payload)

            # Persist log entry for dashboard history
            PredictionLog.objects.create(
                employee_label=form_data["employee_label"],
                date_of_joining=date.fromisoformat(form_data["date_of_joining"]),
                gender=form_data["gender"],
                company_type=form_data["company_type"],
                wfh_setup_available=form_data["wfh_setup_available"],
                designation=form_data["designation"],
                resource_allocation=form_data["resource_allocation"],
                mental_fatigue_score=form_data["mental_fatigue_score"],
                predicted_burn_rate=result["burn_rate"],
                risk_tier=result["risk_tier"],
                model_used=result["model_used"],
            )
        except Exception as exc:
            result = {"error": str(exc)}

    recent_logs = PredictionLog.objects.all()[:8]
    bundle = load_model_bundle()
    return render(
        request,
        "predict.html",
        {
            "active_nav": "predict",
            "form_data": form_data,
            "result": result,
            "recent_logs": recent_logs,
            "best_model_name": bundle["best_model_name"],
        },
    )


def batch_view(request):
    error = None
    rows = None
    columns = None
    summary = None
    csv_token_ready = False

    if request.method == "POST":
        try:
            if request.POST.get("use_sample") == "1":
                sample_path = Path(settings.DATA_DIR) / "sample_batch_input.csv"
                raw_df = pd.read_csv(sample_path)
            elif "csv_file" in request.FILES:
                uploaded = request.FILES["csv_file"]
                raw_df = pd.read_csv(io.TextIOWrapper(uploaded.file, encoding="utf-8"))
            else:
                raise ValueError("Please upload a CSV file or click 'Score Sample Dataset'.")

            if len(raw_df) > 5000:
                raw_df = raw_df.head(5000)

            scored = predict_batch_dataframe(raw_df)
            request.session["last_batch_csv"] = scored.to_csv(index=False)
            csv_token_ready = True

            tier_counts = scored["Risk Tier"].value_counts().to_dict()
            pred_vals = np.asarray(scored["Predicted Burn Rate"], dtype=float)
            summary = {
                "total": len(scored),
                "avg_burn_rate": round(float(np.asarray(np.mean(pred_vals)).item()), 4),
                "max_burn_rate": round(float(np.asarray(np.max(pred_vals)).item()), 4),
                "high_critical": tier_counts.get("High", 0) + tier_counts.get("Critical", 0),
                "tier_counts": {
                    "Low": tier_counts.get("Low", 0),
                    "Moderate": tier_counts.get("Moderate", 0),
                    "High": tier_counts.get("High", 0),
                    "Critical": tier_counts.get("Critical", 0),
                },
            }
            display_cols = [
                c for c in ["Employee ID", "Gender", "Company Type", "WFH Setup Available",
                            "Designation", "Resource Allocation", "Mental Fatigue Score",
                            "Predicted Burn Rate", "Risk Tier"]
                if c in scored.columns
            ]
            columns = display_cols
            rows = scored[display_cols].head(50).to_dict(orient="records")
        except Exception as exc:
            error = str(exc)

    return render(
        request,
        "batch.html",
        {
            "active_nav": "batch",
            "error": error,
            "rows": rows,
            "columns": columns,
            "summary": summary,
            "csv_ready": csv_token_ready,
        },
    )


def download_batch_csv(request):
    csv_data = request.session.get("last_batch_csv")
    if not csv_data:
        raise Http404("No scored batch CSV available. Run a batch prediction first.")
    resp = HttpResponse(csv_data, content_type="text/csv")
    resp["Content-Disposition"] = 'attachment; filename="burnout_predictions_scored.csv"'
    return resp


def insights_view(request):
    eda = load_eda_summary()
    metrics = load_metrics()
    return render(
        request,
        "insights.html",
        {
            "active_nav": "insights",
            "eda": eda,
            "metrics": metrics,
        },
    )


def review_view(request):
    eda = load_eda_summary()
    metrics = load_metrics()
    pptx_exists = (Path(settings.DOCS_DIR) / "Annual_Review_Presentation.pptx").exists()
    pdf_exists = (Path(settings.DOCS_DIR) / "Annual_Review_Presentation.pdf").exists()
    return render(
        request,
        "review.html",
        {
            "active_nav": "review",
            "eda": eda,
            "metrics": metrics,
            "pptx_exists": pptx_exists,
            "pdf_exists": pdf_exists,
        },
    )


def serve_asset(request, folder: str, filename: str):
    """Safely serve generated plots, code screenshots, and presentation downloads."""
    allowed_folders = {
        "plots": Path(settings.ML_PLOTS_DIR),
        "screenshots": Path(settings.SCREENSHOTS_DIR),
        "docs": Path(settings.DOCS_DIR),
    }
    base = allowed_folders.get(folder)
    if base is None:
        raise Http404("Invalid asset folder")
    safe_name = Path(filename).name
    target = (base / safe_name).resolve()
    if not str(target).startswith(str(base.resolve())) or not target.exists():
        raise Http404("File not found")
    return FileResponse(open(target, "rb"), as_attachment=(folder == "docs"))


@csrf_exempt
@require_POST
def api_predict(request):
    """REST JSON endpoint for programmatic burnout prediction."""
    try:
        body = json.loads(request.body.decode("utf-8"))
        result = predict_single(body)
        return JsonResponse({"status": "ok", "prediction": result})
    except Exception as exc:
        return JsonResponse({"status": "error", "message": str(exc)}, status=400)
