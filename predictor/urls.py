from django.urls import path
from . import views

urlpatterns = [
    path("", views.dashboard, name="dashboard"),
    path("predict/", views.predict_view, name="predict"),
    path("batch/", views.batch_view, name="batch"),
    path("batch/download/", views.download_batch_csv, name="batch_download"),
    path("insights/", views.insights_view, name="insights"),
    path("review/", views.review_view, name="review"),
    path("assets/<str:folder>/<str:filename>", views.serve_asset, name="serve_asset"),
    path("api/predict/", views.api_predict, name="api_predict"),
]
