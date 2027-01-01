from django.db import models


class PredictionLog(models.Model):
    """Stores individual burnout predictions made through the web app or API."""

    objects = models.Manager()

    created_at = models.DateTimeField(auto_now_add=True)
    employee_label = models.CharField(max_length=80, blank=True, default="Individual Check")
    date_of_joining = models.DateField()
    gender = models.CharField(max_length=16)
    company_type = models.CharField(max_length=24)
    wfh_setup_available = models.CharField(max_length=8)
    designation = models.IntegerField()
    resource_allocation = models.FloatField()
    mental_fatigue_score = models.FloatField()
    predicted_burn_rate = models.FloatField()
    risk_tier = models.CharField(max_length=24)
    model_used = models.CharField(max_length=64)

    class Meta:
        ordering = ["-created_at"]

    def __str__(self):
        return f"{self.employee_label} — {self.predicted_burn_rate:.3f} ({self.risk_tier})"
