# ============================================
# File: formatter/models.py
# Purpose: AccessKey + GenerationLog (IH snapshot)
# ============================================

from django.db import models
from django.utils import timezone


class AccessKey(models.Model):
    STATUS_CHOICES = [
        ("active", "Active"),
        ("inactive", "Inactive"),
    ]

    # single-session lock
    active_session_key = models.CharField(max_length=64, blank=True, null=True)
    last_seen_at = models.DateTimeField(blank=True, null=True)

    key = models.CharField(max_length=64, unique=True)
    status = models.CharField(max_length=8, choices=STATUS_CHOICES, default="active")

    # validity & admin book-keeping
    duration = models.CharField(max_length=8, default="1m")  # 1m / 3m / 12m
    valid_from = models.DateTimeField(default=timezone.now)
    valid_until = models.DateTimeField(null=True, blank=True)

    created_by = models.CharField(max_length=64, blank=True, default="")
    created_at = models.DateTimeField(auto_now_add=True)

    # usage stats
    files_generated = models.IntegerField(default=0)
    last_generated_at = models.DateTimeField(null=True, blank=True)

    def __str__(self):
        return self.key


    def is_valid_now(self) -> bool:
        if self.status != "active":
            return False
        if self.valid_until and self.valid_until < timezone.now():
            return False
        return True


class GenerationLog(models.Model):
    """
    We persist IH line only (full quoted CSV first line).
    AccessKey FK is nullable so that logs survive even if key is deleted.
    """
    access_key = models.ForeignKey(
        AccessKey,
        null=True,
        blank=True,
        on_delete=models.SET_NULL,
        related_name="logs",
    )
    # snapshot of key text at generation time (so report stays even if FK gone)
    access_key_str = models.CharField(max_length=64, blank=True, default="")

    # optional invoice/meta (kept from your earlier flow)
    invoice_no = models.CharField(max_length=64, blank=True, default="")
    invoice_date = models.CharField(max_length=32, blank=True, default="")
    incoterm = models.CharField(max_length=32, blank=True, default="")
    file_name = models.CharField(max_length=128, blank=True, default="")

    id_rows_count = models.IntegerField(default=0)
    size_bytes = models.IntegerField(default=0)

    # NEW: store whole IH line (nothing should be truncated)
    ih_line = models.TextField(blank=True, default="")

    success = models.BooleanField(default=True)
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ["-created_at"]

    def __str__(self):
        return f"[{self.created_at:%Y-%m-%d %H:%M}] {self.access_key_str or (self.access_key.key if self.access_key else '?')}"
