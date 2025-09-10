# ============================================
# File: D:\surendrabhai\exportimport_invoice_app\smb\formatter\admin.py
# Purpose: Admin site for AccessKey & GenerationLog
# ============================================

from django.contrib import admin
from .models import AccessKey, GenerationLog

@admin.register(AccessKey)
class AccessKeyAdmin(admin.ModelAdmin):
    list_display = ("key", "status", "duration", "valid_until", "files_generated", "last_generated_at", "created_by", "created_at")
    search_fields = ("key", "created_by")
    list_filter = ("status", "duration", "created_at")
    actions = ("make_active", "make_inactive",)

    @admin.action(description="Mark selected keys Active")
    def make_active(self, request, queryset):
        queryset.update(status="active")

    @admin.action(description="Mark selected keys Inactive")
    def make_inactive(self, request, queryset):
        queryset.update(status="inactive")


@admin.register(GenerationLog)
class GenerationLogAdmin(admin.ModelAdmin):
    list_display = ("access_key", "file_name", "invoice_no", "id_rows_count", "size_bytes", "success", "created_at")
    search_fields = ("file_name", "invoice_no")
    list_filter = ("success", "created_at")
