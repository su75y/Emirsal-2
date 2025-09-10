# ============================================
# File: formatter/urls.py
# Purpose: '/' => Gate, '/app/' => Generator, Admin tools
# ============================================

from django.urls import path
from . import views

urlpatterns = [
    # Gate (Enter Access ID)
    path("", views.gate, name="home"),

    # App (Generator)
    path("app/", views.home, name="dashboard"),

    # Access
    path("access/enter/", views.access_enter, name="access_enter"),
    path("access/logout/", views.access_logout, name="access_logout"),

    # Terms (view-only) + Accept (POST)
    path("terms/", views.terms, name="terms"),
    path("terms/accept/", views.terms_accept, name="terms_accept"),

    # Admin auth
    path("admin-login/", views.admin_login, name="admin_login"),
    path("admin-logout/", views.admin_logout, name="admin_logout"),

    # Admin dashboard & actions
    path("admin-dashboard/", views.admin_dashboard, name="admin_dashboard"),
    path("admin-dashboard/create-key/", views.create_access_key, name="create_access_key"),
    path("admin-dashboard/toggle/<int:pk>/", views.toggle_access_key, name="toggle_access_key"),
    path("admin-dashboard/delete/<int:pk>/", views.delete_access_key, name="delete_access_key"),

    # HS Master manage
    path("admin-dashboard/hs/download/", views.hs_master_download, name="hs_master_download"),
    path("admin-dashboard/hs/upload/", views.hs_master_upload, name="hs_master_upload"),

    # IH report
    path("admin-dashboard/ih-report/", views.ih_report_view, name="ih_report_view"),
    path("admin-dashboard/ih-report.csv", views.ih_report_csv, name="ih_report_csv"),
]
