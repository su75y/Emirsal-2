# ============================================
# File: formatter/views.py
# Purpose: Gate + App + Admin (IH report, HS manage, Delete policy) — FIXED redirects & HS upload
# ============================================

from django.shortcuts import render, redirect, get_object_or_404
from django.http import HttpResponse, FileResponse
from django.contrib import messages
from django.utils import timezone
from django.core.cache import cache
from django.conf import settings


from django.contrib.auth import authenticate, login, logout
from django.contrib.auth.decorators import login_required
from django.views.decorators.http import require_http_methods

import pandas as pd
import re
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
import uuid, os, csv, io

from .models import AccessKey, GenerationLog

# Master file (HSCode → Unit)
HSCODE_SHEET_NAME = 0
IH_IDENTIFIER = "IH"
ID_IDENTIFIER = "ID"
GOODS_CONDITION_ID = "N"  # only for ID rows

# 18-column order (fixed)
COLUMN_ORDER = [
    "IDENTIFIER",  # A
    "Row No In Invoice",  # B
    "HSCODE",  # C
    "DESCRIPTION",  # D
    "Goods Condition",  # E
    "Statistical Quantity Measurement Unit",  # F
    "QUANTITY",  # G
    "Net Weight Unit",  # H
    "WEIGHT",  # I
    "Supplementary Quantity Measurement Unit",  # J
    "Supplementary Quantity",  # K
    "VALUE",  # L
    "ORIGIN",  # M
    "BOE REFNO",  # N
    "Previous Customs declaration Invoice Number",  # O
    "Previous Customs declaration Invoice line Number",  # P
    "Exemption Type",  # Q
    "Exemption Reference Number / Trade Agreement Code",  # R
]

FORM_KEYS = [
    'invoice_number','invoice_date','pages_in_invoice','invoice_type','seller_name',
    'payment_type','valuation_method','invoice_currency_code','invoice_value',
    'inco_term_code','freight_currency_code','freight_charges',
    'insurance_currency_code','insurance_charges','buyer_name'
]
# ---- Rate limit helpers ----   <-- यही नया ब्लॉक यहीं लगेगा
def _client_ip(request):
    return request.META.get("REMOTE_ADDR", "0.0.0.0")

def _rl_key(request, access_id):
    return f"rl:{_client_ip(request)}:{access_id or 'none'}"

def _rate_limited(request, access_id):
    k = _rl_key(request, access_id)
    count = cache.get(k, 0)
    if count >= getattr(settings, "RATE_LIMIT_ATTEMPTS", 5):
        return True
    cache.set(k, count + 1, getattr(settings, "RATE_LIMIT_WINDOW_SEC", 300))
    return False

# ---- Single-session lock settings ----
INACTIVITY_MINUTES = 15  # idle timeout (minutes)

def _ensure_session_key(request):
    """Make sure this request has a persistent Django session key."""
    if not request.session.session_key:
        request.session.save()
    return request.session.session_key

def _lock_is_active(ak):
    """Is there a non-expired active lock for this AccessKey?"""
    if not getattr(ak, "active_session_key", None) or not getattr(ak, "last_seen_at", None):
        return False
    return ak.last_seen_at + timezone.timedelta(minutes=INACTIVITY_MINUTES) > timezone.now()

def _lock_matches_request(ak, request):
    """Does the current browser session hold the lock?"""
    sk = request.session.session_key
    return bool(sk and ak.active_session_key == sk)

# ---- Ordinal mappings (1-based) for dropdowns ----
_ORDER_PAYMENT = ["Cash", "T/T", "L/C", "EP", "Other", "Draft", "Bank transfer", "DAC", "DAP", "Courier"]
_ORDER_INVOICE = ["Commercial", "Invoice", "Pro Forma", "Sales", "Trade", "Other", "Delivery"]
_ORDER_VALUATION = ["Transaction", "Identical", "Similar", "Computed", "Deductive", "Fallback"]

def _apply_ordinals(form_dict: dict) -> dict:
    """Return a copy where selected labels are replaced by their 1-based index for 3 specific fields."""
    out = dict(form_dict)  # shallow copy
    def idx(lst, val):
        try:
            # blank / not selected -> keep empty
            v = (val or "").strip()
            if not v:
                return ""
            return str(lst.index(v) + 1)
        except ValueError:
            return ""  # unknown value -> blank
    out["payment_type"] = idx(_ORDER_PAYMENT, out.get("payment_type"))
    out["invoice_type"] = idx(_ORDER_INVOICE, out.get("invoice_type"))
    out["valuation_method"] = idx(_ORDER_VALUATION, out.get("valuation_method"))
    return out

# ---------- Helpers ----------

def _norm_header(s: str) -> str:
    return re.sub(r"\s+", " ", str(s).strip()).lower()

def _norm_hs(x) -> str:
    s = re.sub(r"\D", "", str(x))
    return s.zfill(12)[:12] if s else ""

def _fmt(x, places: int):
    s = str(x).strip()
    if s in ("", "nan", "None"):
        return ""
    try:
        quant = "0." + ("0" * places)
        return str(Decimal(s).quantize(Decimal(quant), rounding=ROUND_HALF_UP))
    except Exception:
        return s

def _clean_text(s: str) -> str:
    return re.sub(r"\s+", " ", str(s).strip())

def build_line(values_list):
    quoted = [f'"{("" if v is None else str(v))}"' for v in values_list]
    return ",".join(quoted)

def _project_root() -> Path:
    return Path(__file__).resolve().parent.parent  # .../smb

def hs_master_path() -> Path:
    return _project_root() / "New12DigitHSCode.xlsx"

def load_hscode_lookup():
    df_master = pd.read_excel(hs_master_path(), sheet_name=HSCODE_SHEET_NAME, dtype=str, keep_default_na=False)
    df_master["__hs"] = df_master["NewHSCode"].apply(_norm_hs)
    df_master["__unit"] = df_master["StatisticalQtyUnit Code"].astype(str).str.strip()
    return dict(zip(df_master["__hs"], df_master["__unit"]))

def _get_valid_access_key_from_session(request):
    ak_id = request.session.get("access_key_id")
    if not ak_id:
        return None
    try:
        ak = AccessKey.objects.get(id=ak_id)
    except AccessKey.DoesNotExist:
        return None
    return ak if ak.is_valid_now() else None

def _collect_form_from_request(request):
    return {k: (request.POST.get(k, '') or '') for k in FORM_KEYS}

def _form_tuple(form_dict):
    return tuple(form_dict.get(k, '') for k in FORM_KEYS)

# ---------- Core build (returns text, id_rows_count, filename, ih_line) ----------

def _build_output_text(df: pd.DataFrame, hs_lookup: dict, f_tuple):
    """
    f_tuple: 1..15 fields in order (tuple)
    Returns: (out_text, id_rows_count, file_name, ih_line_full)
    """
    (f1,f2,f3,f4,f5,f6,f7,f8,f9,f10,f11,f12,f13,f14,f15) = f_tuple
    output_lines = []

    # IH line
    ih_date = (f2 or "").replace("/", "-")  # YYYY/MM/DD -> YYYY-MM-DD
    ih_map = {
        "IDENTIFIER": IH_IDENTIFIER,
        "Row No In Invoice": f1,
        "HSCODE": ih_date,
        "DESCRIPTION": f3,
        "Goods Condition": f4,
        "Statistical Quantity Measurement Unit": f5,
        "QUANTITY": f6,
        "Net Weight Unit": f7,
        "WEIGHT": f8,
        "Supplementary Quantity Measurement Unit": f9,
        "Supplementary Quantity": f10,
        "VALUE": f11,
        "ORIGIN": f12,
        "BOE REFNO": f13,
        "Previous Customs declaration Invoice Number": f14,
        "Previous Customs declaration Invoice line Number": f15,
    }
    IH_COLS = COLUMN_ORDER[:-2]
    ih_values = [ih_map.get(col, "") for col in IH_COLS]
    ih_line = build_line(ih_values)   # ✅ add this
    output_lines.append(ih_line)


    id_rows_count = 0

    # Header rename → canonical
    norm_to_actual = { _norm_header(c): c for c in df.columns }
    rename_map = {}
    for canon in COLUMN_ORDER:
        key = _norm_header(canon)
        if key in norm_to_actual:
            rename_map[norm_to_actual[key]] = canon
    df = df.rename(columns=rename_map)

    # ID lines
    for _, row in df.iterrows():
        data = {col: "" for col in COLUMN_ORDER}
        data["IDENTIFIER"] = ID_IDENTIFIER
        data["Goods Condition"] = GOODS_CONDITION_ID

        for col in COLUMN_ORDER:
            if col in df.columns:
                val = row.get(col, "")
                data[col] = "" if pd.isna(val) else str(val).strip()

        hs_code = _norm_hs(data.get("HSCODE", ""))
        data["HSCODE"] = hs_code
        data["Statistical Quantity Measurement Unit"] = hs_lookup.get(hs_code, "")

        data["DESCRIPTION"] = _clean_text(data.get("DESCRIPTION", ""))

        # H/J/K policy
        data["Net Weight Unit"] = "kg"
        data["Supplementary Quantity Measurement Unit"] = ""
        if not data.get("Supplementary Quantity", "").strip():
            data["Supplementary Quantity"] = ""

        # decimals
        data["QUANTITY"] = _fmt(data.get("QUANTITY", ""), 4)
        data["WEIGHT"]   = _fmt(data.get("WEIGHT", ""), 4)
        data["VALUE"]    = _fmt(data.get("VALUE", ""), 3)
        data["Supplementary Quantity"] = _fmt(data.get("Supplementary Quantity", ""), 4)

        output_lines.append(build_line([data.get(col, "") for col in COLUMN_ORDER]))
        id_rows_count += 1

    out_text = "\n".join(output_lines)
    file_name = f"{f1}_output.txt"
    return out_text, id_rows_count, file_name, ih_line

# ---------- Public: Gate & App ----------

def gate(request):
    # हर विज़िट/रिफ्रेश पर Agree state रीसेट
    request.session.pop("terms_agreed", None)
    request.session.pop("agreed_for_id", None)
    ctx = {"access_key": None, "terms_ok": False}
    return render(request, "home.html", ctx)


def access_enter(request):
    if request.method == "POST":
        # Access ID from form
        posted_id = (request.POST.get("access_key") or "").strip()

        # Silent login rate-limit
        if _rate_limited(request, posted_id):
            return redirect("home")

        # Terms required for this session + same ID
        if not request.session.get("terms_agreed"):
            messages.error(request, "Please read & accept Terms to enable Login.")
            return redirect("home")
        if posted_id != (request.session.get("agreed_for_id") or ""):
            messages.error(request, "Access ID changed. Please accept Terms again.")
            return redirect("home")

        # Validate Access ID
        ak = AccessKey.objects.filter(key=posted_id, status="active").first()
        if not ak:
            messages.error(request, "Invalid or inactive Access ID.")
            return redirect("home")
        if getattr(ak, "valid_until", None) and ak.valid_until < timezone.now():
            messages.error(request, "Access ID expired.")
            return redirect("home")

        # ---- Single-session lock: allow only if no other active lock ----
        current_sk = _ensure_session_key(request)
        if ak.active_session_key and ak.active_session_key != current_sk and _lock_is_active(ak):
            # someone else is using this ID right now -> silent deny
            return redirect("home")

        # set/refresh lock to this browser session
        ak.active_session_key = current_sk
        ak.last_seen_at = timezone.now()
        ak.save(update_fields=["active_session_key", "last_seen_at"])

        # success
        request.session["access_key_id"] = ak.id
        messages.success(request, "Access granted.")
        return redirect("dashboard")

    return redirect("home")



# ---------- Terms (view-only) + Accept ----------

def terms(request):
    # सिर्फ़ Terms दिखाना (यहाँ कोई I-Agree नहीं)
    return render(request, "terms.html", {"agreed": False})


@require_http_methods(["POST"])
def terms_accept(request):
    # Checkbox अनिवार्य
    if not request.POST.get("agree"):
        messages.error(request, "Please check the box to confirm you have read the Terms.")
        return render(request, "home.html", {"access_key": None, "terms_ok": False})

    # जिस Access ID के लिए agree किया गया—उसे लॉक करें
    agreed_id = (request.POST.get("access_key_snapshot") or "").strip()
    request.session["terms_agreed"] = True
    request.session["agreed_for_id"] = agreed_id

    # कोई success message नहीं (ताकि Admin Login पर queue न दिखे)
    return render(request, "home.html", {
        "access_key": None,
        "terms_ok": True,
        "prefill_id": agreed_id,   # ← Gate input में ID वापस भरने के लिए
    })



def access_logout(request):
    # clear single-session lock if this session owns it
    ak = _get_valid_access_key_from_session(request)
    if ak:
        ak.active_session_key = None
        ak.last_seen_at = None
        ak.save(update_fields=["active_session_key", "last_seen_at"])

    # clear session state
    for k in ("access_key_id","uploaded_path","uploaded_name","preview_text","preview_filename","form_data"):
        request.session.pop(k, None)

    messages.success(request, "Access removed.")
    return redirect("home")

def home(request):
    ak = _get_valid_access_key_from_session(request)
def home(request):
    ak = _get_valid_access_key_from_session(request)

    # ---- Single-session guard + heartbeat ----
    if ak:
        _ensure_session_key(request)

        # lock expired -> force re-login
        if not _lock_is_active(ak):
            ak.active_session_key = None
            ak.last_seen_at = None
            ak.save(update_fields=["active_session_key", "last_seen_at"])
            for k in ("access_key_id","uploaded_path","uploaded_name","preview_text","preview_filename","form_data"):
                request.session.pop(k, None)
            messages.error(request, "Session expired due to 15 minutes of inactivity. Please login again.")
            return redirect("home")

        # lock held by some other device/session -> block
        if not _lock_matches_request(ak, request):
            for k in ("access_key_id","uploaded_path","uploaded_name","preview_text","preview_filename","form_data"):
                request.session.pop(k, None)
            messages.error(request, "This Access ID is active on another device. Please login again.")
            return redirect("home")

        # heartbeat: still active
        ak.last_seen_at = timezone.now()
        ak.save(update_fields=["last_seen_at"])

    # sticky form + flags
    form_data = request.session.get("form_data", {k: "" for k in FORM_KEYS})
    ...

    # sticky form + flags
    form_data = request.session.get("form_data", {k: "" for k in FORM_KEYS})
    has_upload = bool(request.session.get("uploaded_path"))
    preview_available = bool(request.session.get("preview_text"))

    ctx = {
        "access_key": ak,
        "has_upload": has_upload,
        "uploaded_name": request.session.get("uploaded_name", ""),
        "preview_available": preview_available,
        "preview_text": request.session.get("preview_text"),
        "form": form_data,
    }

    if request.method != 'POST':
        return render(request, 'home.html', ctx)

    # अगर valid access नहीं है तो Gate पर
    if not ak:
        messages.error(request, "Please enter a valid Access ID to use this feature.")
        return redirect("home")

    action = (request.POST.get("action") or "").lower()
    current_form = _collect_form_from_request(request)

    # ---- RESET ----
    if action == "reset":
        for k in ("uploaded_path","uploaded_name","preview_text","preview_filename","form_data"):
            request.session.pop(k, None)
        messages.success(request, "Reset done.")
        return redirect("dashboard")  # ✅ app पर ही रहें

     # ---- UPLOAD FILE ----
    if action == "upload":
        up = request.FILES.get("excel_file")
        if not up:
            request.session["form_data"] = current_form
            messages.error(request, "Please select an Excel (.xlsx) file.")
            return redirect("dashboard")  # ✅ app पर ही रहें

        # ---- guards (up मौजूद है) ----
        maxb = getattr(settings, "MAX_UPLOAD_BYTES", 10 * 1024 * 1024)
        if getattr(up, "size", 0) > maxb:
            request.session["form_data"] = current_form
            messages.error(request, "File too large. Max allowed is 10 MB.")
            return redirect("dashboard")

        if not up.name.lower().endswith(".xlsx"):
            request.session["form_data"] = current_form
            messages.error(request, "Please upload a .xlsx file.")
            return redirect("dashboard")

        # ---- save to temp ----
        tmp_dir = _project_root() / "_tmp_uploads"
        tmp_dir.mkdir(exist_ok=True)
        tmp_path = tmp_dir / f"{uuid.uuid4().hex}.xlsx"
        with open(tmp_path, "wb+") as dest:
            for chunk in up.chunks():
                dest.write(chunk)

        request.session["uploaded_path"] = str(tmp_path)
        request.session["uploaded_name"] = up.name
        request.session["form_data"] = current_form
        request.session.pop("preview_text", None)
        request.session.pop("preview_filename", None)

        messages.success(request, f"File uploaded: {up.name}. Now click GENERATE REPORT.")
        return redirect("dashboard")


    # need file for preview/download
    path = request.session.get("uploaded_path")
    if not path or not os.path.exists(path):
        request.session["form_data"] = current_form
        messages.error(request, "No uploaded file found. Please UPLOAD FILE first.")
        return redirect("dashboard")  # ✅ app पर ही रहें

    # ---- PREVIEW ----
    if action == "preview":
        request.session["form_data"] = current_form 
        df = pd.read_excel(path)
        hs_lookup = load_hscode_lookup()
        form_for_ih = _apply_ordinals(current_form)
        out_text, id_rows_count, file_name, ih_line = _build_output_text(df, hs_lookup, _form_tuple(form_for_ih))

        request.session["preview_text"] = out_text
        request.session["preview_filename"] = file_name
        messages.success(request, "Report generated. Review the preview below, then click DOWNLOAD.")
        return redirect("dashboard")  # ✅ app पर ही रहें

    # ---- DOWNLOAD ----
    if action == "download":
        form_for_log = request.session.get("form_data", current_form)

        text = request.session.get("preview_text")
        name = request.session.get("preview_filename")
        if not text or not name:
            df = pd.read_excel(path)
            hs_lookup = load_hscode_lookup()
            form_for_ih = _apply_ordinals(form_for_log)
            text, id_rows_count, name, ih_line = _build_output_text(df, hs_lookup, _form_tuple(form_for_ih))

        else:
            ih_line = text.splitlines()[0] if text else ""
            id_rows_count = text.count('\n')
            if id_rows_count > 0:
                id_rows_count -= 1

        size_bytes = len(text.encode("utf-8"))

        if ak:
            ak.files_generated = (ak.files_generated or 0) + 1
            ak.last_generated_at = timezone.now()
            ak.save(update_fields=["files_generated", "last_generated_at"])
            GenerationLog.objects.create(
                access_key=ak,
                access_key_str=ak.key,
                invoice_no=form_for_log.get('invoice_number',''),
                invoice_date=form_for_log.get('invoice_date',''),
                incoterm=form_for_log.get('inco_term_code',''),
                file_name=name,
                id_rows_count=id_rows_count,
                size_bytes=size_bytes,
                ih_line=ih_line,
                success=True,
            )

        response = HttpResponse(text, content_type="text/plain")
        response['Content-Disposition'] = f'attachment; filename="{name}"'
        return response

    messages.error(request, "Unknown action.")
    return redirect("dashboard")  # ✅ app पर ही रहें

# ---------- Admin: Auth ----------

def admin_login(request):
    if request.method == "POST":
        user = authenticate(request,
                            username=request.POST.get("username","").strip(),
                            password=request.POST.get("password","").strip())
        if user is None:
            messages.error(request, "Invalid credentials.")
            return redirect("admin_login")
        login(request, user)
        return redirect("admin_dashboard")
    return render(request, "admin_login.html")

def admin_logout(request):
    logout(request)
    return redirect("admin_login")

# ---------- Admin: Dashboard & Actions ----------

@login_required
def admin_dashboard(request):
    keys = AccessKey.objects.order_by("-created_at")[:500]
    total = AccessKey.objects.count()
    act = AccessKey.objects.filter(status="active").count()
    inact = total - act
    return render(request, "admin_dashboard.html", {
        "keys": keys,
        "stats": {"total": total, "active": act, "inactive": inact},
    })

@login_required
@require_http_methods(["POST"])
def create_access_key(request):
    custom = (request.POST.get("custom_key") or "").strip()
    duration = request.POST.get("duration", "1m")
    regex = r"^[A-Za-z0-9#@$%!]{16,24}$"

    if not re.match(regex, custom):
        messages.error(request, "Key must be 16–24 chars using A–Z a–z 0–9 #@$%!")
        return redirect("admin_dashboard")

    if AccessKey.objects.filter(key=custom).exists():
        messages.error(request, "Key already exists. Please choose another.")
        return redirect("admin_dashboard")

    now = timezone.now()
    if duration == "1m":
        valid_until = now + timezone.timedelta(days=30)
    elif duration == "3m":
        valid_until = now + timezone.timedelta(days=90)
    else:
        valid_until = now + timezone.timedelta(days=365)

    AccessKey.objects.create(
        key=custom,
        status="active",
        duration=duration,
        valid_from=now,
        valid_until=valid_until,
        created_by=(request.user.get_username() or "admin"),
    )
    messages.success(request, f"Access ID created: {custom}")
    return redirect("admin_dashboard")

@login_required
def toggle_access_key(request, pk: int):
    ak = get_object_or_404(AccessKey, pk=pk)
    ak.status = "inactive" if ak.status == "active" else "active"
    ak.save(update_fields=["status"])
    messages.success(request, f"Access ID {ak.key} → {ak.status.upper()}")
    return redirect("admin_dashboard")

@login_required
@require_http_methods(["POST"])
def delete_access_key(request, pk: int):
    ak = get_object_or_404(AccessKey, pk=pk)
    has_history = GenerationLog.objects.filter(access_key=ak).exists()
    if has_history:
        messages.error(request, "This user has history; toggle Inactive instead.")
        return redirect("admin_dashboard")

    key_text = ak.key
    ak.delete()
    messages.success(request, f"Access ID deleted: {key_text}")
    return redirect("admin_dashboard")

# ---------- Admin: HS Master Manage ----------

@login_required
def hs_master_download(request):
    path = hs_master_path()
    if not path.exists():
        messages.error(request, "Master file not found.")
        return redirect("admin_dashboard")
    return FileResponse(open(path, "rb"),
                        as_attachment=True,
                        filename="New12DigitHSCode.xlsx",
                        content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@login_required
@require_http_methods(["POST"])
def hs_master_upload(request):
    up = request.FILES.get("hsfile")
    if not up:
        messages.error(request, "Please select .xlsx file.")
        return redirect("admin_dashboard")

    # ---- guards (admin HS file) ----
    maxb = getattr(settings, "MAX_UPLOAD_BYTES", 10 * 1024 * 1024)
    if getattr(up, "size", 0) > maxb:
        messages.error(request, "File too large. Max allowed is 10 MB.")
        return redirect("admin_dashboard")

    if not up.name.lower().endswith(".xlsx"):
        messages.error(request, "Please select a .xlsx file.")
        return redirect("admin_dashboard")

    # validate by attempting to read expected columns
    try:
        df = pd.read_excel(up, sheet_name=HSCODE_SHEET_NAME, dtype=str, keep_default_na=False)
        if "NewHSCode" not in df.columns or "StatisticalQtyUnit Code" not in df.columns:
            messages.error(request, "Invalid master file. Required columns not found.")
            return redirect("admin_dashboard")
        _ = df.head(1)
    except Exception as e:
        messages.error(request, f"Failed to read file: {e}")
        return redirect("admin_dashboard")

    # IMPORTANT: reset pointer before writing original bytes
    try:
        up.seek(0)  # ✅ यही असली FIX
    except Exception:
        pass

    dest = hs_master_path()
    with open(dest, "wb+") as f:
        for chunk in up.chunks():
            f.write(chunk)

    messages.success(request, "Master file updated.")
    return redirect("admin_dashboard")


# ---------- Admin: IH Report ----------

@login_required
def ih_report_view(request):
    logs = GenerationLog.objects.only("created_at", "access_key_str", "ih_line").order_by("-created_at")[:2000]
    return render(request, "admin_ih_report.html", {"logs": logs})

@login_required
def ih_report_csv(request):
    logs = GenerationLog.objects.only("created_at", "access_key_str", "ih_line").order_by("-created_at")
    buff = io.StringIO()
    writer = csv.writer(buff)
    writer.writerow(["Time", "Access ID", "IH line"])
    for lg in logs:
        writer.writerow([lg.created_at.strftime("%Y-%m-%d %H:%M:%S"), lg.access_key_str, lg.ih_line])
    data = buff.getvalue().encode("utf-8")
    resp = HttpResponse(data, content_type="text/csv; charset=utf-8")
    resp["Content-Disposition"] = 'attachment; filename="ih_report.csv"'
    return resp
