"""
Mobily Overdue Bills Checker
=============================
يقرأ ملف Excel فيه أرقام جوالات وهويات، يستعلم من Mobily API لكل هوية،
ويحفظ النتائج في ملف Excel ملون مع ملخص.

تشغيل:
    python mobily_checker.py

المتطلبات:
    pip install requests openpyxl
"""

from __future__ import annotations

import os
import re
import sys
import time
import json
import signal
from pathlib import Path
from datetime import datetime

import requests
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter, column_index_from_string

import tkinter as tk
from tkinter import ttk, filedialog, messagebox


# ============================================================================
# إعدادات الـAPI
# ============================================================================
API_URL = "https://api.mobily.com.sa/apis/api/payment/v3/overdue"
PORTAL_URL = "https://www.mobily.com.sa/wps/portal/web/personal/previous-overdue-bills/"

# قيم احتياطية لو ما نقدر نجيبهم من الصفحة
FALLBACK_CEM_KEY = "liCENcCCGpHUsEPHNhySYGXCnmhwzZ"

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/131.0.0.0 Safari/537.36"
)

DELAY_SECONDS = 2
REQUEST_TIMEOUT = 20

# تنحط من fetch_auth_tokens() عند بدء التشغيل
REQUEST_HEADERS: dict = {}


# باترنات متعددة لاستخراج الـclientToken (fallbacks لو الموقع غيّر الاسم)
CLIENT_TOKEN_PATTERNS = [
    r"clientToken\s*=\s*['\"]([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})['\"]",
    r"client[_-]?token\s*[:=]\s*['\"]([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})['\"]",
    r"['\"]clientToken['\"]\s*:\s*['\"]([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})['\"]",
    # fallback: أي UUID في سياق window.*Token
    r"window\.\w*[Tt]oken\s*=\s*['\"]([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})['\"]",
]

CEM_KEY_PATTERNS = [
    r"CEM_KEY\s*=\s*['\"]([A-Za-z0-9]{20,})['\"]",
    r"cem[_-]?key\s*[:=]\s*['\"]([A-Za-z0-9]{20,})['\"]",
    r"['\"]cem-?key['\"]\s*:\s*['\"]([A-Za-z0-9]{20,})['\"]",
]


def _try_patterns(text: str, patterns: list[str]) -> str | None:
    for p in patterns:
        m = re.search(p, text, re.IGNORECASE)
        if m:
            return m.group(1)
    return None


def fetch_auth_tokens() -> tuple[str, str]:
    """يحمل صفحة موبايلي ويستخرج clientToken و CEM_KEY الحالية.
    يرجع (cem_key, client_token).
    يرمي RuntimeError لو ما قدر يستخرج clientToken حتى بالـfallbacks.
    """
    s = requests.Session()
    s.headers.update({
        "User-Agent": USER_AGENT,
        "Accept-Language": "ar,en-US;q=0.9,en;q=0.8",
    })
    r = s.get(PORTAL_URL, timeout=REQUEST_TIMEOUT)
    r.raise_for_status()

    client_token = _try_patterns(r.text, CLIENT_TOKEN_PATTERNS)
    cem_key = _try_patterns(r.text, CEM_KEY_PATTERNS) or FALLBACK_CEM_KEY

    if not client_token:
        raise RuntimeError(
            "ما قدرت أستخرج clientToken من موقع موبايلي. "
            "الموقع ممكن يكون تغيّر - حاول تحدّث البرنامج أو راجع المطور."
        )
    return cem_key, client_token


def build_headers(cem_key: str, client_token: str) -> dict:
    return {
        "User-Agent": USER_AGENT,
        "Accept": "application/json, text/plain, */*",
        "Accept-Language": "ar,en-US;q=0.9,en;q=0.8",
        "Origin": "https://www.mobily.com.sa",
        "Referer": PORTAL_URL,
        "cem-key": cem_key,
        "Authorization": f"Bearer {client_token}",
    }

# الحالات
STATUS_CLEAN = "نظيف"
STATUS_OVERDUE = "عليه مبلغ"
STATUS_ERROR = "خطأ"
STATUS_SKIPPED = "تم التخطي"

# ألوان التعبئة
FILL_GREEN = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
FILL_RED = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
FILL_YELLOW = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
FILL_GRAY = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
FILL_HEADER = PatternFill(start_color="305496", end_color="305496", fill_type="solid")

STATUS_FILLS = {
    STATUS_CLEAN: FILL_GREEN,
    STATUS_OVERDUE: FILL_RED,
    STATUS_ERROR: FILL_YELLOW,
    STATUS_SKIPPED: FILL_GRAY,
}


# ============================================================================
# واجهات المستخدم (GUI dialogs)
# ============================================================================
def _make_topmost_root() -> tk.Tk:
    """ينشئ نافذة tk أساسية وتكون فوق كل النوافذ - يصلح مشكلة الـdialogs المخفية."""
    root = tk.Tk()
    root.attributes("-topmost", True)
    root.withdraw()
    root.update()
    return root


def select_input_file() -> Path | None:
    """يفتح نافذة لاختيار ملف Excel."""
    root = _make_topmost_root()
    path = filedialog.askopenfilename(
        parent=root,
        title="اختر ملف Excel فيه أرقام الهوية",
        filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
    )
    root.destroy()
    return Path(path) if path else None


def read_headers(path: Path) -> tuple[list[str], int]:
    """يقرأ الصف الأول كعناوين ويرجع عدد الأعمدة المستخدمة."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    headers = []
    max_col = ws.max_column or 1
    for col_idx in range(1, max_col + 1):
        cell = ws.cell(row=1, column=col_idx).value
        headers.append(str(cell) if cell is not None else "")
    wb.close()
    return headers, max_col


def select_columns(headers: list[str]) -> tuple[int, int, int] | None:
    """نافذة لاختيار أعمدة الجوال والهوية + صف بداية البيانات.
    يرجع (phone_col_idx, id_col_idx, start_row) - الأعمدة 1-indexed.
    """
    result = {"phone": None, "id": None, "start_row": 2, "ok": False}

    # خيارات Combobox: "A - رقم الجوال"
    options = [
        f"{get_column_letter(i+1)} - {h or '(فارغ)'}"
        for i, h in enumerate(headers)
    ]

    root = tk.Tk()
    root.title("اختر الأعمدة")
    root.geometry("420x260")
    root.resizable(False, False)
    root.attributes("-topmost", True)
    root.lift()
    root.focus_force()

    # محاولة محاذاة من اليمين لليسار (يعمل جزئياً على Windows)
    try:
        root.tk.call("tk", "scaling", 1.2)
    except Exception:
        pass

    main = ttk.Frame(root, padding=20)
    main.pack(fill="both", expand=True)

    ttk.Label(main, text="عمود رقم الجوال:", font=("Segoe UI", 10)).grid(
        row=0, column=0, sticky="w", pady=6
    )
    phone_cb = ttk.Combobox(main, values=options, state="readonly", width=35)
    phone_cb.grid(row=0, column=1, pady=6, padx=(10, 0))
    if options:
        phone_cb.current(0)

    ttk.Label(main, text="عمود رقم الهوية:", font=("Segoe UI", 10)).grid(
        row=1, column=0, sticky="w", pady=6
    )
    id_cb = ttk.Combobox(main, values=options, state="readonly", width=35)
    id_cb.grid(row=1, column=1, pady=6, padx=(10, 0))
    if len(options) >= 2:
        id_cb.current(1)
    elif options:
        id_cb.current(0)

    ttk.Label(main, text="صف بداية البيانات:", font=("Segoe UI", 10)).grid(
        row=2, column=0, sticky="w", pady=6
    )
    start_var = tk.StringVar(value="2")
    start_entry = ttk.Entry(main, textvariable=start_var, width=10)
    start_entry.grid(row=2, column=1, sticky="w", pady=6, padx=(10, 0))

    info = ttk.Label(
        main,
        text="ملاحظة: لو فيه أكثر من ورقة، تستخدم الأولى (Active sheet).",
        font=("Segoe UI", 8),
        foreground="gray",
    )
    info.grid(row=3, column=0, columnspan=2, pady=(8, 4), sticky="w")

    def on_ok():
        if phone_cb.current() < 0 or id_cb.current() < 0:
            messagebox.showerror("خطأ", "اختر العمودين")
            return
        try:
            sr = int(start_var.get())
            if sr < 1:
                raise ValueError
        except ValueError:
            messagebox.showerror("خطأ", "صف بداية البيانات لازم يكون رقم >= 1")
            return
        result["phone"] = phone_cb.current() + 1
        result["id"] = id_cb.current() + 1
        result["start_row"] = sr
        result["ok"] = True
        root.destroy()

    def on_cancel():
        root.destroy()

    btn_frame = ttk.Frame(main)
    btn_frame.grid(row=4, column=0, columnspan=2, pady=(15, 0))
    ttk.Button(btn_frame, text="موافق", command=on_ok, width=12).pack(
        side="right", padx=4
    )
    ttk.Button(btn_frame, text="إلغاء", command=on_cancel, width=12).pack(
        side="right", padx=4
    )

    root.protocol("WM_DELETE_WINDOW", on_cancel)
    root.mainloop()

    if not result["ok"]:
        return None
    return result["phone"], result["id"], result["start_row"]


def select_output_file(default_dir: Path) -> Path | None:
    """نافذة Save As لاختيار مسار ملف الإخراج."""
    default_name = f"mobily_results_{datetime.now():%Y-%m-%d_%H-%M}.xlsx"
    root = _make_topmost_root()
    path = filedialog.asksaveasfilename(
        parent=root,
        title="احفظ ملف النتائج",
        initialdir=str(default_dir),
        initialfile=default_name,
        defaultextension=".xlsx",
        filetypes=[("Excel files", "*.xlsx")],
    )
    root.destroy()
    return Path(path) if path else None


# ============================================================================
# قراءة Excel
# ============================================================================
def normalize_id(value) -> str:
    """يحول قيمة الخلية لـstring نظيف ويشيل '.0' من الأرقام العشرية."""
    if value is None:
        return ""
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return str(value)
    return str(value).strip()


def read_rows(path: Path, phone_col: int, id_col: int, start_row: int) -> list[dict]:
    """يقرأ كل الصفوف من start_row إلى آخر صف فيه بيانات."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    rows = []
    for row_idx in range(start_row, ws.max_row + 1):
        phone_val = ws.cell(row=row_idx, column=phone_col).value
        id_val = ws.cell(row=row_idx, column=id_col).value
        rows.append({
            "row": row_idx,
            "phone": normalize_id(phone_val),
            "id_number": normalize_id(id_val),
        })
    wb.close()
    # شيل الصفوف الفاضية من النهاية (لو الصف كله فاضي)
    while rows and not rows[-1]["phone"] and not rows[-1]["id_number"]:
        rows.pop()
    return rows


# ============================================================================
# نداء API
# ============================================================================
def parse_amount(data) -> tuple[float | None, str]:
    """يحاول يستخرج المبلغ والتفاصيل من حقل data بأمان (أي شكل)."""
    if data is None:
        return None, ""

    # أسماء حقول محتملة للمبلغ
    amount_keys = (
        "totalAmount", "totalDue", "amount", "totalOverdue",
        "overdueAmount", "dueAmount", "balance", "totalBalance",
    )

    def find_amount(obj):
        if isinstance(obj, dict):
            for k in amount_keys:
                if k in obj:
                    try:
                        return float(obj[k])
                    except (TypeError, ValueError):
                        pass
            for v in obj.values():
                r = find_amount(v)
                if r is not None:
                    return r
        elif isinstance(obj, list):
            total = 0.0
            found = False
            for it in obj:
                r = find_amount(it)
                if r is not None:
                    total += r
                    found = True
            if found:
                return total
        return None

    amount = find_amount(data)
    # خزّن raw JSON كfallback في التفاصيل
    try:
        details = json.dumps(data, ensure_ascii=False)
        if len(details) > 800:
            details = details[:800] + "..."
    except Exception:
        details = str(data)[:800]
    return amount, details


def _raw_request(id_number: str) -> requests.Response:
    params = {
        "idNumber": id_number,
        "lang": "ar",
        "timestamp": int(time.time() * 1000),
    }
    return requests.get(
        API_URL, params=params, headers=REQUEST_HEADERS, timeout=REQUEST_TIMEOUT
    )


def check_overdue(id_number: str, allow_refresh: bool = True) -> dict:
    """يستدعي الـAPI ويرجع dict فيها status, amount, details.
    لو رجع 401 (token expired) يحاول يجدّد الـtoken مرة واحدة ويعيد.
    """
    global REQUEST_HEADERS
    try:
        r = _raw_request(id_number)
    except requests.Timeout:
        return {"status": STATUS_ERROR, "amount": None, "details": "Timeout"}
    except requests.RequestException as e:
        return {"status": STATUS_ERROR, "amount": None, "details": f"Network error: {e}"}

    # لو 401 - حاول تجدّد الـtoken
    if r.status_code == 401 and allow_refresh:
        try:
            print("\n   ↻ تجديد token...", end=" ", flush=True)
            cem, ct = fetch_auth_tokens()
            REQUEST_HEADERS = build_headers(cem, ct)
            print("تم", flush=True)
            return check_overdue(id_number, allow_refresh=False)
        except Exception as e:
            return {
                "status": STATUS_ERROR,
                "amount": None,
                "details": f"Token refresh failed: {e}",
            }

    # حاول تفسير JSON
    try:
        body = r.json()
    except ValueError:
        return {
            "status": STATUS_ERROR,
            "amount": None,
            "details": f"HTTP {r.status_code} - non-JSON: {r.text[:300]}",
        }

    status_obj = body.get("status") or {}
    code = status_obj.get("code") or status_obj.get("statusCode") or ""
    message = (
        status_obj.get("arabicDetail")
        or status_obj.get("message")
        or status_obj.get("statusMessage")
        or ""
    )
    data = body.get("data")

    # نظيف
    if code == "MAPI-050" or (r.status_code == 200 and data is None):
        return {
            "status": STATUS_CLEAN,
            "amount": None,
            "details": message or "No Due Accounts",
        }

    # عليه مبلغ
    if r.status_code == 200 and data is not None:
        amount, details = parse_amount(data)
        return {"status": STATUS_OVERDUE, "amount": amount, "details": details}

    # خطأ
    return {
        "status": STATUS_ERROR,
        "amount": None,
        "details": f"HTTP {r.status_code} | code={code} | {message}",
    }


# ============================================================================
# كتابة ملف الإخراج
# ============================================================================
def write_results(path: Path, results: list[dict]) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "النتائج"

    # العناوين
    headers = ["رقم الجوال", "رقم الهوية", "الحالة", "المبلغ (ر.س)", "التفاصيل"]
    for col, h in enumerate(headers, start=1):
        c = ws.cell(row=1, column=col, value=h)
        c.font = Font(bold=True, color="FFFFFF", size=11)
        c.fill = FILL_HEADER
        c.alignment = Alignment(horizontal="center", vertical="center")

    # البيانات
    row_idx = 2
    for r in results:
        ws.cell(row=row_idx, column=1, value=r.get("phone", ""))
        ws.cell(row=row_idx, column=2, value=r.get("id_number", ""))
        ws.cell(row=row_idx, column=3, value=r["status"])
        amt = r.get("amount")
        if amt is not None:
            ws.cell(row=row_idx, column=4, value=round(amt, 2))
        ws.cell(row=row_idx, column=5, value=r.get("details", ""))

        fill = STATUS_FILLS.get(r["status"], FILL_GRAY)
        for col in range(1, 6):
            ws.cell(row=row_idx, column=col).fill = fill
        row_idx += 1

    # ملخص
    total = len(results)
    clean_n = sum(1 for r in results if r["status"] == STATUS_CLEAN)
    overdue_n = sum(1 for r in results if r["status"] == STATUS_OVERDUE)
    error_n = sum(1 for r in results if r["status"] == STATUS_ERROR)
    skipped_n = sum(1 for r in results if r["status"] == STATUS_SKIPPED)
    total_amount = sum(
        (r.get("amount") or 0) for r in results if r["status"] == STATUS_OVERDUE
    )

    summary_start = row_idx + 2
    summary = [
        ("الإجمالي", total, None),
        ("نظيف", clean_n, FILL_GREEN),
        ("عليهم مبالغ", overdue_n, FILL_RED),
        ("أخطاء", error_n, FILL_YELLOW),
        ("تم التخطي", skipped_n, FILL_GRAY),
        ("إجمالي المبالغ (ر.س)", round(total_amount, 2), None),
    ]
    for i, (label, val, fill) in enumerate(summary):
        ws.cell(row=summary_start + i, column=1, value=label).font = Font(bold=True)
        c = ws.cell(row=summary_start + i, column=2, value=val)
        if fill:
            ws.cell(row=summary_start + i, column=1).fill = fill
            c.fill = fill

    # تجميد الصف الأول
    ws.freeze_panes = "A2"

    # عرض الأعمدة
    widths = [18, 16, 15, 16, 60]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    wb.save(path)


# ============================================================================
# المنسق الرئيسي
# ============================================================================
_interrupted = False


def _on_sigint(signum, frame):
    global _interrupted
    _interrupted = True
    print("\n⚠ تم استلام طلب الإيقاف. سأحفظ النتائج اللي تمت...")


def main():
    global REQUEST_HEADERS
    signal.signal(signal.SIGINT, _on_sigint)

    print("=" * 60)
    print("  Mobily Overdue Bills Checker")
    print("=" * 60)
    print()

    # 0) جلب tokens طازجة من موقع موبايلي
    print("جاري الاتصال بموقع موبايلي وجلب tokens...")
    try:
        cem_key, client_token = fetch_auth_tokens()
        REQUEST_HEADERS = build_headers(cem_key, client_token)
        print(f"✓ تم جلب Tokens (clientToken: {client_token[:8]}...)")
    except Exception as e:
        print(f"✗ فشل جلب Tokens: {e}")
        try:
            messagebox.showerror(
                "خطأ",
                f"ما قدرت أجيب auth tokens من موقع موبايلي:\n\n{e}\n\n"
                "تأكد من اتصال الإنترنت وحاول مرة ثانية.",
            )
        except Exception:
            pass
        return
    print()
    print("افتح نافذة اختيار ملف Excel... (لو ما طلعت، شوف شريط المهام)")

    # 1) اختر ملف الإدخال
    input_path = select_input_file()
    if not input_path:
        print("✗ لم يتم اختيار ملف. الخروج.")
        return
    print(f"✓ ملف الإدخال: {input_path}")
    print()
    print("افتح نافذة اختيار الأعمدة...")

    # 2) اقرأ العناوين
    try:
        headers, _ = read_headers(input_path)
    except Exception as e:
        messagebox.showerror("خطأ", f"تعذر قراءة الملف:\n{e}")
        return
    if not headers:
        messagebox.showerror("خطأ", "الملف فاضي أو ما فيه عناوين")
        return

    # 3) اختر الأعمدة
    cols = select_columns(headers)
    if not cols:
        print("✗ لم يتم اختيار الأعمدة. الخروج.")
        return
    phone_col, id_col, start_row = cols
    print(f"✓ عمود الجوال: {get_column_letter(phone_col)}")
    print(f"✓ عمود الهوية: {get_column_letter(id_col)}")
    print(f"✓ بداية البيانات: صف {start_row}")

    # 4) اقرأ الصفوف
    try:
        rows = read_rows(input_path, phone_col, id_col, start_row)
    except Exception as e:
        messagebox.showerror("خطأ", f"تعذر قراءة البيانات:\n{e}")
        return
    if not rows:
        messagebox.showinfo("ملاحظة", "ما فيه بيانات في الملف.")
        return
    print(f"✓ عدد الصفوف للفحص: {len(rows)}")
    print()
    print("افتح نافذة 'حفظ باسم'...")

    # 5) اختر مسار الإخراج
    output_path = select_output_file(input_path.parent)
    if not output_path:
        print("✗ لم يتم اختيار ملف الإخراج. الخروج.")
        return
    print(f"✓ ملف الإخراج: {output_path}")
    print()
    print("بدء الفحص...")
    print("-" * 60)

    # 6) الحلقة الرئيسية
    results = []
    total = len(rows)
    for i, row in enumerate(rows, start=1):
        if _interrupted:
            break

        id_num = row["id_number"]
        prefix = f"[{i}/{total}]"

        if not id_num:
            print(f"{prefix} (فاضي) ... ⊘ تم التخطي")
            results.append({
                **row,
                "status": STATUS_SKIPPED,
                "amount": None,
                "details": "رقم الهوية فاضي",
            })
            continue

        # تحقق بسيط: لازم يكون أرقام فقط
        if not id_num.isdigit():
            print(f"{prefix} {id_num} ... ⊘ تم التخطي (غير صالح)")
            results.append({
                **row,
                "status": STATUS_SKIPPED,
                "amount": None,
                "details": "رقم الهوية غير صالح",
            })
            continue

        print(f"{prefix} جاري فحص: {id_num} ... ", end="", flush=True)
        result = check_overdue(id_num)

        if result["status"] == STATUS_CLEAN:
            print("✓ نظيف")
        elif result["status"] == STATUS_OVERDUE:
            amt = result.get("amount")
            amt_str = f"{amt:,.2f} ر.س" if amt is not None else "(غير محدد)"
            print(f"✗ عليه {amt_str}")
        else:
            print(f"⚠ {result['details'][:80]}")

        results.append({**row, **result})

        # تأخير بين الطلبات
        if i < total and not _interrupted:
            time.sleep(DELAY_SECONDS)

    # 7) احفظ النتائج
    print("-" * 60)
    print(f"حفظ النتائج في: {output_path}")
    try:
        write_results(output_path, results)
    except Exception as e:
        messagebox.showerror("خطأ في الحفظ", str(e))
        return

    # ملخص نهائي
    clean_n = sum(1 for r in results if r["status"] == STATUS_CLEAN)
    overdue_n = sum(1 for r in results if r["status"] == STATUS_OVERDUE)
    error_n = sum(1 for r in results if r["status"] == STATUS_ERROR)
    skipped_n = sum(1 for r in results if r["status"] == STATUS_SKIPPED)
    total_amt = sum(
        (r.get("amount") or 0) for r in results if r["status"] == STATUS_OVERDUE
    )

    print()
    print("=" * 60)
    print(f"الإجمالي:        {len(results)}")
    print(f"نظيف:           {clean_n}")
    print(f"عليهم مبالغ:    {overdue_n}")
    print(f"أخطاء:          {error_n}")
    print(f"تم التخطي:      {skipped_n}")
    print(f"إجمالي المبالغ: {total_amt:,.2f} ر.س")
    print("=" * 60)

    messagebox.showinfo(
        "تم!",
        f"تم الفحص بنجاح.\n\n"
        f"الإجمالي: {len(results)}\n"
        f"نظيف: {clean_n}\n"
        f"عليهم مبالغ: {overdue_n}\n"
        f"أخطاء: {error_n}\n"
        f"تم التخطي: {skipped_n}\n"
        f"إجمالي المبالغ: {total_amt:,.2f} ر.س\n\n"
        f"الملف:\n{output_path}",
    )


if __name__ == "__main__":
    # ضمان UTF-8 على Windows
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    main()
