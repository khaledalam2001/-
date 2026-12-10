import asyncio
import inspect
import math
import os
import re
import sqlite3
from datetime import datetime, date, timedelta
from urllib.parse import quote
import flet as ft
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

NURSERY_NAME = "حضانة بيت الخالة"
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def get_db_path() -> str:
    app_data = os.getenv("FLET_APP_STORAGE_DATA")
    if app_data and os.path.isdir(app_data):
        return os.path.join(app_data, "nursery_app.db")
    if os.path.exists("nursery_app.db"):
        return "nursery_app.db"
    home_dir = os.path.expanduser("~")
    if os.path.isdir(home_dir) and os.access(home_dir, os.W_OK):
        return os.path.join(home_dir, "nursery_app.db")
    return "nursery_app.db"


DB_NAME = get_db_path()


# ==================== قاعدة البيانات والترقية التلقائية ====================
def ensure_column(cur, table_name: str, col_name: str, col_def: str):
    cur.execute(f"PRAGMA table_info({table_name})")
    cols = [row[1] for row in cur.fetchall()]
    if col_name not in cols:
        cur.execute(f"ALTER TABLE {table_name} ADD COLUMN {col_name} {col_def}")


def init_db():
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute("""
        CREATE TABLE IF NOT EXISTS settings (
            key TEXT PRIMARY KEY,
            value TEXT
        )
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS active_children (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            child_name TEXT NOT NULL,
            parent_phone TEXT DEFAULT '',
            date_str TEXT NOT NULL,
            check_in TEXT NOT NULL,
            hourly_rate REAL NOT NULL
        )
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS logs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            child_name TEXT NOT NULL,
            parent_phone TEXT DEFAULT '',
            date_str TEXT NOT NULL,
            check_in TEXT NOT NULL,
            check_out TEXT NOT NULL,
            duration_minutes INTEGER NOT NULL,
            billed_minutes INTEGER,
            hourly_rate REAL NOT NULL,
            offer_name TEXT DEFAULT '',
            extra_amount REAL DEFAULT 0.0,
            discount_amount REAL DEFAULT 0.0,
            notes TEXT DEFAULT '',
            total_cost REAL NOT NULL
        )
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS offers (
            offer_key TEXT PRIMARY KEY,
            offer_name TEXT NOT NULL,
            hours_val REAL DEFAULT 3.0,
            price_val REAL DEFAULT 0.0,
            is_active INTEGER DEFAULT 0
        )
    """)

    # ترقية تلقائية لقواعد البيانات القديمة دون فقدان أي بيانات
    ensure_column(cur, "active_children", "parent_phone", "TEXT DEFAULT ''")
    ensure_column(cur, "logs", "parent_phone", "TEXT DEFAULT ''")
    ensure_column(cur, "logs", "billed_minutes", "INTEGER")
    ensure_column(cur, "logs", "offer_name", "TEXT DEFAULT ''")
    ensure_column(cur, "logs", "extra_amount", "REAL DEFAULT 0.0")
    ensure_column(cur, "logs", "discount_amount", "REAL DEFAULT 0.0")
    ensure_column(cur, "logs", "notes", "TEXT DEFAULT ''")

    cur.execute("INSERT OR IGNORE INTO settings (key, value) VALUES ('default_rate', '70.0')")

    # تهيئة العروض الخمسة الافتراضية
    default_offers = [
        ("more_than", "عرض الساعات", 3.0, 60.0, 0),
        ("package", "باكج التوفير", 3.0, 180.0, 0),
        ("daily", "اليومي", 0.0, 0.0, 0),
        ("weekly", "الأسبوعي", 6.0, 0.0, 0),
        ("monthly", "الشهري", 30.0, 0.0, 0),
    ]
    for o_key, o_name, o_hrs, o_price, o_act in default_offers:
        cur.execute("""
            INSERT OR IGNORE INTO offers (offer_key, offer_name, hours_val, price_val, is_active)
            VALUES (?, ?, ?, ?, ?)
        """, (o_key, o_name, o_hrs, o_price, o_act))

    conn.commit()
    conn.close()


def get_default_rate() -> float:
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute("SELECT value FROM settings WHERE key = 'default_rate'")
    row = cur.fetchone()
    conn.close()
    return float(row[0]) if row else 70.0


def set_default_rate(rate: float):
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute("UPDATE settings SET value = ? WHERE key = 'default_rate'", (str(rate),))
    conn.commit()
    conn.close()


def get_all_offers() -> dict:
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute("SELECT offer_key, offer_name, hours_val, price_val, is_active FROM offers")
    rows = cur.fetchall()
    conn.close()
    result = {}
    for k, name, hrs, price, active in rows:
        result[k] = {
            "offer_key": k,
            "offer_name": name or "",
            "hours_val": float(hrs or 0.0),
            "price_val": float(price or 0.0),
            "is_active": int(active or 0),
        }
    return result


def get_active_offers_list() -> list:
    order = ["more_than", "package", "daily", "weekly", "monthly"]
    offers_map = get_all_offers()
    active_list = []
    for k in order:
        item = offers_map.get(k)
        if item and item["is_active"] == 1 and item["offer_name"].strip():
            active_list.append(item)
    return active_list


def save_offer_row(offer_key: str, offer_name: str, hours_val: float, price_val: float, is_active: int):
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute("""
        UPDATE offers
        SET offer_name = ?, hours_val = ?, price_val = ?, is_active = ?
        WHERE offer_key = ?
    """, (offer_name.strip(), hours_val, price_val, int(is_active), offer_key))
    conn.commit()
    conn.close()


# ==================== دوال الوقت والحساب والتنسيق ====================
def get_now_12h_parts():
    now = datetime.now()
    return now.strftime("%I"), now.strftime("%M"), now.strftime("%p")


def split_12h_string(time_str: str):
    dt = datetime.strptime(time_str.strip(), "%I:%M %p")
    return dt.strftime("%I"), dt.strftime("%M"), dt.strftime("%p")


def round_up_to_half_hour(minutes: int) -> int:
    if minutes <= 0:
        return 0
    return int(math.ceil(minutes / 30.0) * 30)


def get_offer_validity_note(offer_key: str, date_str: str) -> str:
    try:
        dt = datetime.strptime(date_str, "%Y-%m-%d").date()
    except ValueError:
        return ""
    if offer_key == "weekly":
        end_dt = dt + timedelta(days=5)  # 6 أيام شاملة يوم الدخول
        return f"اشتراك أسبوعي (6 أيام) من {dt.strftime('%Y-%m-%d')} إلى {end_dt.strftime('%Y-%m-%d')}"
    elif offer_key == "monthly":
        start_m = dt.replace(day=1)
        last_day = 28 if dt.month == 2 else 30
        end_m = dt.replace(day=last_day)
        return f"اشتراك شهري من {start_m.strftime('%Y-%m-%d')} ينتهي {end_m.strftime('%Y-%m-%d')}"
    return ""


def find_existing_active_subscription(child_name: str, date_str: str):
    """التحقق مما إذا كان للطفل اشتراك أسبوعي (6 أيام) أو شهري (يوم 1 إلى 30 من نفس الشهر) مسجل مسبقاً."""
    name_clean = (child_name or "").strip()
    if not name_clean:
        return None
    try:
        cur_dt = datetime.strptime(date_str, "%Y-%m-%d").date()
    except ValueError:
        return None

    offers_map = get_all_offers()
    weekly_name = offers_map.get("weekly", {}).get("offer_name", "الأسبوعي").strip()
    monthly_name = offers_map.get("monthly", {}).get("offer_name", "الشهري").strip()

    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute("""
        SELECT date_str, offer_name, total_cost
        FROM logs
        WHERE child_name = ? AND offer_name != '' AND total_cost > 0
        ORDER BY date_str DESC, id DESC
    """, (name_clean,))
    rows = cur.fetchall()
    conn.close()

    for log_date_s, off_name, cost in rows:
        try:
            log_dt = datetime.strptime(log_date_s, "%Y-%m-%d").date()
        except ValueError:
            continue
        if off_name == weekly_name:
            end_dt = log_dt + timedelta(days=5)
            if log_dt <= cur_dt <= end_dt:
                return f"لديه اشتراك ({off_name}) مسجل بتاريخ {log_date_s} وساري حتى {end_dt.strftime('%Y-%m-%d')}"
        if off_name == monthly_name:
            if log_dt.year == cur_dt.year and log_dt.month == cur_dt.month and 1 <= cur_dt.day <= 30:
                last_day = 28 if cur_dt.month == 2 else 30
                return f"لديه اشتراك ({off_name}) مسجل بتاريخ {log_date_s} وساري حتى {cur_dt.replace(day=last_day).strftime('%Y-%m-%d')}"
    return None


def calculate_duration_and_cost(
    date_str: str,
    check_in: str,
    check_out: str,
    hourly_rate: float,
    extra_amount: float = 0.0,
    discount_amount: float = 0.0,
    offer: dict = None,
    is_prepaid_sub: bool = False,
):
    start_dt = datetime.strptime(f"{date_str} {check_in}", "%Y-%m-%d %I:%M %p")
    end_dt = datetime.strptime(f"{date_str} {check_out}", "%Y-%m-%d %I:%M %p")
    diff_seconds = (end_dt - start_dt).total_seconds()
    if diff_seconds <= 0:
        raise ValueError("وقت الخروج يجب أن يكون بعد وقت الدخول (تأكد من AM و PM)")

    actual_minutes = int(diff_seconds // 60)
    billed_minutes = round_up_to_half_hour(actual_minutes)
    billed_hours = billed_minutes / 60.0

    offer_desc = ""
    if is_prepaid_sub:
        base_cost = 0.0
        offer_desc = "حضور ضمن اشتراك ساري مدفوع مسبقاً (0)"
    elif not offer:
        base_cost = round(billed_hours * hourly_rate, 2)
    else:
        okey = offer["offer_key"]
        oname = offer["offer_name"]
        ohours = float(offer.get("hours_val", 0.0))
        oprice = float(offer.get("price_val", 0.0))

        if okey == "more_than":
            # العرض الأول: أكثر من X ساعات -> إذا جلس X ساعات أو أكثر تحسب كل الساعات بسعر العرض، وإلا بالسعر الأساسي
            if ohours > 0 and billed_hours >= ohours:
                base_cost = round(billed_hours * oprice, 2)
                offer_desc = f"تطبيق ({oname}): {billed_hours:g} ساعة × {oprice}"
            else:
                base_cost = round(billed_hours * hourly_rate, 2)
                offer_desc = f"لم يصل لشرط ({oname}: {ohours:g} س) — حُسب بالسعر العادي ({hourly_rate})"
        elif okey == "package":
            # العرض الثاني: باكج X ساعات بسعر Y -> الزيادة تحسب بقيمة ساعة الباكج (Y / X)
            if ohours > 0:
                pkg_unit_rate = oprice / ohours
                if billed_hours <= ohours:
                    base_cost = round(oprice, 2)
                    offer_desc = f"تطبيق ({oname}): باقة {ohours:g} ساعة = {oprice}"
                else:
                    extra_hrs = billed_hours - ohours
                    base_cost = round(oprice + (extra_hrs * pkg_unit_rate), 2)
                    offer_desc = f"تطبيق ({oname}): {oprice} + {extra_hrs:g} س إضافية × {round(pkg_unit_rate, 2)}"
            else:
                base_cost = round(oprice, 2)
                offer_desc = f"تطبيق ({oname}): {oprice}"
        elif okey in ("daily", "weekly", "monthly"):
            # العروض الثابتة: اليومي / الأسبوعي / الشهري -> تلغي حساب الساعات ويكون المبلغ ثابتاً
            base_cost = round(oprice, 2)
            validity = get_offer_validity_note(okey, date_str)
            offer_desc = f"تطبيق ({oname}): سعر ثابت {oprice}" + (f" | {validity}" if validity else "")
        else:
            base_cost = round(billed_hours * hourly_rate, 2)

    total_cost = round(max(0.0, base_cost + extra_amount - discount_amount), 2)
    return actual_minutes, billed_minutes, base_cost, total_cost, offer_desc


def compute_live_elapsed(date_str: str, check_in: str, hourly_rate: float):
    start_dt = datetime.strptime(f"{date_str} {check_in}", "%Y-%m-%d %I:%M %p")
    now_dt = datetime.now()
    diff_seconds = (now_dt - start_dt).total_seconds()
    if diff_seconds < 0:
        return None, 0, 0.0
    elapsed_mins = int(diff_seconds // 60)
    billed_mins = round_up_to_half_hour(elapsed_mins)
    est_cost = round((billed_mins / 60.0) * hourly_rate, 2)
    return elapsed_mins, billed_mins, est_cost


def format_duration_ar(minutes: int) -> str:
    hrs = minutes // 60
    mins = minutes % 60
    if hrs > 0 and mins > 0:
        return f"{hrs} ساعة و {mins} دقيقة"
    elif hrs > 0:
        return f"{hrs} ساعة"
    return f"{mins} دقيقة"


def format_whatsapp_phone(phone: str) -> str:
    digits = re.sub(r"\D", "", phone or "")
    if not digits:
        return ""
    if digits.startswith("00"):
        digits = digits[2:]
    if digits.startswith("01") and len(digits) == 11:
        digits = "2" + digits
    return digits


def get_candidate_export_dirs() -> list:
    return [
        "/storage/emulated/0/Download",
        os.path.join(os.path.expanduser("~"), "Downloads"),
        os.getenv("FLET_APP_STORAGE_DATA") or "",
        os.path.expanduser("~"),
        os.getcwd(),
    ]


def save_workbook_safely(wb: Workbook, filename: str) -> str:
    for folder in get_candidate_export_dirs():
        if folder and os.path.isdir(folder):
            filepath = os.path.join(folder, filename)
            try:
                wb.save(filepath)
                return filepath
            except Exception:
                continue
    fallback = os.path.abspath(filename)
    wb.save(fallback)
    return fallback


def export_db_backup_safely(filename: str) -> str:
    for folder in get_candidate_export_dirs():
        if folder and os.path.isdir(folder):
            filepath = os.path.join(folder, filename)
            try:
                src = sqlite3.connect(DB_NAME)
                dst = sqlite3.connect(filepath)
                with dst:
                    src.backup(dst)
                dst.close()
                src.close()
                return filepath
            except Exception:
                continue
    fallback = os.path.abspath(filename)
    src = sqlite3.connect(DB_NAME)
    dst = sqlite3.connect(fallback)
    with dst:
        src.backup(dst)
    dst.close()
    src.close()
    return fallback


def restore_db_from_file(backup_path: str):
    if not backup_path or not os.path.isfile(backup_path):
        raise ValueError("ملف النسخة الاحتياطية غير موجود")

    test_conn = sqlite3.connect(backup_path)
    cur = test_conn.cursor()
    cur.execute("SELECT name FROM sqlite_master WHERE type='table'")
    tables = {r[0] for r in cur.fetchall()}
    test_conn.close()

    if "logs" not in tables and "active_children" not in tables:
        raise ValueError("الملف المختار ليس نسخة احتياطية صالحة لبرنامج الحضانة")

    try:
        safety_name = f"auto_before_restore_{datetime.now().strftime('%Y%m%d_%H%M%S')}.db"
        safety_dir = os.path.dirname(os.path.abspath(DB_NAME))
        safety_path = os.path.join(safety_dir, safety_name)
        s_src = sqlite3.connect(DB_NAME)
        s_dst = sqlite3.connect(safety_path)
        with s_dst:
            s_src.backup(s_dst)
        s_dst.close()
        s_src.close()
    except Exception:
        pass

    src = sqlite3.connect(backup_path)
    dst = sqlite3.connect(DB_NAME)
    with dst:
        src.backup(dst)
    dst.close()
    src.close()

    init_db()


# ==================== أدوات توافق واجهة Flet ====================
def make_border(width: int, color: str):
    border_cls = getattr(ft, "Border", None) or getattr(ft, "border", None)
    if border_cls and hasattr(border_cls, "all"):
        return border_cls.all(width, color)
    return None


def make_padding(left: int = 0, top: int = 0, right: int = 0, bottom: int = 0):
    pad_cls = getattr(ft, "Padding", None) or getattr(ft, "padding", None)
    if pad_cls and hasattr(pad_cls, "only"):
        return pad_cls.only(left=left, top=top, right=right, bottom=bottom)
    return None


def make_option(val: str):
    opt_cls = getattr(ft, "DropdownOption", None)
    if opt_cls:
        return opt_cls(val)
    return ft.dropdown.Option(val)


def make_dropdown(label: str, value: str, options_list: list, on_change=None, expand: bool = True, width=None):
    try:
        sig_params = inspect.signature(ft.Dropdown.__init__).parameters
    except Exception:
        sig_params = {}

    kwargs = {
        "label": label,
        "value": value,
        "options": [make_option(o) for o in options_list],
    }

    if "dense" in sig_params:
        kwargs["dense"] = True
    if "text_size" in sig_params:
        kwargs["text_size"] = 13
    if "icon_size" in sig_params:
        kwargs["icon_size"] = 16
    if "content_padding" in sig_params:
        kwargs["content_padding"] = make_padding(left=6, top=6, right=6, bottom=6)

    if on_change is not None:
        if "on_select" in sig_params:
            kwargs["on_select"] = on_change
        elif "on_change" in sig_params:
            kwargs["on_change"] = on_change

    if width is not None:
        kwargs["width"] = width
    elif expand:
        kwargs["expand"] = True

    dd = ft.Dropdown(**kwargs)

    if on_change is not None and "on_select" not in sig_params and "on_change" not in sig_params:
        if hasattr(dd, "on_select"):
            dd.on_select = on_change
        elif hasattr(dd, "on_change"):
            dd.on_change = on_change

    return dd


def make_switch(value: bool = False, on_change=None):
    try:
        sig_params = inspect.signature(ft.Switch.__init__).parameters
    except Exception:
        sig_params = {}

    kwargs = {"value": bool(value)}
    if on_change is not None and "on_change" in sig_params:
        kwargs["on_change"] = on_change
    sw = ft.Switch(**kwargs)
    if on_change is not None and "on_change" not in sig_params and hasattr(sw, "on_change"):
        sw.on_change = on_change
    return sw


def make_btn(label: str, bgcolor=None, color=None, on_click=None, width=None, expand=None):
    btn_cls = (
        getattr(ft, "ElevatedButton", None)
        or getattr(ft, "Button", None)
        or getattr(ft, "FilledButton", None)
    )
    kwargs = {}
    if bgcolor is not None:
        kwargs["bgcolor"] = bgcolor
    if color is not None:
        kwargs["color"] = color
    if on_click is not None:
        kwargs["on_click"] = on_click
    if width is not None:
        kwargs["width"] = width
    if expand is not None:
        kwargs["expand"] = expand
    return btn_cls(label, **kwargs)


def make_outlined_btn(label: str, on_click=None):
    btn_cls = getattr(ft, "OutlinedButton", None) or getattr(ft, "Button", None)
    return btn_cls(label, on_click=on_click)


def make_text_btn(label: str, on_click=None):
    btn_cls = getattr(ft, "TextButton", None) or getattr(ft, "Button", None)
    return btn_cls(label, on_click=on_click)


# ==================== التطبيق الرئيسي ====================
def main(page: ft.Page):
    init_db()

    page.title = NURSERY_NAME
    page.rtl = True
    page.theme_mode = ft.ThemeMode.LIGHT
    page.bgcolor = "#F4F6F9"
    page.padding = 0

    HOURS = [f"{i:02d}" for i in range(1, 13)]
    MINUTES = [f"{i:02d}" for i in range(0, 60)]
    PERIODS = ["AM", "PM"]
    OFFER_HOURS_CHOICES = ["1", "1.5", "2", "2.5", "3", "3.5", "4", "4.5", "5", "6", "7", "8", "9", "10", "12"]

    # تهيئة خدمات Flet 1.x (الحافظة + فتح الروابط الخارجية + مشاركة الملفات)
    clipboard_service = None
    if hasattr(ft, "Clipboard"):
        try:
            clipboard_service = ft.Clipboard()
            if hasattr(page, "services") and clipboard_service not in page.services:
                page.services.append(clipboard_service)
        except Exception:
            clipboard_service = None

    url_launcher_service = None
    if hasattr(ft, "UrlLauncher"):
        try:
            url_launcher_service = ft.UrlLauncher()
            if hasattr(page, "services") and url_launcher_service not in page.services:
                page.services.append(url_launcher_service)
        except Exception:
            url_launcher_service = None

    share_service = None
    if hasattr(ft, "Share"):
        try:
            share_service = ft.Share()
            if hasattr(page, "services") and share_service not in page.services:
                page.services.append(share_service)
        except Exception:
            share_service = None

    def show_msg(text: str, is_error: bool = False):
        sb = ft.SnackBar(
            content=ft.Text(text, color="white", weight=ft.FontWeight.BOLD),
            bgcolor="#D32F2F" if is_error else "#2E7D32",
        )
        if hasattr(page, "open"):
            page.open(sb)
        elif hasattr(page, "show_dialog"):
            page.show_dialog(sb)
        else:
            sb.open = True
            page.overlay.append(sb)
            page.update()

    def open_dialog(dlg):
        if hasattr(page, "show_dialog"):
            page.show_dialog(dlg)
        elif hasattr(page, "open"):
            page.open(dlg)
        else:
            page.overlay.append(dlg)
            dlg.open = True
            page.update()

    def close_dialog(dlg):
        if hasattr(page, "pop_dialog"):
            try:
                page.pop_dialog()
                return
            except Exception:
                pass
        if hasattr(page, "close"):
            try:
                page.close(dlg)
                return
            except Exception:
                pass
        dlg.open = False
        page.update()

    def open_date_picker(target_field: ft.TextField, on_picked=None):
        initial_dt = date.today()
        val = (target_field.value or "").strip()
        if val:
            try:
                initial_dt = datetime.strptime(val, "%Y-%m-%d").date()
            except ValueError:
                pass

        def handle_change(e):
            if e.control.value:
                picked = e.control.value
                if isinstance(picked, datetime):
                    picked_str = picked.strftime("%Y-%m-%d")
                else:
                    picked_str = str(picked)[:10]
                target_field.value = picked_str
                page.update()
                if on_picked:
                    on_picked()

        dp = ft.DatePicker(
            first_date=datetime(2020, 1, 1),
            last_date=datetime(2035, 12, 31),
            value=datetime(initial_dt.year, initial_dt.month, initial_dt.day),
            on_change=handle_change,
        )
        open_dialog(dp)

    async def async_set_clipboard(text: str) -> bool:
        try:
            if clipboard_service is not None and hasattr(clipboard_service, "set"):
                res = clipboard_service.set(text)
                if inspect.isawaitable(res):
                    await res
                return True
            elif hasattr(page, "set_clipboard"):
                res = page.set_clipboard(text)
                if inspect.isawaitable(res):
                    await res
                return True
        except Exception:
            pass

        try:
            import tkinter as tk
            r = tk.Tk()
            r.withdraw()
            r.clipboard_clear()
            r.clipboard_append(text)
            r.update()
            r.destroy()
            return True
        except Exception:
            return False

    def copy_to_clipboard(text: str):
        if hasattr(page, "run_task"):
            async def _copy_job():
                await async_set_clipboard(text)
            page.run_task(_copy_job)

    async def async_launch_external_url(url: str) -> bool:
        if url_launcher_service is not None and hasattr(url_launcher_service, "launch_url"):
            try:
                sig_params = inspect.signature(url_launcher_service.launch_url).parameters
            except Exception:
                sig_params = {}

            kwargs = {}
            if "mode" in sig_params and hasattr(ft, "LaunchMode"):
                ext_mode = getattr(ft.LaunchMode, "EXTERNAL_APPLICATION", None)
                if ext_mode is not None:
                    kwargs["mode"] = ext_mode

            try:
                res = url_launcher_service.launch_url(url, **kwargs)
                if inspect.isawaitable(res):
                    out = await res
                    return True if out is None else bool(out)
                return True
            except Exception:
                try:
                    res = url_launcher_service.launch_url(url)
                    if inspect.isawaitable(res):
                        out = await res
                        return True if out is None else bool(out)
                    return True
                except Exception:
                    pass

        if hasattr(page, "launch_url"):
            try:
                res = page.launch_url(url)
                if inspect.isawaitable(res):
                    await res
                return True
            except Exception:
                pass

        return False

    def send_whatsapp_message(phone: str, message: str):
        wa_phone = format_whatsapp_phone(phone)
        encoded_text = quote(message)
        if wa_phone:
            wa_url = f"https://wa.me/{wa_phone}?text={encoded_text}"
        else:
            wa_url = f"https://wa.me/?text={encoded_text}"

        async def _send_wa_job():
            copied = await async_set_clipboard(message)
            launched = await async_launch_external_url(wa_url)
            if launched:
                show_msg("جاري فتح واتساب..." + (" (تم نسخ الرسالة أيضاً)" if copied else ""))
            else:
                if copied:
                    show_msg("تم نسخ الرسالة للحافظة، افتح واتساب والصقها مباشرة")
                else:
                    show_msg("تعذر فتح واتساب تلقائياً، استخدم زر (نسخ) ثم الصق في واتساب", is_error=True)

        if hasattr(page, "run_task"):
            page.run_task(_send_wa_job)
        else:
            show_msg("تعذر تنفيذ العملية في هذا الإصدار", is_error=True)

    def share_file_to_whatsapp(filepath: str, caption_text: str = ""):
        if not filepath or not os.path.isfile(filepath):
            show_msg("ملف السجل غير موجود للمشاركة", is_error=True)
            return

        if share_service is not None and hasattr(share_service, "share_files"):
            async def _run_share():
                try:
                    file_arg = filepath
                    if hasattr(ft, "ShareFile"):
                        try:
                            sf_params = inspect.signature(ft.ShareFile.__init__).parameters
                            sf_kwargs = {}
                            if "path" in sf_params:
                                sf_kwargs["path"] = filepath
                            elif "src" in sf_params:
                                sf_kwargs["src"] = filepath
                            if "mime_type" in sf_params:
                                sf_kwargs["mime_type"] = XLSX_MIME
                            if "name" in sf_params:
                                sf_kwargs["name"] = os.path.basename(filepath)
                            file_arg = ft.ShareFile(**sf_kwargs) if sf_kwargs else ft.ShareFile(filepath)
                        except Exception:
                            file_arg = filepath

                    method_params = inspect.signature(share_service.share_files).parameters
                    call_kwargs = {}
                    if "text" in method_params and caption_text:
                        call_kwargs["text"] = caption_text
                    if "subject" in method_params:
                        call_kwargs["subject"] = f"سجل {NURSERY_NAME}"

                    res = share_service.share_files([file_arg], **call_kwargs)
                    if inspect.isawaitable(res):
                        await res
                except Exception as err:
                    show_msg(f"تم حفظ الملف في: {filepath} | تعذر فتح المشاركة: {err}", is_error=True)

            if hasattr(page, "run_task"):
                page.run_task(_run_share)
                return

        if hasattr(page, "share"):
            async def _fallback_share():
                try:
                    res = page.share(filepath)
                    if inspect.isawaitable(res):
                        await res
                except Exception:
                    pass
            if hasattr(page, "run_task"):
                page.run_task(_fallback_share)
                return

        show_msg(f"تم حفظ الملف في: {filepath} (افتح واتساب وأرفقه من مجلد التنزيلات)")

    # -------------------- ترويسة اسم الحضانة --------------------
    app_header = ft.Container(
        bgcolor="#1565C0",
        padding=12,
        border_radius=10,
        content=ft.Row(
            alignment=ft.MainAxisAlignment.CENTER,
            controls=[
                ft.Text(f"🏡 {NURSERY_NAME}", size=20, weight=ft.FontWeight.BOLD, color="white"),
            ],
        ),
    )

    # -------------------- عناصر الشاشة الرئيسية --------------------
    rate_field = ft.TextField(
        label="تكلفة الساعة الافتراضية",
        value=str(get_default_rate()),
        keyboard_type=ft.KeyboardType.NUMBER,
        expand=True,
        dense=True,
    )

    def save_rate_click(e):
        try:
            val = float(rate_field.value)
            if val < 0:
                raise ValueError
            set_default_rate(val)
            show_msg(f"تم حفظ تكلفة الساعة الافتراضية: {val}")
        except ValueError:
            show_msg("يرجى إدخال رقم صحيح لتكلفة الساعة", is_error=True)

    h_now, m_now, p_now = get_now_12h_parts()

    child_name_field = ft.TextField(
        label="اسم الطفل",
        hint_text="أدخل اسم الطفل",
        dense=True,
    )
    parent_phone_field = ft.TextField(
        label="رقم هاتف ولي الأمر (اختياري للواتساب)",
        hint_text="مثال: 01012345678",
        keyboard_type=ft.KeyboardType.PHONE,
        dense=True,
    )
    checkin_date_field = ft.TextField(
        label="التاريخ",
        value=date.today().strftime("%Y-%m-%d"),
        read_only=True,
        expand=True,
        dense=True,
        on_click=lambda e: open_date_picker(checkin_date_field),
    )
    in_hour_dd = make_dropdown("ساعة", h_now, HOURS, expand=True)
    in_min_dd = make_dropdown("دقيقة", m_now, MINUTES, expand=True)
    in_period_dd = make_dropdown("AM/PM", p_now, PERIODS, expand=True)

    def set_current_checkin_time(e=None, do_update: bool = True):
        h, m, p = get_now_12h_parts()
        checkin_date_field.value = date.today().strftime("%Y-%m-%d")
        in_hour_dd.value = h
        in_min_dd.value = m
        in_period_dd.value = p
        if do_update:
            page.update()

    active_list_col = ft.Column(spacing=8)

    def open_edit_active_dialog(
        active_id: int,
        child_name: str,
        parent_phone: str,
        date_str: str,
        check_in: str,
        hourly_rate: float,
    ):
        ih, im, ip = split_12h_string(check_in)

        edit_name = ft.TextField(label="اسم الطفل", value=child_name, dense=True)
        edit_phone = ft.TextField(
            label="رقم هاتف ولي الأمر",
            value=parent_phone or "",
            keyboard_type=ft.KeyboardType.PHONE,
            dense=True,
        )
        edit_date = ft.TextField(
            label="التاريخ",
            value=date_str,
            read_only=True,
            expand=True,
            dense=True,
            on_click=lambda e: open_date_picker(edit_date),
        )
        edit_rate = ft.TextField(
            label="تكلفة الساعة لهذا الطفل",
            value=str(hourly_rate),
            keyboard_type=ft.KeyboardType.NUMBER,
            dense=True,
        )

        e_in_h = make_dropdown("ساعة", ih, HOURS, expand=True)
        e_in_m = make_dropdown("دقيقة", im, MINUTES, expand=True)
        e_in_p = make_dropdown("AM/PM", ip, PERIODS, expand=True)

        def set_edit_now(e):
            nh, nm, np = get_now_12h_parts()
            edit_date.value = date.today().strftime("%Y-%m-%d")
            e_in_h.value = nh
            e_in_m.value = nm
            e_in_p.value = np
            page.update()

        def save_active_edit(e):
            new_name = (edit_name.value or "").strip()
            new_phone = (edit_phone.value or "").strip()
            new_date = (edit_date.value or "").strip()
            if not new_name:
                show_msg("اسم الطفل مطلوب", is_error=True)
                return
            try:
                datetime.strptime(new_date, "%Y-%m-%d")
                new_rate = float(edit_rate.value)
                if new_rate < 0:
                    raise ValueError("تكلفة الساعة لا يمكن أن تكون سالبة")
                new_in = f"{e_in_h.value}:{e_in_m.value} {e_in_p.value}"
            except ValueError as err:
                show_msg(f"خطأ في البيانات: {err}", is_error=True)
                return

            conn = sqlite3.connect(DB_NAME)
            cur = conn.cursor()
            cur.execute("""
                UPDATE active_children
                SET child_name = ?, parent_phone = ?, date_str = ?, check_in = ?, hourly_rate = ?
                WHERE id = ?
            """, (new_name, new_phone, new_date, new_in, new_rate, active_id))
            conn.commit()
            conn.close()

            close_dialog(edit_dlg)
            refresh_active_list()
            show_msg(f"تم تعديل بيانات ({new_name}) بنجاح")

        edit_dlg = ft.AlertDialog(
            title=ft.Text("✏️ تعديل بيانات الطفل", weight=ft.FontWeight.BOLD),
            content=ft.Column(
                tight=True,
                scroll=ft.ScrollMode.AUTO,
                spacing=10,
                controls=[
                    edit_name,
                    edit_phone,
                    ft.Row(
                        spacing=6,
                        controls=[
                            edit_date,
                            make_outlined_btn("📅", on_click=lambda e: open_date_picker(edit_date)),
                            make_outlined_btn("🕒 الآن", on_click=set_edit_now),
                        ],
                    ),
                    ft.Text("وقت الدخول:", weight=ft.FontWeight.W_600),
                    ft.Row(spacing=6, controls=[e_in_h, e_in_m, e_in_p]),
                    edit_rate,
                ],
            ),
            actions=[
                make_text_btn("إلغاء", on_click=lambda e: close_dialog(edit_dlg)),
                make_btn("حفظ التعديل", bgcolor="#2E7D32", color="white", on_click=save_active_edit),
            ],
        )
        open_dialog(edit_dlg)

    def confirm_delete_active_child(active_id: int, child_name: str):
        def do_delete(e):
            close_dialog(confirm_dlg)
            conn = sqlite3.connect(DB_NAME)
            cur = conn.cursor()
            cur.execute("DELETE FROM active_children WHERE id = ?", (active_id,))
            conn.commit()
            conn.close()
            refresh_active_list()
            show_msg(f"تم حذف ({child_name}) من المتواجدين")

        confirm_dlg = ft.AlertDialog(
            title=ft.Text("⚠️ تأكيد الحذف", weight=ft.FontWeight.BOLD, color="#D32F2F"),
            content=ft.Text(
                f"هل أنت متأكد من حذف الطفل ({child_name}) من قائمة المتواجدين حالياً؟\nلن يتم احتساب أي تكلفة له."
            ),
            actions=[
                make_text_btn("إلغاء", on_click=lambda e: close_dialog(confirm_dlg)),
                make_btn("نعم، احذف", bgcolor="#D32F2F", color="white", on_click=do_delete),
            ],
        )
        open_dialog(confirm_dlg)

    def open_checkout_dialog(
        active_id: int,
        child_name: str,
        parent_phone: str,
        date_str: str,
        check_in: str,
        hourly_rate: float,
    ):
        ch_h, ch_m, ch_p = get_now_12h_parts()
        preview_text = ft.Text("", size=13, weight=ft.FontWeight.W_600, color="#2E7D32")

        # جلب العروض المفعلة فقط وعرض أسمائها فقط في القائمة
        active_offers = get_active_offers_list()
        offers_by_name = {o["offer_name"]: o for o in active_offers}

        NO_OFFER_LABEL = "بدون عرض (حساب عادي)"
        PREPAID_SUB_LABEL = "اشتراك ساري مدفوع مسبقاً (0)"

        offer_options = [NO_OFFER_LABEL] + [o["offer_name"] for o in active_offers]
        existing_sub_msg = find_existing_active_subscription(child_name, date_str)
        if existing_sub_msg:
            offer_options.append(PREPAID_SUB_LABEL)

        def get_selected_offer_and_sub():
            sel = (offer_dd.value or NO_OFFER_LABEL).strip()
            if sel == PREPAID_SUB_LABEL:
                return None, True, PREPAID_SUB_LABEL
            if sel in offers_by_name:
                return offers_by_name[sel], False, sel
            return None, False, ""

        def parse_extra_discount():
            ex_raw = (extra_field.value or "0").strip()
            di_raw = (discount_field.value or "0").strip()
            ex_val = float(ex_raw) if ex_raw else 0.0
            di_val = float(di_raw) if di_raw else 0.0
            if ex_val < 0 or di_val < 0:
                raise ValueError("الإضافات والخصم يجب أن تكون أرقاماً موجبة")
            return ex_val, di_val

        def update_checkout_preview(e=None):
            check_out_str = f"{out_h_dd.value}:{out_m_dd.value} {out_p_dd.value}"
            try:
                ex_val, di_val = parse_extra_discount()
                sel_offer, is_prepaid, _ = get_selected_offer_and_sub()
                a_mins, b_mins, base_cost, t_cost, off_desc = calculate_duration_and_cost(
                    date_str, check_in, check_out_str, hourly_rate, ex_val, di_val, sel_offer, is_prepaid
                )
                lines = [
                    f"المدة الفعلية: {format_duration_ar(a_mins)}",
                    f"مدة المحاسبة (لأقرب نصف ساعة): {format_duration_ar(b_mins)}",
                ]
                if off_desc:
                    lines.append(f"🎁 {off_desc}")
                lines.append(f"تكلفة الحساب الأساسي: {base_cost}")
                if ex_val > 0:
                    lines.append(f"➕ إضافات: +{ex_val}")
                if di_val > 0:
                    lines.append(f"➖ خصم: -{di_val}")
                lines.append(f"💰 الإجمالي النهائي: {t_cost}")
                preview_text.color = "#2E7D32"
                preview_text.value = "\n".join(lines)
            except ValueError as err:
                preview_text.color = "#D32F2F"
                preview_text.value = str(err)
            if e is not None:
                page.update()

        offer_dd = make_dropdown(
            "🎁 اختيار العرض",
            NO_OFFER_LABEL,
            offer_options,
            on_change=update_checkout_preview,
            expand=True,
        )

        out_h_dd = make_dropdown("ساعة", ch_h, HOURS, on_change=update_checkout_preview, expand=True)
        out_m_dd = make_dropdown("دقيقة", ch_m, MINUTES, on_change=update_checkout_preview, expand=True)
        out_p_dd = make_dropdown("AM/PM", ch_p, PERIODS, on_change=update_checkout_preview, expand=True)

        extra_field = ft.TextField(
            label="إضافات (وجبة / نشاط)",
            value="0",
            keyboard_type=ft.KeyboardType.NUMBER,
            expand=True,
            dense=True,
            on_change=update_checkout_preview,
        )
        discount_field = ft.TextField(
            label="خصم",
            value="0",
            keyboard_type=ft.KeyboardType.NUMBER,
            expand=True,
            dense=True,
            on_change=update_checkout_preview,
        )
        notes_field = ft.TextField(
            label="ملاحظة (اختياري)",
            hint_text="مثال: وجبة غداء / خصم أخوة",
            dense=True,
        )

        update_checkout_preview()

        def set_checkout_now(e):
            nh, nm, np = get_now_12h_parts()
            out_h_dd.value = nh
            out_m_dd.value = nm
            out_p_dd.value = np
            update_checkout_preview()
            page.update()

        def confirm_checkout(e):
            check_out_str = f"{out_h_dd.value}:{out_m_dd.value} {out_p_dd.value}"
            note_str = (notes_field.value or "").strip()
            try:
                ex_val, di_val = parse_extra_discount()
                sel_offer, is_prepaid, applied_offer_name = get_selected_offer_and_sub()
                actual_mins, billed_mins, _, total_cost, _ = calculate_duration_and_cost(
                    date_str, check_in, check_out_str, hourly_rate, ex_val, di_val, sel_offer, is_prepaid
                )
            except ValueError as err:
                show_msg(str(err), is_error=True)
                return

            if sel_offer and sel_offer["offer_key"] in ("weekly", "monthly"):
                v_note = get_offer_validity_note(sel_offer["offer_key"], date_str)
                if v_note and v_note not in note_str:
                    note_str = f"{note_str} | {v_note}" if note_str else v_note

            conn = sqlite3.connect(DB_NAME)
            cur = conn.cursor()
            cur.execute("""
                INSERT INTO logs (
                    child_name, parent_phone, date_str, check_in, check_out,
                    duration_minutes, billed_minutes, hourly_rate, offer_name,
                    extra_amount, discount_amount, notes, total_cost
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                child_name,
                parent_phone or "",
                date_str,
                check_in,
                check_out_str,
                actual_mins,
                billed_mins,
                hourly_rate,
                applied_offer_name,
                ex_val,
                di_val,
                note_str,
                total_cost,
            ))
            cur.execute("DELETE FROM active_children WHERE id = ?", (active_id,))
            conn.commit()
            conn.close()

            close_dialog(dlg)
            refresh_active_list()
            off_msg = f" | العرض: {applied_offer_name}" if applied_offer_name else ""
            show_msg(
                f"تم تسجيل خروج {child_name}{off_msg} | المحاسبة: {format_duration_ar(billed_mins)} | الإجمالي: {total_cost}"
            )

        dlg_controls = [
            ft.Text(f"التاريخ: {date_str} | الدخول: {check_in}"),
            ft.Text(f"تكلفة الساعة الأساسية: {hourly_rate}", color="#1976D2", weight=ft.FontWeight.W_600),
            ft.Row(
                alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
                controls=[
                    ft.Text("وقت الخروج:", weight=ft.FontWeight.W_600),
                    make_outlined_btn("🕒 الآن", on_click=set_checkout_now),
                ],
            ),
            ft.Row(spacing=6, controls=[out_h_dd, out_m_dd, out_p_dd]),
        ]

        if existing_sub_msg:
            dlg_controls.append(
                ft.Container(
                    bgcolor="#E3F2FD",
                    padding=8,
                    border_radius=8,
                    content=ft.Text(f"ℹ️ {existing_sub_msg}", size=12, color="#0D47A1", weight=ft.FontWeight.W_600),
                )
            )

        if len(offer_options) > 1:
            dlg_controls.append(offer_dd)

        dlg_controls.extend([
            ft.Row(spacing=6, controls=[extra_field, discount_field]),
            notes_field,
            ft.Container(
                bgcolor="#F1F8E9",
                padding=8,
                border_radius=8,
                content=preview_text,
            ),
        ])

        dlg = ft.AlertDialog(
            title=ft.Text(f"تسجيل خروج: {child_name}", weight=ft.FontWeight.BOLD),
            content=ft.Column(
                tight=True,
                scroll=ft.ScrollMode.AUTO,
                spacing=8,
                controls=dlg_controls,
            ),
            actions=[
                make_text_btn("إلغاء", on_click=lambda e: close_dialog(dlg)),
                make_btn("تأكيد الخروج", bgcolor="#1976D2", color="white", on_click=confirm_checkout),
            ],
        )
        open_dialog(dlg)

    def send_checkin_whatsapp(name: str, phone: str, d_str: str, c_in: str, rate: float):
        msg = "\n".join([
            f"🏡 *{NURSERY_NAME}*",
            f"تم تسجيل دخول الطفل: *{name}*",
            f"📅 التاريخ: {d_str}",
            f"🕒 وقت الدخول: {c_in}",
            f"💰 تكلفة الساعة: {rate}",
        ])
        send_whatsapp_message(phone, msg)

    def refresh_active_list(e=None):
        active_list_col.controls.clear()
        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute(
            "SELECT id, child_name, parent_phone, date_str, check_in, hourly_rate FROM active_children ORDER BY id DESC"
        )
        rows = cur.fetchall()
        conn.close()

        if not rows:
            active_list_col.controls.append(
                ft.Text("لا يوجد أطفال متواجدون حالياً.", color="#757575", italic=True)
            )
        else:
            for row in rows:
                aid, name, phone, d_str, c_in, rate = row
                elapsed_mins, est_billed_mins, est_cost = compute_live_elapsed(d_str, c_in, rate)
                if elapsed_mins is None:
                    live_label = "⏳ وقت الدخول مجدول في المستقبل"
                else:
                    live_label = (
                        f"⏳ المنقضي: {format_duration_ar(elapsed_mins)} "
                        f"(محاسبة: {format_duration_ar(est_billed_mins)})  |  "
                        f"💵 التقديري: {est_cost}"
                    )

                info_rows = [
                    ft.Row(
                        alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
                        controls=[
                            ft.Text(f"👶 {name}", size=16, weight=ft.FontWeight.BOLD),
                            ft.Text(f"📅 {d_str}", size=13, color="#546E7A"),
                        ],
                    ),
                ]
                if phone:
                    info_rows.append(
                        ft.Text(f"📱 ولي الأمر: {phone}", size=13, color="#00695C", weight=ft.FontWeight.W_600)
                    )

                info_rows.extend([
                    ft.Row(
                        alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
                        controls=[
                            ft.Text(f"🕒 دخول: {c_in}", size=13, color="#424242"),
                            ft.Text(f"💰 تكلفة الساعة: {rate}", size=13, color="#1976D2", weight=ft.FontWeight.W_600),
                        ],
                    ),
                    ft.Container(
                        bgcolor="#FFF8E1",
                        padding=8,
                        border_radius=8,
                        content=ft.Text(live_label, size=13, weight=ft.FontWeight.BOLD, color="#E65100"),
                    ),
                    ft.Divider(height=1),
                    ft.Row(
                        wrap=True,
                        spacing=6,
                        controls=[
                            make_btn(
                                "تسجيل خروج",
                                bgcolor="#E65100",
                                color="white",
                                on_click=lambda e, i=aid, n=name, ph=phone, d=d_str, ci=c_in, r=rate: open_checkout_dialog(
                                    i, n, ph, d, ci, r
                                ),
                            ),
                            make_outlined_btn(
                                "💬 واتساب",
                                on_click=lambda e, n=name, ph=phone, d=d_str, ci=c_in, r=rate: send_checkin_whatsapp(
                                    n, ph, d, ci, r
                                ),
                            ),
                            make_outlined_btn(
                                "✏️ تعديل",
                                on_click=lambda e, i=aid, n=name, ph=phone, d=d_str, ci=c_in, r=rate: open_edit_active_dialog(
                                    i, n, ph, d, ci, r
                                ),
                            ),
                            make_text_btn(
                                "🗑️ حذف",
                                on_click=lambda e, i=aid, n=name: confirm_delete_active_child(i, n),
                            ),
                        ],
                    ),
                ])

                card = ft.Container(
                    bgcolor="white",
                    padding=12,
                    border_radius=10,
                    border=make_border(1, "#E0E0E0"),
                    content=ft.Column(spacing=6, controls=info_rows),
                )
                active_list_col.controls.append(card)
        page.update()

    def add_checkin_click(e):
        name = (child_name_field.value or "").strip()
        phone = (parent_phone_field.value or "").strip()
        d_str = (checkin_date_field.value or "").strip()
        if not name:
            show_msg("يرجى إدخال اسم الطفل", is_error=True)
            return
        try:
            datetime.strptime(d_str, "%Y-%m-%d")
        except ValueError:
            show_msg("صيغة التاريخ غير صحيحة", is_error=True)
            return

        check_in_str = f"{in_hour_dd.value}:{in_min_dd.value} {in_period_dd.value}"
        rate = get_default_rate()

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute(
            "INSERT INTO active_children (child_name, parent_phone, date_str, check_in, hourly_rate) VALUES (?, ?, ?, ?, ?)",
            (name, phone, d_str, check_in_str, rate),
        )
        conn.commit()
        conn.close()

        child_name_field.value = ""
        parent_phone_field.value = ""
        set_current_checkin_time(do_update=False)
        refresh_active_list()
        show_msg(f"تم تسجيل دخول {name} الساعة {check_in_str}")

    # -------------------- النسخ الاحتياطي والاستعادة --------------------
    def backup_db_click(e):
        try:
            ts = datetime.now().strftime("%Y-%m-%d_%H-%M")
            filename = f"beit_alkhala_backup_{ts}.db"
            saved_path = export_db_backup_safely(filename)
            show_msg(f"تم حفظ النسخة الاحتياطية بنجاح: {saved_path}")
        except Exception as err:
            show_msg(f"تعذر إنشاء النسخة الاحتياطية: {err}", is_error=True)

    def handle_restore_file_path(file_path: str):
        try:
            restore_db_from_file(file_path)
            rate_field.value = str(get_default_rate())
            load_offers_into_ui(do_update=False)
            refresh_active_list()
            refresh_logs_list()
            show_msg("تمت استعادة النسخة الاحتياطية وجميع السجلات بنجاح!")
        except Exception as err:
            show_msg(f"فشلت الاستعادة: {err}", is_error=True)

    def restore_db_click(e):
        if not hasattr(ft, "FilePicker"):
            show_msg("أداة اختيار الملفات غير متاحة في هذا الإصدار", is_error=True)
            return

        fp = ft.FilePicker()

        if inspect.iscoroutinefunction(fp.pick_files):
            if hasattr(page, "services") and fp not in page.services:
                page.services.append(fp)

            async def _async_pick():
                try:
                    files = await fp.pick_files(
                        dialog_title="اختر ملف النسخة الاحتياطية (.db)",
                        allow_multiple=False,
                        allowed_extensions=["db"],
                    )
                    if files and len(files) > 0 and getattr(files[0], "path", None):
                        handle_restore_file_path(files[0].path)
                except Exception as err:
                    show_msg(f"خطأ أثناء اختيار الملف: {err}", is_error=True)

            page.run_task(_async_pick)
        else:
            def on_pick_result(ev):
                if ev.files and len(ev.files) > 0 and getattr(ev.files[0], "path", None):
                    handle_restore_file_path(ev.files[0].path)

            fp.on_result = on_pick_result
            if fp not in page.overlay:
                page.overlay.append(fp)
            page.update()
            fp.pick_files(
                dialog_title="اختر ملف النسخة الاحتياطية (.db)",
                allow_multiple=False,
                allowed_extensions=["db"],
            )

    home_view = ft.Column(
        spacing=12,
        controls=[
            ft.Container(
                bgcolor="white",
                padding=12,
                border_radius=10,
                content=ft.Column(
                    spacing=8,
                    controls=[
                        ft.Text("⚙️ إعدادات التكلفة الافتراضية", size=16, weight=ft.FontWeight.BOLD),
                        ft.Row(
                            spacing=8,
                            controls=[
                                rate_field,
                                make_btn("حفظ السعر", bgcolor="#2E7D32", color="white", on_click=save_rate_click),
                            ],
                        ),
                    ],
                ),
            ),
            ft.Container(
                bgcolor="white",
                padding=12,
                border_radius=10,
                content=ft.Column(
                    spacing=10,
                    controls=[
                        ft.Text("➕ تسجيل دخول طفل", size=16, weight=ft.FontWeight.BOLD),
                        child_name_field,
                        parent_phone_field,
                        ft.Row(
                            spacing=6,
                            vertical_alignment=ft.CrossAxisAlignment.CENTER,
                            controls=[
                                checkin_date_field,
                                make_outlined_btn("📅", on_click=lambda e: open_date_picker(checkin_date_field)),
                                make_outlined_btn("🕒 الآن", on_click=set_current_checkin_time),
                            ],
                        ),
                        ft.Row(
                            spacing=6,
                            controls=[
                                in_hour_dd,
                                in_min_dd,
                                in_period_dd,
                            ],
                        ),
                        make_btn(
                            "تسجيل دخول",
                            bgcolor="#1976D2",
                            color="white",
                            width=250,
                            on_click=add_checkin_click,
                        ),
                    ],
                ),
            ),
            ft.Row(
                alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
                vertical_alignment=ft.CrossAxisAlignment.CENTER,
                controls=[
                    ft.Text("👶 الأطفال المتواجدون حالياً", size=16, weight=ft.FontWeight.BOLD),
                    make_outlined_btn("🔄 تحديث العداد", on_click=refresh_active_list),
                ],
            ),
            active_list_col,
            ft.Container(
                bgcolor="white",
                padding=12,
                border_radius=10,
                border=make_border(1, "#CFD8DC"),
                content=ft.Column(
                    spacing=8,
                    controls=[
                        ft.Text("💾 النسخ الاحتياطي واستعادة البيانات", size=15, weight=ft.FontWeight.BOLD),
                        ft.Text(
                            "احفظ نسخة من قاعدة البيانات في مجلد التنزيلات أو استعدها عند نقل التطبيق لهاتف آخر.",
                            size=12,
                            color="#546E7A",
                        ),
                        ft.Row(
                            wrap=True,
                            spacing=8,
                            controls=[
                                make_btn(
                                    "📤 تصدير نسخة احتياطية",
                                    bgcolor="#455A64",
                                    color="white",
                                    on_click=backup_db_click,
                                ),
                                make_outlined_btn(
                                    "📥 استعادة من ملف (.db)",
                                    on_click=restore_db_click,
                                ),
                            ],
                        ),
                    ],
                ),
            ),
            ft.Container(height=16),
        ],
    )

    # -------------------- عناصر شاشة السجل --------------------
    search_name_field = ft.TextField(
        label="🔍 بحث باسم الطفل",
        hint_text="اكتب اسم الطفل...",
        expand=True,
        dense=True,
        on_change=lambda e: refresh_logs_list(),
    )

    def clear_name_search(e):
        search_name_field.value = ""
        refresh_logs_list()

    from_date_field = ft.TextField(
        label="من تاريخ (اضغط للاختيار)",
        value=date.today().replace(day=1).strftime("%Y-%m-%d"),
        read_only=True,
        expand=True,
        dense=True,
        on_click=lambda e: open_date_picker(from_date_field, refresh_logs_list),
    )
    to_date_field = ft.TextField(
        label="إلى تاريخ (اضغط للاختيار)",
        value=date.today().strftime("%Y-%m-%d"),
        read_only=True,
        expand=True,
        dense=True,
        on_click=lambda e: open_date_picker(to_date_field, refresh_logs_list),
    )
    summary_text = ft.Text("", weight=ft.FontWeight.BOLD, color="#1565C0", size=13)
    logs_list_col = ft.Column(spacing=10)

    def fetch_filtered_logs():
        f_date = (from_date_field.value or "").strip()
        t_date = (to_date_field.value or "").strip()
        name_q = (search_name_field.value or "").strip()

        conditions = []
        params = []

        if f_date and t_date:
            conditions.append("date_str BETWEEN ? AND ?")
            params.extend([f_date, t_date])
        elif f_date:
            conditions.append("date_str >= ?")
            params.append(f_date)
        elif t_date:
            conditions.append("date_str <= ?")
            params.append(t_date)

        if name_q:
            conditions.append("child_name LIKE ?")
            params.append(f"%{name_q}%")

        where_clause = f"WHERE {' AND '.join(conditions)}" if conditions else ""

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute(f"""
            SELECT id, child_name, parent_phone, date_str, check_in, check_out,
                   duration_minutes, billed_minutes, hourly_rate, offer_name,
                   extra_amount, discount_amount, notes, total_cost
            FROM logs
            {where_clause}
            ORDER BY date_str DESC, id DESC
        """, params)
        raw_rows = cur.fetchall()
        conn.close()

        normalized = []
        for r in raw_rows:
            (
                rec_id,
                name,
                phone,
                d_str,
                c_in,
                c_out,
                actual_mins,
                billed_mins,
                rate,
                off_name,
                extra_amt,
                disc_amt,
                notes,
                cost,
            ) = r
            if billed_mins is None:
                billed_mins = round_up_to_half_hour(actual_mins)
            extra_amt = float(extra_amt or 0.0)
            disc_amt = float(disc_amt or 0.0)
            phone = phone or ""
            off_name = off_name or ""
            notes = notes or ""
            normalized.append((
                rec_id,
                name,
                phone,
                d_str,
                c_in,
                c_out,
                actual_mins,
                billed_mins,
                rate,
                off_name,
                extra_amt,
                disc_amt,
                notes,
                cost,
            ))
        return normalized

    def open_edit_log_dialog(rec):
        (
            rec_id,
            name,
            phone,
            d_str,
            c_in,
            c_out,
            actual_mins,
            billed_mins,
            rate,
            off_name,
            extra_amt,
            disc_amt,
            notes,
            cost,
        ) = rec
        ih, im, ip = split_12h_string(c_in)
        oh, om, op = split_12h_string(c_out)

        edit_name = ft.TextField(label="اسم الطفل", value=name, dense=True)
        edit_phone = ft.TextField(
            label="رقم هاتف ولي الأمر",
            value=phone,
            keyboard_type=ft.KeyboardType.PHONE,
            dense=True,
        )
        edit_date = ft.TextField(
            label="التاريخ",
            value=d_str,
            read_only=True,
            expand=True,
            dense=True,
            on_click=lambda e: open_date_picker(edit_date),
        )
        edit_rate = ft.TextField(
            label="تكلفة الساعة",
            value=str(rate),
            keyboard_type=ft.KeyboardType.NUMBER,
            dense=True,
        )
        edit_extra = ft.TextField(
            label="إضافات",
            value=str(extra_amt),
            keyboard_type=ft.KeyboardType.NUMBER,
            expand=True,
            dense=True,
        )
        edit_discount = ft.TextField(
            label="خصم",
            value=str(disc_amt),
            keyboard_type=ft.KeyboardType.NUMBER,
            expand=True,
            dense=True,
        )
        edit_notes = ft.TextField(
            label="ملاحظة",
            value=notes,
            dense=True,
        )

        active_offers = get_active_offers_list()
        offers_by_name = {o["offer_name"]: o for o in active_offers}
        NO_OFFER_LABEL = "بدون عرض (حساب عادي)"
        edit_offer_opts = [NO_OFFER_LABEL] + [o["offer_name"] for o in active_offers]
        if off_name and off_name not in edit_offer_opts:
            edit_offer_opts.append(off_name)
        initial_off_val = off_name if off_name else NO_OFFER_LABEL
        edit_offer_dd = make_dropdown("🎁 العرض", initial_off_val, edit_offer_opts, expand=True)

        e_in_h = make_dropdown("ساعة", ih, HOURS, expand=True)
        e_in_m = make_dropdown("دقيقة", im, MINUTES, expand=True)
        e_in_p = make_dropdown("AM/PM", ip, PERIODS, expand=True)

        e_out_h = make_dropdown("ساعة", oh, HOURS, expand=True)
        e_out_m = make_dropdown("دقيقة", om, MINUTES, expand=True)
        e_out_p = make_dropdown("AM/PM", op, PERIODS, expand=True)

        def save_edit(e):
            new_name = (edit_name.value or "").strip()
            new_phone = (edit_phone.value or "").strip()
            new_date = (edit_date.value or "").strip()
            new_notes = (edit_notes.value or "").strip()
            if not new_name:
                show_msg("اسم الطفل مطلوب", is_error=True)
                return
            try:
                datetime.strptime(new_date, "%Y-%m-%d")
                new_rate = float(edit_rate.value)
                new_extra = float((edit_extra.value or "0").strip() or 0.0)
                new_discount = float((edit_discount.value or "0").strip() or 0.0)
                if new_rate < 0 or new_extra < 0 or new_discount < 0:
                    raise ValueError("المبالغ لا يمكن أن تكون سالبة")
                new_in = f"{e_in_h.value}:{e_in_m.value} {e_in_p.value}"
                new_out = f"{e_out_h.value}:{e_out_m.value} {e_out_p.value}"

                sel_off_label = (edit_offer_dd.value or NO_OFFER_LABEL).strip()
                new_off_name = "" if sel_off_label == NO_OFFER_LABEL else sel_off_label
                sel_off_obj = offers_by_name.get(new_off_name)
                is_prepaid = "مدفوع مسبقاً" in new_off_name

                new_actual_mins, new_billed_mins, _, new_cost, _ = calculate_duration_and_cost(
                    new_date, new_in, new_out, new_rate, new_extra, new_discount, sel_off_obj, is_prepaid
                )
            except ValueError as err:
                show_msg(f"خطأ في البيانات: {err}", is_error=True)
                return

            conn = sqlite3.connect(DB_NAME)
            cur = conn.cursor()
            cur.execute("""
                UPDATE logs
                SET child_name = ?, parent_phone = ?, date_str = ?, check_in = ?, check_out = ?,
                    duration_minutes = ?, billed_minutes = ?, hourly_rate = ?, offer_name = ?,
                    extra_amount = ?, discount_amount = ?, notes = ?, total_cost = ?
                WHERE id = ?
            """, (
                new_name,
                new_phone,
                new_date,
                new_in,
                new_out,
                new_actual_mins,
                new_billed_mins,
                new_rate,
                new_off_name,
                new_extra,
                new_discount,
                new_notes,
                new_cost,
                rec_id,
            ))
            conn.commit()
            conn.close()

            close_dialog(edit_dlg)
            refresh_logs_list()
            show_msg("تم تعديل السجل وإعادة حساب التكلفة بنجاح")

        edit_dlg = ft.AlertDialog(
            title=ft.Text("✏️ تعديل سجل الطفل", weight=ft.FontWeight.BOLD),
            content=ft.Column(
                tight=True,
                scroll=ft.ScrollMode.AUTO,
                spacing=8,
                controls=[
                    edit_name,
                    edit_phone,
                    ft.Row(
                        spacing=6,
                        controls=[
                            edit_date,
                            make_outlined_btn("📅", on_click=lambda e: open_date_picker(edit_date)),
                        ],
                    ),
                    ft.Text("وقت الدخول:", weight=ft.FontWeight.W_600),
                    ft.Row(spacing=6, controls=[e_in_h, e_in_m, e_in_p]),
                    ft.Text("وقت الخروج:", weight=ft.FontWeight.W_600),
                    ft.Row(spacing=6, controls=[e_out_h, e_out_m, e_out_p]),
                    edit_offer_dd,
                    edit_rate,
                    ft.Row(spacing=6, controls=[edit_extra, edit_discount]),
                    edit_notes,
                ],
            ),
            actions=[
                make_text_btn("إلغاء", on_click=lambda e: close_dialog(edit_dlg)),
                make_btn("حفظ التعديل", bgcolor="#2E7D32", color="white", on_click=save_edit),
            ],
        )
        open_dialog(edit_dlg)

    def confirm_delete_log_record(rec):
        rec_id = rec[0]
        name = rec[1]
        d_str = rec[3]
        cost = rec[13]

        def do_delete(e):
            close_dialog(confirm_dlg)
            conn = sqlite3.connect(DB_NAME)
            cur = conn.cursor()
            cur.execute("DELETE FROM logs WHERE id = ?", (rec_id,))
            conn.commit()
            conn.close()
            refresh_logs_list()
            show_msg(f"تم حذف سجل ({name}) بنجاح")

        confirm_dlg = ft.AlertDialog(
            title=ft.Text("⚠️ تأكيد حذف السجل", weight=ft.FontWeight.BOLD, color="#D32F2F"),
            content=ft.Text(
                f"هل أنت متأكد من حذف سجل الطفل ({name}) بتاريخ {d_str} (الإجمالي: {cost})؟\n"
                "لا يمكن التراجع عن هذه الخطوة بعد الحذف."
            ),
            actions=[
                make_text_btn("إلغاء", on_click=lambda e: close_dialog(confirm_dlg)),
                make_btn("نعم، احذف", bgcolor="#D32F2F", color="white", on_click=do_delete),
            ],
        )
        open_dialog(confirm_dlg)

    def build_receipt_text(rec, for_whatsapp: bool = False) -> str:
        (
            _,
            name,
            phone,
            d_str,
            c_in,
            c_out,
            actual_mins,
            billed_mins,
            rate,
            off_name,
            extra_amt,
            disc_amt,
            notes,
            cost,
        ) = rec
        lines = [
            f"🏡 {NURSERY_NAME}",
            f"الطفل: {name}",
            f"التاريخ: {d_str}",
            f"الدخول: {c_in} | الخروج: {c_out}",
        ]
        if not for_whatsapp:
            lines.append(f"المدة الفعلية: {format_duration_ar(actual_mins)}")
        lines.append(f"مدة المحاسبة: {format_duration_ar(billed_mins)}")
        if off_name:
            lines.append(f"العرض: {off_name}")
        else:
            lines.append(f"تكلفة الساعة: {rate}")
        if extra_amt > 0:
            lines.append(f"إضافات: +{extra_amt}")
        if disc_amt > 0:
            lines.append(f"خصم: -{disc_amt}")
        if notes:
            lines.append(f"ملاحظة: {notes}")
        lines.append(f"💰 التكلفة الإجمالية: {cost}")
        return "\n".join(lines)

    def copy_single_record(rec):
        copy_to_clipboard(build_receipt_text(rec, for_whatsapp=False))
        show_msg(f"تم نسخ فاتورة ({rec[1]}) إلى الحافظة")

    def whatsapp_single_record(rec):
        send_whatsapp_message(rec[2], build_receipt_text(rec, for_whatsapp=True))

    def build_filtered_summary_text(rows: list, for_whatsapp: bool = False) -> str:
        name_q = (search_name_field.value or "").strip()
        title_filter = f" - الطفل: {name_q}" if name_q else ""
        lines = [
            f"📊 سجل {NURSERY_NAME} ({from_date_field.value or 'الكل'} إلى {to_date_field.value or 'الكل'}{title_filter}):",
            "",
        ]
        grand_total = 0.0
        for r in rows:
            _, name, _, d_str, c_in, c_out, actual_mins, billed_mins, rate, off_name, extra_amt, disc_amt, notes, cost = r
            grand_total += cost
            extras_part = ""
            if off_name:
                extras_part += f" | العرض: {off_name}"
            if extra_amt > 0:
                extras_part += f" | إضافات: +{extra_amt}"
            if disc_amt > 0:
                extras_part += f" | خصم: -{disc_amt}"
            if notes:
                extras_part += f" ({notes})"
            if for_whatsapp:
                duration_part = f"مدة المحاسبة: {format_duration_ar(billed_mins)}"
            else:
                duration_part = f"المدة: {format_duration_ar(actual_mins)} (محاسبة: {format_duration_ar(billed_mins)})"
            lines.append(
                f"- {name} | {d_str} | دخول: {c_in} - خروج: {c_out} | "
                f"{duration_part} | "
                f"سعر الساعة: {rate}{extras_part} | الإجمالي: {cost}"
            )
        lines.append("")
        lines.append(f"💰 الإجمالي الكلي: {round(grand_total, 2)}")
        return "\n".join(lines)

    def copy_all_filtered(e):
        rows = fetch_filtered_logs()
        if not rows:
            show_msg("لا توجد سجلات لنسخها في هذه الفترة", is_error=True)
            return
        copy_to_clipboard(build_filtered_summary_text(rows, for_whatsapp=False))
        show_msg("تم نسخ جميع السجلات المعروضة إلى الحافظة")

    def build_and_save_excel(rows: list) -> str:
        wb = Workbook()
        ws = wb.active
        ws.title = "سجل حضانة بيت الخالة"
        ws.views.sheetView[0].rightToLeft = True

        ws.merge_cells("A1:N1")
        title_cell = ws.cell(row=1, column=1, value=f"سجل {NURSERY_NAME}")
        title_cell.font = Font(bold=True, size=14, color="1565C0")
        title_cell.alignment = Alignment(horizontal="center")

        headers = [
            "م",
            "اسم الطفل",
            "هاتف ولي الأمر",
            "التاريخ",
            "ساعة الدخول",
            "ساعة الخروج",
            "المدة الفعلية",
            "مدة المحاسبة",
            "تكلفة الساعة",
            "العرض",
            "إضافات",
            "خصم",
            "ملاحظات",
            "التكلفة الإجمالية",
        ]
        ws.append(headers)

        header_fill = PatternFill(start_color="1976D2", end_color="1976D2", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF")
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=2, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")

        total_sum = 0.0
        for idx, r in enumerate(rows, start=1):
            _, name, phone, d_str, c_in, c_out, actual_mins, billed_mins, rate, off_name, extra_amt, disc_amt, notes, cost = r
            total_sum += cost
            ws.append([
                idx,
                name,
                phone,
                d_str,
                c_in,
                c_out,
                format_duration_ar(actual_mins),
                format_duration_ar(billed_mins),
                rate,
                off_name,
                extra_amt,
                disc_amt,
                notes,
                cost,
            ])

        sum_row_idx = len(rows) + 3
        ws.cell(row=sum_row_idx, column=13, value="الإجمالي الكلي:").font = Font(bold=True)
        ws.cell(row=sum_row_idx, column=14, value=round(total_sum, 2)).font = Font(bold=True)

        f_str = (from_date_field.value or "all").strip()
        t_str = (to_date_field.value or "all").strip()
        filename = f"beit_alkhala_log_{f_str}_to_{t_str}.xlsx"
        return save_workbook_safely(wb, filename)

    def show_export_options_dialog(filepath: str, whatsapp_summary_msg: str):
        export_dlg = ft.AlertDialog(
            title=ft.Text("📊 تم تصدير ملف السجل بنجاح", weight=ft.FontWeight.BOLD),
            content=ft.Column(
                tight=True,
                spacing=10,
                controls=[
                    ft.Text("تم حفظ ملف Excel في المسار:", size=13, weight=ft.FontWeight.W_600),
                    ft.Container(
                        bgcolor="#F1F8E9",
                        padding=8,
                        border_radius=8,
                        content=ft.Text(filepath, size=12, color="#2E7D32"),
                    ),
                    ft.Text("هل تريد إرسال السجل مباشرة إلى واتساب؟", size=14, weight=ft.FontWeight.W_600),
                    make_btn(
                        "💬 إرسال ملف Excel إلى واتساب",
                        bgcolor="#25D366",
                        color="white",
                        on_click=lambda e: (
                            close_dialog(export_dlg),
                            share_file_to_whatsapp(filepath, f"📊 سجل {NURSERY_NAME}"),
                        ),
                    ),
                    make_outlined_btn(
                        "📝 إرسال الملخص النصي إلى واتساب",
                        on_click=lambda e: (
                            close_dialog(export_dlg),
                            send_whatsapp_message("", whatsapp_summary_msg),
                        ),
                    ),
                ],
            ),
            actions=[
                make_text_btn("إغلاق", on_click=lambda e: close_dialog(export_dlg)),
            ],
        )
        open_dialog(export_dlg)

    def export_to_excel(e, send_directly_whatsapp: bool = False):
        rows = fetch_filtered_logs()
        if not rows:
            show_msg("لا توجد سجلات لتصديرها في المدة المحددة", is_error=True)
            return

        try:
            filepath = build_and_save_excel(rows)
        except Exception as err:
            show_msg(f"تعذر تصدير ملف Excel: {err}", is_error=True)
            return

        whatsapp_summary_msg = build_filtered_summary_text(rows, for_whatsapp=True)
        if send_directly_whatsapp:
            show_msg(f"تم حفظ الملف وجاري فتح المشاركة لواتساب: {os.path.basename(filepath)}")
            share_file_to_whatsapp(filepath, f"📊 سجل {NURSERY_NAME}")
        else:
            show_export_options_dialog(filepath, whatsapp_summary_msg)

    def set_filter_today(e):
        today_s = date.today().strftime("%Y-%m-%d")
        from_date_field.value = today_s
        to_date_field.value = today_s
        refresh_logs_list()

    def set_filter_all(e):
        from_date_field.value = ""
        to_date_field.value = ""
        search_name_field.value = ""
        refresh_logs_list()

    def refresh_logs_list(e=None):
        logs_list_col.controls.clear()
        rows = fetch_filtered_logs()
        total_revenue = sum(r[13] for r in rows)
        total_billed_hrs = round(sum(r[7] for r in rows) / 60.0, 2)
        summary_text.value = (
            f"السجلات: {len(rows)}  |  ساعات المحاسبة: {total_billed_hrs} س  |  الإجمالي: {round(total_revenue, 2)}"
        )

        if not rows:
            logs_list_col.controls.append(ft.Text("لا توجد سجلات مطابقة للبحث.", color="#757575", italic=True))
        else:
            for r in rows:
                (
                    rec_id,
                    name,
                    phone,
                    d_str,
                    c_in,
                    c_out,
                    actual_mins,
                    billed_mins,
                    rate,
                    off_name,
                    extra_amt,
                    disc_amt,
                    notes,
                    cost,
                ) = r

                card_controls = [
                    ft.Row(
                        alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
                        controls=[
                            ft.Text(f"👶 {name}", size=16, weight=ft.FontWeight.BOLD),
                            ft.Text(f"📅 {d_str}", size=13, color="#546E7A"),
                        ],
                    ),
                ]
                if phone:
                    card_controls.append(
                        ft.Text(f"📱 ولي الأمر: {phone}", size=13, color="#00695C")
                    )

                card_controls.extend([
                    ft.Text(f"🕒 دخول: {c_in}   ⬅️   خروج: {c_out}", size=14),
                    ft.Row(
                        wrap=True,
                        alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
                        controls=[
                            ft.Text(f"⏱️ الفعلي: {format_duration_ar(actual_mins)}", size=13, color="#37474F"),
                            ft.Text(
                                f"📌 المحاسبة: {format_duration_ar(billed_mins)}",
                                size=13,
                                weight=ft.FontWeight.BOLD,
                                color="#E65100",
                            ),
                        ],
                    ),
                ])

                if off_name:
                    card_controls.append(
                        ft.Text(f"🎁 العرض: {off_name}", size=13, weight=ft.FontWeight.BOLD, color="#7B1FA2")
                    )

                if extra_amt > 0 or disc_amt > 0 or notes:
                    extra_parts = []
                    if extra_amt > 0:
                        extra_parts.append(f"➕ إضافات: +{extra_amt}")
                    if disc_amt > 0:
                        extra_parts.append(f"➖ خصم: -{disc_amt}")
                    if notes:
                        extra_parts.append(f"📝 {notes}")
                    card_controls.append(
                        ft.Text("  |  ".join(extra_parts), size=12, color="#6A1B9A", weight=ft.FontWeight.W_600)
                    )

                card_controls.extend([
                    ft.Row(
                        alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
                        controls=[
                            ft.Text(f"تكلفة الساعة: {rate}", size=13, color="#1976D2"),
                            ft.Text(f"الإجمالي: {cost}", size=15, weight=ft.FontWeight.BOLD, color="#2E7D32"),
                        ],
                    ),
                    ft.Divider(height=1),
                    ft.Row(
                        wrap=True,
                        spacing=6,
                        controls=[
                            make_btn(
                                "💬 واتساب",
                                bgcolor="#25D366",
                                color="white",
                                on_click=lambda e, rec=r: whatsapp_single_record(rec),
                            ),
                            make_outlined_btn("✏️ تعديل", on_click=lambda e, rec=r: open_edit_log_dialog(rec)),
                            make_outlined_btn("📋 نسخ", on_click=lambda e, rec=r: copy_single_record(rec)),
                            make_text_btn("🗑️ حذف", on_click=lambda e, rec=r: confirm_delete_log_record(rec)),
                        ],
                    ),
                ])

                card = ft.Container(
                    bgcolor="white",
                    padding=12,
                    border_radius=10,
                    border=make_border(1, "#CFD8DC"),
                    content=ft.Column(spacing=6, controls=card_controls),
                )
                logs_list_col.controls.append(card)
        page.update()

    logs_view = ft.Column(
        visible=False,
        spacing=12,
        controls=[
            ft.Container(
                bgcolor="white",
                padding=12,
                border_radius=10,
                content=ft.Column(
                    spacing=8,
                    controls=[
                        ft.Text("📅 تصفية وتصدير السجل", size=16, weight=ft.FontWeight.BOLD),
                        ft.Row(
                            spacing=6,
                            controls=[
                                search_name_field,
                                make_outlined_btn("✖", on_click=clear_name_search),
                            ],
                        ),
                        ft.Row(
                            spacing=6,
                            controls=[
                                from_date_field,
                                make_outlined_btn("📅", on_click=lambda e: open_date_picker(from_date_field, refresh_logs_list)),
                            ],
                        ),
                        ft.Row(
                            spacing=6,
                            controls=[
                                to_date_field,
                                make_outlined_btn("📅", on_click=lambda e: open_date_picker(to_date_field, refresh_logs_list)),
                            ],
                        ),
                        ft.Row(
                            wrap=True,
                            controls=[
                                make_btn("بحث", bgcolor="#1976D2", color="white", on_click=refresh_logs_list),
                                make_outlined_btn("اليوم", on_click=set_filter_today),
                                make_outlined_btn("الكل", on_click=set_filter_all),
                            ],
                        ),
                        ft.Row(
                            wrap=True,
                            spacing=6,
                            controls=[
                                make_btn(
                                    "📊 تصدير Excel",
                                    bgcolor="#2E7D32",
                                    color="white",
                                    on_click=lambda e: export_to_excel(e, send_directly_whatsapp=False),
                                ),
                                make_btn(
                                    "💬 تصدير وإرسال واتساب",
                                    bgcolor="#25D366",
                                    color="white",
                                    on_click=lambda e: export_to_excel(e, send_directly_whatsapp=True),
                                ),
                                make_outlined_btn("📋 نسخ السجل المعروض", on_click=copy_all_filtered),
                            ],
                        ),
                    ],
                ),
            ),
            summary_text,
            logs_list_col,
            ft.Container(height=16),
        ],
    )

    # -------------------- عناصر شاشة العروض (بسيطة ومباشرة) --------------------
    def format_num_for_field(val: float) -> str:
        if val == 0:
            return ""
        return f"{val:g}"

    def format_hours_choice(val: float) -> str:
        s = f"{val:g}"
        return s if s in OFFER_HOURS_CHOICES else "3"

    # العرض الأول: اسم العرض | أكثر من [عدد الساعات] | سعر الساعة [السعر]
    off1_name = ft.TextField(label="اسم العرض", value="عرض الساعات", expand=True, dense=True)
    off1_hours = make_dropdown("الساعات", "3", OFFER_HOURS_CHOICES, width=95)
    off1_price = ft.TextField(label="السعر", value="60", keyboard_type=ft.KeyboardType.NUMBER, width=95, dense=True)
    off1_switch = make_switch(False)

    # العرض الثاني: اسم العرض | باكج [عدد الساعات] | السعر الإجمالي [السعر]
    off2_name = ft.TextField(label="اسم العرض", value="باكج التوفير", expand=True, dense=True)
    off2_hours = make_dropdown("الساعات", "3", OFFER_HOURS_CHOICES, width=95)
    off2_price = ft.TextField(label="الإجمالي", value="180", keyboard_type=ft.KeyboardType.NUMBER, width=95, dense=True)
    off2_switch = make_switch(False)

    # العرض الثالث: اليومي + خانة السعر الثابت
    off3_name = ft.TextField(label="اسم العرض", value="اليومي", expand=True, dense=True)
    off3_price = ft.TextField(label="السعر الثابت", value="", hint_text="مثال: 350", keyboard_type=ft.KeyboardType.NUMBER, width=115, dense=True)
    off3_switch = make_switch(False)

    # العرض الرابع: الأسبوعي (6 أيام) + خانة السعر الثابت
    off4_name = ft.TextField(label="اسم العرض", value="الأسبوعي", expand=True, dense=True)
    off4_price = ft.TextField(label="سعر 6 أيام", value="", hint_text="المبلغ", keyboard_type=ft.KeyboardType.NUMBER, width=115, dense=True)
    off4_switch = make_switch(False)

    # العرض الخامس: الشهري (من يوم 1 إلى يوم 30 من نفس الشهر) + خانة السعر الثابت
    off5_name = ft.TextField(label="اسم العرض", value="الشهري", expand=True, dense=True)
    off5_price = ft.TextField(label="سعر الشهر", value="", hint_text="المبلغ", keyboard_type=ft.KeyboardType.NUMBER, width=115, dense=True)
    off5_switch = make_switch(False)

    def load_offers_into_ui(do_update: bool = True):
        omap = get_all_offers()

        o1 = omap.get("more_than", {})
        off1_name.value = o1.get("offer_name") or "عرض الساعات"
        off1_hours.value = format_hours_choice(o1.get("hours_val", 3.0))
        off1_price.value = format_num_for_field(o1.get("price_val", 60.0))
        off1_switch.value = bool(o1.get("is_active", 0))

        o2 = omap.get("package", {})
        off2_name.value = o2.get("offer_name") or "باكج التوفير"
        off2_hours.value = format_hours_choice(o2.get("hours_val", 3.0))
        off2_price.value = format_num_for_field(o2.get("price_val", 180.0))
        off2_switch.value = bool(o2.get("is_active", 0))

        o3 = omap.get("daily", {})
        off3_name.value = o3.get("offer_name") or "اليومي"
        off3_price.value = format_num_for_field(o3.get("price_val", 0.0))
        off3_switch.value = bool(o3.get("is_active", 0))

        o4 = omap.get("weekly", {})
        off4_name.value = o4.get("offer_name") or "الأسبوعي"
        off4_price.value = format_num_for_field(o4.get("price_val", 0.0))
        off4_switch.value = bool(o4.get("is_active", 0))

        o5 = omap.get("monthly", {})
        off5_name.value = o5.get("offer_name") or "الشهري"
        off5_price.value = format_num_for_field(o5.get("price_val", 0.0))
        off5_switch.value = bool(o5.get("is_active", 0))

        if do_update:
            page.update()

    def parse_offer_price(raw_val: str, label_name: str, is_enabled: bool) -> float:
        txt = (raw_val or "").strip()
        if not txt:
            if is_enabled:
                raise ValueError(f"يرجى إدخال السعر لـ ({label_name}) قبل تفعيله")
            return 0.0
        val = float(txt)
        if val < 0:
            raise ValueError(f"السعر لا يمكن أن يكون سالباً في ({label_name})")
        if is_enabled and val == 0:
            raise ValueError(f"يرجى إدخال سعر أكبر من صفر لـ ({label_name})")
        return val

    def save_all_offers_click(e=None):
        try:
            n1 = (off1_name.value or "").strip() or "عرض الساعات"
            h1 = float(off1_hours.value or "3")
            p1 = parse_offer_price(off1_price.value, n1, bool(off1_switch.value))

            n2 = (off2_name.value or "").strip() or "باكج التوفير"
            h2 = float(off2_hours.value or "3")
            p2 = parse_offer_price(off2_price.value, n2, bool(off2_switch.value))

            n3 = (off3_name.value or "").strip() or "اليومي"
            p3 = parse_offer_price(off3_price.value, n3, bool(off3_switch.value))

            n4 = (off4_name.value or "").strip() or "الأسبوعي"
            p4 = parse_offer_price(off4_price.value, n4, bool(off4_switch.value))

            n5 = (off5_name.value or "").strip() or "الشهري"
            p5 = parse_offer_price(off5_price.value, n5, bool(off5_switch.value))

            save_offer_row("more_than", n1, h1, p1, 1 if off1_switch.value else 0)
            save_offer_row("package", n2, h2, p2, 1 if off2_switch.value else 0)
            save_offer_row("daily", n3, 0.0, p3, 1 if off3_switch.value else 0)
            save_offer_row("weekly", n4, 6.0, p4, 1 if off4_switch.value else 0)
            save_offer_row("monthly", n5, 30.0, p5, 1 if off5_switch.value else 0)

            show_msg("تم حفظ إعدادات العروض وتفعيلها بنجاح ✅")
        except ValueError as err:
            show_msg(str(err), is_error=True)

    # ربط مفاتيح التفعيل/الإيقاف بالحفظ التلقائي المباشر
    off1_switch.on_change = save_all_offers_click
    off2_switch.on_change = save_all_offers_click
    off3_switch.on_change = save_all_offers_click
    off4_switch.on_change = save_all_offers_click
    off5_switch.on_change = save_all_offers_click

    def make_offer_card(title_badge: str, controls_list: list):
        return ft.Container(
            bgcolor="white",
            padding=12,
            border_radius=10,
            border=make_border(1, "#CFD8DC"),
            content=ft.Column(
                spacing=8,
                controls=[
                    ft.Text(title_badge, size=14, weight=ft.FontWeight.BOLD, color="#1565C0"),
                    *controls_list,
                ],
            ),
        )

    offers_view = ft.Column(
        visible=False,
        spacing=12,
        controls=[
            make_offer_card(
                "1️⃣ العرض الأول (خصم بعد عدد ساعات)",
                [
                    ft.Row(spacing=8, vertical_alignment=ft.CrossAxisAlignment.CENTER, controls=[off1_name, off1_switch]),
                    ft.Row(
                        spacing=6,
                        vertical_alignment=ft.CrossAxisAlignment.CENTER,
                        controls=[
                            ft.Text("أكثر من", size=13, weight=ft.FontWeight.W_600),
                            off1_hours,
                            ft.Text("سعر الساعة", size=13, weight=ft.FontWeight.W_600),
                            off1_price,
                        ],
                    ),
                ],
            ),
            make_offer_card(
                "2️⃣ العرض الثاني (باكج ساعات)",
                [
                    ft.Row(spacing=8, vertical_alignment=ft.CrossAxisAlignment.CENTER, controls=[off2_name, off2_switch]),
                    ft.Row(
                        spacing=6,
                        vertical_alignment=ft.CrossAxisAlignment.CENTER,
                        controls=[
                            ft.Text("باكج", size=13, weight=ft.FontWeight.W_600),
                            off2_hours,
                            ft.Text("السعر الإجمالي", size=13, weight=ft.FontWeight.W_600),
                            off2_price,
                        ],
                    ),
                ],
            ),
            make_offer_card(
                "3️⃣ العرض الثالث (اليومي - سعر ثابت)",
                [
                    ft.Row(
                        spacing=8,
                        vertical_alignment=ft.CrossAxisAlignment.CENTER,
                        controls=[off3_name, off3_price, off3_switch],
                    ),
                ],
            ),
            make_offer_card(
                "4️⃣ العرض الرابع (الأسبوعي - لمدة 6 أيام)",
                [
                    ft.Row(
                        spacing=8,
                        vertical_alignment=ft.CrossAxisAlignment.CENTER,
                        controls=[off4_name, off4_price, off4_switch],
                    ),
                ],
            ),
            make_offer_card(
                "5️⃣ العرض الخامس (الشهري - من يوم 1 إلى 30)",
                [
                    ft.Row(
                        spacing=8,
                        vertical_alignment=ft.CrossAxisAlignment.CENTER,
                        controls=[off5_name, off5_price, off5_switch],
                    ),
                ],
            ),
            make_btn(
                "💾 حفظ العروض",
                bgcolor="#2E7D32",
                color="white",
                width=260,
                on_click=save_all_offers_click,
            ),
            ft.Container(height=16),
        ],
    )

    # -------------------- شريط التنقل العلوي الثابت + منطقة التمرير السفلية --------------------
    scrollable_body = ft.Column(
        scroll=ft.ScrollMode.AUTO,
        expand=True,
        spacing=12,
        controls=[
            home_view,
            logs_view,
            offers_view,
        ],
    )

    def switch_tab(tab_name: str):
        home_view.visible = (tab_name == "home")
        logs_view.visible = (tab_name == "logs")
        offers_view.visible = (tab_name == "offers")

        btn_home.bgcolor = "#1976D2" if tab_name == "home" else "#E0E0E0"
        btn_home.color = "white" if tab_name == "home" else "black"

        btn_logs.bgcolor = "#1976D2" if tab_name == "logs" else "#E0E0E0"
        btn_logs.color = "white" if tab_name == "logs" else "black"

        btn_offers.bgcolor = "#1976D2" if tab_name == "offers" else "#E0E0E0"
        btn_offers.color = "white" if tab_name == "offers" else "black"

        if tab_name == "home":
            set_current_checkin_time(do_update=False)
            refresh_active_list()
        elif tab_name == "logs":
            refresh_logs_list()
        elif tab_name == "offers":
            load_offers_into_ui(do_update=False)

        if hasattr(scrollable_body, "scroll_to") and hasattr(page, "run_task"):
            async def _scroll_top():
                try:
                    res = scrollable_body.scroll_to(offset=0)
                    if inspect.isawaitable(res):
                        await res
                except Exception:
                    pass
            page.run_task(_scroll_top)

        page.update()

    btn_home = make_btn(
        "🏠 الرئيسية",
        bgcolor="#1976D2",
        color="white",
        expand=True,
        on_click=lambda e: switch_tab("home"),
    )
    btn_logs = make_btn(
        "📋 السجل",
        bgcolor="#E0E0E0",
        color="black",
        expand=True,
        on_click=lambda e: switch_tab("logs"),
    )
    btn_offers = make_btn(
        "🎁 العروض",
        bgcolor="#E0E0E0",
        color="black",
        expand=True,
        on_click=lambda e: switch_tab("offers"),
    )

    main_layout = ft.Container(
        expand=True,
        padding=make_padding(left=12, top=10, right=12, bottom=0),
        content=ft.Column(
            expand=True,
            spacing=10,
            controls=[
                app_header,
                ft.Row(spacing=6, controls=[btn_home, btn_logs, btn_offers]),
                scrollable_body,
            ],
        ),
    )

    safe_area_cls = getattr(ft, "SafeArea", None)
    if safe_area_cls:
        page.add(safe_area_cls(content=main_layout, expand=True))
    else:
        main_layout.padding = make_padding(left=12, top=36, right=12, bottom=0)
        page.add(main_layout)

    load_offers_into_ui(do_update=False)
    refresh_active_list()

    async def auto_refresh_timer():
        while True:
            await asyncio.sleep(30)
            try:
                if home_view.visible:
                    refresh_active_list()
            except Exception:
                break

    if hasattr(page, "run_task"):
        try:
            page.run_task(auto_refresh_timer)
        except Exception:
            pass


if __name__ == "__main__":
    if hasattr(ft, "run"):
        ft.run(main)
    else:
        ft.app(target=main)
