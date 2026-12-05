import os
import sqlite3
from datetime import datetime, date
import flet as ft
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

NURSERY_NAME = "حضانة بيت الخالة"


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


# ==================== قاعدة البيانات ====================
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
            date_str TEXT NOT NULL,
            check_in TEXT NOT NULL,
            hourly_rate REAL NOT NULL
        )
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS logs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            child_name TEXT NOT NULL,
            date_str TEXT NOT NULL,
            check_in TEXT NOT NULL,
            check_out TEXT NOT NULL,
            duration_minutes INTEGER NOT NULL,
            hourly_rate REAL NOT NULL,
            total_cost REAL NOT NULL
        )
    """)
    cur.execute("INSERT OR IGNORE INTO settings (key, value) VALUES ('default_rate', '50.0')")
    conn.commit()
    conn.close()


def get_default_rate() -> float:
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute("SELECT value FROM settings WHERE key = 'default_rate'")
    row = cur.fetchone()
    conn.close()
    return float(row[0]) if row else 50.0


def set_default_rate(rate: float):
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute("UPDATE settings SET value = ? WHERE key = 'default_rate'", (str(rate),))
    conn.commit()
    conn.close()


# ==================== دوال الوقت والحساب ====================
def get_now_12h_parts():
    now = datetime.now()
    return now.strftime("%I"), now.strftime("%M"), now.strftime("%p")


def split_12h_string(time_str: str):
    dt = datetime.strptime(time_str.strip(), "%I:%M %p")
    return dt.strftime("%I"), dt.strftime("%M"), dt.strftime("%p")


def calculate_duration_and_cost(date_str: str, check_in: str, check_out: str, hourly_rate: float):
    start_dt = datetime.strptime(f"{date_str} {check_in}", "%Y-%m-%d %I:%M %p")
    end_dt = datetime.strptime(f"{date_str} {check_out}", "%Y-%m-%d %I:%M %p")
    diff_seconds = (end_dt - start_dt).total_seconds()
    if diff_seconds <= 0:
        raise ValueError("وقت الخروج يجب أن يكون بعد وقت الدخول (تأكد من AM و PM)")
    minutes = int(diff_seconds // 60)
    total_cost = round((minutes / 60.0) * hourly_rate, 2)
    return minutes, total_cost


def format_duration_ar(minutes: int) -> str:
    hrs = minutes // 60
    mins = minutes % 60
    if hrs > 0 and mins > 0:
        return f"{hrs} ساعة و {mins} دقيقة"
    elif hrs > 0:
        return f"{hrs} ساعة"
    return f"{mins} دقيقة"


def save_workbook_safely(wb: Workbook, filename: str) -> str:
    candidate_dirs = [
        "/storage/emulated/0/Download",
        os.path.join(os.path.expanduser("~"), "Downloads"),
        os.getenv("FLET_APP_STORAGE_DATA") or "",
        os.path.expanduser("~"),
        os.getcwd(),
    ]
    for folder in candidate_dirs:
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


# ==================== أدوات توافق واجهة Flet ====================
def make_border(width: int, color: str):
    border_cls = getattr(ft, "Border", None) or getattr(ft, "border", None)
    if border_cls and hasattr(border_cls, "all"):
        return border_cls.all(width, color)
    return None


def make_option(val: str):
    opt_cls = getattr(ft, "DropdownOption", None)
    if opt_cls:
        return opt_cls(val)
    return ft.dropdown.Option(val)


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
    page.padding = 12
    page.scroll = ft.ScrollMode.AUTO

    HOURS = [f"{i:02d}" for i in range(1, 13)]
    MINUTES = [f"{i:02d}" for i in range(0, 60)]
    PERIODS = ["AM", "PM"]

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

    def copy_to_clipboard(text: str):
        copied = False
        try:
            if hasattr(ft, "Clipboard"):
                cb = ft.Clipboard()
                if hasattr(page, "services") and cb not in page.services:
                    page.services.append(cb)
                res = cb.set(text)
                if hasattr(res, "__await__"):
                    page.run_task(lambda: res)
                copied = True
            elif hasattr(page, "set_clipboard"):
                res = page.set_clipboard(text)
                if hasattr(res, "__await__"):
                    page.run_task(lambda: res)
                copied = True
        except Exception:
            copied = False

        if not copied:
            try:
                import tkinter as tk
                r = tk.Tk()
                r.withdraw()
                r.clipboard_clear()
                r.clipboard_append(text)
                r.update()
                r.destroy()
            except Exception:
                pass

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
        width=170,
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
    checkin_date_field = ft.TextField(
        label="التاريخ (YYYY-MM-DD)",
        value=date.today().strftime("%Y-%m-%d"),
        dense=True,
    )
    in_hour_dd = ft.Dropdown(
        label="ساعة",
        value=h_now,
        options=[make_option(h) for h in HOURS],
        width=85,
        dense=True,
    )
    in_min_dd = ft.Dropdown(
        label="دقيقة",
        value=m_now,
        options=[make_option(m) for m in MINUTES],
        width=85,
        dense=True,
    )
    in_period_dd = ft.Dropdown(
        label="AM/PM",
        value=p_now,
        options=[make_option(p) for p in PERIODS],
        width=95,
        dense=True,
    )

    def set_current_checkin_time(e=None, do_update: bool = True):
        h, m, p = get_now_12h_parts()
        checkin_date_field.value = date.today().strftime("%Y-%m-%d")
        in_hour_dd.value = h
        in_min_dd.value = m
        in_period_dd.value = p
        if do_update:
            page.update()

    active_list_col = ft.Column(spacing=8)

    def open_edit_active_dialog(active_id: int, child_name: str, date_str: str, check_in: str, hourly_rate: float):
        ih, im, ip = split_12h_string(check_in)

        edit_name = ft.TextField(label="اسم الطفل", value=child_name, dense=True)
        edit_date = ft.TextField(label="التاريخ (YYYY-MM-DD)", value=date_str, dense=True)
        edit_rate = ft.TextField(
            label="تكلفة الساعة لهذا الطفل",
            value=str(hourly_rate),
            keyboard_type=ft.KeyboardType.NUMBER,
            dense=True,
        )

        e_in_h = ft.Dropdown(label="ساعة", value=ih, options=[make_option(h) for h in HOURS], width=78, dense=True)
        e_in_m = ft.Dropdown(label="دقيقة", value=im, options=[make_option(m) for m in MINUTES], width=78, dense=True)
        e_in_p = ft.Dropdown(label="AM/PM", value=ip, options=[make_option(p) for p in PERIODS], width=88, dense=True)

        def set_edit_now(e):
            nh, nm, np = get_now_12h_parts()
            edit_date.value = date.today().strftime("%Y-%m-%d")
            e_in_h.value = nh
            e_in_m.value = nm
            e_in_p.value = np
            page.update()

        def save_active_edit(e):
            new_name = (edit_name.value or "").strip()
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
                SET child_name = ?, date_str = ?, check_in = ?, hourly_rate = ?
                WHERE id = ?
            """, (new_name, new_date, new_in, new_rate, active_id))
            conn.commit()
            conn.close()

            close_dialog(edit_dlg)
            refresh_active_list()
            show_msg(f"تم تعديل بيانات ({new_name}) بنجاح")

        edit_dlg = ft.AlertDialog(
            title=ft.Text("✏️ تعديل وقت الدخول والسعر", weight=ft.FontWeight.BOLD),
            content=ft.Column(
                tight=True,
                scroll=ft.ScrollMode.AUTO,
                controls=[
                    edit_name,
                    edit_date,
                    ft.Text("وقت الدخول:", weight=ft.FontWeight.W_600),
                    ft.Row(
                        [e_in_h, e_in_m, e_in_p, make_outlined_btn("🕒 الآن", on_click=set_edit_now)],
                        wrap=True,
                    ),
                    edit_rate,
                ],
            ),
            actions=[
                make_text_btn("إلغاء", on_click=lambda e: close_dialog(edit_dlg)),
                make_btn("حفظ التعديل", bgcolor="#2E7D32", color="white", on_click=save_active_edit),
            ],
        )
        open_dialog(edit_dlg)

    def delete_active_child(active_id: int, child_name: str):
        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute("DELETE FROM active_children WHERE id = ?", (active_id,))
        conn.commit()
        conn.close()
        refresh_active_list()
        show_msg(f"تم حذف ({child_name}) من المتواجدين")

    def open_checkout_dialog(active_id: int, child_name: str, date_str: str, check_in: str, hourly_rate: float):
        ch_h, ch_m, ch_p = get_now_12h_parts()
        out_h_dd = ft.Dropdown(label="ساعة", value=ch_h, options=[make_option(h) for h in HOURS], width=80, dense=True)
        out_m_dd = ft.Dropdown(label="دقيقة", value=ch_m, options=[make_option(m) for m in MINUTES], width=80, dense=True)
        out_p_dd = ft.Dropdown(label="AM/PM", value=ch_p, options=[make_option(p) for p in PERIODS], width=90, dense=True)

        def set_checkout_now(e):
            nh, nm, np = get_now_12h_parts()
            out_h_dd.value = nh
            out_m_dd.value = nm
            out_p_dd.value = np
            page.update()

        def confirm_checkout(e):
            check_out_str = f"{out_h_dd.value}:{out_m_dd.value} {out_p_dd.value}"
            try:
                mins, total_cost = calculate_duration_and_cost(date_str, check_in, check_out_str, hourly_rate)
            except ValueError as err:
                show_msg(str(err), is_error=True)
                return

            conn = sqlite3.connect(DB_NAME)
            cur = conn.cursor()
            cur.execute("""
                INSERT INTO logs (child_name, date_str, check_in, check_out, duration_minutes, hourly_rate, total_cost)
                VALUES (?, ?, ?, ?, ?, ?, ?)
            """, (child_name, date_str, check_in, check_out_str, mins, hourly_rate, total_cost))
            cur.execute("DELETE FROM active_children WHERE id = ?", (active_id,))
            conn.commit()
            conn.close()

            close_dialog(dlg)
            refresh_active_list()
            show_msg(f"تم تسجيل خروج {child_name} | التكلفة: {total_cost}")

        dlg = ft.AlertDialog(
            title=ft.Text(f"تسجيل خروج: {child_name}", weight=ft.FontWeight.BOLD),
            content=ft.Column(
                tight=True,
                controls=[
                    ft.Text(f"التاريخ: {date_str} | الدخول: {check_in}"),
                    ft.Text(f"تكلفة الساعة: {hourly_rate}", color="#1976D2", weight=ft.FontWeight.W_600),
                    ft.Text("وقت الخروج (الافتراضي الوقت الحالي):", weight=ft.FontWeight.W_600),
                    ft.Row(
                        [out_h_dd, out_m_dd, out_p_dd, make_outlined_btn("🕒 الآن", on_click=set_checkout_now)],
                        wrap=True,
                    ),
                ],
            ),
            actions=[
                make_text_btn("إلغاء", on_click=lambda e: close_dialog(dlg)),
                make_btn("تأكيد الخروج", bgcolor="#1976D2", color="white", on_click=confirm_checkout),
            ],
        )
        open_dialog(dlg)

    def refresh_active_list():
        active_list_col.controls.clear()
        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute("SELECT id, child_name, date_str, check_in, hourly_rate FROM active_children ORDER BY id DESC")
        rows = cur.fetchall()
        conn.close()

        if not rows:
            active_list_col.controls.append(
                ft.Text("لا يوجد أطفال متواجدون حالياً.", color="#757575", italic=True)
            )
        else:
            for row in rows:
                aid, name, d_str, c_in, rate = row
                card = ft.Container(
                    bgcolor="white",
                    padding=12,
                    border_radius=10,
                    border=make_border(1, "#E0E0E0"),
                    content=ft.Column(
                        spacing=6,
                        controls=[
                            ft.Row(
                                alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
                                controls=[
                                    ft.Text(f"👶 {name}", size=16, weight=ft.FontWeight.BOLD),
                                    ft.Text(f"📅 {d_str}", size=13, color="#546E7A"),
                                ],
                            ),
                            ft.Row(
                                alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
                                controls=[
                                    ft.Text(f"🕒 دخول: {c_in}", size=13, color="#424242"),
                                    ft.Text(f"💰 تكلفة الساعة: {rate}", size=13, color="#1976D2", weight=ft.FontWeight.W_600),
                                ],
                            ),
                            ft.Divider(height=1),
                            ft.Row(
                                wrap=True,
                                controls=[
                                    make_btn(
                                        "تسجيل خروج",
                                        bgcolor="#E65100",
                                        color="white",
                                        on_click=lambda e, i=aid, n=name, d=d_str, ci=c_in, r=rate: open_checkout_dialog(i, n, d, ci, r),
                                    ),
                                    make_outlined_btn(
                                        "✏️ تعديل الوقت والسعر",
                                        on_click=lambda e, i=aid, n=name, d=d_str, ci=c_in, r=rate: open_edit_active_dialog(i, n, d, ci, r),
                                    ),
                                    make_text_btn(
                                        "🗑️ حذف",
                                        on_click=lambda e, i=aid, n=name: delete_active_child(i, n),
                                    ),
                                ],
                            ),
                        ],
                    ),
                )
                active_list_col.controls.append(card)
        page.update()

    def add_checkin_click(e):
        name = (child_name_field.value or "").strip()
        d_str = (checkin_date_field.value or "").strip()
        if not name:
            show_msg("يرجى إدخال اسم الطفل", is_error=True)
            return
        try:
            datetime.strptime(d_str, "%Y-%m-%d")
        except ValueError:
            show_msg("صيغة التاريخ غير صحيحة (يجب أن تكون YYYY-MM-DD)", is_error=True)
            return

        check_in_str = f"{in_hour_dd.value}:{in_min_dd.value} {in_period_dd.value}"
        rate = get_default_rate()

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute(
            "INSERT INTO active_children (child_name, date_str, check_in, hourly_rate) VALUES (?, ?, ?, ?)",
            (name, d_str, check_in_str, rate),
        )
        conn.commit()
        conn.close()

        child_name_field.value = ""
        set_current_checkin_time(do_update=False)
        refresh_active_list()
        show_msg(f"تم تسجيل دخول {name} الساعة {check_in_str}")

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
                            controls=[
                                rate_field,
                                make_btn("حفظ السعر", bgcolor="#2E7D32", color="white", on_click=save_rate_click),
                            ]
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
                        checkin_date_field,
                        ft.Row(
                            wrap=True,
                            vertical_alignment=ft.CrossAxisAlignment.CENTER,
                            controls=[
                                in_hour_dd,
                                in_min_dd,
                                in_period_dd,
                                make_outlined_btn("🕒 الآن", on_click=set_current_checkin_time),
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
            ft.Text("👶 الأطفال المتواجدون حالياً", size=16, weight=ft.FontWeight.BOLD),
            active_list_col,
        ],
    )

    # -------------------- عناصر شاشة السجل --------------------
    from_date_field = ft.TextField(
        label="من تاريخ",
        value=date.today().replace(day=1).strftime("%Y-%m-%d"),
        width=145,
        dense=True,
    )
    to_date_field = ft.TextField(
        label="إلى تاريخ",
        value=date.today().strftime("%Y-%m-%d"),
        width=145,
        dense=True,
    )
    summary_text = ft.Text("", weight=ft.FontWeight.BOLD, color="#1565C0")
    logs_list_col = ft.Column(spacing=10)

    def fetch_filtered_logs():
        f_date = (from_date_field.value or "").strip()
        t_date = (to_date_field.value or "").strip()
        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        if f_date and t_date:
            cur.execute("""
                SELECT id, child_name, date_str, check_in, check_out, duration_minutes, hourly_rate, total_cost
                FROM logs
                WHERE date_str BETWEEN ? AND ?
                ORDER BY date_str DESC, id DESC
            """, (f_date, t_date))
        else:
            cur.execute("""
                SELECT id, child_name, date_str, check_in, check_out, duration_minutes, hourly_rate, total_cost
                FROM logs
                ORDER BY date_str DESC, id DESC
            """)
        rows = cur.fetchall()
        conn.close()
        return rows

    def open_edit_log_dialog(rec):
        rec_id, name, d_str, c_in, c_out, mins, rate, cost = rec
        ih, im, ip = split_12h_string(c_in)
        oh, om, op = split_12h_string(c_out)

        edit_name = ft.TextField(label="اسم الطفل", value=name, dense=True)
        edit_date = ft.TextField(label="التاريخ (YYYY-MM-DD)", value=d_str, dense=True)
        edit_rate = ft.TextField(label="تكلفة الساعة لهذا الطفل", value=str(rate), keyboard_type=ft.KeyboardType.NUMBER, dense=True)

        e_in_h = ft.Dropdown(label="ساعة", value=ih, options=[make_option(h) for h in HOURS], width=78, dense=True)
        e_in_m = ft.Dropdown(label="دقيقة", value=im, options=[make_option(m) for m in MINUTES], width=78, dense=True)
        e_in_p = ft.Dropdown(label="AM/PM", value=ip, options=[make_option(p) for p in PERIODS], width=88, dense=True)

        e_out_h = ft.Dropdown(label="ساعة", value=oh, options=[make_option(h) for h in HOURS], width=78, dense=True)
        e_out_m = ft.Dropdown(label="دقيقة", value=om, options=[make_option(m) for m in MINUTES], width=78, dense=True)
        e_out_p = ft.Dropdown(label="AM/PM", value=op, options=[make_option(p) for p in PERIODS], width=88, dense=True)

        def save_edit(e):
            new_name = (edit_name.value or "").strip()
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
                new_out = f"{e_out_h.value}:{e_out_m.value} {e_out_p.value}"
                new_mins, new_cost = calculate_duration_and_cost(new_date, new_in, new_out, new_rate)
            except ValueError as err:
                show_msg(f"خطأ في البيانات: {err}", is_error=True)
                return

            conn = sqlite3.connect(DB_NAME)
            cur = conn.cursor()
            cur.execute("""
                UPDATE logs
                SET child_name = ?, date_str = ?, check_in = ?, check_out = ?,
                    duration_minutes = ?, hourly_rate = ?, total_cost = ?
                WHERE id = ?
            """, (new_name, new_date, new_in, new_out, new_mins, new_rate, new_cost, rec_id))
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
                controls=[
                    edit_name,
                    edit_date,
                    ft.Text("وقت الدخول:", weight=ft.FontWeight.W_600),
                    ft.Row([e_in_h, e_in_m, e_in_p], wrap=True),
                    ft.Text("وقت الخروج:", weight=ft.FontWeight.W_600),
                    ft.Row([e_out_h, e_out_m, e_out_p], wrap=True),
                    edit_rate,
                ],
            ),
            actions=[
                make_text_btn("إلغاء", on_click=lambda e: close_dialog(edit_dlg)),
                make_btn("حفظ التعديل", bgcolor="#2E7D32", color="white", on_click=save_edit),
            ],
        )
        open_dialog(edit_dlg)

    def delete_log_record(rec_id: int):
        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute("DELETE FROM logs WHERE id = ?", (rec_id,))
        conn.commit()
        conn.close()
        refresh_logs_list()
        show_msg("تم حذف السجل")

    def copy_single_record(rec):
        _, name, d_str, c_in, c_out, mins, rate, cost = rec
        text = "\n".join([
            f"🏡 {NURSERY_NAME}",
            f"الطفل: {name}",
            f"التاريخ: {d_str}",
            f"الدخول: {c_in} | الخروج: {c_out}",
            f"المدة: {format_duration_ar(mins)}",
            f"تكلفة الساعة: {rate}",
            f"التكلفة الإجمالية: {cost}",
        ])
        copy_to_clipboard(text)
        show_msg(f"تم نسخ سجل ({name}) إلى الحافظة")

    def copy_all_filtered(e):
        rows = fetch_filtered_logs()
        if not rows:
            show_msg("لا توجد سجلات لنسخها في هذه الفترة", is_error=True)
            return
        lines = [f"📊 سجل {NURSERY_NAME} ({from_date_field.value} إلى {to_date_field.value}):", ""]
        grand_total = 0.0
        for r in rows:
            _, name, d_str, c_in, c_out, mins, rate, cost = r
            grand_total += cost
            lines.append(
                f"- {name} | {d_str} | دخول: {c_in} - خروج: {c_out} | "
                f"سعر الساعة: {rate} | الإجمالي: {cost}"
            )
        lines.append("")
        lines.append(f"💰 الإجمالي الكلي للفترة: {round(grand_total, 2)}")
        copy_to_clipboard("\n".join(lines))
        show_msg("تم نسخ جميع السجلات المعروضة إلى الحافظة")

    def export_to_excel(e):
        rows = fetch_filtered_logs()
        if not rows:
            show_msg("لا توجد سجلات لتصديرها في المدة المحددة", is_error=True)
            return

        wb = Workbook()
        ws = wb.active
        ws.title = "سجل حضانة بيت الخالة"
        ws.views.sheetView[0].rightToLeft = True

        ws.merge_cells("A1:H1")
        title_cell = ws.cell(row=1, column=1, value=f"سجل {NURSERY_NAME}")
        title_cell.font = Font(bold=True, size=14, color="1565C0")
        title_cell.alignment = Alignment(horizontal="center")

        headers = ["م", "اسم الطفل", "التاريخ", "ساعة الدخول", "ساعة الخروج", "المدة", "تكلفة الساعة", "التكلفة الإجمالية"]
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
            _, name, d_str, c_in, c_out, mins, rate, cost = r
            total_sum += cost
            ws.append([idx, name, d_str, c_in, c_out, format_duration_ar(mins), rate, cost])

        sum_row_idx = len(rows) + 3
        ws.cell(row=sum_row_idx, column=7, value="الإجمالي الكلي:").font = Font(bold=True)
        ws.cell(row=sum_row_idx, column=8, value=round(total_sum, 2)).font = Font(bold=True)

        f_str = (from_date_field.value or "all").strip()
        t_str = (to_date_field.value or "all").strip()
        filename = f"beit_alkhala_log_{f_str}_to_{t_str}.xlsx"
        filepath = save_workbook_safely(wb, filename)
        show_msg(f"تم التصدير إلى Excel بنجاح: {filepath}")

    def set_filter_today(e):
        today_s = date.today().strftime("%Y-%m-%d")
        from_date_field.value = today_s
        to_date_field.value = today_s
        refresh_logs_list()

    def set_filter_all(e):
        from_date_field.value = ""
        to_date_field.value = ""
        refresh_logs_list()

    def refresh_logs_list(e=None):
        logs_list_col.controls.clear()
        rows = fetch_filtered_logs()
        total_revenue = sum(r[7] for r in rows)
        summary_text.value = f"عدد السجلات: {len(rows)}  |  الإجمالي: {round(total_revenue, 2)}"

        if not rows:
            logs_list_col.controls.append(ft.Text("لا توجد سجلات في هذه المدة.", color="#757575", italic=True))
        else:
            for r in rows:
                rec_id, name, d_str, c_in, c_out, mins, rate, cost = r
                card = ft.Container(
                    bgcolor="white",
                    padding=12,
                    border_radius=10,
                    border=make_border(1, "#CFD8DC"),
                    content=ft.Column(
                        spacing=6,
                        controls=[
                            ft.Row(
                                alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
                                controls=[
                                    ft.Text(f"👶 {name}", size=16, weight=ft.FontWeight.BOLD),
                                    ft.Text(f"📅 {d_str}", size=13, color="#546E7A"),
                                ],
                            ),
                            ft.Text(f"🕒 دخول: {c_in}   ⬅️   خروج: {c_out}", size=14),
                            ft.Text(f"⏱️ المدة: {format_duration_ar(mins)}", size=13, color="#37474F"),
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
                                controls=[
                                    make_outlined_btn("✏️ تعديل", on_click=lambda e, rec=r: open_edit_log_dialog(rec)),
                                    make_outlined_btn("📋 نسخ", on_click=lambda e, rec=r: copy_single_record(rec)),
                                    make_text_btn("🗑️ حذف", on_click=lambda e, i=rec_id: delete_log_record(i)),
                                ],
                            ),
                        ],
                    ),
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
                        ft.Row([from_date_field, to_date_field], wrap=True),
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
                            controls=[
                                make_btn("📊 تصدير Excel", bgcolor="#2E7D32", color="white", on_click=export_to_excel),
                                make_outlined_btn("📋 نسخ السجل المعروض", on_click=copy_all_filtered),
                            ],
                        ),
                    ],
                ),
            ),
            summary_text,
            logs_list_col,
        ],
    )

    # -------------------- شريط التنقل العلوي --------------------
    def switch_tab(tab_name: str):
        if tab_name == "home":
            home_view.visible = True
            logs_view.visible = False
            btn_home.bgcolor = "#1976D2"
            btn_home.color = "white"
            btn_logs.bgcolor = "#E0E0E0"
            btn_logs.color = "black"
            set_current_checkin_time(do_update=False)
            refresh_active_list()
        else:
            home_view.visible = False
            logs_view.visible = True
            btn_logs.bgcolor = "#1976D2"
            btn_logs.color = "white"
            btn_home.bgcolor = "#E0E0E0"
            btn_home.color = "black"
            refresh_logs_list()
        page.update()

    btn_home = make_btn(
        "🏠 الشاشة الرئيسية",
        bgcolor="#1976D2",
        color="white",
        expand=True,
        on_click=lambda e: switch_tab("home"),
    )
    btn_logs = make_btn(
        "📋 شاشة السجل",
        bgcolor="#E0E0E0",
        color="black",
        expand=True,
        on_click=lambda e: switch_tab("logs"),
    )

    page.add(
        app_header,
        ft.Row([btn_home, btn_logs]),
        home_view,
        logs_view,
    )

    refresh_active_list()


if __name__ == "__main__":
    if hasattr(ft, "run"):
        ft.run(main)
    else:
        ft.app(target=main)
