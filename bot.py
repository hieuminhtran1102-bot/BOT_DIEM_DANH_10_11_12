
import os
import json
import asyncio
from datetime import datetime, timedelta, time
from zoneinfo import ZoneInfo
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from telegram import Update, ReplyKeyboardMarkup
from telegram.ext import (
    Application, CommandHandler, MessageHandler, ContextTypes, filters
)
from dotenv import load_dotenv


load_dotenv()

VN_TZ = ZoneInfo("Asia/Ho_Chi_Minh")
BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
DATA_DIR.mkdir(exist_ok=True)

TOKEN = os.getenv("BOT_TOKEN", "").strip()
ADMIN_IDS = {
    int(x.strip()) for x in os.getenv("ADMIN_IDS", "").split(",")
    if x.strip().isdigit()
}

EMPLOYEES_FILE = DATA_DIR / "employees.json"
STATE_FILE = DATA_DIR / "state.json"
ATTENDANCE_FILE = DATA_DIR / "attendance.json"
ACTIVITY_FILE = DATA_DIR / "activities.json"

SHIFT_DEFS = {
    "🕘 CA 10H00": {"name": "Ca 10H00", "start": time(10, 0), "end": time(20, 0)},
    "🕙 CA 11H00": {"name": "Ca 11H00", "start": time(11, 0), "end": time(21, 0)},
    "🕚 CA 12H00": {"name": "Ca 12H00", "start": time(12, 0), "end": time(22, 0)},
}

ACTIVITY_LIMITS = {
    "🍚 ĂN CƠM": {"name": "Ăn cơm", "minutes": 20, "max": 2},
    "🚻 WC NHẸ": {"name": "WC nhẹ", "minutes": 5, "max": 3},
    "🚽 WC NẶNG": {"name": "WC nặng", "minutes": 10, "max": 2},
}

MAIN_MENU = [
    ["🕘 CA 10H00", "🕙 CA 11H00"],
    ["🕚 CA 12H00", "🏁 KẾT THÚC CA"],
    ["🍚 ĂN CƠM", "🚻 WC NHẸ"],
    ["🚽 WC NẶNG", "✅ QUAY LẠI"],
    ["📊 XUẤT EXCEL HÔM NAY"],
    ["📊 XUẤT EXCEL HÔM QUA"],
]

def load_json(path, default):
    if not path.exists():
        save_json(path, default)
        return default
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return default

def save_json(path, data):
    path.write_text(
        json.dumps(data, ensure_ascii=False, indent=2),
        encoding="utf-8"
    )

def load_employees():
    return load_json(EMPLOYEES_FILE, {})

def user_name(user):
    employees = load_employees()
    uid = str(user.id)
    if uid in employees:
        return employees[uid]["name"]
    full = " ".join(x for x in [user.first_name, user.last_name] if x).strip()
    return full or user.username or str(user.id)

def username(user):
    return f"@{user.username}" if user.username else ""

def now():
    return datetime.now(VN_TZ)

def today_str():
    return now().strftime("%Y-%m-%d")

def fmt_dt(dt):
    return dt.strftime("%Y-%m-%d %H:%M:%S")

def fmt_duration(seconds):
    seconds = max(0, int(seconds))
    h, rem = divmod(seconds, 3600)
    m, s = divmod(rem, 60)
    parts = []
    if h:
        parts.append(f"{h} giờ")
    if m or h:
        parts.append(f"{m} phút")
    parts.append(f"{s} giây")
    return " ".join(parts)

def shift_end_datetime(date_value, shift):
    d = datetime.strptime(date_value, "%Y-%m-%d").date()
    return datetime.combine(d, shift["end"])

def shift_start_datetime(date_value, shift):
    d = datetime.strptime(date_value, "%Y-%m-%d").date()
    return datetime.combine(d, shift["start"])

def result_for_shift(started_at, ended_at, shift):
    """So sánh giờ thực tế với giờ quy định của ca."""
    planned_start = shift_start_datetime(started_at.strftime("%Y-%m-%d"), shift)
    planned_end = shift_end_datetime(started_at.strftime("%Y-%m-%d"), shift)

    late_seconds = max(0, int((started_at - planned_start).total_seconds()))
    early_seconds = max(0, int((planned_end - ended_at).total_seconds()))
    overtime_seconds = max(0, int((ended_at - planned_end).total_seconds()))

    # Nếu vừa đi trễ vừa về sớm, ưu tiên hiển thị cả hai.
    if late_seconds and early_seconds:
        return (
            f"Đi trễ {fmt_duration(late_seconds)} | "
            f"Về sớm {fmt_duration(early_seconds)}"
        )
    if late_seconds:
        return f"Đi trễ {fmt_duration(late_seconds)}"
    if early_seconds:
        return f"Về sớm {fmt_duration(early_seconds)}"
    if overtime_seconds:
        return f"Quá giờ {fmt_duration(overtime_seconds)}"
    return "Đúng giờ"


def ensure_state():
    return load_json(STATE_FILE, {"active_shifts": {}, "active_activities": {}})

def save_state(state):
    save_json(STATE_FILE, state)

def get_active_shift(state, uid):
    return state["active_shifts"].get(str(uid))

def get_active_activity(state, uid):
    return state["active_activities"].get(str(uid))

def clear_active_activity(state, uid):
    state["active_activities"].pop(str(uid), None)
    save_state(state)

def append_json(path, row):
    data = load_json(path, [])
    data.append(row)
    save_json(path, data)

def admin_only(update):
    return update.effective_user and update.effective_user.id in ADMIN_IDS

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = (
        "👋 Chào mừng bạn đến BOT ĐIỂM DANH.\n\n"
        "Hãy chọn ca làm việc trước khi sử dụng các chức năng.\n\n"
        "🕘 Ca 10H00 → 20H00\n"
        "🕙 Ca 11H00 → 21H00\n"
        "🕚 Ca 12H00 → 22H00\n\n"
        "🍚 Ăn cơm: 20 phút × 2 lần\n"
        "🚻 WC nhẹ: 5 phút × 3 lần\n"
        "🚽 WC nặng: 10 phút × 2 lần"
    )
    await update.message.reply_text(
        text,
        reply_markup=ReplyKeyboardMarkup(MAIN_MENU, resize_keyboard=True)
    )

async def help_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "Các nút chính:\n"
        "🕘 Ca 10H00 → 20H00\n"
        "🕙 Ca 11H00 → 21H00\n"
        "🕚 Ca 12H00 → 22H00\n"
        "🏁 Kết thúc ca\n"
        "🍚 Ăn cơm: 20 phút/lần, tối đa 2 lần\n"
        "🚻 WC nhẹ: 5 phút/lần, tối đa 3 lần\n"
        "🚽 WC nặng: 10 phút/lần, tối đa 2 lần\n\n"
        "Admin:\n"
        "/them ID Tên nhân viên\n"
        "/xoa ID\n"
        "/danhsach"
    )

async def add_employee(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not admin_only(update):
        return
    if len(context.args) < 2:
        await update.message.reply_text("Cú pháp: /them TELEGRAM_ID Tên nhân viên")
        return
    uid = context.args[0]
    name = " ".join(context.args[1:]).strip()
    if not uid.isdigit():
        await update.message.reply_text("Telegram ID phải là số.")
        return
    employees = load_employees()
    employees[uid] = {"name": name}
    save_json(EMPLOYEES_FILE, employees)
    await update.message.reply_text(f"✅ Đã thêm nhân viên: {name}\nTelegram ID: {uid}")

async def remove_employee(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not admin_only(update):
        return
    if len(context.args) != 1:
        await update.message.reply_text("Cú pháp: /xoa TELEGRAM_ID")
        return
    uid = context.args[0]
    employees = load_employees()
    if uid not in employees:
        await update.message.reply_text("❌ Không tìm thấy nhân viên.")
        return
    name = employees[uid]["name"]
    del employees[uid]
    save_json(EMPLOYEES_FILE, employees)
    await update.message.reply_text(f"✅ Đã xóa: {name}")

async def list_employees(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not admin_only(update):
        return
    employees = load_employees()
    if not employees:
        await update.message.reply_text("Danh sách nhân viên đang trống.")
        return
    lines = ["👥 DANH SÁCH NHÂN VIÊN"]
    for uid, info in employees.items():
        lines.append(f"- {info['name']} | {uid}")
    await update.message.reply_text("\n".join(lines))

async def start_shift(update: Update, shift_key: str):
    user = update.effective_user
    uid = str(user.id)
    state = ensure_state()

    if get_active_shift(state, uid):
        await update.message.reply_text("⚠️ Bạn đang có một ca chưa kết thúc.")
        return

    shift = SHIFT_DEFS[shift_key]
    started = now()
    date_value = started.strftime("%Y-%m-%d")

    state["active_shifts"][uid] = {
        "date": date_value,
        "shift": shift["name"],
        "start": fmt_dt(started),
        "shift_key": shift_key,
    }
    save_state(state)

    planned = shift_start_datetime(date_value, shift)
    planned_end = shift_end_datetime(date_value, shift)
    late_seconds = max(0, int((started - planned).total_seconds()))
    status = f"⚠️ Đi trễ {fmt_duration(late_seconds)}" if late_seconds else "✅ Đúng giờ"

    await update.message.reply_text(
        "🟣 ĐIỂM DANH – ONLINE\n\n"
        "🟢 ĐÃ BẮT ĐẦU CA\n\n"
        f"👤 Nhân viên: {user_name(user)}\n"
        f"💳 Tài khoản: {username(user) or 'Không có username'}\n"
        f"🕐 Bắt đầu: {fmt_dt(started)}\n"
        f"⏰ Giờ quy định: {planned.strftime('%H:%M:%S')} – {planned_end.strftime('%H:%M:%S')}\n"
        f"📌 Kết quả: {status}"
    )


def parse_duration_seconds(value):
    """Chuyển chuỗi '2 giờ 3 phút 4 giây' về số giây."""
    import re
    if not value:
        return 0
    h = int(re.search(r"(\d+)\s*giờ", value).group(1)) if re.search(r"(\d+)\s*giờ", value) else 0
    m = int(re.search(r"(\d+)\s*phút", value).group(1)) if re.search(r"(\d+)\s*phút", value) else 0
    s = int(re.search(r"(\d+)\s*giây", value).group(1)) if re.search(r"(\d+)\s*giây", value) else 0
    return h * 3600 + m * 60 + s

async def end_shift(update: Update):
    user = update.effective_user
    uid = str(user.id)
    state = ensure_state()
    active = get_active_shift(state, uid)

    if not active:
        await update.message.reply_text("⚠️ Bạn chưa bắt đầu ca.")
        return

    if get_active_activity(state, uid):
        await update.message.reply_text(
            "⚠️ Bạn đang trong một hoạt động. Hãy bấm ✅ QUAY LẠI trước."
        )
        return

    ended = now()
    shift = next(v for v in SHIFT_DEFS.values() if v["name"] == active["shift"])
    started = datetime.strptime(active["start"], "%Y-%m-%d %H:%M:%S")
    result = result_for_shift(started, ended, shift)

    append_json(ATTENDANCE_FILE, {
        "Ngày": active["date"],
        "Ca": active["shift"],
        "Tên nhân viên": user_name(user),
        "Username": username(user),
        "Telegram ID": user.id,
        "Bắt đầu ca": active["start"],
        "Kết thúc ca": fmt_dt(ended),
        "Kết quả": result,
    })

    activities = [
        x for x in load_json(ACTIVITY_FILE, [])
        if x.get("Telegram ID") == user.id
        and x.get("Ngày") == active["date"]
        and x.get("Ca") == active["shift"]
    ]
    total_activity_seconds = 0
    activity_counts = {}
    for item in activities:
        total_activity_seconds += parse_duration_seconds(item.get("Thời gian sử dụng", ""))
        name = item.get("Hoạt động", "")
        activity_counts[name] = activity_counts.get(name, 0) + 1

    state["active_shifts"].pop(uid, None)
    save_state(state)

    planned_end = shift_end_datetime(active["date"], shift)

    summary = []
    for name in ["Ăn cơm", "WC nhẹ", "WC nặng"]:
        summary.append(f"• {name}: {activity_counts.get(name, 0)} lần")

    await update.message.reply_text(
        "🟣 ĐIỂM DANH – ONLINE\n\n"
        "🏁 ĐÃ KẾT THÚC CA\n\n"
        f"👤 Nhân viên: {user_name(user)}\n"
        f"💳 Tài khoản: {username(user) or 'Không có username'}\n"
        f"🕐 Bắt đầu ca: {active['start']}\n"
        f"🕘 Kết thúc ca: {fmt_dt(ended)}\n"
        f"⏰ Giờ quy định kết thúc: {planned_end.strftime('%H:%M:%S')}\n"
        f"📌 Kết quả: {result}\n\n"
        "📊 THỐNG KÊ TRONG CA\n"
        + "\n".join(summary)
        + f"\n⏱️ Tổng thời gian hoạt động: {fmt_duration(total_activity_seconds)}"
    )


async def activity_start(update: Update, context: ContextTypes.DEFAULT_TYPE, activity_key: str):
    user = update.effective_user
    uid = str(user.id)
    state = ensure_state()
    shift = get_active_shift(state, uid)

    if not shift:
        await update.message.reply_text("⚠️ Bạn cần vào ca trước.")
        return

    if get_active_activity(state, uid):
        await update.message.reply_text(
            "⚠️ Bạn đang có một hoạt động chưa kết thúc. Hãy bấm ✅ QUAY LẠI."
        )
        return

    config = ACTIVITY_LIMITS[activity_key]
    activities = load_json(ACTIVITY_FILE, [])
    date_value = shift["date"]

    count = sum(
        1 for x in activities
        if x.get("Telegram ID") == user.id
        and x.get("Ngày") == date_value
        and x.get("Ca") == shift["shift"]
        and x.get("Hoạt động") == config["name"]
    )

    if count >= config["max"]:
        await update.message.reply_text(
            f"❌ {config['name']} đã đủ {config['max']} lần trong ca."
        )
        return

    started = now()
    state["active_activities"][uid] = {
        "date": date_value,
        "shift": shift["shift"],
        "activity_key": activity_key,
        "activity": config["name"],
        "start": fmt_dt(started),
        "limit_seconds": config["minutes"] * 60,
        "count": count + 1,
    }
    save_state(state)

    await update.message.reply_text(
        "🟣 ĐIỂM DANH – ONLINE\n\n"
        f"🍚 {config['name']}\n\n"
        f"👤 Nhân viên: {user_name(user)}\n"
        f"💳 Tài khoản: {username(user) or 'Không có username'}\n"
        f"🕐 Thời gian bắt đầu: {fmt_dt(started)}\n"
        f"⏰ Quy định: {config['minutes']} phút\n"
        f"🔢 Đã sử dụng: {count + 1}/{config['max']} lần\n\n"
        "👉 Khi quay lại, bấm ✅ QUAY LẠI."
    )

    context.application.create_task(
        activity_reminder(
            update.effective_chat.id,
            user.id,
            config["minutes"] * 60
        )
    )


async def activity_end(update: Update, uid: int, state):
    active = get_active_activity(state, uid)
    if not active:
        return False

    user = update.effective_user
    ended = now()
    started = datetime.strptime(active["start"], "%Y-%m-%d %H:%M:%S")
    seconds = max(0, int((ended - started).total_seconds()))
    limit = int(active["limit_seconds"])

    result = (
        "Đúng giờ"
        if seconds <= limit
        else f"Quá giờ {fmt_duration(seconds - limit)}"
    )

    append_json(ACTIVITY_FILE, {
        "Ngày": active["date"],
        "Ca": active["shift"],
        "Tên nhân viên": user_name(user),
        "Username": username(user),
        "Telegram ID": user.id,
        "Hoạt động": active["activity"],
        "Bắt đầu hoạt động": active["start"],
        "Quay lại": fmt_dt(ended),
        "Thời gian sử dụng": fmt_duration(seconds),
        "Quy định": f"{limit // 60} phút",
        "Kết quả": result,
    })

    # Thống kê sau khi kết thúc hoạt động.
    activities = [
        x for x in load_json(ACTIVITY_FILE, [])
        if x.get("Telegram ID") == user.id
        and x.get("Ngày") == active["date"]
        and x.get("Ca") == active["shift"]
    ]
    total_seconds = sum(
        parse_duration_seconds(x.get("Thời gian sử dụng", ""))
        for x in activities
    )

    counts = {}
    for x in activities:
        name = x.get("Hoạt động", "")
        counts[name] = counts.get(name, 0) + 1

    clear_active_activity(state, uid)

    await update.message.reply_text(
        "🟣 ĐIỂM DANH – ONLINE\n\n"
        "✅ ĐÃ QUAY LẠI\n\n"
        f"👤 Nhân viên: {user_name(user)}\n"
        f"💳 Tài khoản: {username(user) or 'Không có username'}\n"
        f"📌 Hoạt động: {active['activity']}\n"
        f"🕐 Thời gian bắt đầu: {active['start']}\n"
        f"🕐 Thời gian quay lại: {fmt_dt(ended)}\n"
        f"⏱️ Tổng thời gian: {fmt_duration(seconds)}\n"
        f"⏰ Quy định: {limit // 60} phút\n"
        f"📌 Kết quả: {'⚠️ ' if result != 'Đúng giờ' else '✅ '}{result}\n\n"
        "📊 THỐNG KÊ TRONG CA\n"
        f"🔢 Ăn cơm: {counts.get('Ăn cơm', 0)}/{ACTIVITY_LIMITS['🍚 ĂN CƠM']['max']} lần\n"
        f"🚻 WC nhẹ: {counts.get('WC nhẹ', 0)}/{ACTIVITY_LIMITS['🚻 WC NHẸ']['max']} lần\n"
        f"🚽 WC nặng: {counts.get('WC nặng', 0)}/{ACTIVITY_LIMITS['🚽 WC NẶNG']['max']} lần\n"
        f"⏱️ Tổng thời gian: {fmt_duration(total_seconds)}"
    )
    return True


async def activity_reminder(chat_id, uid, limit_seconds):
    # Cảnh báo 1 phút trước khi hết thời gian.
    if limit_seconds > 60:
        await asyncio.sleep(limit_seconds - 60)
        state = ensure_state()
        active = get_active_activity(state, uid)
        if active:
            try:
                await application_global.bot.send_message(
                    chat_id=chat_id,
                    text=(
                        f"⚠️ CÒN 1 PHÚT!\n"
                        f"{active['activity']} của bạn sắp hết thời gian.\n"
                        "👉 Hãy bấm ✅ QUAY LẠI khi đã quay lại."
                    )
                )
            except Exception:
                pass

    # Cảnh báo 30 giây trước khi hết thời gian.
    if limit_seconds > 30:
        await asyncio.sleep(30)
        state = ensure_state()
        active = get_active_activity(state, uid)
        if active:
            try:
                await application_global.bot.send_message(
                    chat_id=chat_id,
                    text=(
                        f"⏰ CÒN 30 GIÂY!\n"
                        f"{active['activity']} sắp quá giờ."
                    )
                )
            except Exception:
                pass

    # Chờ đến đúng thời điểm hết hạn.
    await asyncio.sleep(30 if limit_seconds > 30 else limit_seconds)
    state = ensure_state()
    active = get_active_activity(state, uid)
    if active:
        try:
            await application_global.bot.send_message(
                chat_id=chat_id,
                text=(
                    f"🚨 ĐÃ HẾT {active['limit_seconds'] // 60} PHÚT!\n"
                    f"{active['activity']} đã quá thời gian quy định.\n"
                    "👉 Vui lòng bấm ✅ QUAY LẠI."
                )
            )
        except Exception:
            pass


def build_workbook(date_value):
    attendance = [
        x for x in load_json(ATTENDANCE_FILE, [])
        if x.get("Ngày") == date_value
    ]
    activities = [
        x for x in load_json(ACTIVITY_FILE, [])
        if x.get("Ngày") == date_value
    ]

    wb = Workbook()
    ws1 = wb.active
    ws1.title = "Điểm danh"

    headers1 = [
        "Ngày", "Ca", "Tên nhân viên", "Username", "Telegram ID",
        "Bắt đầu ca", "Kết thúc ca", "Kết quả"
    ]
    ws1.append(headers1)
    for row in attendance:
        ws1.append([row.get(h, "") for h in headers1])

    ws2 = wb.create_sheet("Hoạt động")
    headers2 = [
        "Ngày", "Ca", "Tên nhân viên", "Username", "Telegram ID",
        "Hoạt động", "Bắt đầu hoạt động", "Quay lại",
        "Thời gian sử dụng", "Quy định", "Kết quả"
    ]
    ws2.append(headers2)
    for row in activities:
        ws2.append([row.get(h, "") for h in headers2])

    for ws in [ws1, ws2]:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for col in range(1, ws.max_column + 1):
            values = [str(ws.cell(r, col).value or "") for r in range(1, ws.max_row + 1)]
            width = min(max(max(map(len, values), default=10) + 2, 10), 45)
            ws.column_dimensions[get_column_letter(col)].width = width

    out = DATA_DIR / f"diem_danh_{date_value}.xlsx"
    wb.save(out)
    return out

async def export_excel(update: Update, context: ContextTypes.DEFAULT_TYPE, date_value: str):
    if not admin_only(update):
        await update.message.reply_text("❌ Chỉ quản lý mới được xuất Excel.")
        return
    path = build_workbook(date_value)
    with path.open("rb") as f:
        await update.message.reply_document(
            document=f,
            filename=path.name,
            caption=f"📊 File điểm danh ngày {date_value}"
        )

async def handle_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = update.message.text
    uid = update.effective_user.id

    if text in SHIFT_DEFS:
        await start_shift(update, text)
        return

    if text == "🏁 KẾT THÚC CA":
        await end_shift(update)
        return

    if text in ACTIVITY_LIMITS:
        await activity_start(update, context, text)
        return

    if text == "✅ QUAY LẠI":
        state = ensure_state()
        if await activity_end(update, uid, state):
            return
        await update.message.reply_text(
            "🏠 Đã quay lại menu chính.",
            reply_markup=ReplyKeyboardMarkup(MAIN_MENU, resize_keyboard=True)
        )
        return

    if text == "📊 XUẤT EXCEL HÔM NAY":
        await export_excel(update, context, today_str())
        return

    if text == "📊 XUẤT EXCEL HÔM QUA":
        yesterday = (now() - timedelta(days=1)).strftime("%Y-%m-%d")
        await export_excel(update, context, yesterday)
        return

    await update.message.reply_text(
        "Vui lòng chọn một nút trong menu.",
        reply_markup=ReplyKeyboardMarkup(MAIN_MENU, resize_keyboard=True)
    )

def main():
    global application_global
    if not TOKEN:
        raise RuntimeError("Chưa có BOT_TOKEN trong file .env")

    application_global = Application.builder().token(TOKEN).build()

    application_global.add_handler(CommandHandler("start", start))
    application_global.add_handler(CommandHandler("help", help_cmd))
    application_global.add_handler(CommandHandler("them", add_employee))
    application_global.add_handler(CommandHandler("xoa", remove_employee))
    application_global.add_handler(CommandHandler("danhsach", list_employees))
    application_global.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_message))

    print("BOT ĐIỂM DANH đang chạy...")
    application_global.run_polling()

if __name__ == "__main__":
    main()

import os
import json
import asyncio
from datetime import datetime, timedelta, time
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from telegram import Update, ReplyKeyboardMarkup
from telegram.ext import (
    Application, CommandHandler, MessageHandler, ContextTypes, filters
)
from dotenv import load_dotenv

load_dotenv()

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
DATA_DIR.mkdir(exist_ok=True)

TOKEN = os.getenv("BOT_TOKEN", "").strip()
ADMIN_IDS = {
    int(x.strip()) for x in os.getenv("ADMIN_IDS", "").split(",")
    if x.strip().isdigit()
}

EMPLOYEES_FILE = DATA_DIR / "employees.json"
STATE_FILE = DATA_DIR / "state.json"
ATTENDANCE_FILE = DATA_DIR / "attendance.json"
ACTIVITY_FILE = DATA_DIR / "activities.json"

SHIFT_DEFS = {
    "🕘 CA 10H00": {"name": "Ca 10H00", "start": time(10, 0), "end": time(20, 0)},
    "🕙 CA 11H00": {"name": "Ca 11H00", "start": time(11, 0), "end": time(21, 0)},
    "🕚 CA 12H00": {"name": "Ca 12H00", "start": time(12, 0), "end": time(22, 0)},
}

ACTIVITY_LIMITS = {
    "🍚 ĂN CƠM": {"name": "Ăn cơm", "minutes": 20, "max": 2},
    "🚻 WC NHẸ": {"name": "WC nhẹ", "minutes": 5, "max": 3},
    "🚽 WC NẶNG": {"name": "WC nặng", "minutes": 10, "max": 2},
}

MAIN_MENU = [
    ["🕘 CA 10H00", "🕙 CA 11H00"],
    ["🕚 CA 12H00", "🏁 KẾT THÚC CA"],
    ["🍚 ĂN CƠM", "🚻 WC NHẸ"],
    ["🚽 WC NẶNG", "✅ QUAY LẠI"],
    ["📊 XUẤT EXCEL HÔM NAY"],
    ["📊 XUẤT EXCEL HÔM QUA"],
]

def load_json(path, default):
    if not path.exists():
        save_json(path, default)
        return default
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return default

def save_json(path, data):
    path.write_text(
        json.dumps(data, ensure_ascii=False, indent=2),
        encoding="utf-8"
    )

def load_employees():
    return load_json(EMPLOYEES_FILE, {})

def user_name(user):
    employees = load_employees()
    uid = str(user.id)
    if uid in employees:
        return employees[uid]["name"]
    full = " ".join(x for x in [user.first_name, user.last_name] if x).strip()
    return full or user.username or str(user.id)

def username(user):
    return f"@{user.username}" if user.username else ""

def now():
    return datetime.now(VN_TZ)

def today_str():
    return now().strftime("%Y-%m-%d")

def fmt_dt(dt):
    return dt.strftime("%Y-%m-%d %H:%M:%S")

def fmt_duration(seconds):
    seconds = max(0, int(seconds))
    h, rem = divmod(seconds, 3600)
    m, s = divmod(rem, 60)
    parts = []
    if h:
        parts.append(f"{h} giờ")
    if m or h:
        parts.append(f"{m} phút")
    parts.append(f"{s} giây")
    return " ".join(parts)

def shift_end_datetime(date_value, shift):
    d = datetime.strptime(date_value, "%Y-%m-%d").date()
    return datetime.combine(d, shift["end"])

def shift_start_datetime(date_value, shift):
    d = datetime.strptime(date_value, "%Y-%m-%d").date()
    return datetime.combine(d, shift["start"])

def result_for_shift(started_at, ended_at, shift):
    """So sánh giờ thực tế với giờ quy định của ca."""
    planned_start = shift_start_datetime(started_at.strftime("%Y-%m-%d"), shift)
    planned_end = shift_end_datetime(started_at.strftime("%Y-%m-%d"), shift)

    late_seconds = max(0, int((started_at - planned_start).total_seconds()))
    early_seconds = max(0, int((planned_end - ended_at).total_seconds()))
    overtime_seconds = max(0, int((ended_at - planned_end).total_seconds()))

    # Nếu vừa đi trễ vừa về sớm, ưu tiên hiển thị cả hai.
    if late_seconds and early_seconds:
        return (
            f"Đi trễ {fmt_duration(late_seconds)} | "
            f"Về sớm {fmt_duration(early_seconds)}"
        )
    if late_seconds:
        return f"Đi trễ {fmt_duration(late_seconds)}"
    if early_seconds:
        return f"Về sớm {fmt_duration(early_seconds)}"
    if overtime_seconds:
        return f"Quá giờ {fmt_duration(overtime_seconds)}"
    return "Đúng giờ"


def ensure_state():
    return load_json(STATE_FILE, {"active_shifts": {}, "active_activities": {}})

def save_state(state):
    save_json(STATE_FILE, state)

def get_active_shift(state, uid):
    return state["active_shifts"].get(str(uid))

def get_active_activity(state, uid):
    return state["active_activities"].get(str(uid))

def clear_active_activity(state, uid):
    state["active_activities"].pop(str(uid), None)
    save_state(state)

def append_json(path, row):
    data = load_json(path, [])
    data.append(row)
    save_json(path, data)

def admin_only(update):
    return update.effective_user and update.effective_user.id in ADMIN_IDS

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = (
        "👋 Chào mừng bạn đến BOT ĐIỂM DANH.\n\n"
        "Hãy chọn ca làm việc trước khi sử dụng các chức năng.\n\n"
        "🕘 Ca 10H00 → 20H00\n"
        "🕙 Ca 11H00 → 21H00\n"
        "🕚 Ca 12H00 → 22H00\n\n"
        "🍚 Ăn cơm: 20 phút × 2 lần\n"
        "🚻 WC nhẹ: 5 phút × 3 lần\n"
        "🚽 WC nặng: 10 phút × 2 lần"
    )
    await update.message.reply_text(
        text,
        reply_markup=ReplyKeyboardMarkup(MAIN_MENU, resize_keyboard=True)
    )

async def help_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "Các nút chính:\n"
        "🕘 Ca 10H00 → 20H00\n"
        "🕙 Ca 11H00 → 21H00\n"
        "🕚 Ca 12H00 → 22H00\n"
        "🏁 Kết thúc ca\n"
        "🍚 Ăn cơm: 20 phút/lần, tối đa 2 lần\n"
        "🚻 WC nhẹ: 5 phút/lần, tối đa 3 lần\n"
        "🚽 WC nặng: 10 phút/lần, tối đa 2 lần\n\n"
        "Admin:\n"
        "/them ID Tên nhân viên\n"
        "/xoa ID\n"
        "/danhsach"
    )

async def add_employee(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not admin_only(update):
        return
    if len(context.args) < 2:
        await update.message.reply_text("Cú pháp: /them TELEGRAM_ID Tên nhân viên")
        return
    uid = context.args[0]
    name = " ".join(context.args[1:]).strip()
    if not uid.isdigit():
        await update.message.reply_text("Telegram ID phải là số.")
        return
    employees = load_employees()
    employees[uid] = {"name": name}
    save_json(EMPLOYEES_FILE, employees)
    await update.message.reply_text(f"✅ Đã thêm nhân viên: {name}\nTelegram ID: {uid}")

async def remove_employee(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not admin_only(update):
        return
    if len(context.args) != 1:
        await update.message.reply_text("Cú pháp: /xoa TELEGRAM_ID")
        return
    uid = context.args[0]
    employees = load_employees()
    if uid not in employees:
        await update.message.reply_text("❌ Không tìm thấy nhân viên.")
        return
    name = employees[uid]["name"]
    del employees[uid]
    save_json(EMPLOYEES_FILE, employees)
    await update.message.reply_text(f"✅ Đã xóa: {name}")

async def list_employees(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not admin_only(update):
        return
    employees = load_employees()
    if not employees:
        await update.message.reply_text("Danh sách nhân viên đang trống.")
        return
    lines = ["👥 DANH SÁCH NHÂN VIÊN"]
    for uid, info in employees.items():
        lines.append(f"- {info['name']} | {uid}")
    await update.message.reply_text("\n".join(lines))

async def start_shift(update: Update, shift_key: str):
    user = update.effective_user
    uid = str(user.id)
    state = ensure_state()

    if get_active_shift(state, uid):
        await update.message.reply_text("⚠️ Bạn đang có một ca chưa kết thúc.")
        return

    shift = SHIFT_DEFS[shift_key]
    started = now()
    date_value = started.strftime("%Y-%m-%d")

    state["active_shifts"][uid] = {
        "date": date_value,
        "shift": shift["name"],
        "start": fmt_dt(started),
        "shift_key": shift_key,
    }
    save_state(state)

    planned = shift_start_datetime(date_value, shift)
    planned_end = shift_end_datetime(date_value, shift)
    late_seconds = max(0, int((started - planned).total_seconds()))
    status = f"⚠️ Đi trễ {fmt_duration(late_seconds)}" if late_seconds else "✅ Đúng giờ"

    await update.message.reply_text(
        "🟣 ĐIỂM DANH – ONLINE\n\n"
        "🟢 ĐÃ BẮT ĐẦU CA\n\n"
        f"👤 Nhân viên: {user_name(user)}\n"
        f"💳 Tài khoản: {username(user) or 'Không có username'}\n"
        f"🕐 Bắt đầu: {fmt_dt(started)}\n"
        f"⏰ Giờ quy định: {planned.strftime('%H:%M:%S')} – {planned_end.strftime('%H:%M:%S')}\n"
        f"📌 Kết quả: {status}"
    )


def parse_duration_seconds(value):
    """Chuyển chuỗi '2 giờ 3 phút 4 giây' về số giây."""
    import re
    if not value:
        return 0
    h = int(re.search(r"(\d+)\s*giờ", value).group(1)) if re.search(r"(\d+)\s*giờ", value) else 0
    m = int(re.search(r"(\d+)\s*phút", value).group(1)) if re.search(r"(\d+)\s*phút", value) else 0
    s = int(re.search(r"(\d+)\s*giây", value).group(1)) if re.search(r"(\d+)\s*giây", value) else 0
    return h * 3600 + m * 60 + s

async def end_shift(update: Update):
    user = update.effective_user
    uid = str(user.id)
    state = ensure_state()
    active = get_active_shift(state, uid)

    if not active:
        await update.message.reply_text("⚠️ Bạn chưa bắt đầu ca.")
        return

    if get_active_activity(state, uid):
        await update.message.reply_text(
            "⚠️ Bạn đang trong một hoạt động. Hãy bấm ✅ QUAY LẠI trước."
        )
        return

    ended = now()
    shift = next(v for v in SHIFT_DEFS.values() if v["name"] == active["shift"])
    started = datetime.strptime(active["start"], "%Y-%m-%d %H:%M:%S")
    result = result_for_shift(started, ended, shift)

    append_json(ATTENDANCE_FILE, {
        "Ngày": active["date"],
        "Ca": active["shift"],
        "Tên nhân viên": user_name(user),
        "Username": username(user),
        "Telegram ID": user.id,
        "Bắt đầu ca": active["start"],
        "Kết thúc ca": fmt_dt(ended),
        "Kết quả": result,
    })

    activities = [
        x for x in load_json(ACTIVITY_FILE, [])
        if x.get("Telegram ID") == user.id
        and x.get("Ngày") == active["date"]
        and x.get("Ca") == active["shift"]
    ]
    total_activity_seconds = 0
    activity_counts = {}
    for item in activities:
        total_activity_seconds += parse_duration_seconds(item.get("Thời gian sử dụng", ""))
        name = item.get("Hoạt động", "")
        activity_counts[name] = activity_counts.get(name, 0) + 1

    state["active_shifts"].pop(uid, None)
    save_state(state)

    planned_end = shift_end_datetime(active["date"], shift)

    summary = []
    for name in ["Ăn cơm", "WC nhẹ", "WC nặng"]:
        summary.append(f"• {name}: {activity_counts.get(name, 0)} lần")

    await update.message.reply_text(
        "🟣 ĐIỂM DANH – ONLINE\n\n"
        "🏁 ĐÃ KẾT THÚC CA\n\n"
        f"👤 Nhân viên: {user_name(user)}\n"
        f"💳 Tài khoản: {username(user) or 'Không có username'}\n"
        f"🕐 Bắt đầu ca: {active['start']}\n"
        f"🕘 Kết thúc ca: {fmt_dt(ended)}\n"
        f"⏰ Giờ quy định kết thúc: {planned_end.strftime('%H:%M:%S')}\n"
        f"📌 Kết quả: {result}\n\n"
        "📊 THỐNG KÊ TRONG CA\n"
        + "\n".join(summary)
        + f"\n⏱️ Tổng thời gian hoạt động: {fmt_duration(total_activity_seconds)}"
    )


async def activity_start(update: Update, context: ContextTypes.DEFAULT_TYPE, activity_key: str):
    user = update.effective_user
    uid = str(user.id)
    state = ensure_state()
    shift = get_active_shift(state, uid)

    if not shift:
        await update.message.reply_text("⚠️ Bạn cần vào ca trước.")
        return

    if get_active_activity(state, uid):
        await update.message.reply_text(
            "⚠️ Bạn đang có một hoạt động chưa kết thúc. Hãy bấm ✅ QUAY LẠI."
        )
        return

    config = ACTIVITY_LIMITS[activity_key]
    activities = load_json(ACTIVITY_FILE, [])
    date_value = shift["date"]

    count = sum(
        1 for x in activities
        if x.get("Telegram ID") == user.id
        and x.get("Ngày") == date_value
        and x.get("Ca") == shift["shift"]
        and x.get("Hoạt động") == config["name"]
    )

    if count >= config["max"]:
        await update.message.reply_text(
            f"❌ {config['name']} đã đủ {config['max']} lần trong ca."
        )
        return

    started = now()
    state["active_activities"][uid] = {
        "date": date_value,
        "shift": shift["shift"],
        "activity_key": activity_key,
        "activity": config["name"],
        "start": fmt_dt(started),
        "limit_seconds": config["minutes"] * 60,
        "count": count + 1,
    }
    save_state(state)

    await update.message.reply_text(
        "🟣 ĐIỂM DANH – ONLINE\n\n"
        f"🍚 {config['name']}\n\n"
        f"👤 Nhân viên: {user_name(user)}\n"
        f"💳 Tài khoản: {username(user) or 'Không có username'}\n"
        f"🕐 Thời gian bắt đầu: {fmt_dt(started)}\n"
        f"⏰ Quy định: {config['minutes']} phút\n"
        f"🔢 Đã sử dụng: {count + 1}/{config['max']} lần\n\n"
        "👉 Khi quay lại, bấm ✅ QUAY LẠI."
    )

    context.application.create_task(
        activity_reminder(
            update.effective_chat.id,
            user.id,
            config["minutes"] * 60
        )
    )


async def activity_end(update: Update, uid: int, state):
    active = get_active_activity(state, uid)
    if not active:
        return False

    user = update.effective_user
    ended = now()
    started = datetime.strptime(active["start"], "%Y-%m-%d %H:%M:%S")
    seconds = max(0, int((ended - started).total_seconds()))
    limit = int(active["limit_seconds"])

    result = (
        "Đúng giờ"
        if seconds <= limit
        else f"Quá giờ {fmt_duration(seconds - limit)}"
    )

    append_json(ACTIVITY_FILE, {
        "Ngày": active["date"],
        "Ca": active["shift"],
        "Tên nhân viên": user_name(user),
        "Username": username(user),
        "Telegram ID": user.id,
        "Hoạt động": active["activity"],
        "Bắt đầu hoạt động": active["start"],
        "Quay lại": fmt_dt(ended),
        "Thời gian sử dụng": fmt_duration(seconds),
        "Quy định": f"{limit // 60} phút",
        "Kết quả": result,
    })

    # Thống kê sau khi kết thúc hoạt động.
    activities = [
        x for x in load_json(ACTIVITY_FILE, [])
        if x.get("Telegram ID") == user.id
        and x.get("Ngày") == active["date"]
        and x.get("Ca") == active["shift"]
    ]
    total_seconds = sum(
        parse_duration_seconds(x.get("Thời gian sử dụng", ""))
        for x in activities
    )

    counts = {}
    for x in activities:
        name = x.get("Hoạt động", "")
        counts[name] = counts.get(name, 0) + 1

    clear_active_activity(state, uid)

    await update.message.reply_text(
        "🟣 ĐIỂM DANH – ONLINE\n\n"
        "✅ ĐÃ QUAY LẠI\n\n"
        f"👤 Nhân viên: {user_name(user)}\n"
        f"💳 Tài khoản: {username(user) or 'Không có username'}\n"
        f"📌 Hoạt động: {active['activity']}\n"
        f"🕐 Thời gian bắt đầu: {active['start']}\n"
        f"🕐 Thời gian quay lại: {fmt_dt(ended)}\n"
        f"⏱️ Tổng thời gian: {fmt_duration(seconds)}\n"
        f"⏰ Quy định: {limit // 60} phút\n"
        f"📌 Kết quả: {'⚠️ ' if result != 'Đúng giờ' else '✅ '}{result}\n\n"
        "📊 THỐNG KÊ TRONG CA\n"
        f"🔢 Ăn cơm: {counts.get('Ăn cơm', 0)}/{ACTIVITY_LIMITS['🍚 ĂN CƠM']['max']} lần\n"
        f"🚻 WC nhẹ: {counts.get('WC nhẹ', 0)}/{ACTIVITY_LIMITS['🚻 WC NHẸ']['max']} lần\n"
        f"🚽 WC nặng: {counts.get('WC nặng', 0)}/{ACTIVITY_LIMITS['🚽 WC NẶNG']['max']} lần\n"
        f"⏱️ Tổng thời gian: {fmt_duration(total_seconds)}"
    )
    return True


async def activity_reminder(chat_id, uid, limit_seconds):
    # Cảnh báo 1 phút trước khi hết thời gian.
    if limit_seconds > 60:
        await asyncio.sleep(limit_seconds - 60)
        state = ensure_state()
        active = get_active_activity(state, uid)
        if active:
            try:
                await application_global.bot.send_message(
                    chat_id=chat_id,
                    text=(
                        f"⚠️ CÒN 1 PHÚT!\n"
                        f"{active['activity']} của bạn sắp hết thời gian.\n"
                        "👉 Hãy bấm ✅ QUAY LẠI khi đã quay lại."
                    )
                )
            except Exception:
                pass

    # Cảnh báo 30 giây trước khi hết thời gian.
    if limit_seconds > 30:
        await asyncio.sleep(30)
        state = ensure_state()
        active = get_active_activity(state, uid)
        if active:
            try:
                await application_global.bot.send_message(
                    chat_id=chat_id,
                    text=(
                        f"⏰ CÒN 30 GIÂY!\n"
                        f"{active['activity']} sắp quá giờ."
                    )
                )
            except Exception:
                pass

    # Chờ đến đúng thời điểm hết hạn.
    await asyncio.sleep(30 if limit_seconds > 30 else limit_seconds)
    state = ensure_state()
    active = get_active_activity(state, uid)
    if active:
        try:
            await application_global.bot.send_message(
                chat_id=chat_id,
                text=(
                    f"🚨 ĐÃ HẾT {active['limit_seconds'] // 60} PHÚT!\n"
                    f"{active['activity']} đã quá thời gian quy định.\n"
                    "👉 Vui lòng bấm ✅ QUAY LẠI."
                )
            )
        except Exception:
            pass


def build_workbook(date_value):
    attendance = [
        x for x in load_json(ATTENDANCE_FILE, [])
        if x.get("Ngày") == date_value
    ]
    activities = [
        x for x in load_json(ACTIVITY_FILE, [])
        if x.get("Ngày") == date_value
    ]

    wb = Workbook()
    ws1 = wb.active
    ws1.title = "Điểm danh"

    headers1 = [
        "Ngày", "Ca", "Tên nhân viên", "Username", "Telegram ID",
        "Bắt đầu ca", "Kết thúc ca", "Kết quả"
    ]
    ws1.append(headers1)
    for row in attendance:
        ws1.append([row.get(h, "") for h in headers1])

    ws2 = wb.create_sheet("Hoạt động")
    headers2 = [
        "Ngày", "Ca", "Tên nhân viên", "Username", "Telegram ID",
        "Hoạt động", "Bắt đầu hoạt động", "Quay lại",
        "Thời gian sử dụng", "Quy định", "Kết quả"
    ]
    ws2.append(headers2)
    for row in activities:
        ws2.append([row.get(h, "") for h in headers2])

    for ws in [ws1, ws2]:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for col in range(1, ws.max_column + 1):
            values = [str(ws.cell(r, col).value or "") for r in range(1, ws.max_row + 1)]
            width = min(max(max(map(len, values), default=10) + 2, 10), 45)
            ws.column_dimensions[get_column_letter(col)].width = width

    out = DATA_DIR / f"diem_danh_{date_value}.xlsx"
    wb.save(out)
    return out

async def export_excel(update: Update, context: ContextTypes.DEFAULT_TYPE, date_value: str):
    if not admin_only(update):
        await update.message.reply_text("❌ Chỉ quản lý mới được xuất Excel.")
        return
    path = build_workbook(date_value)
    with path.open("rb") as f:
        await update.message.reply_document(
            document=f,
            filename=path.name,
            caption=f"📊 File điểm danh ngày {date_value}"
        )

async def handle_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = update.message.text
    uid = update.effective_user.id

    if text in SHIFT_DEFS:
        await start_shift(update, text)
        return

    if text == "🏁 KẾT THÚC CA":
        await end_shift(update)
        return

    if text in ACTIVITY_LIMITS:
        await activity_start(update, context, text)
        return

    if text == "✅ QUAY LẠI":
        state = ensure_state()
        if await activity_end(update, uid, state):
            return
        await update.message.reply_text(
            "🏠 Đã quay lại menu chính.",
            reply_markup=ReplyKeyboardMarkup(MAIN_MENU, resize_keyboard=True)
        )
        return

    if text == "📊 XUẤT EXCEL HÔM NAY":
        await export_excel(update, context, today_str())
        return

    if text == "📊 XUẤT EXCEL HÔM QUA":
        yesterday = (now() - timedelta(days=1)).strftime("%Y-%m-%d")
        await export_excel(update, context, yesterday)
        return

    await update.message.reply_text(
        "Vui lòng chọn một nút trong menu.",
        reply_markup=ReplyKeyboardMarkup(MAIN_MENU, resize_keyboard=True)
    )

def main():
    global application_global
    if not TOKEN:
        raise RuntimeError("Chưa có BOT_TOKEN trong file .env")

    application_global = Application.builder().token(TOKEN).build()

    application_global.add_handler(CommandHandler("start", start))
    application_global.add_handler(CommandHandler("help", help_cmd))
    application_global.add_handler(CommandHandler("them", add_employee))
    application_global.add_handler(CommandHandler("xoa", remove_employee))
    application_global.add_handler(CommandHandler("danhsach", list_employees))
    application_global.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_message))

    print("BOT ĐIỂM DANH đang chạy...")
    application_global.run_polling()

if __name__ == "__main__":
    main()
