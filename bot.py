import json
import os
import re
from datetime import datetime
from typing import Dict, List, Optional, Tuple

import gspread
import requests
from google.oauth2.service_account import Credentials
from telegram import InlineKeyboardButton, InlineKeyboardMarkup, Update
from telegram.ext import (
    Application,
    CallbackQueryHandler,
    CommandHandler,
    ContextTypes,
    MessageHandler,
    filters,
)

BOT_TOKEN = os.environ.get("TG_BOT_TOKEN", "").strip()
SHEET_ID = os.environ.get("GOOGLE_SHEET_ID", "").strip()
SA_JSON_RAW = os.environ.get("GOOGLE_SERVICE_ACCOUNT_JSON", "").strip()

SHEET_NAME = "Реестр монтажа"
DASH_SHEET_NAME = "Дашборд (Сводка)"
LOG_SHEET_NAME = "Журнал_ТГ"

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive.readonly",
]


def get_gspread_client() -> gspread.Client:
    if not SA_JSON_RAW:
        raise RuntimeError("Не задан GOOGLE_SERVICE_ACCOUNT_JSON")
    info = json.loads(SA_JSON_RAW)
    creds = Credentials.from_service_account_info(info, scopes=SCOPES)
    return gspread.authorize(creds)


def load_structure() -> Tuple[List[Dict], Dict[int, Dict]]:
    gc = get_gspread_client()
    sh = gc.open_by_key(SHEET_ID)
    ws = sh.worksheet(SHEET_NAME)
    rows = ws.get_all_values()

    categories: List[Dict] = []
    cat_map: Dict[str, Dict] = {}
    by_row: Dict[int, Dict] = {}

    # Строки данных начинаются с 6-й строки (индекс 5 в 0-based списке)
    for idx in range(5, len(rows)):
        row = rows[idx]
        if len(row) < 7:
            continue
        cat = (row[1] or "").strip()   # B: Категория
        mark = (row[2] or "").strip()  # C: Марка
        unit = (row[5] or "ед.").strip()  # F: Ед. изм.
        plan_raw = (row[6] or "0").replace(",", ".").strip()  # G: Проект, кол-во
        if not cat or re.match(r"^итого", cat, re.I) or not mark or re.match(r"^итого", mark, re.I):
            continue
        try:
            plan = float(plan_raw)
        except ValueError:
            plan = 0.0

        row_num = idx + 1
        if cat not in cat_map:
            cat_map[cat] = {"name": cat, "items": []}
            categories.append(cat_map[cat])

        item = {
            "row_num": row_num,
            "mark": mark,
            "unit": unit,
            "plan": plan,
            "cat": cat,
        }
        cat_map[cat]["items"].append(item)
        by_row[row_num] = item

    return categories, by_row


def categories_keyboard(categories: List[Dict]) -> InlineKeyboardMarkup:
    keyboard = []
    row_buf = []
    for i, cat in enumerate(categories):
        row_buf.append(InlineKeyboardButton(f"📁 {cat['name']}", callback_data=f"cat|{i}"))
        if len(row_buf) == 2:
            keyboard.append(row_buf)
            row_buf = []
    if row_buf:
        keyboard.append(row_buf)

    keyboard.append([
        InlineKeyboardButton("📊 Сводка", callback_data="status"),
        InlineKeyboardButton("📥 Выгрузить (.xlsx)", callback_data="export"),
    ])
    return InlineKeyboardMarkup(keyboard)


def marks_keyboard(items: List[Dict], cat_idx: int) -> InlineKeyboardMarkup:
    keyboard = []
    row_buf = []
    for it in items:
        plan_str = f"{it['plan']:g}" if it["plan"] else "0"
        btn = InlineKeyboardButton(
            f"{it['mark']} ({plan_str} {it['unit']})",
            callback_data=f"mark|{it['row_num']}|{cat_idx}",
        )
        row_buf.append(btn)
        if len(row_buf) == 2:
            keyboard.append(row_buf)
            row_buf = []
    if row_buf:
        keyboard.append(row_buf)

    keyboard.append([InlineKeyboardButton("⬅️ Назад к разделам", callback_data="home")])
    return InlineKeyboardMarkup(keyboard)


def mode_keyboard(row_num: int, cat_idx: int) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup([
        [
            InlineKeyboardButton("🏗 + Монтаж", callback_data=f"mode|{row_num}|mount|{cat_idx}"),
            InlineKeyboardButton("🚚 + Поставка", callback_data=f"mode|{row_num}|supply|{cat_idx}"),
        ],
        [
            InlineKeyboardButton("🎨 АКЗ %", callback_data=f"mode|{row_num}|akz|{cat_idx}"),
            InlineKeyboardButton("🎯 Задать факт", callback_data=f"mode|{row_num}|set_mount|{cat_idx}"),
        ],
        [
            InlineKeyboardButton("⬅️ К маркам", callback_data=f"cat|{cat_idx}"),
            InlineKeyboardButton("🏠 В начало", callback_data="home"),
        ],
    ])


def values_keyboard(row_num: int, mode: str, cat_idx: int) -> InlineKeyboardMarkup:
    if mode == "akz":
        return InlineKeyboardMarkup([
            [
                InlineKeyboardButton("0%", callback_data=f"val|{row_num}|akz|set|0|{cat_idx}"),
                InlineKeyboardButton("25%", callback_data=f"val|{row_num}|akz|set|25|{cat_idx}"),
                InlineKeyboardButton("50%", callback_data=f"val|{row_num}|akz|set|50|{cat_idx}"),
            ],
            [
                InlineKeyboardButton("75%", callback_data=f"val|{row_num}|akz|set|75|{cat_idx}"),
                InlineKeyboardButton("100%", callback_data=f"val|{row_num}|akz|set|100|{cat_idx}"),
                InlineKeyboardButton("⌨️ Свой %", callback_data=f"val|{row_num}|akz|set|custom|{cat_idx}"),
            ],
            [InlineKeyboardButton("⬅️ Назад", callback_data=f"mark|{row_num}|{cat_idx}")],
        ])

    op = "set" if mode == "set_mount" else "add"
    prefix = "+" if op == "add" else "="
    return InlineKeyboardMarkup([
        [
            InlineKeyboardButton(f"{prefix}1", callback_data=f"val|{row_num}|{mode}|{op}|1|{cat_idx}"),
            InlineKeyboardButton(f"{prefix}2", callback_data=f"val|{row_num}|{mode}|{op}|2|{cat_idx}"),
            InlineKeyboardButton(f"{prefix}3", callback_data=f"val|{row_num}|{mode}|{op}|3|{cat_idx}"),
        ],
        [
            InlineKeyboardButton(f"{prefix}5", callback_data=f"val|{row_num}|{mode}|{op}|5|{cat_idx}"),
            InlineKeyboardButton(f"{prefix}10", callback_data=f"val|{row_num}|{mode}|{op}|10|{cat_idx}"),
            InlineKeyboardButton("⌨️ Свое число", callback_data=f"val|{row_num}|{mode}|{op}|custom|{cat_idx}"),
        ],
        [InlineKeyboardButton("⬅️ Назад", callback_data=f"mark|{row_num}|{cat_idx}")],
    ])


def after_action_keyboard(row_num: int, cat_idx: int, mark: str) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup([
        [
            InlineKeyboardButton(f"➕ Еще по {mark}", callback_data=f"mark|{row_num}|{cat_idx}"),
            InlineKeyboardButton("📂 К разделу", callback_data=f"cat|{cat_idx}"),
        ],
        [
            InlineKeyboardButton("📊 Сводка", callback_data="status"),
            InlineKeyboardButton("📥 Выгрузить (.xlsx)", callback_data="export"),
        ],
    ])


def apply_update(row_num: int, mode: str, op: str, val: float, author: str, source_desc: str) -> str:
    gc = get_gspread_client()
    sh = gc.open_by_key(SHEET_ID)
    ws = sh.worksheet(SHEET_NAME)

    exact_mark = (ws.cell(row_num, 3).value or "").strip()
    unit = (ws.cell(row_num, 6).value or "ед.").strip()
    plan_qty = float((ws.cell(row_num, 7).value or "0").replace(",", "."))

    # I = 9 (Поставлено), K = 11 (Смонтировано), O = 15 (АКЗ %)
    if mode == "supply":
        col_idx = 9
        label = "Поставлено"
    elif mode == "akz":
        col_idx = 15
        label = "АКЗ / Огнезащита"
    else:
        col_idx = 11
        label = "Смонтировано"

    cur_raw = (ws.cell(row_num, col_idx).value or "0").replace(",", ".").replace("%", "").strip()
    try:
        cur_val = float(cur_raw)
    except ValueError:
        cur_val = 0.0

    new_val = val if op == "set" else cur_val + val
    ws.update_cell(row_num, col_idx, new_val)

    try:
        log_ws = sh.worksheet(LOG_SHEET_NAME)
    except gspread.WorksheetNotFound:
        log_ws = sh.add_worksheet(title=LOG_SHEET_NAME, rows=1000, cols=8)
        log_ws.append_row(["Дата и время", "Сотрудник", "Марка", "Параметр", "Было", "Стало", "Источник"])

    log_ws.append_row([
        datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        author,
        exact_mark,
        label,
        cur_val,
        new_val,
        source_desc,
    ])

    if mode == "akz":
        pct_disp = new_val * 100 if new_val <= 1.0 else new_val
        return f"✅ <b>{exact_mark}</b> — {label}: <b>{pct_disp:.0f}%</b>"

    pct_str = f"{(new_val / plan_qty * 100):.1f}%" if plan_qty > 0 else "—"
    return f"✅ <b>{exact_mark}</b> — {label}: <b>{new_val:g}</b> из {plan_qty:g} {unit} ({pct_str})"


def get_status_text() -> str:
    gc = get_gspread_client()
    sh = gc.open_by_key(SHEET_ID)
    dash = sh.worksheet(DASH_SHEET_NAME)

    def parse_num(cell_val: Optional[str]) -> float:
        s = (cell_val or "0").replace(" ", "").replace(" ", "").replace(",", ".").replace("%", "").strip()
        try:
            return float(s)
        except ValueError:
            return 0.0

    total_net = parse_num(dash.acell("D17").value)
    delivered = parse_num(dash.acell("E17").value)
    mounted = parse_num(dash.acell("F17").value)
    pct = parse_num(dash.acell("I17").value)
    if pct > 1.0:
        pct = pct / 100.0

    return (
        "📊 <b>Сводка по объекту (нетто):</b>
"
        f"• Всего по КМ: <b>{total_net / 1000:.2f} т</b>
"
        f"• Поставлено: <b>{delivered / 1000:.2f} т</b>
"
        f"• Смонтировано: <b>{mounted / 1000:.2f} т</b> ({pct * 100:.1f}%)"
    )


def export_xlsx_bytes() -> Tuple[bytes, str]:
    info = json.loads(SA_JSON_RAW)
    creds = Credentials.from_service_account_info(info, scopes=SCOPES)
    creds.refresh(requests.Request()) if False else None
    from google.auth.transport.requests import Request as GoogleRequest
    creds.refresh(GoogleRequest())

    export_url = f"https://docs.google.com/spreadsheets/d/{SHEET_ID}/export?format=xlsx"
    resp = requests.get(export_url, headers={"Authorization": f"Bearer {creds.token}"}, timeout=60)
    resp.raise_for_status()
    filename = f"Сводная_ведомость_монтажа_КМ_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    return resp.content, filename


async def cmd_start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    categories, _ = load_structure()
    await update.message.reply_text(
        "🏗 <b>Бот учета монтажа КМ (ВГУК)</b>
Выберите раздел конструкций:",
        parse_mode="HTML",
        reply_markup=categories_keyboard(categories),
    )


async def cmd_status(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    categories, _ = load_structure()
    await update.message.reply_text(
        get_status_text(),
        parse_mode="HTML",
        reply_markup=categories_keyboard(categories),
    )


async def cmd_export(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    content, filename = export_xlsx_bytes()
    await update.message.reply_document(
        document=content,
        filename=filename,
        caption="📥 Актуальная сводная ведомость монтажа (.xlsx)",
    )


async def on_callback(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    cq = update.callback_query
    await cq.answer()
    data = cq.data or ""
    author = cq.from_user.full_name or cq.from_user.username or "Пользователь"

    if data == "home":
        categories, _ = load_structure()
        await cq.edit_message_text(
            "🏗 <b>Бот учета монтажа КМ (ВГУК)</b>
Выберите раздел конструкций:",
            parse_mode="HTML",
            reply_markup=categories_keyboard(categories),
        )
        return

    if data == "status":
        categories, _ = load_structure()
        await cq.message.reply_text(
            get_status_text(),
            parse_mode="HTML",
            reply_markup=categories_keyboard(categories),
        )
        return

    if data == "export":
        content, filename = export_xlsx_bytes()
        await cq.message.reply_document(
            document=content,
            filename=filename,
            caption="📥 Актуальная сводная ведомость монтажа (.xlsx)",
        )
        return

    if data.startswith("cat|"):
        cat_idx = int(data.split("|")[1])
        categories, _ = load_structure()
        if cat_idx < 0 or cat_idx >= len(categories):
            await cq.edit_message_text(
                "⚠️ Раздел не найден:",
                reply_markup=categories_keyboard(categories),
            )
            return
        cat_obj = categories[cat_idx]
        await cq.edit_message_text(
            f"📂 Раздел: <b>{cat_obj['name']}</b>
Выберите марку элемента:",
            parse_mode="HTML",
            reply_markup=marks_keyboard(cat_obj["items"], cat_idx),
        )
        return

    if data.startswith("mark|"):
        _, row_s, cat_s = data.split("|")
        row_num, cat_idx = int(row_s), int(cat_s)
        _, by_row = load_structure()
        item = by_row.get(row_num)
        mark = item["mark"] if item else f"Строка {row_num}"
        plan_str = f" (план: <b>{item['plan']:g} {item['unit']}</b>)" if item else ""
        await cq.edit_message_text(
            f"🔩 Элемент: <b>{mark}</b>{plan_str}
Что обновляем?",
            parse_mode="HTML",
            reply_markup=mode_keyboard(row_num, cat_idx),
        )
        return

    if data.startswith("mode|"):
        _, row_s, mode, cat_s = data.split("|")
        row_num, cat_idx = int(row_s), int(cat_s)
        _, by_row = load_structure()
        item = by_row.get(row_num)
        mark = item["mark"] if item else f"Строка {row_num}"
        mode_title = {
            "supply": "Поставка (+ ед.)",
            "akz": "АКЗ / огнезащита (%)",
            "set_mount": "Задать точное кол-во монтажа",
        }.get(mode, "Монтаж (+ ед.)")
        await cq.edit_message_text(
            f"✏️ <b>{mark}</b> — {mode_title}
Выберите значение или отправьте число:",
            parse_mode="HTML",
            reply_markup=values_keyboard(row_num, mode, cat_idx),
        )
        return

    if data.startswith("val|"):
        _, row_s, mode, op, raw_val, cat_s = data.split("|")
        row_num, cat_idx = int(row_s), int(cat_s)
        _, by_row = load_structure()
        item = by_row.get(row_num)
        mark = item["mark"] if item else f"Строка {row_num}"

        if raw_val == "custom":
            context.user_data["pending"] = {"row_num": row_num, "mode": mode, "cat_idx": cat_idx}
            await cq.message.reply_text("⌨️ Введите число (например, <code>3</code> или <code>50</code>):", parse_mode="HTML")
            return

        num = float(raw_val)
        val = num / 100.0 if mode == "akz" else num
        reply = apply_update(row_num, mode, op, val, author, f"Кнопка: {mode} {raw_val}")
        await cq.message.reply_text(
            reply,
            parse_mode="HTML",
            reply_markup=after_action_keyboard(row_num, cat_idx, mark),
        )


async def on_text(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if not update.message or not update.message.text:
        return
    text = update.message.text.strip()
    author = update.message.from_user.full_name or update.message.from_user.username or "Пользователь"

    pending = context.user_data.get("pending")
    if pending and re.match(r"^[+-]?\d+(?:[.,]\d+)?\s*%?$", text):
        context.user_data.pop("pending", None)
        row_num = pending["row_num"]
        mode = pending["mode"]
        cat_idx = pending["cat_idx"]
        num = float(text.replace(",", ".").replace("%", ""))
        val = (num / 100.0 if num > 1.0 else num) if mode == "akz" else num
        op = "set" if (mode == "akz" or text.startswith("=")) else "add"

        _, by_row = load_structure()
        mark = by_row.get(row_num, {}).get("mark", f"Строка {row_num}")
        reply = apply_update(row_num, mode, op, val, author, f"Ввод: {text}")
        await update.message.reply_text(
            reply,
            parse_mode="HTML",
            reply_markup=after_action_keyboard(row_num, cat_idx, mark),
        )
        return

    categories, _ = load_structure()
    await update.message.reply_text(
        "Выберите раздел конструкций кнопкой ниже:",
        reply_markup=categories_keyboard(categories),
    )


def main() -> None:
    if not BOT_TOKEN or not SHEET_ID:
        raise RuntimeError("Задайте переменные окружения TG_BOT_TOKEN и GOOGLE_SHEET_ID")
    app = Application.builder().token(BOT_TOKEN).build()
    app.add_handler(CommandHandler("start", cmd_start))
    app.add_handler(CommandHandler("status", cmd_status))
    app.add_handler(CommandHandler("export", cmd_export))
    app.add_handler(CallbackQueryHandler(on_callback))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, on_text))
    app.run_polling(drop_pending_updates=True)


if __name__ == "__main__":
    main()
