import html
import os
import math
import asyncio
import threading
import time
import random
import json
from types import SimpleNamespace
import calendar
import re
import io
import sqlite3
import logging
from datetime import datetime, timedelta, time as dt_time
from zoneinfo import ZoneInfo
from pathlib import Path

import pandas as pd
from telegram import Update, BotCommand, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.error import BadRequest
from telegram.ext import (
    Application, CommandHandler, MessageHandler, ConversationHandler, CallbackQueryHandler,
    ContextTypes, filters
)

logging.basicConfig(
    format="%(asctime)s %(levelname)s %(name)s: %(message)s",
    level=logging.INFO
)
logging.getLogger("httpx").setLevel(logging.WARNING)
log = logging.getLogger(__name__)

TOKEN = os.getenv("BOT_TOKEN")
OWNER_ID = os.getenv("OWNER_ID")
DB_PATH = os.getenv("DB_PATH", "/data/analytics.sqlite3")
DATE_WAIT = 1

# Automated Telegram group reports (Kyiv time).
REPORT_TZ = ZoneInfo("Europe/Kyiv")
GROUP_CHAT_ID = os.getenv("REPORT_GROUP_CHAT_ID", "").strip()

STORE_ORDER = [
    "Буча-Рітейл Парк", "Київ-Аладдін", "Київ-Аркадія",
    "Київ-Блокбастер", "Київ-Дрімтаун_new", "Київ-Квадрат",
    "Київ-Комод", "Київ-Лавіна Молл", "Київ-Материк",
    "Київ-Нью Вей", "Київ-Олімпійський", "Київ-Республіка Парк",
    "Київ-Ретровіль", "Київ-Хрещатик 21"
]

ALIASES = {
    "store": ["Склад", "Магазин", "ТТ"],
    "sales": ["Продажи", "Продажі", "Продажи $", "Продажі $", "Продажи, $", "Продажі, $"],
    "py": ["ПродажиPY", "ПродажіPY", "Продажи PY", "Продажі PY"],
    "direct": ["Прямые Продажи", "Прямі Продажі", "Прямые продажи"],
    "pickup": ["Пикап", "Пікап"],
    "services": ["Услуги, $", "Послуги, $", "Услуги", "Послуги"],
    "accessories": ["Акс, $", "Аксесуари, $", "Акс", "Аксесуари"],
    "plan": ["План", "План $", "ПланДень"]
}

def norm(value):
    return re.sub(r"\s+", " ", str(value).strip().lower().replace("\n", " "))

def find_col(df, aliases, required=True):
    lookup = {norm(c): c for c in df.columns}
    for alias in aliases:
        if norm(alias) in lookup:
            return lookup[norm(alias)]
    if required:
        raise ValueError("Не знайшов колонку: " + " / ".join(aliases))
    return None

def to_num(series):
    return pd.to_numeric(
        series.astype(str).str.replace(r"\s+", "", regex=True)
              .str.replace(",", ".", regex=False)
              .str.replace("$", "", regex=False),
        errors="coerce"
    ).fillna(0)

def read_report(raw: bytes, filename: str) -> pd.DataFrame:
    suffix = Path(filename).suffix.lower()
    if suffix in (".xlsx", ".xls"):
        df = pd.read_excel(io.BytesIO(raw), header=None)
    elif suffix == ".csv":
        try:
            df = pd.read_csv(io.BytesIO(raw), sep=None, engine="python", header=None, encoding="utf-8-sig")
        except UnicodeDecodeError:
            df = pd.read_csv(io.BytesIO(raw), sep=None, engine="python", header=None, encoding="cp1251")
    else:
        raise ValueError("Підтримуються лише XLSX, XLS та CSV.")
    header_row = None
    for index, row in df.iterrows():
        values = {norm(value) for value in row if pd.notna(value)}
        if (values.intersection(map(norm, ALIASES["store"]))
                and values.intersection(map(norm, ALIASES["sales"]))):
            header_row = index
            break
    if header_row is None:
        raise ValueError("Не знайшов заголовки магазину та продажів у таблиці.")
    df.columns = [str(c).strip() for c in df.loc[header_row]]
    df = df.loc[header_row + 1:].copy()
    df = df.dropna(subset=[find_col(df, ALIASES["store"])])

    cols = {
        key: find_col(df, aliases, required=(key != "plan"))
        for key, aliases in ALIASES.items()
    }
    out = pd.DataFrame()
    out["store"] = df[cols["store"]].astype(str).str.strip()
    for key in ("sales", "py", "direct", "pickup", "services", "accessories", "plan"):
        col = cols[key]
        out[key] = to_num(df[col]) if col else 0.0
    out = out[out["store"].notna() & (out["store"] != "")].copy()
    out = out.groupby("store", as_index=False).sum(numeric_only=True)
    return out

def db():
    Path(DB_PATH).parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS snapshots (
            report_date TEXT NOT NULL,
            store TEXT NOT NULL,
            sales REAL, py REAL, direct REAL, pickup REAL,
            services REAL, accessories REAL, plan REAL,
            PRIMARY KEY (report_date, store)
        )
    """)
    return conn

def get_snapshot(report_date):
    conn = db()
    df = pd.read_sql_query(
        "SELECT * FROM snapshots WHERE report_date = ?",
        conn, params=(report_date,)
    )
    conn.close()
    return df

def save_snapshot(report_date, df):
    conn = db()
    with conn:
        for _, row in df.iterrows():
            conn.execute("""
                INSERT OR REPLACE INTO snapshots
                (report_date, store, sales, py, direct, pickup, services, accessories, plan)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (report_date, row.store, row.sales, row.py, row.direct,
                  row.pickup, row.services, row.accessories, row.plan))
    conn.close()

def previous_snapshot(report_date):
    conn = db()
    row = conn.execute(
        "SELECT MAX(report_date) FROM snapshots WHERE report_date < ?",
        (report_date,)
    ).fetchone()
    conn.close()
    return row[0] if row and row[0] else None

def fmt(n):
    return f"${n:,.0f}".replace(",", " ")

def pct(n, d):
    return n / d * 100 if d else 0

def make_report(report_date, current, previous, previous_date):
    metrics = ["sales", "direct", "pickup", "py", "services", "accessories"]
    labels = {
        "sales": "Продажі", "direct": "Прямі", "pickup": "Пікап",
        "py": "Продажі PY", "services": "Послуги", "accessories": "Аксесуари"
    }
    cur = current.set_index("store")
    if previous is not None and not previous.empty:
        prev = previous.set_index("store")
        delta = cur[metrics].subtract(prev[metrics], fill_value=0)
        compare_text = f"Приріст за день: {previous_date} → {report_date}"
    else:
        prev = None
        delta = cur[metrics].copy()
        compare_text = "Перший звіт збережено як стартову базу. Денний приріст з'явиться після наступного звіту."

    totals = cur[metrics].sum()
    changes = delta.sum()
    plan = cur["plan"].sum()
    lines = [
        f"📊 РЕГІОН — {report_date}",
        compare_text,
        "",
        "ДЕННИЙ ПРИРІСТ" if prev is not None else "СТАРТОВІ НАКОПИЧУВАЛЬНІ ДАНІ"
    ]
    for m in metrics:
        lines.append(f"• {labels[m]}: {fmt(changes[m])}")
    report_day = datetime.strptime(report_date, "%Y-%m-%d")
    days_in_month = calendar.monthrange(report_day.year, report_day.month)[1]
    lines += ["", f"НАКОПИЧУВАЛЬНО З 01.{report_day.month:02d}"]
    for m in metrics:
        lines.append(f"• {labels[m]}: {fmt(totals[m])}")
    trend_frame = current.copy()
    for metric in PLAN_COLUMNS:
        trend_frame["cumulative_" + metric] = trend_frame[metric]
    trend_store = trend_frame.iloc[0].store if len(trend_frame) == 1 else None
    lines.extend(monthly_trend_lines({report_date: trend_frame}, trend_store))

    if prev is not None:
        lines += ["", "ПРИРІСТ ПРОДАЖІВ ПО МАГАЗИНАХ"]
        store_delta = delta["sales"].sort_values(ascending=False)
        for store, value in store_delta.items():
            lines.append(f"• {store}: {fmt(value)}")
    else:
        lines += ["", "Наступного дня надішли новий накопичувальний звіт — бот порівняє його з цією базою."]
    return "\n".join(lines)

def is_owner(update: Update) -> bool:
    return bool(OWNER_ID) and update.effective_user and str(update.effective_user.id) == str(OWNER_ID)

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_owner(update):
        await update.message.reply_text("Цей бот приватний і доступний лише власнику.")
        return
    await update.message.reply_text(
        "Вітаю! Я бот щоденної аналітики регіону.\n\n"
        "Надішли Excel або CSV зі звітом Power BI. "
        "У підписі до файлу вкажи дату звіту у форматі ДД.ММ.РРРР "
        "(наприклад, 15.11.2026).\n\n"
        "Перший файл буде стартовою базою, наступні — порівнюватиму з попередніми."
    )

async def help_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_owner(update):
        await update.message.reply_text("Цей бот приватний і доступний лише власнику.")
        return
    await update.message.reply_text(
        "Надішли файл XLSX, XLS або CSV з накопичувальними даними з 01 числа. "
        "У підписі вкажи дату зрізу, наприклад: 16.11.2026.\n"
        "Команда /status покаже останню збережену дату.\n"
        "/focus — фокуси й категорії: дата (місяць до місяця / Рік до Року), тиждень та Поточний місяць.\n"
        "/weeks — обрати тиждень за номером без порівняння.\n"
        "/week — порівняти календарні тижні."
    )

async def status(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_owner(update):
        await update.message.reply_text("Цей бот приватний і доступний лише власнику.")
        return
    frames = daily_frames()
    if frames:
        await update.message.reply_text("Денні звіти:\n" + "\n".join(f"{day} — {len(frame)} магазинів" for day, frame in list(frames.items())[-30:]))
        return
    conn = db()
    row = conn.execute("SELECT MAX(report_date) FROM snapshots").fetchone()
    conn.close()
    await update.message.reply_text(
        f"Останній збережений звіт: {row[0] or 'ще немає'}"
    )

async def dates_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_owner(update):
        return
    frames = daily_frames()
    if frames:
        await update.message.reply_text("Денні звіти:\n" + "\n".join(f"{day} — {len(frame)} магазинів" for day, frame in list(frames.items())[-30:]))
        return
    conn = db()
    try:
        rows = conn.execute(
            "SELECT report_date, COUNT(*) FROM snapshots GROUP BY report_date ORDER BY report_date DESC LIMIT 30"
        ).fetchall()
    finally:
        conn.close()
    lines = ["Останні збережені дати (до 30):"]
    lines.extend(f"{date} — {count} магазинів" for date, count in rows)
    await update.message.reply_text("\n".join(lines) if rows else "Звітів ще немає.")

async def report_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_owner(update):
        return
    if await daily_command(update, context, "report"):
        return
    conn = db()
    try:
        report_date = conn.execute("SELECT MAX(report_date) FROM snapshots").fetchone()[0]
    finally:
        conn.close()
    if not report_date:
        await update.message.reply_text("Спочатку надішли звіт.")
        return
    current = get_snapshot(report_date)
    prev_date = previous_snapshot(report_date)
    previous = get_snapshot(prev_date) if prev_date else None
    report = make_report(report_date, current, previous, prev_date)
    for offset in range(0, len(report), 4000):
        await update.message.reply_text(bold_report_percentages(report[offset:offset + 4000]), parse_mode="HTML")

async def store_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_owner(update):
        return
    if not context.args:
        await choose_store(update, "store")
        return
    if await daily_command(update, context, "store"):
        return
    conn = db()
    try:
        report_date = conn.execute("SELECT MAX(report_date) FROM snapshots").fetchone()[0]
    finally:
        conn.close()
    if not report_date:
        await update.message.reply_text("Спочатку надішли звіт.")
        return
    current = get_snapshot(report_date)
    query = norm(" ".join(context.args))
    stores = current["store"].tolist()
    if not query:
        await update.message.reply_text(
            "Введи назву, наприклад /store Ретровіль\n\nМагазини в останньому звіті:\n"
            + "\n".join(stores)
        )
        return
    exact = [name for name in stores if norm(name) == query]
    matches = exact or [name for name in stores if query in norm(name)]
    if len(matches) != 1:
        message = ("Уточни назву магазину:\n" + "\n".join(matches)
                   if matches else "Магазин не знайдено. /store покаже доступні назви.")
        await update.message.reply_text(message)
        return
    store = matches[0]
    current = current[current["store"] == store].copy()
    prev_date = previous_snapshot(report_date)
    previous = get_snapshot(prev_date) if prev_date else None
    if previous is not None:
        previous = previous[previous["store"] == store].copy()
    report = make_report(report_date, current, previous, prev_date)
    report = report.replace(f"📊 РЕГІОН — {report_date}", f"📊 {store} — {report_date}", 1)
    await update.message.reply_text(bold_report_percentages(report), parse_mode="HTML")

WEEK_METRICS = {
    "sales": "Продажі", "direct": "Прямі", "pickup": "Пікап",
    "services": "Послуги", "accessories": "Аксесуари",
}


def period_boundaries(start, end):
    """Split cumulative monthly data into differences within each month."""
    segments = []
    while start <= end:
        month_end = start.replace(day=calendar.monthrange(start.year, start.month)[1])
        segment_end = min(end, month_end)
        baseline = start - timedelta(days=1) if start.day > 1 else None
        segments.append((baseline, segment_end))
        start = segment_end + timedelta(days=1)
    return segments


def weekly_report(end, store=None):
    # Use the latest complete Monday–Sunday week covered by the report date.
    end -= timedelta(days=(end.weekday() + 1) % 7)
    current_start = end - timedelta(days=6)
    previous_end = current_start - timedelta(days=1)
    previous_start = previous_end - timedelta(days=6)
    periods = [period_boundaries(previous_start, previous_end),
               period_boundaries(current_start, end)]
    required = sorted({day for segments in periods for pair in segments
                       for day in pair if day is not None})
    snapshots = {day: get_snapshot(day.isoformat()) for day in required}
    missing = []
    for day, frame in snapshots.items():
        if store:
            frame = frame[frame["store"] == store]
            snapshots[day] = frame
        if frame.empty:
            missing.append(day.strftime("%d.%m.%Y"))
    if missing:
        return ("Для порівняння потрібні накопичувальні звіти з початку відповідного місяця "
                "по ці дати включно" + (f" для {store}" if store else "")
                + ":\n" + "\n".join(missing))
    store_sets = [set(frame["store"]) for frame in snapshots.values()]
    if any(names != store_sets[0] for names in store_sets[1:]):
        return ("Склад магазинів у звітах на граничні дати відрізняється. "
                "Завантаж повні звіти з однаковим переліком магазинів або скористайся /week назва_магазину.")
    totals = []
    for segments in periods:
        total = pd.Series(0.0, index=list(WEEK_METRICS))
        for baseline, segment_end in segments:
            total += snapshots[segment_end][list(WEEK_METRICS)].sum()
            if baseline is not None:
                total -= snapshots[baseline][list(WEEK_METRICS)].sum()
        totals.append(total)
    previous, current = totals
    lines = [f"📊 ТИЖДЕНЬ ДО ТИЖНЯ — {store or 'РЕГІОН'}",
             "Попередній: " + week_title(previous_start),
             "Останній повний: " + week_title(current_start),
             "", "Попередній → поточний | зміна"]
    for metric, label in WEEK_METRICS.items():
        lines.append(comparison_line(label, previous[metric], current[metric], money=True))
    for name in sorted(store_sets[0]):
        values = []
        for segments in periods:
            total = pd.Series(0.0, index=list(WEEK_METRICS))
            for baseline, segment_end in segments:
                frame = snapshots[segment_end]
                total += frame[frame.store == name][list(WEEK_METRICS)].sum()
                if baseline is not None:
                    frame = snapshots[baseline]
                    total -= frame[frame.store == name][list(WEEK_METRICS)].sum()
            values.append(pd.DataFrame([total]))
        actions = decline_actions(values[0], values[1], end, include_quality=False)
        if actions:
            lines.extend(["", f"План дій — {name}", "Цілі: повернення до рівня попереднього тижня.", *actions])
    conn = db()
    try:
        last = conn.execute("SELECT MAX(report_date) FROM snapshots").fetchone()[0]
    finally:
        conn.close()
    if last:
        latest_frame = get_snapshot(last)
        for metric in PLAN_COLUMNS:
            latest_frame["cumulative_" + metric] = latest_frame[metric]
        lines.extend(monthly_trend_lines({last: latest_frame}, store))
    return "\n".join(lines)


async def week_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_owner(update):
        return
    if not context.args:
        await choose_store(update, "week")
        return
    if await daily_command(update, context, "week"):
        return
    conn = db()
    try:
        latest = conn.execute("SELECT MAX(report_date) FROM snapshots").fetchone()[0]
    finally:
        conn.close()
    if not latest:
        await update.message.reply_text("Спочатку надішли звіт.")
        return
    args = list(context.args)
    end = datetime.strptime(latest, "%Y-%m-%d").date()
    if args and re.fullmatch(r"\d{2}\.\d{2}\.\d{4}", args[-1]):
        try:
            end = datetime.strptime(args.pop(), "%d.%m.%Y").date()
        except ValueError:
            await update.message.reply_text("Некоректна дата. Приклад: /week Ретровіль 15.11.2026")
            return
    query = norm(" ".join(args))
    store = None
    if query and query != "регіон":
        conn = db()
        try:
            stores = [row[0] for row in conn.execute("SELECT DISTINCT store FROM snapshots ORDER BY store")]
        finally:
            conn.close()
        exact = [name for name in stores if norm(name) == query]
        matches = exact or [name for name in stores if query in norm(name)]
        if len(matches) != 1:
            message = "Уточни назву:\n" + "\n".join(matches) if matches else "Магазин не знайдено. Перелік — /store."
            await update.message.reply_text(message)
            return
        store = matches[0]
    await update.message.reply_text(bold_report_percentages(weekly_report(end, store)), parse_mode="HTML")


def daily_db():
    conn = db()
    conn.execute("CREATE TABLE IF NOT EXISTS daily_reports (report_date TEXT PRIMARY KEY, payload TEXT NOT NULL)")
    return conn


def daily_frames():
    conn = daily_db()
    try:
        stored = {day: pd.read_json(io.StringIO(payload), orient="records")
                  for day, payload in conn.execute("SELECT report_date, payload FROM daily_reports ORDER BY report_date")}
    finally:
        conn.close()
    return derive_daily_sales(stored)


def derive_daily_sales(stored):
    # Stored sales are month-to-date snapshots; quality values are daily.
    result = {}
    metrics = list(WEEK_METRICS) + ["py"]
    for day, source in stored.items():
        frame = source.copy()
        for metric in metrics:
            frame["cumulative_" + metric] = frame[metric]
        report_day = datetime.strptime(day, "%Y-%m-%d").date()
        if report_day.day > 1:
            previous_date = (report_day - timedelta(days=1)).isoformat()
            previous = stored.get(previous_date)
            if previous is None:
                frame[metrics] = float("nan")
            else:
                baseline = previous.set_index("store")
                for metric in metrics:
                    frame[metric] = source[metric] - source.store.map(baseline[metric])
        result[day] = frame
    return result


def read_daily(raw):
    sheets = pd.read_excel(io.BytesIO(raw), sheet_name=None)
    sheets = {name.strip(): frame for name, frame in sheets.items()}
    if not {"Продажі", "Якісні"}.issubset(sheets):
        raise ValueError("Потрібні вкладки Продажі та Якісні.")
    buffer = io.BytesIO()
    sheets["Продажі"].to_excel(buffer, index=False)
    sales = read_report(buffer.getvalue(), "sales.xlsx")
    quality = sheets["Якісні"].copy()
    quality.columns = quality.columns.str.strip()
    quality = quality.dropna(subset=["Склад"])
    quality["store"] = quality["Склад"].astype(str).str.strip()
    if quality["store"].duplicated().any():
        raise ValueError("На вкладці Якісні повторюються магазини.")
    mapping = {"traffic": "Трафік загальний", "receipts": "Кіл-ть Чеків",
               "pudo": "Трафік PUDO", "ktc": "К-ть Товарів у Чеку", "quality_sales": "Сума, $"}
    for target, column in mapping.items():
        values = pd.to_numeric(quality[column].astype(str).str.replace(r"\s+", "", regex=True).str.replace(",", ".", regex=False), errors="coerce")
        if values.isna().any():
            raise ValueError(f"Порожні або некоректні числа у колонці {column}.")
        quality[target] = values
    if (quality[["traffic", "receipts", "pudo", "ktc"]] < 0).any().any():
        raise ValueError("Трафік, чеки та КТЧ мають бути невід’ємними.")
    if (quality.pudo > quality.traffic).any():
        raise ValueError("Трафік PUDO перевищує загальний трафік.")
    if set(sales.store) != set(quality.store):
        raise ValueError("Перелік магазинів на двох вкладках має збігатися.")
    quality["estimated_items"] = quality.ktc * quality.receipts
    return sales.merge(quality[["store", *mapping, "estimated_items"]], on="store", validate="one_to_one")


def daily_period(frames, start, end, store=None):
    days = [start + timedelta(days=i) for i in range((end-start).days+1)]
    missing = [day.isoformat() for day in days if day.isoformat() not in frames]
    if missing:
        raise ValueError("Бракує денних звітів: " + ", ".join(missing))
    selected = [frames[day.isoformat()] for day in days]
    if store:
        if any(store not in set(frame.store) for frame in selected):
            raise ValueError("Магазин відсутній у частині денних звітів.")
        selected = [frame[frame.store == store] for frame in selected]
    elif any(set(frame.store) != set(selected[0].store) for frame in selected):
        raise ValueError("Перелік магазинів у денних звітах відрізняється.")
    if any(frame[list(WEEK_METRICS)].isna().any().any() for frame in selected):
        raise ValueError("Для денних продажів бракує звіту за попередню дату або магазину в ньому. Завантаж також дату перед початком періоду.")
    return pd.concat(selected, ignore_index=True)


def quality_summary(frame):
    totals = frame.sum(numeric_only=True)
    traffic = totals.traffic - totals.pudo
    return {"Трафік": traffic, "Чеки": totals.receipts,
            "КОП, %": totals.receipts / traffic * 100 if traffic else None,
            "Середній чек, $": totals.quality_sales / totals.receipts if totals.receipts else None,
            "КТЧ ≈": totals.estimated_items / totals.receipts if totals.receipts else None}


def daily_plan_lines(frame, report_day, plans):
    days = calendar.monthrange(report_day.year, report_day.month)[1]
    lines = ["ПЛАН / ФАКТ ЗА ДЕНЬ", f"Денний план = місячний план ÷ {days}."]
    for metric, label in (("sales", "Оборот"), ("accessories", "Аксесуари"), ("services", "Послуги")):
        values, missing = [], []
        for _, row in frame.iterrows():
            value = plans.loc[row.store, metric] if row.store in plans.index else None
            if (value is None or pd.isna(value)) and metric == "sales":
                value = row.get("plan")
            if value is None or pd.isna(value):
                missing.append(row.store)
            else:
                values.append(float(value))
        daily_target = sum(values) / days if not missing else None
        if frame[metric].isna().any():
            target_text = f"план {fmt(daily_target)}; " if daily_target is not None else ""
            lines.append(f"⚪ {label}: {target_text}факт і виконання не визначені — потрібен звіт за {report_day-timedelta(days=1):%d.%m.%Y} для всіх магазинів.")
            continue
        actual = frame[metric].sum()
        if missing:
            lines.append(f"⚪ {label}: факт {fmt(actual)}; немає місячного плану для: " + ", ".join(missing))
            continue
        if daily_target <= 0:
            lines.append(f"⚪ {label}: план {fmt(daily_target)} / факт {fmt(actual)}; виконання у % не визначається за нульового плану.")
            continue
        fulfillment = actual / daily_target * 100
        difference = actual - daily_target
        if difference < -1e-9:
            status, icon = f"недовиконання {fmt(-difference)}", "🔴"
        elif difference > 1e-9:
            status, icon = f"перевиконання {fmt(difference)}", "🟢"
        else:
            status, icon = "план виконано", "🟢"
        lines.append(f"{icon} {label}: план {fmt(daily_target)} / факт {fmt(actual)}; виконання {fulfillment:.2f}%; {status}.")
    return lines



def daily_summary(frames, store=None):
    latest = max(frames)
    end = datetime.strptime(latest, "%Y-%m-%d").date()
    day = frames[latest]
    if store:
        day = day[day.store == store]
    if day.empty:
        raise ValueError("Магазин відсутній в останньому звіті.")
    lines = [f"📊 {store or 'РЕГІОН'} — {latest}", "ЗА ДЕНЬ"]
    plans = load_monthly_plans(latest[:7])
    lines.extend(daily_plan_lines(day, end, plans))
    lines.extend(["", "Інші показники за день:"])
    for metric, label in (("direct", "Прямі"), ("pickup", "Пікап")):
        if day[metric].isna().any():
            lines.append(f"• {label}: потрібен звіт за {end-timedelta(days=1):%d.%m.%Y}")
        else:
            lines.append(f"• {label}: {fmt(day[metric].sum())}")
    for label, value in quality_summary(day).items():
        lines.append(f"• {label}: {value:.2f}" if value is not None else f"• {label}: немає бази")
    lines.extend(monthly_trend_lines(frames, store, plans))
    return "\n".join(lines)


def week_title(start):
    year, number, _ = start.isocalendar()
    end = start + timedelta(days=6)
    return f"Тиждень {number} ({year}) · {start:%d.%m.%Y}–{end:%d.%m.%Y}"


def single_week_report(frames, monday, store=None):
    sunday = monday + timedelta(days=6)
    dates = sorted(day for day in frames if monday.isoformat() <= day <= sunday.isoformat())
    if not dates:
        return "За цей тиждень даних немає. Онови їх через /sync."
    start = datetime.strptime(dates[0], "%Y-%m-%d").date()
    end = datetime.strptime(dates[-1], "%Y-%m-%d").date()
    lines = [f"📊 {store or 'РЕГІОН'}", week_title(monday)]
    if len(dates) < 7:
        lines.append(f"Неповний тиждень: дані за {start:%d.%m}–{end:%d.%m.%Y} ({len(dates)} із 7 днів).")
    frame = daily_period(frames, start, end, store)
    for metric, label in WEEK_METRICS.items():
        lines.append(f"• {label}: {fmt(frame[metric].sum())}")
    sales = frame.sales.sum()
    for metric, label in (("direct", "Частка прямих"), ("pickup", "Частка пікап"),
                          ("accessories", "Частка аксесуарів"), ("services", "Частка послуг")):
        value = f"{frame[metric].sum() / sales * 100:.2f}%" if sales else "немає бази"
        lines.append(f"• {label}: {value}")
    for label, value in quality_summary(frame).items():
        lines.append(f"• {label}: {value:.2f}" if value is not None else f"• {label}: немає бази")
    lines.extend(monthly_trend_lines(frames, store))
    return "\n".join(lines)


async def weeks_menu(message, page=0):
    frames = daily_frames()
    mondays = sorted({(datetime.strptime(day, "%Y-%m-%d").date() -
                       timedelta(days=datetime.strptime(day, "%Y-%m-%d").weekday()))
                      for day in frames}, reverse=True)
    if not mondays:
        await message.reply_text("Спочатку онови дані через /sync.")
        return
    page = min(max(page, 0), (len(mondays)-1)//12)
    buttons = [[InlineKeyboardButton(week_title(day), callback_data=f"wsdate:{day.isoformat()}")]
               for day in mondays[page*12:(page+1)*12]]
    nav = []
    if page:
        nav.append(InlineKeyboardButton("Новіші", callback_data=f"wspage:{page-1}"))
    if (page+1)*12 < len(mondays):
        nav.append(InlineKeyboardButton("Старіші", callback_data=f"wspage:{page+1}"))
    if nav:
        buttons.append(nav)
    await message.reply_text("Обери тиждень (Пн–Нд):", reply_markup=InlineKeyboardMarkup(buttons))


async def weeks_cmd(update, context):
    if is_owner(update):
        await weeks_menu(update.message)


async def weeks_selected(update, context):
    query = update.callback_query
    if not is_owner(update):
        await query.answer("Доступ лише власнику.", show_alert=True)
        return
    await query.answer()
    action, value = query.data.split(":", 1)
    if action == "wspage":
        await weeks_menu(query.message, int(value))
        return
    frames = daily_frames()
    if action == "wsdate":
        monday = datetime.strptime(value, "%Y-%m-%d").date()
        sunday = monday + timedelta(days=6)
        names = sorted({name for day, frame in frames.items()
                        if value <= day <= sunday.isoformat() for name in frame.store})
        if not names:
            await query.message.reply_text("Даних немає. Відкрий /weeks знову.")
            return
        import uuid
        menu_id = uuid.uuid4().hex[:12]
        menus = context.user_data.setdefault("week_menus", {})
        menus[menu_id] = (value, names)
        if len(menus) > 50:
            del menus[next(iter(menus))]
        buttons = [[InlineKeyboardButton("Увесь регіон", callback_data=f"wspick:{menu_id}:-1")]]
        buttons.extend([InlineKeyboardButton(name, callback_data=f"wspick:{menu_id}:{index}")]
                       for index, name in enumerate(names))
        await query.message.reply_text(week_title(monday) + "\nОбери магазин або регіон:",
                                       reply_markup=InlineKeyboardMarkup(buttons))
        return
    menu_id, index = value.split(":")
    menu = context.user_data.get("week_menus", {}).get(menu_id)
    index = int(index)
    if menu is None or index < -1 or index >= len(menu[1]):
        await query.message.reply_text("Відкрий вибір тижня знову через /weeks.")
        return
    monday = datetime.strptime(menu[0], "%Y-%m-%d").date()
    try:
        report = single_week_report(frames, monday, menu[1][index] if index >= 0 else None)
    except ValueError as exc:
        report = str(exc)
    for offset in range(0, len(report), 3500):
        await query.message.reply_text(bold_report_percentages(report[offset:offset+3500]), parse_mode="HTML")




PLAN_COLUMNS = {"sales": "План обороту", "accessories": "План аксесуарів", "services": "План послуг"}


def parse_monthly_plans(frame):
    required = ["Місяць", "Склад", *PLAN_COLUMNS.values()]
    if any(column not in frame.columns for column in required):
        raise ValueError("Вкладка Плани: потрібні колонки " + ", ".join(required))
    records, seen = [], set()
    for _, row in frame.iterrows():
        if all(pd.isna(row[c]) or str(row[c]).strip() == "" for c in required):
            continue
        name = str(row["Склад"]).strip() if pd.notna(row["Склад"]) else ""
        month = str(row["Місяць"]).strip()
        try:
            month = datetime.strptime(month, "%m.%Y").strftime("%Y-%m")
        except ValueError:
            raise ValueError(f"Вкладка Плани: місяць для {name or 'рядка'} має бути текстом ММ.РРРР, наприклад 11.2026.")
        if not name:
            raise ValueError("Вкладка Плани: заповни Склад.")
        if (month, name) in seen:
            raise ValueError(f"Вкладка Плани: повтор магазину {name} за {month}.")
        seen.add((month, name))
        values = []
        for column in PLAN_COLUMNS.values():
            raw = row[column]
            if pd.isna(raw) or str(raw).strip() == "":
                values.append(None)
                continue
            try:
                value = float(re.sub(r"\s+", "", str(raw)).replace(",", "."))
            except ValueError:
                raise ValueError(f"Вкладка Плани: {name}, {column} — потрібне число в доларах.")
            if not math.isfinite(value) or value < 0:
                raise ValueError(f"Вкладка Плани: {name}, {column} — план має бути невід’ємним числом.")
            values.append(value)
        records.append((month, name, *values))
    return records


def monthly_plans_db(conn):
    conn.execute("CREATE TABLE IF NOT EXISTS monthly_plans (month TEXT, store TEXT, sales REAL, accessories REAL, services REAL, PRIMARY KEY(month, store))")


def load_monthly_plans(month):
    conn = db()
    try:
        monthly_plans_db(conn)
        return pd.read_sql_query("SELECT * FROM monthly_plans WHERE month = ?", conn, params=(month,)).set_index("store")
    finally:
        conn.close()


def monthly_trend_lines(frames, store=None, plans=None):
    if not frames:
        return ["Місячний тренд: немає даних."]
    latest = max(frames)
    day = datetime.strptime(latest, "%Y-%m-%d").date()
    frame = frames[latest]
    if store:
        frame = frame[frame.store == store]
    lines = ["", f"📈 Місячний тренд на {day:%d.%m.%Y} — {store or 'РЕГІОН'}",
             f"Місяць {day:%m.%Y}; минуло {day.day} із {calendar.monthrange(day.year, day.month)[1]} днів."]
    if frame.empty:
        return lines + ["Магазин відсутній у звіті за останню відому дату."]
    if plans is None:
        plans = load_monthly_plans(latest[:7])
    for metric, label in (("sales", "Оборот"), ("accessories", "Аксесуари"), ("services", "Послуги")):
        actuals = frame["cumulative_" + metric]
        if actuals.isna().any():
            lines.append(f"⚪ {label}: неповні дані факту.")
            continue
        actual = actuals.sum()
        targets, missing = [], []
        for _, row in frame.iterrows():
            value = plans.loc[row.store, metric] if row.store in plans.index else None
            # Preserve the existing turnover plan when the new tab has no override.
            if (value is None or pd.isna(value)) and metric == "sales":
                value = row.get("plan")
            if value is None or pd.isna(value):
                missing.append(row.store)
            else:
                targets.append(float(value))
        if missing:
            lines.append(f"⚪ {label}: факт {fmt(actual)}; немає плану для: " + ", ".join(missing))
            continue
        target = sum(targets)
        if target <= 0:
            lines.append(f"⚪ {label}: факт {fmt(actual)}; план {fmt(target)} — тренд не визначається.")
            continue
        forecast = actual / day.day * calendar.monthrange(day.year, day.month)[1]
        trend = forecast / target * 100
        icon = "🟢" if trend >= 100 else "🔴"
        lines.append(f"{icon} {label}: факт {fmt(actual)} / план {fmt(target)}; виконання {actual/target*100:.2f}%; тренд {trend:.2f}% (прогноз {fmt(forecast)}).")
    return lines



def comparison_line(label, old, new, money=False):
    if old is None or new is None or pd.isna(old) or pd.isna(new):
        return f"⚪ {label}: немає бази для порівняння"
    delta = new - old
    icon = "🟢" if delta > 1e-9 else "🔴" if delta < -1e-9 else "⚪"
    change = f"{delta / old * 100:+.2f}%" if old > 0 else "немає бази для %"
    values = f"{fmt(old)} → {fmt(new)}" if money else f"{old:.2f} → {new:.2f}"
    points = f"; {delta:+.2f} в.п." if label == "КОП, %" else ""
    return f"{icon} {label}: {values} ({change}{points})"


def decline_actions(before, after, end, include_quality=True):
    # Targets restore the previous week's level; they are not forecasts.
    actions = []
    checkpoint = end + timedelta(days=3)
    deadline = end + timedelta(days=7)
    control = f"Контроль {checkpoint:%d.%m}: перевірка 5 чеків і консультацій; підсумок {deadline:%d.%m.%Y}."
    tactics = {
        "direct": ("Оборот прямий", "Керуючому виділити продавця для активних консультацій у пікові години та відпрацювати з командою пропозицію комплекту."),
        "services": ("Послуги", "Керуючому відпрацювати з командою презентацію доречної послуги до основного товару; на контрольній точці розібрати причини відмов."),
        "accessories": ("Аксесуари", "Керуючому сформувати комплекти аксесуарів до ходових моделей, перевірити наявність і закріпити пропозицію комплекту на консультації."),
    }
    for metric, (label, action) in tactics.items():
        old, new = before[metric].sum(), after[metric].sum()
        if new < old - 1e-9:
            actions.append(f"🔴 {label}: {action} Ціль на наступний тиждень — {fmt(old)} (+{fmt(old-new)} до поточного). {control}")
    if include_quality:
        oldq, newq = quality_summary(before), quality_summary(after)
        tactics_q = {
            "КОП, %": ("КОП", "%", "Керуючому організувати парні консультації у пікові години та на контрольній точці розібрати 5 незавершених продажів."),
            "Середній чек, $": ("Середній чек", " $", "Керуючому відпрацювати з продавцями презентацію дорожчої альтернативи й комплекту під потребу клієнта."),
            "КТЧ ≈": ("КТЧ", "", "Керуючому підготувати по 2 доречні доповнення до ходових товарів та відпрацювати їх пропозицію в команді."),
        }
        for key, (label, unit, action) in tactics_q.items():
            old, new = oldq[key], newq[key]
            if old is not None and new is not None and new < old - 1e-9:
                gap_unit = " в.п." if key == "КОП, %" else unit
                actions.append(f"🔴 {label}: {action} Ціль на наступний тиждень — {old:.2f}{unit} (+{old-new:.2f}{gap_unit} до поточного). {control}")
    return actions


def daily_week(frames, end, store=None):
    end -= timedelta(days=(end.weekday()+1)%7)
    current = daily_period(frames, end-timedelta(days=6), end, store)
    previous = daily_period(frames, end-timedelta(days=13), end-timedelta(days=7), store)
    lines = [f"📊 {store or 'РЕГІОН'} — календарні тижні",
             "Попередній: " + week_title(end-timedelta(days=13)),
             "Поточний: " + week_title(end-timedelta(days=6)),
             "Попередній → поточний | зміна"]
    for metric, label in WEEK_METRICS.items():
        lines.append(comparison_line(label, previous[metric].sum(), current[metric].sum(), money=True))
    oldq, newq = quality_summary(previous), quality_summary(current)
    for label in oldq:
        lines.append(comparison_line(label, oldq[label], newq[label]))
    lines.extend(monthly_trend_lines(frames, store))
    for name in sorted(set(current.store)):
        before, after = previous[previous.store == name], current[current.store == name]
        if before.empty:
            continue
        actions = decline_actions(before, after, end)
        if actions:
            lines.extend(["", f"План дій — {name}",
                          "Цілі: повернення до рівня попереднього тижня.", *actions])
    return "\n".join(lines)



def monthly_store_summary(frames, store=None, plans=None):
    latest = max(frames)
    end = datetime.strptime(latest, "%Y-%m-%d").date()
    start = end.replace(day=1)
    current = frames[latest]
    if store:
        current = current[current.store == store]
    if current.empty:
        raise ValueError("Магазин відсутній у звіті за останню завантажену дату.")
    lines = [f"📊 {store or 'РЕГІОН'} — З ПОЧАТКУ МІСЯЦЯ",
             f"{start:%d.%m.%Y}–{end:%d.%m.%Y}"]
    trend = monthly_trend_lines(frames, store, plans)
    lines.extend(trend[1:])
    sales = current.cumulative_sales.sum()
    lines.extend(["", "Продажі за місяць:"])
    for metric, label in (("direct", "Прямий оборот"), ("pickup", "Пікап")):
        value = current["cumulative_" + metric].sum()
        share = f"; частка {value/sales*100:.2f}%" if sales else ""
        lines.append(f"• {label}: {fmt(value)}{share}")
    for metric, label in (("accessories", "Частка аксесуарів"), ("services", "Частка послуг")):
        value = current["cumulative_" + metric].sum()
        lines.append(f"• {label}: {value/sales*100:.2f}%" if sales else f"• {label}: немає бази")
    lines.extend(["", "Якісні показники з початку місяця:"])
    selected, missing = [], []
    expected_names = set(current.store)
    for offset in range(end.day):
        day = (start + timedelta(days=offset)).isoformat()
        frame = frames.get(day)
        if frame is None:
            missing.append(day)
            continue
        if store:
            frame = frame[frame.store == store]
        if frame.empty or set(frame.store) != expected_names:
            missing.append(day)
            continue
        selected.append(frame)
    if missing:
        lines.append("Не розраховано за повний період: бракує звітів або магазинів за " + ", ".join(missing) + ".")
    else:
        # Quality columns are daily: aggregate totals, then calculate weighted ratios.
        quality = quality_summary(pd.concat(selected, ignore_index=True))
        for label, value in quality.items():
            lines.append(f"• {label}: {value:.2f}" if value is not None else f"• {label}: немає бази")
    return "\n".join(lines)



async def daily_command(update, context, mode):
    frames=daily_frames()
    if not frames:
        return False
    args=list(context.args) if mode in ('store','week') else []
    end=datetime.strptime(max(frames), '%Y-%m-%d').date()
    try:
        if mode=='week' and args and re.fullmatch(r'\d{2}\.\d{2}\.\d{4}',args[-1]):
            end=datetime.strptime(args.pop(),'%d.%m.%Y').date()
        query=norm(' '.join(args)); store=None
        if query and query!='регіон':
            names=sorted({name for frame in frames.values() for name in frame.store})
            matches=[name for name in names if norm(name)==query] or [name for name in names if query in norm(name)]
            if len(matches)!=1:
                raise ValueError('Уточни магазин: '+', '.join(matches or names))
            store=matches[0]
        if mode=='store' and not query:
            result='Приклад: /store Материк\n'+'\n'.join(frames[max(frames)].store)
        elif mode=='week':
            result=daily_week(frames,end,store)
        elif mode=='store':
            result=monthly_store_summary(frames,store)
        else:
            result=daily_summary(frames,store)
    except ValueError as exc:
        result=str(exc)
    for offset in range(0,len(result),3500):
        await update.message.reply_text(bold_report_percentages(result[offset:offset+3500]), parse_mode="HTML")
    return True


async def choose_store(update, mode):
    frames = daily_frames()
    if frames:
        names = sorted(frames[max(frames)].store.tolist())
    else:
        conn = db()
        try:
            names = [row[0] for row in conn.execute(
                "SELECT store FROM snapshots WHERE report_date = (SELECT MAX(report_date) FROM snapshots) ORDER BY store"
            )]
        finally:
            conn.close()
    if not names:
        await update.message.reply_text("Спочатку надішли звіт.")
        return
    buttons = [[InlineKeyboardButton("Увесь регіон", callback_data=f"pick:{mode}:регіон")]]
    buttons.extend([InlineKeyboardButton(name, callback_data=f"pick:{mode}:{name}")] for name in names)
    await update.message.reply_text("Обери магазин або регіон:", reply_markup=InlineKeyboardMarkup(buttons))


async def store_selected(update, context):
    query = update.callback_query
    if not is_owner(update):
        await query.answer("Доступ лише власнику.", show_alert=True)
        return
    await query.answer()
    _, mode, name = query.data.split(":", 2)
    selected_update = SimpleNamespace(message=query.message, effective_user=update.effective_user)
    context.args = [name]
    if mode == "week":
        await week_cmd(selected_update, context)
    elif name == "регіон":
        if not await daily_command(selected_update, context, "store"):
            await report_cmd(selected_update, context)
    else:
        await store_cmd(selected_update, context)


async def day_menu(message, page=0):
    frames = daily_frames()
    dates = sorted(frames, reverse=True)
    if not dates:
        await message.reply_text("Спочатку завантаж Excel із вкладками Продажі та Якісні.")
        return
    page = min(max(page, 0), (len(dates)-1)//20)
    buttons = [[InlineKeyboardButton(datetime.strptime(day, "%Y-%m-%d").strftime("%d.%m.%Y"),
                                     callback_data=f"daydate:{day}")]
               for day in dates[page*20:(page+1)*20]]
    navigation = []
    if page:
        navigation.append(InlineKeyboardButton("Новіші дати", callback_data=f"daypage:{page-1}"))
    if (page+1)*20 < len(dates):
        navigation.append(InlineKeyboardButton("Старіші дати", callback_data=f"daypage:{page+1}"))
    if navigation:
        buttons.append(navigation)
    await message.reply_text("Обери дату звіту:", reply_markup=InlineKeyboardMarkup(buttons))


async def day_stores(message, day, context):
    frames = daily_frames()
    if day not in frames:
        await message.reply_text("За цю дату звіту немає. Вибери іншу дату через /day.")
        return
    names = sorted(frames[day].store.tolist())
    # Each menu keeps its own mapping, so older buttons remain unambiguous.
    import uuid
    menu_id = uuid.uuid4().hex[:12]
    menus = context.user_data.setdefault("day_menus", {})
    menus[menu_id] = (day, names)
    if len(menus) > 50:
        del menus[next(iter(menus))]
    buttons = [[InlineKeyboardButton("Увесь регіон", callback_data=f"daypick:{menu_id}:-1")]]
    buttons.extend([InlineKeyboardButton(name, callback_data=f"daypick:{menu_id}:{index}")]
                   for index, name in enumerate(names))
    await message.reply_text(f"{day} — обери магазин або регіон:", reply_markup=InlineKeyboardMarkup(buttons))


async def day_cmd(update, context):
    if not is_owner(update):
        return
    if not context.args:
        await day_menu(update.message)
        return
    try:
        day = datetime.strptime(context.args[0], "%d.%m.%Y").date().isoformat()
    except ValueError:
        await update.message.reply_text("Приклад: /day 03.11.2026. Або натисни /day для вибору дати.")
        return
    await day_stores(update.message, day, context)


async def day_selected(update, context):
    query = update.callback_query
    if not is_owner(update):
        await query.answer("Доступ лише власнику.", show_alert=True)
        return
    await query.answer()
    action, value = query.data.split(":", 1)
    if action == "daypage":
        await day_menu(query.message, int(value))
    elif action == "daydate":
        await day_stores(query.message, value, context)
    else:
        menu_id, index = value.split(":")
        menu = context.user_data.get("day_menus", {}).get(menu_id)
        if menu is None:
            await query.message.reply_text("Відкрий вибір дати знову через /day.")
            return
        day, names = menu
        index = int(index)
        if index < -1 or index >= len(names):
            await query.message.reply_text("Відкрий вибір дати знову через /day.")
            return
        frames = daily_frames()
        if day not in frames:
            await query.message.reply_text("За цю дату звіту немає.")
            return
        try:
            report = daily_summary({date: frame for date, frame in frames.items() if date <= day},
                                   names[index] if index >= 0 else None)
        except ValueError as exc:
            report = str(exc)
        for offset in range(0, len(report), 3500):
            await query.message.reply_text(bold_report_percentages(report[offset:offset+3500]), parse_mode="HTML")


SALES_SHEET_ID = "1JmXrIBABlzrUFG5IsOgjTD_rG7zbAzvdLBnB4FDlqnE"
QUALITY_SHEET_ID = "18snM8aRqhGmnws4Fx7UbyXzAKexpVzl5p60nEAKJaNQ"
PLANS_SHEET_ID = "1vPS13rER8_vzJxKkoKaDHcrWTcxjntQXJFEgLBu8w50"


def sheet_dates(metadata):
    dates = {}
    for sheet in metadata.get("sheets", []):
        title = sheet["properties"]["title"]
        try:
            day = datetime.strptime(title.strip(), "%d.%m.%Y").date().isoformat()
        except ValueError:
            continue
        if day in dates:
            raise ValueError(f"Дві вкладки позначають одну дату {day}. Залиш одну вкладку на дату.")
        dates[day] = title
    return dates


# Serialize Google Sheets requests across manual and scheduled jobs.
_google_request_lock = threading.Lock()

def google_get(session, url, **kwargs):
    import requests
    with _google_request_lock:
        for attempt in range(6):
            try:
                response = session.get(url, **kwargs)
                if response.status_code not in (429, 500, 502, 503, 504):
                    return response
                if attempt == 5:
                    response.raise_for_status()
                delay = min(60, 2 ** (attempt + 1)) + random.random()
                try:
                    delay = max(delay, float(response.headers.get('Retry-After', 0)))
                except ValueError:
                    pass
            except (requests.exceptions.ConnectionError, requests.exceptions.Timeout):
                if attempt == 5:
                    raise
                delay = min(60, 2 ** (attempt + 1)) + random.random()
            log.warning('Google request retry %s/5 in %.1fs', attempt + 1, delay)
            time.sleep(delay)


def google_batch(session, sheet_id, ranges):
    result = []
    for start in range(0, len(ranges), 40):
        chunk = ranges[start:start+40]
        response = google_get(session, f'https://sheets.googleapis.com/v4/spreadsheets/{sheet_id}/values:batchGet',
                              params={'ranges': chunk, 'valueRenderOption': 'UNFORMATTED_VALUE', 'dateTimeRenderOption': 'SERIAL_NUMBER'}, timeout=90)
        response.raise_for_status()
        values = response.json().get('valueRanges', [])
        if len(values) != len(chunk):
            raise ValueError('Google Sheets: неповна відповідь batchGet.')
        result.extend(v.get('values', []) for v in values)
    return result


def sheet_range(title):
    return "'" + title.replace("'", "''") + "'"


def google_table(session, sheet_id, title):
    from urllib.parse import quote
    escaped = "'" + title.replace("'", "''") + "'"
    response = google_get(session, 
        f"https://sheets.googleapis.com/v4/spreadsheets/{sheet_id}/values/{quote(escaped, safe='')}",
        params={"valueRenderOption": "UNFORMATTED_VALUE"}, timeout=45)
    response.raise_for_status()
    return google_rows(response.json().get("values", []), title)


def google_rows(rows, title):
    for index, row in enumerate(rows):
        if "Склад" in [str(value).strip() for value in row]:
            header = [str(value).strip() for value in row]
            body = rows[index+1:]
            if any(len(values) > len(header) for values in body):
                raise ValueError(f"Зайві колонки у вкладці {title}.")
            return pd.DataFrame([values + [None]*(len(header)-len(values)) for values in body], columns=header)
    raise ValueError(f"У вкладці {title} не знайдено заголовок Склад.")


def fetch_monthly_plans(session, only_month=None):
    response = google_get(session, f"https://sheets.googleapis.com/v4/spreadsheets/{PLANS_SHEET_ID}",
                           params={"fields": "sheets.properties.title"}, timeout=45)
    response.raise_for_status()
    months = {}
    for sheet in response.json().get("sheets", []):
        title = sheet["properties"]["title"]
        if not re.fullmatch(r"\d{2}\.\d{4}", title.strip()):
            continue
        try:
            month = datetime.strptime(title.strip(), "%m.%Y").strftime("%m.%Y")
        except ValueError:
            raise ValueError(f"Таблиця планів: некоректний місяць у назві вкладки {title}.")
        if month in months:
            raise ValueError(f"Таблиця планів: дві вкладки за {month}. Залиш одну.")
        months[month] = title
    if not months:
        raise ValueError("Таблиця планів: назви вкладки місяцями у форматі ММ.РРРР, наприклад 11.2026.")
    records = []
    if only_month and only_month not in months:
        raise ValueError(f"У таблиці планів немає вкладки {datetime.strptime(only_month, chr(37)+chr(89)+chr(37)+chr(109)):%m.%Y}.")
    for month, title in months.items():
        if only_month and month != only_month:
            continue
        try:
            frame = google_table(session, PLANS_SHEET_ID, title)
            frame = frame.loc[~frame.apply(lambda row: all(pd.isna(v) or str(v).strip() == "" for v in row), axis=1)].copy()
            frame["Місяць"] = month
            records.extend(parse_monthly_plans(frame))
        except ValueError as exc:
            raise ValueError(f"Плани за {month}: {exc}") from exc
    return records


_lock_sync_google_sheets = threading.Lock()

def sync_google_sheets():
    with _lock_sync_google_sheets:
        return _sync_google_sheets()

def _sync_google_sheets():
    from google.oauth2.service_account import Credentials
    from google.auth.transport.requests import AuthorizedSession
    config = os.getenv("GOOGLE_SERVICE_ACCOUNT_JSON")
    if not config:
        raise ValueError("Додай GOOGLE_SERVICE_ACCOUNT_JSON у змінні Railway та надай службовому акаунту доступ до всіх трьох таблиць.")
    credentials = Credentials.from_service_account_info(json.loads(config), scopes=["https://www.googleapis.com/auth/spreadsheets.readonly"])
    with AuthorizedSession(credentials) as session:
        calendars = []
        for sheet_id in (SALES_SHEET_ID, QUALITY_SHEET_ID):
            response = google_get(session, f"https://sheets.googleapis.com/v4/spreadsheets/{sheet_id}",
                                   params={"fields": "sheets.properties.title"}, timeout=45)
            response.raise_for_status()
            metadata = response.json()
            calendars.append(sheet_dates(metadata))
        sales_dates, quality_dates = calendars
        common = sorted(set(sales_dates) & set(quality_dates))
        if not common:
            raise ValueError("Немає спільних дат. Назви вкладки в обох таблицях однаково, наприклад 01.11.2026.")
        plans = fetch_monthly_plans(session)
        prepared = []
        sales_rows = google_batch(session, SALES_SHEET_ID, [sheet_range(sales_dates[d]) for d in common])
        quality_rows = google_batch(session, QUALITY_SHEET_ID, [sheet_range(quality_dates[d]) for d in common])
        for day, sr, qr in zip(common, sales_rows, quality_rows):
            sales = google_rows(sr, sales_dates[day])
            quality = google_rows(qr, quality_dates[day])
            buffer = io.BytesIO()
            with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
                sales.to_excel(writer, sheet_name="Продажі", index=False)
                quality.to_excel(writer, sheet_name="Якісні", index=False)
            try:
                frame = read_daily(buffer.getvalue())
                if frame.empty:
                    raise ValueError("Таблиця порожня.")
            except (ValueError, KeyError) as exc:
                raise ValueError(f"Перевір вкладки за {day}: {exc}") from exc
            prepared.append((day, frame.to_json(orient="records", force_ascii=False)))
    conn = daily_db()
    try:
        with conn:
            monthly_plans_db(conn)
            conn.executemany("INSERT OR REPLACE INTO daily_reports VALUES (?, ?)", prepared)
            conn.execute("DELETE FROM monthly_plans")
            conn.executemany("INSERT INTO monthly_plans VALUES (?, ?, ?, ?, ?)", plans)
    finally:
        conn.close()
    unpaired = sorted(set(sales_dates) ^ set(quality_dates))
    result = f"Оновлено {len(prepared)} дат. Остання дата — {common[-1]}. Перегляд — /day або /report."
    result += f"\nПлани: завантажено {len(plans)} рядків із окремої таблиці."
    if unpaired:
        result += "\nПропущені дати без пари вкладок: " + ", ".join(unpaired)
    return result


FOCUS_SHEET_ID = "1oGoXLgzy7sIp7tqg2oiziix3ImYZaFuyBnC-3CqfJ5Q"
# Accepted headers prevent copied historical blocks of unrelated products being imported.
FOCUS_CONFIG = {
    "ЕЗ": ("ЕЗ", "шт.", {"ез"}),
    "ТВ": ("ТВ", "шт.", {"тв", "телевізори", "телевізор"}),
    "Монітори": ("Монітори", "шт.", {"монітори", "монітор"}),
    "Скріни": ("Скріни", "шт.", {"скрін"}),
    "Вуха1": ("Вуха", "шт.", {"вуха"}),
    "Вуха 2е": ("Вуха 2е", "шт.", {"вуха 2е"}),
    "Реф Епл": ("Реф Епл", "шт.", {"реф"}),
    "Реф Самсунг": ("Реф Самсунг", "шт.", {"реф"}),
    "Павери": ("Павери", "шт.", {"павери"}),
    "Носії1": ("Носії", "шт.", {"носії"}),
    "Android": ("Android", "шт.", {"андроїд"}),
    "Самсунг": ("Самсунг", "шт.", {"самсунг"}),
    "Айфон": ("Айфон", "шт.", {"айфон"}),
    "Ноутбуки": ("Ноутбуки", "шт.", {"ноути", "ноутбуки"}),
    "PlayStation": ("PlayStation", "шт.", {"ps", "playstation"}),
    "Акс PS": ("Акс PS", "шт.", {"акс ps"}),
    "Закази з магазину": ("Замовлення з магазину", "$", {"закази з магазину"}),
    "Виторг місяць + рік": ("Виторг", "$", {"оборот $"}),
}


def focus_header(value):
    return re.sub(r"^(штуки|шт\.?)\s*", "", str(value).strip().lower()).strip()


def focus_month(value):
    if isinstance(value, datetime):
        return value.year, value.month
    if isinstance(value, (int, float)) and 30000 < value < 80000:
        date = datetime(1899, 12, 30) + timedelta(days=value)
        return date.year, date.month
    for pattern in ("%m.%Y", "%d.%m.%Y", "%Y-%m-%d", "%m/%d/%Y"):
        try:
            date = datetime.strptime(str(value).strip(), pattern)
            return date.year, date.month
        except ValueError:
            pass
    return None


def parse_focus_sheets(sheets, warnings=None):
    warnings = warnings if warnings is not None else []
    result = {}
    conflicts = set()

    def add_record(identity, record, title):
        if identity in conflicts:
            return
        if identity in result:
            if result[identity] == record:
                return
            conflicts.add(identity)
            result.pop(identity)
            warnings.append(f"{title}: {identity[0]} за {identity[1]} — різні значення в дублях; пропущено.")
            return
        result[identity] = record
    found = set()
    for title, rows in sheets.items():
        key = title.strip()
        if key in FOCUS_CONFIG:
            category, unit, headers = FOCUS_CONFIG[key]
        else:
            category, unit, headers = key, "шт.", set()
            for row in rows[:5]:
                for c, value in enumerate(row):
                    if norm(value) == "день" and c+2 < len(row) and focus_month(row[c+2]):
                        header = str(row[c+1]).strip()
                        if re.match(r"^(штуки|шт\.?)", header, re.I) or norm(header) == norm(key):
                            headers.add(focus_header(header))
            if not headers:
                log.warning("Unknown focus layout: %s", title)
                continue
        found.add(key)
        for r, row in enumerate(rows[:5]):
            for c, value in enumerate(row):
                if str(value).strip().lower() != "день" or c + 2 >= len(row):
                    continue
                if focus_header(row[c+1]) not in headers:
                    continue
                month = focus_month(row[c+2])
                if month is None:
                    raise ValueError(f"Фокуси: {title}, не розпізнав місяць у колонці {c+3}.")
                for values in rows[r+1:r+32]:
                    if c+1 >= len(values):
                        continue
                    raw_day, raw = values[c], values[c+1]
                    if raw is None or str(raw).strip() == "":
                        continue
                    try:
                        day_number = float(raw_day)
                        if not day_number.is_integer() or not 1 <= day_number <= 31:
                            continue
                        if day_number > calendar.monthrange(*month)[1]:
                            continue  # Template has 31 rows even in shorter months.
                        date = datetime(*month, int(day_number)).date().isoformat()
                        quantity = float(re.sub(r"\s+", "", str(raw)).replace(",", "."))
                    except (ValueError, TypeError):
                        raise ValueError(f"Фокуси: {title}, день {raw_day} — некоректне число.")
                    if not math.isfinite(quantity) or (unit == "шт." and not quantity.is_integer()):
                        raise ValueError(f"Фокуси: {title}, {date} — перевір кількість.")
                    identity = (category, date)
                    add_record(identity, (date, category, unit, quantity), title)
                    # The adjacent column contains the monetary amount on tabs
                    # where it is filled. Its header is the month, not "Сума".
                    amount_raw = values[c+2] if c+2 < len(values) else None
                    if unit != "$" and amount_raw is not None and str(amount_raw).strip() != "":
                        try:
                            amount = float(re.sub(r"\s+", "", str(amount_raw)).replace(",", "."))
                        except (ValueError, TypeError):
                            raise ValueError(f"Фокуси: {title}, {date} — некоректна сума.")
                        # Negative monetary values are valid: refunds/corrections
                        # can make the day's net amount negative.
                        if not math.isfinite(amount):
                            raise ValueError(f"Фокуси: {title}, {date} — сума не є скінченним числом.")
                        amount_identity = (category + " · сума", date)
                        add_record(amount_identity, (date, category + " · сума", "грн", amount), title)
    # Removed/renamed optional tabs must not stop the whole sync.
    if "ЕЗ" not in found:
        raise ValueError("Фокуси: не знайдено вкладку ЕЗ (потрібна для визначення останньої дати).")
    anchor = [date for category, date in result if category == "ЕЗ"]
    if not anchor:
        raise ValueError("Фокуси: немає заповнених днів ЕЗ для визначення останньої дати.")
    cutoff = max(anchor)
    # ЕЗ is the completion marker; blank future cells there exclude padded zeros elsewhere.
    records = [row for row in result.values() if row[0] <= cutoff]
    return records, cutoff


def focus_db():
    conn = db()
    conn.execute("CREATE TABLE IF NOT EXISTS focus_reports (report_date TEXT, category TEXT, unit TEXT, value REAL, PRIMARY KEY(report_date, category))")
    return conn


_lock_sync_focus_google = threading.Lock()

def sync_focus_google():
    with _lock_sync_focus_google:
        return _sync_focus_google()

def _sync_focus_google():
    from google.oauth2.service_account import Credentials
    from google.auth.transport.requests import AuthorizedSession
    from urllib.parse import quote
    config = os.getenv("GOOGLE_SERVICE_ACCOUNT_JSON")
    if not config:
        raise ValueError("Додай GOOGLE_SERVICE_ACCOUNT_JSON у Railway.")
    creds = Credentials.from_service_account_info(json.loads(config), scopes=["https://www.googleapis.com/auth/spreadsheets.readonly"])
    with AuthorizedSession(creds) as session:
        response = google_get(session, f"https://sheets.googleapis.com/v4/spreadsheets/{FOCUS_SHEET_ID}", params={"fields": "sheets.properties.title"}, timeout=45)
        response.raise_for_status()
        sheets = {}
        for item in response.json().get("sheets", []):
            title = item["properties"]["title"]
            if any(t.strip() == title.strip() for t in sheets):
                raise ValueError(f"Фокуси: дубль вкладки {title}.")
            sheets[title] = []
        titles = list(sheets)
        rows = google_batch(session, FOCUS_SHEET_ID, [sheet_range(t) + '!A1:ZZ40' for t in titles])
        sheets = dict(zip(titles, rows))
    warnings = []
    records, cutoff = parse_focus_sheets(sheets, warnings)
    conn = focus_db()
    try:
        with conn:
            conn.execute("DELETE FROM focus_reports")
            conn.executemany("INSERT INTO focus_reports VALUES (?, ?, ?, ?)", records)
    finally:
        conn.close()
    message = f"Фокуси + категорії: {len(records)} записів, дані до {cutoff}. Перегляд — /focus."
    if warnings:
        message += "\n⚠️ Конфлікти даних: " + str(len(warnings)) + "\n" + "\n".join(warnings[:8])
        if len(warnings) > 8:
            message += "\nРешта конфліктів — у журналі Railway."
        for warning in warnings:
            log.warning(warning)
    return message


def focus_data():
    conn = focus_db()
    try:
        return {(name, day): (unit, value) for day, name, unit, value in conn.execute("SELECT * FROM focus_reports")}
    finally:
        conn.close()


def focus_value(value, unit):
    if value is None:
        return "немає даних"
    return fmt(value) if unit == "$" else (f"{value:,.0f} грн".replace(",", " ") if unit == "грн" else f"{value:,.0f} шт.".replace(",", " "))


def focus_total(data, category, start, end):
    values = [data.get((category, (start+timedelta(days=i)).isoformat()))
              for i in range((end-start).days+1)]
    return sum(v[1] for v in values) if values and all(v is not None for v in values) else None


def focus_change(old, new, unit):
    if old is None or new is None:
        return "⚪ Немає повних даних для порівняння"
    delta = new-old
    icon = "🟢" if delta > 0 else "🔴" if delta < 0 else "⚪"
    change = f"{delta/old*100:+.2f}%" if old > 0 else "немає додатної бази для %"
    sign = "+" if delta > 0 else "−" if delta < 0 else ""
    return f"{icon} {focus_value(old, unit)} → {focus_value(new, unit)}; {sign}{focus_value(abs(delta), unit)} ({change})"


def focus_comparison_date(day, year, month):
    """Same calendar day; nonexistent dates are not silently substituted."""
    if day.day > calendar.monthrange(year, month)[1]:
        return None
    return day.replace(year=year, month=month)



def focus_key(name):
    import hashlib
    return hashlib.sha256(name.encode()).hexdigest()[:16]


def focus_index(choice):
    if choice == "all":
        return None
    for i, (name, _, _) in enumerate(active_focus_categories()):
        if focus_key(name) == choice:
            return i
    raise ValueError("Меню застаріло. Відкрий /focus знову.")


def active_focus_categories():
    data = focus_data()
    if not data:
        return list(FOCUS_CONFIG.values())
    names = {}
    for (name, day), (unit, value) in data.items():
        if not name.endswith(" · сума"):
            names.setdefault(name, unit)
    return [(name, unit, set()) for name, unit in names.items()]

def focus_categories(selected=None):
    """Return one selected focus or all directions, preserving sheet order."""
    values = active_focus_categories()
    if selected is None:
        return values
    if not 0 <= selected < len(values):
        raise ValueError("Невідомий напрямок фокусів.")
    return [values[selected]]



def focus_metrics(category, unit, data, start, end=None):
    """Show amount when it exists anywhere in the imported history."""
    metrics = [(category, unit, "Кількість" if unit != "$" else "Сума")]
    amount_category = category + " · сума"
    if unit != "$" and any(name == amount_category for name, _ in data):
        metrics.append((amount_category, "грн", "Сума"))
    return metrics


def focus_amount_value(value):
    """Amounts adjacent to quantity are in UAH, not USD."""
    if value is None:
        return "немає даних"
    return f"{value:,.0f} грн".replace(",", " ")


def focus_pair(data, category, unit, start, end):
    quantity = focus_total(data, category, start, end)
    if unit == "$":
        return focus_value(quantity, unit)
    amount = focus_total(data, category + " · сума", start, end)
    if amount is None:
        return focus_value(quantity, unit)
    return f"{focus_value(quantity, unit)} / {focus_amount_value(amount)}"


def focus_pair_change(data, category, unit, old_start, old_end, new_start, new_end):
    old = focus_total(data, category, old_start, old_end)
    new = focus_total(data, category, new_start, new_end)
    if old is None or new is None:
        return "⚪ Немає повних даних для порівняння"
    delta = new - old
    icon = "🟢" if delta > 0 else "🔴" if delta < 0 else "⚪"
    pct = f"{delta / old * 100:+.2f}%" if old > 0 else "немає бази для %"
    sign = "+" if delta > 0 else "−" if delta < 0 else ""
    result = (f"{icon} {focus_pair(data, category, unit, old_start, old_end)} → "
              f"{focus_pair(data, category, unit, new_start, new_end)}; "
              f"{sign}{focus_value(abs(delta), unit)} ({pct})")
    if unit != "$":
        amount_category = category + " · сума"
        old_amount = focus_total(data, amount_category, old_start, old_end)
        new_amount = focus_total(data, amount_category, new_start, new_end)
        if old_amount is not None and new_amount is not None:
            amount_delta = new_amount - old_amount
            # Yellow indicates opposing trends in units and revenue.
            # Do not flag a zero change as an opposing trend.
            if delta * amount_delta < 0:
                result = "🟡" + result[len(icon):]
            amount_pct = f"{amount_delta / old_amount * 100:+.2f}%" if old_amount > 0 else "немає бази для %"
            amount_sign = "+" if amount_delta > 0 else "−" if amount_delta < 0 else ""
            result += f" / {amount_sign}{focus_amount_value(abs(amount_delta))} ({amount_pct})"
    return result


def focus_date_report(data, day, selected=None):
    previous_month = day.replace(day=1) - timedelta(days=1)
    lines = [f"🎯 Фокуси + категорії — РЕГІОН, {day:%d.%m.%Y}"]
    for category, unit, _ in focus_categories(selected):
        lines.extend(["", category, f"Факт: {focus_pair(data, category, unit, day, day)}"])
        for label, year, month in (("місяць до місяця", previous_month.year, previous_month.month),
                                   ("Рік до Року", day.year - 1, day.month)):
            old = focus_comparison_date(day, year, month)
            lines.append(f"{label}: " + (focus_pair_change(data, category, unit, old, old, day, day)
                                        if old else "немає аналогічної календарної дати"))
    return "\n".join(lines)


def focus_mtd_report(data, day, selected=None):
    previous_month = day.replace(day=1) - timedelta(days=1)
    start = day.replace(day=1)
    lines = ["🎯 Фокуси + категорії — РЕГІОН · Поточний місяць",
             f"Поточний період: {start:%d.%m.%Y}–{day:%d.%m.%Y}"]
    for category, unit, _ in focus_categories(selected):
        lines.extend(["", "", category, f"Факт: {focus_pair(data, category, unit, start, day)}"])
        for label, year, month in (("місяць до місяця", previous_month.year, previous_month.month),
                                   ("Рік до Року", day.year - 1, day.month)):
            if day.day > calendar.monthrange(year, month)[1]:
                lines.append(f"{label}: немає рівного календарного періоду")
                continue
            old_end = day.replace(year=year, month=month)
            lines.append(f"{label}: " + focus_pair_change(
                data, category, unit, old_end.replace(day=1), old_end, start, day))
    return "\n".join(lines)


def focus_week_report(data, monday, selected=None):
    latest = datetime.strptime(max(day for _, day in data), "%Y-%m-%d").date()
    end = min(monday + timedelta(days=6), latest)
    if end < monday:
        return "За цей тиждень немає даних."
    previous_start, previous_end = monday - timedelta(days=7), end - timedelta(days=7)
    lines = ["🎯 Фокуси + категорії — РЕГІОН", week_title(monday),
             f"Порівняння: {previous_start:%d.%m.%Y}–{previous_end:%d.%m.%Y} → {monday:%d.%m.%Y}–{end:%d.%m.%Y}"]
    if (end - monday).days < 6:
        lines.append("Неповний тиждень: порівнюються однакові дні тижня.")
    for category, unit, _ in focus_categories(selected):
        lines.extend(["", category, f"Факт: {focus_pair(data, category, unit, monday, end)}",
                      "тиждень до тижня: " + focus_pair_change(
                          data, category, unit, previous_start, previous_end, monday, end)])
    return "\n".join(lines)


def bold_report_percentages(report):
    """Escape report text and bold every numeric percentage for Telegram HTML."""
    import html
    escaped = html.escape(str(report))
    return re.sub(r"(?<![\w])([+−-]?\d+(?:[.,]\d+)?%)", r"<b>\1</b>", escaped)


async def focus_send(message, report):
    # Telegram HTML: bold percentage changes only, not the rest of the comparison.
    import html
    chunks, chunk = [], ""
    for line in report.splitlines():
        escaped = html.escape(line)
        escaped = re.sub(r"(?<![\w])([+−-]?\d+(?:[.,]\d+)?%)", r"<b>\1</b>", escaped)
        if len(chunk) + len(escaped) + 1 > 3500 and chunk:
            chunks.append(chunk)
            chunk = ""
        chunk += escaped + "\n"
    if chunk:
        chunks.append(chunk)
    for part in chunks:
        await message.reply_text(part, parse_mode="HTML")


async def focus_cmd(update, context):
    if not is_owner(update):
        return
    buttons = [[InlineKeyboardButton("📋 Усі напрямки", callback_data="focus:menu:all")]]
    for i, (category, _, _) in enumerate(active_focus_categories()):
        buttons.append([InlineKeyboardButton(f"🎯 {category}", callback_data=f"focus:menu:{focus_key(category)}")])
    await update.message.reply_text("🎯 Фокуси + категорії — регіон\nОбери напрямок:",
                                    reply_markup=InlineKeyboardMarkup(buttons))


async def focus_selected(update, context):
    query = update.callback_query
    if not is_owner(update):
        await query.answer("Доступ лише власнику.", show_alert=True)
        return
    await query.answer()
    parts = query.data.split(":")
    mode = parts[1]
    data = focus_data()
    if not data:
        await query.message.reply_text("Спочатку онови фокуси через /sync.")
        return
    dates = sorted({day for _, day in data}, reverse=True)
    if mode == "menu":
        choice = parts[2]
        selected = focus_index(choice)
        name = "Усі напрямки" if selected is None else focus_categories(selected)[0][0]
        await query.message.reply_text(f"🎯 {name}\nОбери період:", reply_markup=InlineKeyboardMarkup([
            [InlineKeyboardButton("📅 Конкретна дата · порівняння", callback_data=f"focus:dates:{choice}:0")],
            [InlineKeyboardButton("📊 Тиждень до тижня", callback_data=f"focus:weeks:{choice}:0")],
            [InlineKeyboardButton("📈 Поточний місяць", callback_data=f"focus:mtd:{choice}:latest")],
            [InlineKeyboardButton("↩️ Інший напрямок", callback_data="focus:back:all")]]))
        return
    if mode == "back":
        await focus_cmd(SimpleNamespace(message=query.message, effective_user=update.effective_user), context)
        return
    if len(parts) != 4:
        await query.message.reply_text("Меню застаріло. Відкрий /focus знову.")
        return
    choice, value = parts[2], parts[3]
    selected = focus_index(choice)
    focus_categories(selected)
    if mode in ("dates", "weeks"):
        if mode == "weeks":
            choices = sorted({(datetime.strptime(day, "%Y-%m-%d").date() -
                              timedelta(days=datetime.strptime(day, "%Y-%m-%d").weekday())).isoformat()
                              for day in dates}, reverse=True)
        else:
            choices = dates
        page = min(max(int(value), 0), (len(choices)-1)//15)
        buttons = []
        for date in choices[page*15:(page+1)*15]:
            day = datetime.strptime(date, "%Y-%m-%d").date()
            label = week_title(day) if mode == "weeks" else f"{day:%d.%m.%Y}"
            action = "week" if mode == "weeks" else "date"
            buttons.append([InlineKeyboardButton(label, callback_data=f"focus:{action}:{choice}:{date}")])
        nav = []
        if page:
            nav.append(InlineKeyboardButton("Новіші", callback_data=f"focus:{mode}:{choice}:{page-1}"))
        if (page+1)*15 < len(choices):
            nav.append(InlineKeyboardButton("Старіші", callback_data=f"focus:{mode}:{choice}:{page+1}"))
        if nav:
            buttons.append(nav)
        buttons.append([InlineKeyboardButton("↩️ До періодів", callback_data=f"focus:menu:{choice}")])
        await query.message.reply_text("Обери тиждень:" if mode == "weeks" else "Обери дату:",
                                       reply_markup=InlineKeyboardMarkup(buttons))
        return
    if mode not in ("date", "week", "mtd"):
        await query.message.reply_text("Невідомий режим. Відкрий /focus.")
        return
    day = datetime.strptime(max(dates) if mode == "mtd" else value, "%Y-%m-%d").date()
    if mode == "date" and value not in dates:
        await query.message.reply_text("Цієї дати вже немає. Відкрий /focus знову.")
        return
    report = (focus_week_report(data, day, selected) if mode == "week" else
              focus_mtd_report(data, day, selected) if mode == "mtd" else
              focus_date_report(data, day, selected))
    await focus_send(query.message, report)


async def sync_cmd(update, context):
    if not is_owner(update):
        return
    if context.bot_data.get("sync_running"):
        await update.message.reply_text("Оновлення вже виконується.")
        return
    context.bot_data["sync_running"] = True
    try:
        await update.message.reply_text("Читаю таблиці Google…")
        result = await asyncio.to_thread(sync_google_sheets)
        try:
            result += "\n" + await asyncio.to_thread(sync_focus_google)
        except ValueError as exc:
            result += "\nФокуси не оновлено: " + str(exc)
        except Exception as exc:
            log.error("Focus sync failed: %s | HTTP status: %s", type(exc).__name__, getattr(getattr(exc, "response", None), "status_code", None))
            result += "\nФокуси не оновлено. Google Sheets тимчасово недоступний або повернув помилку. Попередні дані фокусів збережені."
    except ImportError:
        result = "Додай google-auth[requests]>=2,<3 до requirements.txt та онови Railway."
    except ValueError as exc:
        result = str(exc)
    except Exception as exc:
        log.error("Google Sheets sync failed: %s", type(exc).__name__)
        result = "Оновлення не вдалося. Перевір доступ службового акаунта до всіх трьох таблиць, увімкнення Google Sheets API та з’єднання. Спробуй /sync знову."
    finally:
        context.bot_data["sync_running"] = False
    for offset in range(0, len(result), 3500):
        await update.message.reply_text(bold_report_percentages(result[offset:offset+3500]), parse_mode="HTML")





WOW_METRICS = {
    "services": ("🛠 ПОСЛУГИ", "money"),
    "accessories": ("🎧 АКСЕСУАРИ", "money"),
    "direct": ("💵 ПРЯМІ ПРОДАЖІ", "money"),
    "sales": ("💰 ЗАГАЛЬНИЙ ОБОРОТ", "money"),
    "pickup": ("📦 ПІКАП", "money"),
    "conversion": ("📊 КОП", "percent"),
    "ktc": ("🧾 КТЧ", "ratio"),
    "average": ("🛒 СЕРЕДНІЙ ЧЕК", "money"),
}

def weekly_metric_comparison(metric="direct", store=None, as_of=None):
    if metric not in WOW_METRICS:
        raise ValueError("Невідомий показник")
    if store is not None and store not in STORE_ORDER:
        raise ValueError("Невідомий магазин")
    title, kind = WOW_METRICS[metric]
    as_of = as_of or datetime.now(REPORT_TZ).date()
    monday = as_of - timedelta(days=as_of.weekday())
    n = as_of.weekday()
    if n == 0:
        return f'📊 {title} | ТИЖДЕНЬ ДО ТИЖНЯ\nПорівняння буде доступне у вівторок, коли будуть дані за понеділок.'
    current_dates = [monday + timedelta(days=i) for i in range(n)]
    previous_dates = [d - timedelta(days=7) for d in current_dates]
    frames = daily_frames()
    required = {
        "conversion": ("traffic", "pudo", "receipts"),
        "ktc": ("receipts", "estimated_items"),
        "average": ("receipts", "quality_sales"),
    }.get(metric, (metric,))
    stores = [store] if store else STORE_ORDER
    missing = []
    for day in previous_dates + current_dates:
        frame = frames.get(day.isoformat())
        if frame is None or frame.empty or any(col not in frame.columns for col in required):
            missing.append(day.strftime('%d.%m.%Y'))
            continue
        relevant = frame[frame.store.isin(stores)]
        if set(relevant.store) != set(stores) or relevant[list(required)].isna().any().any():
            missing.append(day.strftime('%d.%m.%Y') + ' (неповні дані)')
    if missing:
        return (f'📊 {title} | ТИЖДЕНЬ ДО ТИЖНЯ\n'
                'Недостатньо даних: ' + ', '.join(missing) +
                '.\nОнови звіти через /sync. Відсутні значення не замінюються нулями.')

    def calculate(dates, selected_store):
        parts = [frames[d.isoformat()] for d in dates]
        combined = pd.concat(parts, ignore_index=True)
        combined = combined[combined.store == selected_store] if selected_store else combined[combined.store.isin(stores)]
        if kind == "money" and metric not in ("average",):
            return float(combined[metric].sum())
        receipts = float(combined.receipts.sum())
        if metric == "conversion":
            effective_traffic = float((combined.traffic - combined.pudo).sum())
            return receipts / effective_traffic * 100 if effective_traffic > 0 else None
        if metric == "ktc":
            return float(combined.estimated_items.sum()) / receipts if receipts > 0 else None
        if metric == "average":
            return float(combined.quality_sales.sum()) / receipts if receipts > 0 else None
        raise ValueError("Невідомий показник")

    def fmt(value):
        if value is None: return '—'
        if kind == "percent": return f'{value:.2f}%'
        if kind == "ratio": return f'{value:.2f}'
        return f'{value:,.0f}'.replace(',', ' ') + ' $'

    def delta_line(old, new):
        if old is None or new is None:
            return '⚪ <b>Недостатньо бази для розрахунку</b>'
        diff = new - old
        sign = '+' if diff > 0 else ''
        color = '🟢' if diff > 0 else '🔴' if diff < 0 else '⚪'
        if kind == "percent":
            return f'{color} <b>{sign}{diff:.2f} в.п.</b>'
        pct = f'{diff / old * 100:+.1f}%' if old > 0 else ('Вихід із мінуса' if old < 0 < new else 'немає бази для %')
        return f'{color} <b>{sign}{fmt(diff)} ({pct})</b>'

    old = calculate(previous_dates, store)
    new = calculate(current_dates, store)
    lines = [
        f'📊 {title} | ТИЖДЕНЬ ДО ТИЖНЯ',
        f'🏬 {html.escape(store) if store else "Весь регіон"}',
        f'📅 Минулий: {previous_dates[0]:%d.%m}–{previous_dates[-1]:%d.%m.%Y}',
        f'📅 Поточний: {current_dates[0]:%d.%m}–{current_dates[-1]:%d.%m.%Y}',
        f'Однакові завершені дні: {n}', '',
        f'Минулий тиждень: {fmt(old)}',
        f'Поточний тиждень: {fmt(new)}',
        'Зміна: ' + delta_line(old, new)
    ]
    if not store:
        lines += ['', '🏬 ПО МАГАЗИНАХ (минулий → поточний | зміна)']
        for name in STORE_ORDER:
            a, b = calculate(previous_dates, name), calculate(current_dates, name)
            lines.append(f'{html.escape(name.replace("Київ-", ""))}: {fmt(a)} → {fmt(b)} | {delta_line(a,b)}')
    if metric == "conversion":
        lines += ['', 'КОП = чеки / (трафік − PUDO) × 100. Зміна у відсоткових пунктах.']
    if metric in ("average", "ktc"):
        lines += ['', 'Показник розрахований з підсумкових чеків за період (не середнє денних значень).']
    return "\n".join(lines)


def digest_dashboard(day):
    """Render a Telegram-friendly PNG using actual stored sales, plans and focus data."""
    from PIL import Image, ImageDraw, ImageFont
    frames = daily_frames()
    key = day.isoformat()
    if key not in frames:
        raise ValueError(f"Немає продажів за {day:%d.%m.%Y}.")
    frame = frames[key]
    metrics = [('sales','Оборот'), ('accessories','Аксесуари'), ('services','Послуги')]
    if frame.empty or frame[[m for m,_ in metrics]+['direct','pickup']].isna().any().any():
        raise ValueError('Неповні продажі за звітний день')
    plans = load_monthly_plans(day.strftime('%Y-%m'))
    days = calendar.monthrange(day.year, day.month)[1]
    aliases = {'Київ-Олімпійський':'Олімпійський','Київ-Аркадія':'Аркадія',
               'Київ-Нью Вей':'Нью Вей','Київ-Хрещатик 21':'Хрещатик 21',
               'Київ-Аладдін':'Аладін','Київ-Комод':'Комод',
               'Буча-Рітейл Парк':'Буча','Київ-Квадрат':'Квадрат',
               'Київ-Материк':'Материк','Київ-Ретровіль':'Ретровіль',
               'Київ-Дрімтаун_new':'Дрім Таун','Київ-Лавіна Молл':'Лавіна',
               'Київ-Республіка Парк':'Республіка Парк','Київ-Блокбастер':'Блокбастер'}
    def target(store, metric, source=None):
        value = plans.loc[store,metric] if store in plans.index and metric in plans.columns else None
        if (value is None or pd.isna(value)) and metric=='sales' and source is not None:
            value = source.get('plan')
        return float(value) if value is not None and pd.notna(value) else None
    def percentage(actual, goal):
        return actual/goal*100 if goal is not None and goal>0 and pd.notna(actual) else None
    region=[]
    for metric,label in metrics:
        goals=[target(row.store,metric,row) for _,row in frame.iterrows()]
        region.append((label,percentage(frame[metric].sum(),sum(goals)/days) if all(g is not None for g in goals) else None))
    ranking=[]
    for _,row in frame.iterrows():
        vals=[percentage(float(row[m]), (target(row.store,m,row) or 0)/days) for m,_ in metrics]
        ranking.append((str(row.store),vals))
    ranking.sort(key=lambda r: r[1][0] if r[1][0] is not None else -1,reverse=True)
    latest_keys=[k for k in frames if k[:7]==day.strftime('%Y-%m') and k<=key]
    latest=max(latest_keys) if latest_keys else key
    trend_day=datetime.strptime(latest,'%Y-%m-%d').date()
    trend_frame=frames[latest]
    trends=[]
    for metric,label in metrics:
        col='cumulative_'+metric
        actuals=trend_frame[col] if col in trend_frame else None
        goals=[target(row.store,metric,row) for _,row in trend_frame.iterrows()]
        if actuals is None or actuals.isna().any() or not all(g is not None for g in goals):
            trends.append((label,None,None,None))
            continue
        actual=float(actuals.sum()); goal=sum(goals)
        forecast=actual/trend_day.day*calendar.monthrange(trend_day.year,trend_day.month)[1]
        trends.append((label,percentage(forecast,goal),actual,forecast))
    focus=focus_data()
    if not any(k[1]==key for k in focus):
        log.warning('No focus data for %s; rendering available metrics', key)

    # The same 1700px visual language and dense plan/fact/%/share table as 1C.
    from matplotlib import font_manager
    W, H = 1700, 2150
    im = Image.new('RGB', (W,H), '#e7f2ff')
    d = ImageDraw.Draw(im)
    regular = font_manager.findfont(font_manager.FontProperties(family='DejaVu Sans'))
    boldfont = font_manager.findfont(font_manager.FontProperties(family='DejaVu Sans', weight='bold'))
    fonts = {}
    def ft(n, bold=False):
        key=(n,bold)
        if key not in fonts:
            fonts[key]=ImageFont.truetype(boldfont if bold else regular,n)
        return fonts[key]
    def rect(x0,y0,x1,y1,fill,r=16):
        d.rounded_rectangle((x0,y0,x1,y1),radius=r,fill=fill)
    def txt(x,y,v,n=20,c='#173455',b=False,anchor=None):
        d.text((x,y),str(v),font=ft(n,b),fill=c,anchor=anchor)
    def money(v): return f'{v:,.0f}'.replace(',',' ')
    def pct(v): return '—' if v is None else f'{v:.1f}%'
    def color(v): return '#079e5c' if v is not None and v>=100 else '#bf8700' if v is not None and v>=70 else '#d62735'
    navy='#10355e'; muted='#52677f'
    results=[]
    for store in STORE_ORDER:
        selected=frame[frame.store==store]
        if len(selected)!=1:
            raise ValueError(f'У звіті за {day:%d.%m.%Y} немає одного рядка для {store}')
        r=selected.iloc[0]
        values={k:float(r[k]) for k,_ in metrics}
        targets={}
        for k,_ in metrics:
            v=target(store,k,r)
            targets[k]=v/days if v is not None else None
        results.append((store,values,targets))
    totals={k:sum(v[k] for _,v,_ in results) for k,_ in metrics}
    goals={k:sum(g[k] for _,_,g in results) if all(g[k] is not None for _,_,g in results) else None for k,_ in metrics}
    def perf(a,g): return 100*a/g if g is not None and g>0 else None
    rect(14,14,W-14,145,navy,24)
    txt(40,27,'MOYO  |  ПІДСУМКИ ЗА ВЧОРА',44,'white',True)
    txt(42,91,'РЕГІОН — ЦЕНТР    •    ДЕННИЙ ЗВІТ',23,'#c7e1fa')
    txt(W-36,35,day.strftime('%d.%m.%Y'),30,'white',True,'ra')
    txt(W-36,87,'Дані за завершений день  •  USD',21,'#dcecff',True,'ra')
    cards=[('ОБОРОТ','sales','#216dc4'),('АКСЕСУАРИ','accessories','#0e9962'),('ПОСЛУГИ','services','#b63f62')]
    cw=(W-56)//3
    for i,(label,k,accent) in enumerate(cards):
        x=14+i*(cw+14); rect(x,160,x+cw,495,'white',21)
        rect(x+18,180,x+65,229,accent,12)
        txt(x+78,184,label,27,navy,True)
        txt(x+31,186,{'sales':'▣','accessories':'◇','services':'✦'}[k],27,'white',True)
        txt(x+20,239,money(totals[k])+' $',39,accent if k!='sales' else navy,True)
        p=perf(totals[k],goals[k])
        rect(x+cw-161,178,x+cw-18,228,'#e1f4e9' if p is not None and p>=100 else '#e9f0fa',12)
        txt(x+cw-90,187,pct(p),25,color(p),True,'ma')
        for j,(name,value) in enumerate([('План, $',money(goals[k]) if goals[k] is not None else '—'),
                                         ('Факт, $',money(totals[k])),('Виконання',pct(p))]):
            yy=308+j*44
            txt(x+22,yy,name,20,muted)
            txt(x+cw-20,yy,value,22,color(p) if j==2 else navy,True,'ra')
            if j<2: d.line((x+20,yy+33,x+cw-20,yy+33),fill='#e4edf7',width=2)
        rect(x+20,446,x+cw-20,461,'#dce7f3',8)
        if p is not None and p>0:
            rect(x+20,446,x+20+(cw-40)*min(p,100)/100,461,accent,8)
        if k!='sales':
            share=100*totals[k]/totals['sales'] if totals['sales'] else 0
            txt(x+cw-22,468,f'Частка в обороті: {share:.2f}%',19,navy,True,'ra')
    rect(14,511,W-14,1505,'white',20)
    txt(36,526,'МАГАЗИНИ — ВИКОНАННЯ ДЕННОГО ПЛАНУ',32,navy,True)
    rect(30,587,1670,687,navy,12)
    txt(43,621,'Магазин',22,'white',True)
    for mid,name in ((480,'ОБОРОТ'),(931,'АКСЕСУАРИ'),(1426,'ПОСЛУГИ')):
        txt(mid,595,name,23,'white',True,'ma')
    for x,label in [(380,'План'),(500,'Факт'),(635,'%'),(786,'План'),(905,'Факт'),
                    (1052,'%'),(1160,'Частка'),(1280,'План'),(1390,'Факт'),
                    (1538,'%'),(1650,'Частка')]:
        txt(x,645,label,18,'#dcecff',True,'ra')
    short={'Буча-Рітейл Парк':'Буча-Рітейл','Київ-Аладдін':'Аладін',
           'Київ-Аркадія':'Аркадія','Київ-Блокбастер':'Блокбастер',
           'Київ-Дрімтаун_new':'Дрім Таун','Київ-Квадрат':'Квадрат',
           'Київ-Комод':'Комод','Київ-Лавіна Молл':'Лавіна',
           'Київ-Материк':'Материк','Київ-Нью Вей':'Нью Вей',
           'Київ-Олімпійський':'Олімпійський',
           'Київ-Республіка Парк':'Республіка Парк',
           'Київ-Ретровіль':'Ретровіль','Київ-Хрещатик 21':'Хрещатик 21'}
    for i,(store,vals,plan) in enumerate(results):
        y=690+i*54
        if i%2==0: rect(30,y,1670,y+52,'#eef5fd',5)
        txt(43,y+13,short.get(store,store),21,navy,True)
        for k,xp,xf,xe,xs in (('sales',380,500,556,None),
                               ('accessories',786,905,973,1160),
                               ('services',1280,1390,1458,1650)):
            pp=perf(vals[k],plan[k])
            share=100*vals[k]/vals['sales'] if vals['sales'] else 0
            txt(xp,y+14,money(plan[k]) if plan[k] is not None else '—',19,muted,False,'ra')
            txt(xf,y+12,money(vals[k]),23,navy,True,'ra')
            if pp is not None:
                rect(xe,y+8,xe+90,y+44,
                     '#dff7e9' if pp>=100 else '#fff1ce' if pp>=70 else '#ffe3e8',9)
                txt(xe+45,y+11,pct(pp),20,color(pp),True,'ma')
            if xs is not None: txt(xs,y+14,f'{share:.1f}%',19,navy,True,'ra')
    yy=690+14*54+5
    rect(30,yy,1670,yy+53,navy,8)
    txt(43,yy+13,'РАЗОМ',20,'white',True)
    for k,xp,xf,xe,xs in (('sales',380,500,556,None),
                           ('accessories',786,905,973,1160),
                           ('services',1280,1390,1458,1650)):
        txt(xp,yy+13,money(goals[k]) if goals[k] is not None else '—',19,'white',True,'ra')
        txt(xf,yy+13,money(totals[k]),20,'white',True,'ra')
        txt(xe+82,yy+13,pct(perf(totals[k],goals[k])),20,'#b9f2d6',True,'ra')
        if xs is not None:
            txt(xs,yy+13,f'{100*totals[k]/totals["sales"] if totals["sales"] else 0:.1f}%',19,'white',True,'ra')
    rect(14,1522,837,1816,'white',20); rect(851,1522,1686,1816,'white',20)
    rect(30,1539,822,1598,'#dcf6e9',13); rect(866,1539,1670,1598,'#fbe5e8',13)
    txt(50,1551,'↑ ТОП-3  •  ОБОРОТ',29,'#07854e',True)
    txt(885,1551,'↓ АНТИТОП-3  •  ОБОРОТ',29,'#c82e43',True)
    ranking=[(store,perf(vals['sales'],plan['sales']),vals['sales']) for store,vals,plan in results]
    ranking=[v for v in ranking if v[1] is not None]
    ranking.sort(key=lambda z:z[1],reverse=True)
    for x,group in ((50,ranking[:3]),(870,list(reversed(ranking[-3:])))):
        for i,(store,pc,actual) in enumerate(group):
            y=1620+i*60
            txt(x,y,f'{i+1}. {short.get(store,store)}',20,navy,True)
            txt(x+530,y,pct(pc),21,color(pc),True)
            txt(x+745,y,money(actual)+' $',21,navy,True,'ra')
    rect(14,1832,1686,2128,'white',20)
    txt(36,1846,'МІСЯЧНИЙ ТРЕНД РЕГІОНУ',27,navy,True)
    for i,(label,value,actual,forecast) in enumerate(trends):
        y=1901+i*43
        txt(42,y,label,20,navy,True)
        txt(295,y,pct(value),23,color(value),True)
        txt(505,y,'Факт: '+money(actual)+' $' if actual is not None else 'Факт: —',19,navy)
        txt(910,y,'Прогноз: '+money(forecast)+' $' if forecast is not None else 'Прогноз: —',19,navy)
    txt(42,2014,'ФОКУСИ ЗА ДЕНЬ:',19,navy,True)
    # Four focus categories in a 2x2 grid, each with quantity and UAH amount.
    # Missing values are displayed explicitly rather than converted to zero.
    for i,category in enumerate(('ЕЗ','ТВ','PlayStation','Монітори')):
        unit=FOCUS_CONFIG[category][1]
        x=42 if i%2==0 else 860
        y=2044+(i//2)*42
        txt(x,y,category+': '+focus_pair(focus,category,unit,day,day),19,navy,True)
    buf=io.BytesIO()
    im.save(buf,format='PNG',optimize=True)
    buf.seek(0); buf.name='moyo_daily_unified.png'
    return buf

# Additional visual reports: completed week and current-month store trends.
def performance_dashboard(mode, reference_day):
    from PIL import Image, ImageDraw, ImageFont
    import matplotlib
    frames = daily_frames()
    metrics = [('sales', 'Оборот'), ('accessories', 'Аксесуари'), ('services', 'Послуги')]
    if mode == 'week':
        end = reference_day
        start = end - timedelta(days=6)
        dates = [(start + timedelta(days=i)).isoformat() for i in range(7)]
        missing = [x for x in dates if x not in frames]
        if missing:
            raise ValueError('Немає повних даних за тиждень: ' + ', '.join(missing))
        daily = [frames[x] for x in dates]
        stores = sorted(set().union(*(set(f.store) for f in daily)))
        records = []
        for store in stores:
            rows = [f[f.store == store] for f in daily]
            if any(len(r) != 1 for r in rows):
                raise ValueError(f'Неповний тиждень для {store}')
            actual = {m: sum(float(r.iloc[0][m]) for r in rows) for m, _ in metrics}
            goals = {}
            for m, _ in metrics:
                goal = 0.0
                for day_key in dates:
                    d = datetime.strptime(day_key, '%Y-%m-%d').date()
                    plans = load_monthly_plans(d.strftime('%Y-%m'))
                    if store not in plans.index or m not in plans.columns or pd.isna(plans.loc[store,m]):
                        goal = None
                        break
                    goal += float(plans.loc[store,m]) / calendar.monthrange(d.year,d.month)[1]
                goals[m] = goal
            records.append((store, actual, goals))
        title = 'ПІДСУМКИ ТИЖНЯ'
        period = f'{start:%d.%m.%Y} — {end:%d.%m.%Y}'
        descriptor = 'Виконання плану за 7 днів'
    else:
        month = reference_day.strftime('%Y-%m')
        keys = sorted(k for k in frames if k.startswith(month) and k <= reference_day.isoformat())
        if not keys:
            raise ValueError('Немає даних за поточний місяць')
        latest = datetime.strptime(keys[-1], '%Y-%m-%d').date()
        source = frames[keys[-1]]
        plans = load_monthly_plans(month)
        records = []
        for _, r in source.iterrows():
            store = str(r.store)
            actual = {m: float(r['cumulative_'+m]) for m,_ in metrics}
            goals = {m: float(plans.loc[store,m]) if store in plans.index and m in plans.columns and pd.notna(plans.loc[store,m]) else None for m,_ in metrics}
            records.append((store,actual,goals))
        title = 'МІСЯЧНИЙ ТРЕНД ПО МАГАЗИНАХ'
        period = f'01.{latest:%m.%Y} — {latest:%d.%m.%Y}'
        descriptor = f'Прогноз виконання на кінець місяця · {latest.day} днів факту'
    def percent(actual, goal):
        if goal is None or goal <= 0 or not math.isfinite(actual):
            return None
        if mode == 'month':
            actual = actual / latest.day * calendar.monthrange(latest.year,latest.month)[1]
        return actual / goal * 100
    ranking = [(store, [percent(actual[m],goals[m]) for m,_ in metrics], actual, goals)
               for store,actual,goals in records]
    ranking.sort(key=lambda x: x[1][0] if x[1][0] is not None else -1,reverse=True)
    totals = []
    for m,label in metrics:
        valid = all(a[m] is not None and g[m] is not None and math.isfinite(a[m]) for _,a,g in records)
        total_actual = sum(a[m] for _,a,g in records) if valid else None
        total_goal = sum(g[m] for _,a,g in records) if valid else None
        totals.append((label,percent(total_actual,total_goal) if valid else None,total_actual))
    W=1100
    H=445+len(ranking)*52+250
    im=Image.new('RGB',(W,H),'#eaf2fb')
    d=ImageDraw.Draw(im)
    font_dir=Path(matplotlib.get_data_path())/'fonts'/'ttf'
    def font(sz,bold=False):
        return ImageFont.truetype(str(font_dir/('DejaVuSans-Bold.ttf' if bold else 'DejaVuSans.ttf')),sz)
    def text(x,y,value,sz=19,color='#193451',bold=False):
        d.text((x,y),str(value),font=font(sz,bold),fill=color)
    def rect(x0,y0,x1,y1,color,r=12):
        d.rounded_rectangle((x0,y0,x1,y1),radius=r,fill=color)
    def pct(v):
        return 'н/д' if v is None else f'{v:.1f}%'
    def color(v):
        return '#7b8fa6' if v is None else '#17a85b' if v>=100 else '#f0b52e' if v>=90 else '#e44f59'
    def bar(x,y,w,v):
        rect(x,y,x+w,y+13,'#e1eaf2',6)
        if v is not None and v>0:
            rect(x,y,x+max(4,int(w*min(v,100)/100)),y+13,color(v),6)
    aliases={'Київ-Олімпійський':'Олімпійський','Київ-Аркадія':'Аркадія','Київ-Нью Вей':'Нью Вей','Київ-Хрещатик 21':'Хрещатик 21','Київ-Аладдін':'Аладін','Київ-Комод':'Комод','Буча-Рітейл Парк':'Буча','Київ-Квадрат':'Квадрат','Київ-Материк':'Материк','Київ-Ретровіль':'Ретровіль','Київ-Дрімтаун_new':'Дрім Таун','Київ-Лавіна Молл':'Лавіна','Київ-Республіка Парк':'Республіка Парк','Київ-Блокбастер':'Блокбастер'}
    rect(15,15,W-15,92,'#12375c',16)
    text(35,32,'MOYO | '+title,27,'white',True)
    rect(15,107,W-15,290,'white')
    text(35,122,period,24,bold=True)
    text(35,157,descriptor,17,'#60758b')
    for i,(label,value,actual) in enumerate(totals):
        x=35+i*350
        text(x,202,label,21,bold=True)
        text(x+145,202,pct(value),25,color(value),True)
        bar(x,252,300,value)
    table_top=308
    table_end=table_top+102+len(ranking)*52
    rect(15,table_top,W-15,table_end,'white')
    text(35,table_top+12,'МАГАЗИНИ — '+('ВИКОНАННЯ ТИЖНЯ' if mode=='week' else 'ПРОГНОЗ ВИКОНАННЯ МІСЯЦЯ'),22,bold=True)
    rect(32,table_top+48,W-32,table_top+86,'#23466f',6)
    for x,label in [(45,'Магазин'),(395,'Оборот'),(630,'Аксесуари'),(865,'Послуги')]:
        text(x,table_top+54,label,18,'white',True)
    for i,(store,vals,_,_) in enumerate(ranking):
        y=table_top+92+i*52
        if i%2==0: rect(33,y,W-33,y+45,'#eff4fa',5)
        text(45,y+10,aliases.get(store,store.removeprefix('Київ-'))[:22],18,bold=True)
        for x,v in zip((395,630,865),vals):
            text(x,y+10,pct(v),18,color(v),True)
            bar(x+110,y+18,92,v)
    bottom=table_end+18
    rect(15,bottom,W-15,bottom+207,'white')
    text(35,bottom+12,'ТОП / АНТИТОП — ЗА ОБОРОТОМ',24,bold=True)
    valid=[r for r in ranking if r[1][0] is not None]
    for x,items,label,c in [(40,valid[:3],'ТОП-3','#168d51'),(565,list(reversed(valid[-3:])),'АНТИТОП-3','#c9404b')]:
        text(x,bottom+54,label,21,c,True)
        for i,(store,vals,_,_) in enumerate(items):
            y=bottom+88+i*34
            text(x,y,f'{i+1}. {aliases.get(store,store.removeprefix("Київ-"))[:20]}',17,bold=True)
            text(x+365,y,pct(vals[0]),18,c,True)
    buf=io.BytesIO()
    im.crop((0,0,W,bottom+224)).save(buf,format='PNG',optimize=True)
    buf.seek(0)
    buf.name=f'moyo_{mode}.png'
    return buf

def extra_digest_db():
    conn=db()
    conn.execute('CREATE TABLE IF NOT EXISTS extra_digest_sent (kind TEXT, period TEXT, chat_id TEXT, PRIMARY KEY(kind,period,chat_id))')
    return conn

async def send_extra_digest(bot,chat_id,kind,day,force=False):
    period=(day-timedelta(days=6)).isoformat() if kind=='week' else day.isoformat()
    conn=extra_digest_db()
    try:
        sent=conn.execute('SELECT 1 FROM extra_digest_sent WHERE kind=? AND period=? AND chat_id=?',(kind,period,str(chat_id))).fetchone()
    finally:
        conn.close()
    if sent and not force:
        return False
    picture=await asyncio.to_thread(performance_dashboard,kind,day)
    caption=('📊 МОЙО — тижневий звіт' if kind=='week' else '📈 МОЙО — місячний тренд по магазинах')
    await bot.send_photo(chat_id=int(chat_id),photo=picture,caption=caption)
    conn=extra_digest_db()
    try:
        with conn:
            conn.execute('INSERT OR REPLACE INTO extra_digest_sent VALUES (?,?,?)',(kind,period,str(chat_id)))
    finally:
        conn.close()
    return True

async def group_week_test(update,context):
    if not is_owner(update): return
    chat_id=GROUP_CHAT_ID or str(update.effective_chat.id)
    today=datetime.now(REPORT_TZ).date()
    last_sunday=today-timedelta(days=today.weekday()+1)
    try:
        await asyncio.to_thread(sync_google_sheets)
        await send_extra_digest(context.bot,chat_id,'week',last_sunday,True)
        await update.message.reply_text('Тижневий тест надіслано.')
    except Exception as exc:
        log.exception('Weekly report test failed')
        await update.message.reply_text(f'Тижневий тест: {exc}')

async def group_month_test(update,context):
    if not is_owner(update): return
    chat_id=GROUP_CHAT_ID or str(update.effective_chat.id)
    today=datetime.now(REPORT_TZ).date()
    try:
        await asyncio.to_thread(sync_google_sheets)
        await send_extra_digest(context.bot,chat_id,'month',today-timedelta(days=1),True)
        await update.message.reply_text('Тест місячного тренду надіслано.')
    except Exception as exc:
        log.exception('Monthly trend test failed')
        await update.message.reply_text(f'Тест місячного тренду: {exc}')

async def extra_digest_loop(app,kind):
    # Week: Monday 12:10 for completed Mon-Sun; month: daily 12:15 for latest data.
    hour,minute=12,(10 if kind=='week' else 15)
    while True:
        now=datetime.now(REPORT_TZ)
        target=datetime.combine(now.date(),dt_time(hour,minute),REPORT_TZ)
        if kind=='week':
            target+=timedelta(days=(7-now.weekday())%7)
        if now>=target:
            target+=timedelta(days=7 if kind=='week' else 1)
        await asyncio.sleep(max(1,(target-now).total_seconds()))
        if not GROUP_CHAT_ID: continue
        today=datetime.now(REPORT_TZ).date()
        day=today-timedelta(days=1)
        if kind=='week':
            day=today-timedelta(days=today.weekday()+1)
        try:
            await asyncio.to_thread(sync_google_sheets)
            await send_extra_digest(app.bot,GROUP_CHAT_ID,kind,day)
        except Exception:
            log.exception('Scheduled %s report failed',kind)


def digest_db():
    conn = db()
    conn.execute("CREATE TABLE IF NOT EXISTS group_digest_sent (report_date TEXT PRIMARY KEY, chat_id TEXT NOT NULL)")
    return conn

async def send_digest(bot, chat_id, day, force=False):
    conn = digest_db()
    try:
        already = conn.execute("SELECT chat_id FROM group_digest_sent WHERE report_date = ?", (day.isoformat(),)).fetchone()
    finally:
        conn.close()
    if already and not force:
        return False
    picture = await asyncio.to_thread(digest_dashboard, day)
    await bot.send_photo(chat_id=int(chat_id), photo=picture,
                         caption=f"📊 МОЙО — звіт за {day:%d.%m.%Y} | тренд регіону")
    conn = digest_db()
    try:
        with conn:
            conn.execute("INSERT OR REPLACE INTO group_digest_sent VALUES (?, ?)", (day.isoformat(), str(chat_id)))
    finally:
        conn.close()
    return True

async def group_here(update, context):
    if not is_owner(update):
        return
    if update.effective_chat.type not in ("group", "supergroup"):
        await update.message.reply_text("Додай бота до групи та виконай /group_here там.")
        return
    await update.message.reply_text(
        f"ID цієї групи: {update.effective_chat.id}\n"
        "Додай у Railway змінну REPORT_GROUP_CHAT_ID з цим значенням. "
        "Після перезапуску бот відправлятиме звіт щодня о 12:00 за Києвом."
    )

async def refresh_focus_optional():
    try:
        await asyncio.to_thread(sync_focus_google)
    except Exception as exc:
        log.warning('Focus refresh unavailable: %s | HTTP status: %s', type(exc).__name__, getattr(getattr(exc, 'response', None), 'status_code', None))


async def group_test(update, context):
    if not is_owner(update):
        return
    chat_id = GROUP_CHAT_ID or (str(update.effective_chat.id)
              if update.effective_chat.type in ("group", "supergroup") else "")
    if not chat_id:
        await context.bot.send_message(chat_id=update.effective_chat.id, text="Спочатку додай REPORT_GROUP_CHAT_ID у Railway або виконай /group_test у групі.")
        return
    day = datetime.now(REPORT_TZ).date() - timedelta(days=1)
    try:
        await context.bot.send_message(chat_id=update.effective_chat.id, text="🔄 Оновлюю продажі, плани та фокуси з Google Sheets перед тестом…")
        await asyncio.to_thread(sync_google_sheets)
        await refresh_focus_optional()
        await send_digest(context.bot, chat_id, day, force=True)
        await context.bot.send_message(chat_id=update.effective_chat.id, text=f"Тестовий звіт за {day:%d.%m.%Y} надіслано.")
    except Exception as exc:
        log.exception("Test group digest failed")
        frames = daily_frames()
        available = sorted(frames)
        recent = ", ".join(available[-5:]) if available else "жодної"
        await context.bot.send_message(chat_id=update.effective_chat.id, text=
            f"Тест не надіслано: {exc}\nОстанні дати продажів у базі: {recent}.\n"
            "Перевір, що в таблицях Продажі та Якісні є вкладки з однаковою датою, "
            "а для розрахунку денного виторгу є також попередній день."
        )

async def digest_loop(app):
    while True:
        now = datetime.now(REPORT_TZ)
        target = datetime.combine(now.date(), dt_time(12, 0), REPORT_TZ)
        if now >= target:
            target += timedelta(days=1)
        await asyncio.sleep(max(1, (target - now).total_seconds()))
        if not GROUP_CHAT_ID:
            continue
        day = datetime.now(REPORT_TZ).date() - timedelta(days=1)
        try:
            # Refresh both sources before sending, avoid stale data.
            await asyncio.to_thread(sync_google_sheets)
            await refresh_focus_optional()
            await send_digest(app.bot, GROUP_CHAT_ID, day)
        except Exception:
            log.exception("Scheduled group digest failed; will not send incomplete report")

async def automatic_startup_test(app):
    """One-off delayed send to verify the Railway scheduler without Telegram commands."""
    if os.getenv("AUTO_TEST_ON_START", "").strip() != "1":
        return
    if not GROUP_CHAT_ID:
        log.error("AUTO_TEST_ON_START enabled, but REPORT_GROUP_CHAT_ID is missing")
        return
    log.info("AUTO_TEST_ON_START enabled: scheduled a one-off report in 300 seconds")
    await asyncio.sleep(300)
    try:
        day = datetime.now(REPORT_TZ).date() - timedelta(days=1)
        await asyncio.to_thread(sync_google_sheets)
        await refresh_focus_optional()
        await send_digest(app.bot, GROUP_CHAT_ID, day, force=True)
        log.info("AUTO TEST SUCCESS: photo sent to group %s for %s", GROUP_CHAT_ID, day)
    except Exception:
        log.exception("AUTO TEST FAILED: report not sent")

# ---- Interim 1C report (Google Sheets) ----
INTERIM_SHEET_ID = os.getenv('INTERIM_SHEET_ID', '18jazHrriQXyfQxbDohZJmHPl1l6XR9706e9tuHZ1vsc').strip()

def _interim_number(value):
    if value is None or str(value).strip() == '':
        return 0.0
    try:
        return float(str(value).replace('\u00a0', '').replace(' ', '').replace(',', '.').replace('₴', ''))
    except (ValueError, TypeError):
        raise ValueError(f'Некоректна сума в 1С: {value!r}')

def parse_interim_rows(rows, report_day, allow_partial=False):
    """Read ONLY store subtotals; receipt/date rows are deliberately ignored."""
    import hashlib
    header_text = '\n'.join(str(c) for row in rows[:8] for c in row)
    match = re.search(r'курс[^\n]*?\b(?:на\s+\d{2}\.\d{2}\.\d{4}\s*[-–:]\s*)(\d+[,.]\d+)', header_text, re.I)
    if not match:
        raise ValueError('У заголовку 1С не знайдено обліковий курс. Очікується «Учетный курс ... - 45,4».')
    rate = _interim_number(match.group(1))
    if not (0 < rate < 1000):
        raise ValueError('Некоректний курс 1С.')
    header_index = next((i for i, row in enumerate(rows) if any(str(x).strip() == 'Дата продажи' for x in row)
                         and any(str(x).strip() == 'Сумма всего ТО' for x in row)), None)
    if header_index is None:
        raise ValueError('Не знайдено заголовки «Дата продажи / Сумма всего ТО».')
    data = {}
    for row in rows[header_index + 1:]:
        if not row:
            continue
        name = str(row[0]).strip()
        if name not in STORE_ORDER:
            continue
        if name in data:
            raise ValueError(f'Повторний підсумковий рядок магазину {name}.')
        data[name] = {'sales': _interim_number(row[1] if len(row)>1 else None),
                      'accessories': _interim_number(row[2] if len(row)>2 else None),
                      'services': _interim_number(row[3] if len(row)>3 else None)}
    if not data:
        raise ValueError("У вкладці 1С поки немає даних жодного магазину.")
    if not allow_partial and set(data) != set(STORE_ORDER):
        missing = sorted(set(STORE_ORDER) - set(data))
        raise ValueError('Неповні дані 1С: відсутні магазини: ' + ', '.join(missing))
    # Hash of meaningful source values, independent of receipt count and cell formatting.
    canonical = json.dumps({'rate': rate, 'stores': data}, sort_keys=True, ensure_ascii=False)
    signature = hashlib.sha256(canonical.encode('utf-8')).hexdigest()
    return rate, data, signature

def fetch_interim_sheet(report_day, allow_partial=False):
    from google.oauth2.service_account import Credentials
    from google.auth.transport.requests import AuthorizedSession
    from urllib.parse import quote
    config = os.getenv('GOOGLE_SERVICE_ACCOUNT_JSON')
    if not config:
        raise ValueError('Немає GOOGLE_SERVICE_ACCOUNT_JSON у Railway.')
    credentials = Credentials.from_service_account_info(json.loads(config), scopes=['https://www.googleapis.com/auth/spreadsheets.readonly'])
    with AuthorizedSession(credentials) as session:
        metadata = google_get(session, f'https://sheets.googleapis.com/v4/spreadsheets/{INTERIM_SHEET_ID}',
                               params={'fields':'sheets.properties.title'},timeout=45)
        metadata.raise_for_status()
        title = sheet_dates(metadata.json()).get(report_day.isoformat())
        if not title:
            raise ValueError(f'Немає вкладки {report_day:%d.%m.%Y} у проміжковій таблиці.')
        address = quote("'" + title.replace("'", "''") + "'", safe='')
        response = google_get(session, f'https://sheets.googleapis.com/v4/spreadsheets/{INTERIM_SHEET_ID}/values/{address}',
                               params={'valueRenderOption':'FORMATTED_VALUE'},timeout=45)
        response.raise_for_status()
        return parse_interim_rows(response.json().get('values', []), report_day, allow_partial=allow_partial)

def interim_dashboard(report_day, slot, rate, data, detected_at=None, show_missing=False):
    """Render the approved dense MOYO dashboard: grouped plan/fact/%/share columns."""
    from PIL import Image, ImageDraw, ImageFont
    from matplotlib import font_manager
    W,H=1700,1900
    im=Image.new('RGB',(W,H),'#e7f2ff'); d=ImageDraw.Draw(im)
    regular=font_manager.findfont(font_manager.FontProperties(family='DejaVu Sans'))
    bold=font_manager.findfont(font_manager.FontProperties(family='DejaVu Sans',weight='bold'))
    fonts={}
    def ft(n,b=False):
        key=(n,b)
        if key not in fonts: fonts[key]=ImageFont.truetype(bold if b else regular,n)
        return fonts[key]
    def rect(x0,y0,x1,y1,fill,r=16,outline=None):
        d.rounded_rectangle((x0,y0,x1,y1),radius=r,fill=fill,outline=outline,width=2 if outline else 1)
    def txt(x,y,v,n=20,c='#173455',b=False,anchor=None):
        d.text((x,y),str(v),font=ft(n,b),fill=c,anchor=anchor)
    def money(v): return f'{v:,.0f}'.replace(',',' ')
    def pct(v): return '—' if v is None else f'{v:.1f}%'
    def color(v): return '#079e5c' if v is not None and v>=100 else '#bf8700' if v is not None and v>=70 else '#d62735'
    month_days=calendar.monthrange(report_day.year,report_day.month)[1]
    plans=load_monthly_plans(report_day.strftime('%Y-%m'))
    results=[]
    for store in STORE_ORDER:
        values=data.get(store,{'sales':0,'accessories':0,'services':0})
        targets={}
        for k in ('sales','accessories','services'):
            try:
                v=plans.loc[store,k]
                targets[k]=float(v)*rate/month_days if pd.notna(v) else None
            except (KeyError,TypeError,ValueError): targets[k]=None
        results.append((store,values,targets))
    totals={k:sum(v[k] for _,v,_ in results) for k in ('sales','accessories','services')}
    targets={k:sum(p[k] for _,_,p in results) if all(p[k] is not None for _,_,p in results) else None for k in totals}
    def perf(actual,plan): return 100*actual/plan if plan is not None and plan>0 else None
    navy='#10355e'; muted='#52677f'
    rect(14,14,W-14,145,navy,24)
    txt(40,27,'MOYO  |  ПРОМІЖКОВИЙ ЗВІТ',46,'white',True)
    txt(42,91,('РЕГІОН — ЦЕНТР    •    НЕПОВНІ ДАНІ' if show_missing and len(data)<len(STORE_ORDER) else 'РЕГІОН — ЦЕНТР    •    ДЕНЬ В ДЕНЬ'),23,'#c7e1fa')
    txt(W-36,33,report_day.strftime('%d.%m.%Y'),29,'white',True,'ra')
    txt(W-36,80,f'Дані виявлено: {(detected_at or datetime.now(REPORT_TZ)):%H:%M}   |   Курс {rate:g} грн/$',21,'#dcecff',True,'ra')
    cards=[('ОБОРОТ','sales','#216dc4'),('АКСЕСУАРИ','accessories','#0e9962'),('ПОСЛУГИ','services','#b63f62')]
    cw=(W-56)//3
    for i,(label,k,accent) in enumerate(cards):
        x=14+i*(cw+14); rect(x,160,x+cw,495,'white',21)
        rect(x+18,180,x+65,229,accent,12)
        txt(x+78,184,label,27,navy,True)
        txt(x+31,186,{'sales':'▣','accessories':'◇','services':'✦'}[k],27,'white',True)
        txt(x+20,239,money(totals[k])+' ₴',39,accent if k!='sales' else navy,True)
        p=perf(totals[k],targets[k]); rect(x+cw-161,178,x+cw-18,228,'#e1f4e9' if p is not None and p>=100 else '#e9f0fa',12)
        txt(x+cw-90,187,pct(p),25,color(p),True,'ma')
        txt(x+22,308,'План, грн',20,muted)
        txt(x+cw-20,308,money(targets[k]) if targets[k] is not None else '—',22,navy,True,'ra')
        d.line((x+20,341,x+cw-20,341),fill='#e4edf7',width=2)
        txt(x+22,350,'Факт, грн',20,muted)
        txt(x+cw-20,350,money(totals[k]),22,navy,True,'ra')
        d.line((x+20,386,x+cw-20,386),fill='#e4edf7',width=2)
        txt(x+22,397,'Виконання',20,muted)
        txt(x+cw-20,397,pct(p),22,color(p),True,'ra')
        rect(x+20,446,x+cw-20,461,'#dce7f3',8)
        if p is not None and p>0: rect(x+20,446,x+20+(cw-40)*min(p,100)/100,461,accent,8)
        if k!='sales':
            share=100*totals[k]/totals['sales'] if totals['sales'] else 0
            txt(x+cw-22,468,f'Частка в обороті: {share:.2f}%',19,navy,True,'ra')
    rect(14,511,W-14,1505,'white',20)
    txt(36,526,('МАГАЗИНИ — ДАНІ '+str(len(data))+'/'+str(len(STORE_ORDER)) if show_missing else 'МАГАЗИНИ — ВИКОНАННЯ ПЛАНУ'),34,navy,True)
    # Widths: store 248; turnover 405; accessories 505; services 505
    x0=30; boundaries=[x0,280,680,1182,1670]
    rect(30,587,1670,687,navy,12)
    txt(43,621,'Магазин',22,'white',True)
    for mid,name in ((480,'ОБОРОТ'),(931,'АКСЕСУАРИ'),(1426,'ПОСЛУГИ')):
        txt(mid,595,name,23,'white',True,'ma')
    columns=[(380,'План'),(500,'Факт'),(635,'%'),(786,'План'),(905,'Факт'),(1052,'%'),(1160,'Частка'),(1280,'План'),(1390,'Факт'),(1538,'%'),(1650,'Частка')]
    for x,label in columns: txt(x,645,label,18,'#dcecff',True,'ra')
    for x in boundaries[1:-1]: d.line((x,587,x,1490),fill='#d0dce9',width=2)
    short={'Буча-Рітейл Парк':'Буча-Рітейл','Київ-Аладдін':'Аладін','Київ-Аркадія':'Аркадія','Київ-Блокбастер':'Блокбастер','Київ-Дрімтаун_new':'Дрім Таун','Київ-Квадрат':'Квадрат','Київ-Комод':'Комод','Київ-Лавіна Молл':'Лавіна','Київ-Материк':'Материк','Київ-Нью Вей':'Нью Вей','Київ-Олімпійський':'Олімпійський','Київ-Республіка Парк':'Республіка Парк','Київ-Ретровіль':'Ретровіль','Київ-Хрещатик 21':'Хрещатик 21'}
    rowh=54
    for i,(store,vals,plan) in enumerate(results):
        y=690+i*rowh
        if i%2==0: rect(30,y,1670,y+rowh-2,'#eef5fd',5)
        txt(43,y+13,short.get(store,store),21,navy,True)
        if show_missing and store not in data:
            # Monthly plan is independent of whether 1C has reported any sales.
            # Preserve missingness: do not show zero facts or 0% completion.
            for k,xp in (('sales',380),('accessories',786),('services',1280)):
                txt(xp,y+14,money(plan[k]) if plan[k] is not None else '—',19,muted,False,'ra')
            txt(465,y+14,"Немає даних",16,"#b63f62",True)
            txt(905,y+14,"—",19,muted,False,'ra')
            txt(1390,y+14,"—",19,muted,False,'ra')
            continue
        for k,xp,xf,xe,xs in (('sales',380,500,556,None),('accessories',786,905,973,1160),('services',1280,1390,1458,1650)):
            pp=perf(vals[k],plan[k]); share=100*vals[k]/vals['sales'] if vals['sales'] else 0
            txt(xp,y+14,money(plan[k]) if plan[k] is not None else '—',19,muted,False,'ra')
            txt(xf,y+12,money(vals[k]),23,navy,True,'ra')
            if pp is not None:
                badge_x=xe
                rect(badge_x,y+8,badge_x+90,y+44,
                     '#dff7e9' if pp>=100 else '#fff1ce' if pp>=70 else '#ffe3e8',9)
                txt(badge_x+45,y+11,pct(pp),20,color(pp),True,'ma')
            if xs is not None: txt(xs,y+14,f'{share:.1f}%',19,navy,True,'ra')
    yy=690+14*rowh+5
    rect(30,yy,1670,yy+53,navy,8)
    txt(43,yy+13,'РАЗОМ',20,'white',True)
    for k,xp,xf,xe,xs in (('sales',380,500,556,None),('accessories',786,905,973,1160),('services',1280,1390,1458,1650)):
        txt(xp,yy+13,money(targets[k]) if targets[k] is not None else '—',19,'white',True,'ra')
        txt(xf,yy+13,money(totals[k]),20,'white',True,'ra')
        txt(xe+82,yy+13,pct(perf(totals[k],targets[k])),20,'#b9f2d6',True,'ra')
        if xs is not None: txt(xs,yy+13,f'{100*totals[k]/totals["sales"] if totals["sales"] else 0:.1f}%',19,'white',True,'ra')
    rect(14,1522,837,1816,'white',20); rect(851,1522,1686,1816,'white',20)
    rect(30,1539,822,1598,'#dcf6e9',13); rect(866,1539,1670,1598,'#fbe5e8',13)
    d.polygon([(66,1548),(49,1567),(59,1567),(59,1582),(73,1582),(73,1567),(83,1567)],fill='#07854e')
    txt(94,1551,'ТОП-3  •  ОБОРОТ',29,'#07854e',True)
    txt(885,1551,'↓ АНТИТОП-3  •  ОБОРОТ',29,'#c82e43',True)
    ranking=[(store,perf(vals['sales'],plan['sales']),vals['sales']) for store,vals,plan in results]
    ranking=[v for v in ranking if v[1] is not None and (not show_missing or v[0] in data)]
    ranking.sort(key=lambda z:z[1],reverse=True)
    if not ranking:
        txt(55,1650,'Плани ще не завантажені',22,muted)
        txt(885,1650,'Плани ще не завантажені',22,muted)
    else:
        # For partial 1C data, avoid overlapping best/worst store rankings.
        # Six reporting stores are required for two distinct sets of three.
        groups = [(50, ranking[:3])]
        if len(ranking) >= 6:
            groups.append((870, list(reversed(ranking[-3:]))))
        else:
            txt(885,1650,'Недостатньо даних для рейтингу',22,muted)
        for x,group in groups:
            for i,(store,pc,actual) in enumerate(group):
                y=1620+i*60
                txt(x,y,f'{i+1}. {short.get(store,store)}',20,navy,True)
                txt(x+530,y,pct(pc),21,color(pc),True)
                txt(x+745,y,money(actual)+' ₴',21,navy,True,'ra')
                if i<2: d.line((x,y+46,x+765,y+46),fill='#e5edf6',width=2)
    from PIL import ImageEnhance, ImageFilter
    im=ImageEnhance.Contrast(im).enhance(1.07)
    im=im.filter(ImageFilter.UnsharpMask(radius=1.2,percent=145,threshold=2))
    buf=io.BytesIO(); im.save(buf,format='PNG',optimize=True); buf.seek(0)
    buf.name=f'moyo_interim_{report_day:%Y%m%d}_{slot}.png'
    return buf

def refresh_interim_plans(report_day):
    """Refresh only the plans sheet, without requiring today's sales/quality tabs."""
    from google.oauth2.service_account import Credentials
    from google.auth.transport.requests import AuthorizedSession
    config = os.getenv("GOOGLE_SERVICE_ACCOUNT_JSON")
    if not config:
        raise ValueError("GOOGLE_SERVICE_ACCOUNT_JSON не налаштовано")
    credentials = Credentials.from_service_account_info(
        json.loads(config), scopes=["https://www.googleapis.com/auth/spreadsheets.readonly"])
    with AuthorizedSession(credentials) as session:
        records = fetch_monthly_plans(session, only_month=report_day.strftime("%m.%Y"))
    month = report_day.strftime("%Y-%m")
    current = {store: (sales, accessories, services)
               for m, store, sales, accessories, services in records if m == month}
    missing = [store for store in STORE_ORDER
               if store not in current or any(value is None for value in current[store])]
    if missing:
        raise ValueError("Немає повних планів за " + month + ": " + ", ".join(missing))
    conn = db()
    try:
        with conn:
            monthly_plans_db(conn)
            conn.execute("DELETE FROM monthly_plans WHERE month = ?", (month,))
            conn.executemany("INSERT INTO monthly_plans VALUES (?, ?, ?, ?, ?)",
                             [(month, store, *current[store]) for store in STORE_ORDER])
    finally:
        conn.close()
    return len(current)


def interim_db():
    conn=db()
    conn.execute('CREATE TABLE IF NOT EXISTS interim_sent (day TEXT, slot INTEGER, chat_id TEXT, signature TEXT, PRIMARY KEY(day,slot,chat_id))')
    return conn

async def interim_test(update, context):
    """Manual preview for today; never marks either scheduled slot as sent."""
    if not is_owner(update):
        return
    day = datetime.now(REPORT_TZ).date()
    chat_id = update.effective_chat.id
    try:
        await context.bot.send_message(
            chat_id=chat_id,
            text=f"🔄 Читаю проміжкові продажі 1С за {day:%d.%m.%Y}…"
        )
        # Refresh monthly plans, so the image uses the newest plan figures.
        await asyncio.to_thread(refresh_interim_plans, day)
        rate, data, _ = await asyncio.to_thread(fetch_interim_sheet, day, True)
        slot = 21 if datetime.now(REPORT_TZ).hour >= 21 else 18 if datetime.now(REPORT_TZ).hour >= 18 else 15
        picture = await asyncio.to_thread(interim_dashboard, day, slot, rate, data, None, True)
        await context.bot.send_photo(
            chat_id=chat_id,
            photo=picture,
            caption=f"🧪 ТЕСТ • МОЙО — {day:%d.%m.%Y}\n"
                    f"🕒 Дані перевірено: {datetime.now(REPORT_TZ):%H:%M} (Київ)\n"
                    f"Отримано магазинів: {len(data)}/{len(STORE_ORDER)}. "
                    f"Відсутні: {', '.join(x for x in STORE_ORDER if x not in data) or 'немає'}. "
                    f"Курс {rate:g} грн/$. Автоматичні відправки не змінено."
        )
    except Exception as exc:
        log.exception("Manual interim test failed")
        await context.bot.send_message(
            chat_id=chat_id,
            text=f"❌ Проміжковий тест не сформовано: {exc}"
        )


def interim_watch_db():
    conn = db()
    conn.execute("""CREATE TABLE IF NOT EXISTS interim_watch_state (
        chat_id TEXT NOT NULL, day TEXT NOT NULL, signature TEXT NOT NULL,
        detected_at TEXT, sent_at TEXT, PRIMARY KEY(chat_id, day))""")
    return conn


async def interim_loop(app):
    """Send the first valid daily 1C upload and each stable changed snapshot once."""
    pending = None
    while True:
        await asyncio.sleep(60)
        if not GROUP_CHAT_ID:
            continue
        now = datetime.now(REPORT_TZ)
        day = now.date()
        day_key = day.isoformat()
        chat_key = str(GROUP_CHAT_ID)
        try:
            rate, data, signature = await asyncio.to_thread(fetch_interim_sheet, day, True)
            conn = interim_watch_db()
            try:
                saved = conn.execute(
                    'SELECT signature, sent_at FROM interim_watch_state WHERE chat_id=? AND day=?',
                    (chat_key, day_key)).fetchone()
            finally:
                conn.close()
            # A baseline without sent_at is NOT a delivered report. This also
            # migrates today's baseline created by older versions of the bot.
            if saved is not None and saved[1] and saved[0] == signature:
                pending = None
                continue
            key = (day_key, signature)
            if pending is None or pending[0] != key:
                pending = (key, now)
                continue  # Verify identical complete data on the next poll.
            detected_at = pending[1]
            await asyncio.to_thread(refresh_interim_plans, day)
            picture = await asyncio.to_thread(interim_dashboard, day, now.hour, rate, data, detected_at, True)
            await app.bot.send_photo(
                chat_id=int(GROUP_CHAT_ID), photo=picture,
                caption=(f'📊 МОЙО ЦЕНТР | ПРОМІЖКОВИЙ ЗВІТ\n'
                         f'🕒 Актуально на {detected_at:%H:%M}'))
            sent_at = datetime.now(REPORT_TZ)
            conn = interim_watch_db()
            try:
                with conn:
                    conn.execute(
                        'INSERT INTO interim_watch_state (chat_id,day,signature,detected_at,sent_at) '
                        'VALUES (?,?,?,?,?) ON CONFLICT(chat_id,day) DO UPDATE SET '
                        'signature=excluded.signature,detected_at=excluded.detected_at,sent_at=excluded.sent_at',
                        (chat_key, day_key, signature, detected_at.isoformat(), sent_at.isoformat()))
            finally:
                conn.close()
            log.info('Interim report delivered for %s; change detected at %s', day_key, detected_at.isoformat())
            pending = None
        except Exception:
            log.exception('Interim report poll failed; will retry')


# ---- Independent daily focus report ----
FOCUS_DAY_SHEET_ID = os.getenv('FOCUS_DAY_SHEET_ID', '').strip()

def parse_focus_day(settings, rows):
    groups, rules = {}, {}
    for row in settings[1:]:
        if not any(row): continue
        if len(row)<4: raise ValueError('Неповний рядок налаштувань фокусів')
        if norm(row[3]) not in ('так','ні'): raise ValueError('Активний: Так або Ні')
        if norm(row[3]) == 'ні': continue
        order, label, term = int(row[0]), str(row[1]).strip(), norm(row[2])
        if not label or not term: raise ValueError('Порожній фокус або номенклатура')
        if label in groups and groups[label]!=order: raise ValueError('Різні номери однієї групи')
        groups[label]=order
        if term in rules and rules[term]!=label: raise ValueError('Номенклатура у двох групах')
        rules[term]=label
    labels=sorted(groups,key=lambda x:(groups[x],x))
    if not labels: raise ValueError('Немає активних фокусів')
    header=next((i for i,r in enumerate(rows) if len(r)>2 and norm(r[1])=='склад' and norm(r[2])=='количество'),None)
    if header is None: raise ValueError('Не знайдено заголовок Склад / Количество')
    data={}; store=None
    for row in rows[header+1:]:
        if len(row)<2 or not row[1]: continue
        name=str(row[1]).strip(); key=norm(name)
        if key in ('итог','итого','всього','разом'): break
        if name in STORE_ORDER:
            if name in data: raise ValueError('Повтор магазину: '+name)
            store=name; data[store]=dict.fromkeys(labels,0); continue
        if store is None or len(row)<3 or row[2]=='': continue
        matches={label for term,label in rules.items() if key==term or (re.fullmatch(r'[a-z0-9-]+',term) and re.search(r'(?<![a-z0-9-])'+re.escape(term)+r'(?![a-z0-9-])',key))}
        if len(matches)>1: raise ValueError('Неоднозначний фокус: '+name)
        for label in matches: data[store][label]+=_interim_number(row[2])
    if not data: raise ValueError('Немає даних магазинів')
    import hashlib
    signature=hashlib.sha256(json.dumps([labels,data],sort_keys=True,ensure_ascii=False).encode()).hexdigest()
    return labels,data,signature

def fetch_focus_day(day):
    from google.oauth2.service_account import Credentials
    from google.auth.transport.requests import AuthorizedSession
    from urllib.parse import quote
    if not FOCUS_DAY_SHEET_ID: raise ValueError('Немає FOCUS_DAY_SHEET_ID')
    credentials=Credentials.from_service_account_info(json.loads(os.environ['GOOGLE_SERVICE_ACCOUNT_JSON']),scopes=['https://www.googleapis.com/auth/spreadsheets.readonly'])
    with AuthorizedSession(credentials) as session:
        base=f'https://sheets.googleapis.com/v4/spreadsheets/{FOCUS_DAY_SHEET_ID}'
        def read(title):
            response=google_get(session,base+'/values/'+quote("'"+title+"'",safe=''),params={'valueRenderOption':'UNFORMATTED_VALUE'},timeout=45)
            response.raise_for_status(); return response.json().get('values',[])
        return parse_focus_day(read('Налаштування'),read(day.strftime('%d.%m.%Y')))

def focus_week_bounds(today, previous=False):
    monday=today-timedelta(days=today.weekday())
    return (monday-timedelta(days=7), monday-timedelta(days=1)) if previous else (monday,today)


def fetch_focus_week(start,end):
    from google.oauth2.service_account import Credentials
    from google.auth.transport.requests import AuthorizedSession
    from urllib.parse import quote
    credentials=Credentials.from_service_account_info(json.loads(os.environ['GOOGLE_SERVICE_ACCOUNT_JSON']),scopes=['https://www.googleapis.com/auth/spreadsheets.readonly'])
    with AuthorizedSession(credentials) as session:
        base=f'https://sheets.googleapis.com/v4/spreadsheets/{FOCUS_DAY_SHEET_ID}'
        response=google_get(session,base,params={'fields':'sheets(properties(title))'},timeout=45)
        response.raise_for_status()
        titles={x['properties']['title'] for x in response.json().get('sheets',[])}
        def read(title):
            response=google_get(session,base+'/values/'+quote("'"+title+"'",safe=''),params={'valueRenderOption':'UNFORMATTED_VALUE'},timeout=45)
            response.raise_for_status(); return response.json().get('values',[])
        settings=read('Налаштування')
        total={}; missing=[]; incomplete=[]; count=0; labels=[]
        for i in range((end-start).days+1):
            day=start+timedelta(days=i); title=day.strftime('%d.%m.%Y')
            if title not in titles: missing.append(title); continue
            labels,data,_=parse_focus_day(settings,read(title)); count+=1
            if len(data)<len(STORE_ORDER):
                absent=[store.replace("Київ-", "") for store in STORE_ORDER if store not in data]
                incomplete.append(f"{day:%d.%m} — відсутні дані: {', '.join(absent)}")
            for store,values in data.items():
                dest=total.setdefault(store,dict.fromkeys(labels,0))
                for label,value in values.items(): dest[label]+=value
        return labels,total,count,missing,incomplete


async def focus_week_show(update,context,previous=False):
    now=datetime.now(REPORT_TZ); start,end=focus_week_bounds(now.date(),previous)
    labels,data,count,missing,incomplete=await asyncio.to_thread(fetch_focus_week,start,end)
    if not count:
        await update.effective_message.reply_text('Немає вкладок за обраний тиждень.'); return
    period=f'{start:%d.%m.%Y} – {end:%d.%m.%Y}'
    coverage=f'Днів {count}/{(end-start).days+1}'
    if missing: coverage+=' • НЕПОВНІ ДАНІ'
    photo=await asyncio.to_thread(focus_day_dashboard,start,labels,data,now,period,coverage)
    caption=f'🎯 Фокуси | {period} • {coverage}'
    if missing: caption+='\nВідсутні вкладки: '+', '.join(missing)
    if incomplete: caption+='\n'+'\n'.join(incomplete)
    buttons=[]
    if GROUP_CHAT_ID and str(update.effective_chat.id)!=str(GROUP_CHAT_ID):
        buttons.append([InlineKeyboardButton('📤 Надіслати в групу',callback_data='fd:send')])
    buttons.append([InlineKeyboardButton('⬅️ Обрати іншу дату',callback_data='fd:menu')])
    await context.bot.send_photo(chat_id=update.effective_chat.id,photo=photo,caption=caption[:1024],reply_markup=InlineKeyboardMarkup(buttons))
    if len(caption)>1024:
        for note in incomplete:
            await update.effective_message.reply_text(note)


def focus_day_dashboard(day, labels, data, now, period=None, coverage=None):
    from PIL import Image, ImageDraw, ImageFont
    from matplotlib import font_manager
    import textwrap
    n=len(labels); cols=max(1,n); pages=1; W=max(1700,360+224*n)
    H=170+pages*(160+110+55*(len(STORE_ORDER)+1))+65
    im=Image.new('RGB',(W,H),'#e7f2ff'); d=ImageDraw.Draw(im)
    regular=font_manager.findfont(font_manager.FontProperties(family='DejaVu Sans')); bold=font_manager.findfont(font_manager.FontProperties(family='DejaVu Sans',weight='bold'))
    def t(x,y,s,size=25,b=False,c='#10355e',anchor=None):
        d.text((x,y),str(s),font=ImageFont.truetype(bold if b else regular,size),fill=c,anchor=anchor)
    def box(x,y,w,h,c): d.rounded_rectangle((x,y,x+w,y+h),radius=15,fill=c)
    def val(v): return f'{v:g}'
    def color(v): return '#079e5c' if v>0 else '#d62735'
    box(14,14,W-28,130,'#10355e'); t(40,30,'MOYO | ТИЖНЕВИЙ ЗВІТ — ФОКУСИ' if period else 'MOYO | ПРОМІЖКОВИЙ ЗВІТ — ФОКУСИ',40,True,'white'); t(42,91,(f'ЦЕНТР • {period} • {coverage}' if period else f'ЦЕНТР • {day:%d.%m.%Y} • Перевірено {now:%H:%M} • Магазини {len(data)}/{len(STORE_ORDER)}'),25,False,'#dcecff')
    y=160
    for start in range(0,n,cols):
        chunk=labels[start:start+cols]; cw=(W-40)//len(chunk); tw=(W-360)//len(chunk)
        for i,label in enumerate(chunk):
            x=20+i*cw; box(x,y,cw-10,140,'white'); t(x+12,y+12,'\n'.join(textwrap.wrap(label,max(8,(cw-25)//15))),23,True); total=sum(v[label] for v in data.values()); t(x+cw//2,y+105,val(total)+' шт.',38,True,color(total),'mm')
        y+=155; box(14,y,W-28,100,'#10355e'); t(30,y+35,'Магазин',26,True,'white')
        for i,label in enumerate(chunk): t(350+i*tw+tw//2,y+12,'\n'.join(textwrap.wrap(label,max(8,(tw-12)//13))),21,True,'white','ma')
        y+=105
        for j,store in enumerate(STORE_ORDER+['Регіон']):
            box(14,y,W-28,52,'#dcecff' if j%2==0 else 'white'); t(30,y+12,store.replace('Київ-',''),25,True)
            for i,label in enumerate(chunk):
                v=sum(a[label] for a in data.values()) if store=='Регіон' else data.get(store,{}).get(label)
                t(350+i*tw+tw//2,y+26,'—' if v is None else val(v),28,True,'#52677f' if v is None else color(v),'mm')
            y+=55
        y+=10
    t(25,y+5,'— немає даних магазину • 0 — немає продажів • кількість з урахуванням повернень',23)
    buf=io.BytesIO(); im.save(buf,format='PNG'); buf.seek(0); buf.name='focus_day.png'; return buf

def focus_day_menu():
    return InlineKeyboardMarkup([
        [InlineKeyboardButton('📊 Сьогодні', callback_data='fd:today'), InlineKeyboardButton('📊 Вчора', callback_data='fd:yesterday')],
        [InlineKeyboardButton('📅 Поточний тиждень', callback_data='fd:week'), InlineKeyboardButton('📅 Минулий тиждень', callback_data='fd:lastweek')],
        [InlineKeyboardButton('📅 Обрати дату', callback_data='fd:dates:0')],
        [InlineKeyboardButton('⬅️ Назад', callback_data='nav:section:products')]])


def focus_day_available_dates():
    from google.oauth2.service_account import Credentials
    from google.auth.transport.requests import AuthorizedSession
    credentials=Credentials.from_service_account_info(json.loads(os.environ['GOOGLE_SERVICE_ACCOUNT_JSON']),scopes=['https://www.googleapis.com/auth/spreadsheets.readonly'])
    with AuthorizedSession(credentials) as session:
        response=google_get(session,f'https://sheets.googleapis.com/v4/spreadsheets/{FOCUS_DAY_SHEET_ID}',params={'fields':'sheets(properties(title))'},timeout=45)
        response.raise_for_status()
        dates=set()
        for sheet in response.json().get('sheets',[]):
            title=sheet['properties']['title']
            try:
                day=datetime.strptime(title,'%d.%m.%Y').date()
                if day.strftime('%d.%m.%Y')==title and day<=datetime.now(REPORT_TZ).date(): dates.add(day)
            except ValueError: pass
        return sorted(dates,reverse=True)


async def focus_day_show(update,context,day):
    now=datetime.now(REPORT_TZ)
    if day>now.date(): raise ValueError('Дата не може бути в майбутньому')
    labels,data,_=await asyncio.to_thread(fetch_focus_day,day)
    photo=await asyncio.to_thread(focus_day_dashboard,day,labels,data,now)
    buttons=[]
    if GROUP_CHAT_ID and str(update.effective_chat.id)!=str(GROUP_CHAT_ID):
        buttons.append([InlineKeyboardButton('📤 Надіслати в групу',callback_data='fd:send')])
    buttons.append([InlineKeyboardButton('⬅️ Обрати іншу дату',callback_data='fd:menu')])
    await context.bot.send_photo(chat_id=update.effective_chat.id,photo=photo,caption=f'🎯 Фокуси | {day:%d.%m.%Y} • {now:%H:%M}',reply_markup=InlineKeyboardMarkup(buttons))


async def focus_day_cmd(update,context):
    if not is_owner(update): return
    try:
        if not context.args:
            await update.effective_message.reply_text('🎯 Фокуси день — оберіть дату:',reply_markup=focus_day_menu()); return
        day=datetime.strptime(context.args[0],'%d.%m.%Y').date()
        await focus_day_show(update,context,day)
    except Exception:
        log.exception('Focus day manual report failed'); await update.effective_message.reply_text('Не вдалося сформувати фокуси. Перевірте дату, наявність вкладки та доступ до таблиці.')


async def focus_day_callback(update,context):
    q=update.callback_query
    if not is_owner(update):
        await q.answer('Доступ лише власнику.',show_alert=True); return
    await q.answer()
    action=q.data.split(':')
    try:
        if action[1]=='menu':
            await q.message.reply_text('🎯 Фокуси день — оберіть дату:',reply_markup=focus_day_menu()); return
        if action[1]=='send':
            if not GROUP_CHAT_ID: raise ValueError('Групу не налаштовано')
            if not q.message.photo: raise ValueError('Немає зображення звіту')
            await context.bot.send_photo(chat_id=int(GROUP_CHAT_ID),photo=q.message.photo[-1].file_id,caption=q.message.caption)
            await q.edit_message_reply_markup(reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton('⬅️ Обрати іншу дату',callback_data='fd:menu')]]))
            await q.message.reply_text('✅ Звіт надіслано в групу.'); return
        if action[1] in ('week','lastweek'):
            await focus_week_show(update,context,action[1]=='lastweek'); return
        if action[1]=='dates':
            dates=await asyncio.to_thread(focus_day_available_dates); page=max(0,int(action[2])); page=min(page,max(0,(len(dates)-1)//10))
            rows=[[InlineKeyboardButton(d.strftime('%d.%m.%Y'),callback_data='fd:pick:'+d.isoformat())] for d in dates[page*10:page*10+10]]
            nav=[]
            if page: nav.append(InlineKeyboardButton('◀️ Новіші',callback_data=f'fd:dates:{page-1}'))
            if (page+1)*10<len(dates): nav.append(InlineKeyboardButton('Старіші ▶️',callback_data=f'fd:dates:{page+1}'))
            if nav: rows.append(nav)
            rows.append([InlineKeyboardButton('⬅️ Назад',callback_data='fd:menu')])
            await q.message.reply_text('📅 Оберіть дату:' if dates else 'Немає доступних вкладок з датами.',reply_markup=InlineKeyboardMarkup(rows)); return
        today=datetime.now(REPORT_TZ).date()
        if action[1]=='today': day=today
        elif action[1]=='yesterday': day=today-timedelta(days=1)
        elif action[1]=='pick': day=datetime.strptime(action[2],'%Y-%m-%d').date()
        else: return
        await focus_day_show(update,context,day)
    except Exception:
        log.exception('Focus day callback failed'); await q.message.reply_text('Не вдалося виконати дію. Перевірте наявність вкладки за дату, доступ до таблиці або налаштування групи.')


async def focus_day_loop(app):
    pending=None
    while True:
        await asyncio.sleep(60)
        if not GROUP_CHAT_ID or not FOCUS_DAY_SHEET_ID: continue
        try:
            now=datetime.now(REPORT_TZ); day=now.date(); key=(str(GROUP_CHAT_ID),day.isoformat())
            labels,data,sig=await asyncio.to_thread(fetch_focus_day,day)
            conn=db()
            try:
                with conn:
                    conn.execute('CREATE TABLE IF NOT EXISTS focus_day_sent (chat TEXT, day TEXT, signature TEXT, PRIMARY KEY(chat,day))')
                    saved=conn.execute('SELECT signature FROM focus_day_sent WHERE chat=? AND day=?',key).fetchone()
            finally: conn.close()
            if saved and saved[0]==sig: pending=None; continue
            if pending!=(key,sig): pending=(key,sig); continue
            photo=await asyncio.to_thread(focus_day_dashboard,day,labels,data,now)
            await app.bot.send_photo(chat_id=int(GROUP_CHAT_ID),photo=photo,caption=f'🎯 МОЙО ЦЕНТР | ФОКУСИ ДЕНЬ\n🕒 Перевірено {now:%H:%M}')
            conn=db()
            try:
                with conn: conn.execute('INSERT OR REPLACE INTO focus_day_sent VALUES (?,?,?)',(*key,sig))
            finally: conn.close()
            pending=None
        except Exception:
            pending=None; log.exception('Focus day poll failed; will retry')


# Year-over-year turnover: cumulative sales and same-day differences from Power BI PY.
def turnover_yoy_report(report_day=None):
    frames = daily_frames()
    if not frames:
        raise ValueError('Немає даних продажів. Виконай /sync.')
    day_key = report_day.isoformat() if report_day else max(frames)
    if day_key not in frames:
        raise ValueError('Немає звіту за ' + day_key)
    day = datetime.strptime(day_key, '%Y-%m-%d').date()
    current = frames[day_key]
    required = {'store', 'cumulative_sales', 'cumulative_py'}
    if not required.issubset(current.columns):
        raise ValueError('У звіті бракує обороту або ПродажиPY.')
    current = current[current.store.isin(STORE_ORDER)].copy()
    if set(current.store) != set(STORE_ORDER) or current[list(required - {'store'})].isna().any().any():
        raise ValueError('Неповні накопичувальні дані за ' + day_key)
    def n(v):
        return f'{v:,.0f}'.replace(',', ' ')
    def diff(old, new):
        change = new-old
        symbol = '🟢' if change>0 else '🔴' if change<0 else '⚪'
        sign = '+' if change>0 else ''
        percent = f'{sign}{change/old*100:.1f}%' if old else ('0.0%' if new==0 else 'н/д (база 0)')
        return f'{symbol} {sign}{n(change)} $ ({percent})'
    old = float(current.cumulative_py.sum())
    new = float(current.cumulative_sales.sum())
    lines = [
        '📊 МОЙО | ОБОРОТ РІК ДО РОКУ',
        f'📅 01–{day:%d.%m.%Y} проти 01–{day.day:02d}.{day.month:02d}.{day.year-1}',
        '', f'2025: {n(old)} $', f'2026: {n(new)} $',
        'Зміна: '+diff(old,new), '', '🏬 ПО МАГАЗИНАХ (2025 → 2026):'
    ]
    rows=[]
    for _,r in current.iterrows():
        a=float(r.cumulative_py); b=float(r.cumulative_sales)
        rows.append((str(r.store),a,b,b-a))
    for name,a,b,change in sorted(rows,key=lambda x:x[3]):
        lines.append(f'{html.escape(name.replace("Київ-", ""))}: {n(a)} → {n(b)} $ | {diff(a,b)}')
    lines.extend(['', '📉 НАЙБІЛЬШЕ ПАДІННЯ:'])
    for name,a,b,change in sorted(rows,key=lambda x:x[3])[:3]:
        lines.append(f'• {html.escape(name.replace("Київ-", ""))}: {diff(a,b)}')
    lines.append('📈 НАЙБІЛЬШЕ ЗРОСТАННЯ:')
    for name,a,b,change in sorted(rows,key=lambda x:x[3],reverse=True)[:3]:
        lines.append(f'• {html.escape(name.replace("Київ-", ""))}: {diff(a,b)}')
    if day.day>1:
        previous_key=(day-timedelta(days=1)).isoformat()
        previous=frames.get(previous_key)
        if previous is not None and {'store','cumulative_sales','cumulative_py'}.issubset(previous.columns):
            previous=previous[previous.store.isin(STORE_ORDER)]
            if set(previous.store)==set(STORE_ORDER) and not previous[['cumulative_sales','cumulative_py']].isna().any().any():
                yesterday_old=old-float(previous.cumulative_py.sum())
                yesterday_new=new-float(previous.cumulative_sales.sum())
                lines.extend(['', f'📆 ЛИШЕ ЗА {day:%d.%m}:',
                              f'{day.year-1}: {n(yesterday_old)} $ | {day.year}: {n(yesterday_new)} $',
                              'Зміна: '+diff(yesterday_old,yesterday_new)])
            else:
                lines.extend(['', 'Денне порівняння недоступне: неповний попередній зріз.'])
        else:
            lines.extend(['', 'Денне порівняння недоступне: немає попереднього накопичувального зрізу.'])
    lines.extend(['', 'Джерело: накопичувальні Продажи та ПродажиPY з Power BI.'])
    return '\n'.join(lines)


async def yoy_cmd(update, context):
    if not is_owner(update):
        return
    try:
        day=None
        if context.args:
            day=datetime.strptime(context.args[0], '%d.%m.%Y').date()
        report=await asyncio.to_thread(turnover_yoy_report, day)
        for start in range(0,len(report),3500):
            await update.effective_message.reply_text(report[start:start+3500])
    except (ValueError, IndexError) as exc:
        await update.effective_message.reply_text('❌ '+str(exc)+'\nПриклад: /yoy 21.11.2026')


# Private-only interactive preview. Does not touch scheduled-send state.
def focus_dashboard(data, start, end, old_start=None, old_end=None, compact=True):
    from PIL import Image, ImageDraw, ImageFont
    from matplotlib import font_manager
    names = {name: unit for (name, _), (unit, _) in data.items() if not name.endswith(' · сума')}
    def pair(metric):
        old = focus_total(data, metric, old_start, old_end) if old_start else None
        new = focus_total(data, metric, start, end)
        change = (new-old)/old*100 if new is not None and old is not None and old>0 else (0.0 if old == new == 0 else None)
        return old,new,change
    rows = [(name,unit,pair(name),pair(name+' · сума')) for name,unit in names.items()]
    groups = [('ФОКУСНІ ТОВАРИ',[r for r in rows if r[1]!='$' and r[0] not in ('Android','Самсунг','Айфон','Ноутбуки','Реф Епл','Реф Самсунг')]),('СМАРТФОНИ ТА НОУТБУКИ',[r for r in rows if r[1]!='$' and r[0] in ('Android','Самсунг','Айфон','Ноутбуки','Реф Епл','Реф Самсунг')]),('ФІНАНСОВІ ПОКАЗНИКИ',[r for r in rows if r[1]=='$'])]
    groups=[(t,r) for t,r in groups if r]
    W=1800 if compact else 2200; H=390+len(rows)*53+len(groups)*110+220
    im=Image.new('RGB',(W,H),'#e7f2ff'); d=ImageDraw.Draw(im); fonts={}
    navy='#08294f'
    def text(x,y,v,n=25,b=False,c=navy,a='la'):
        k=(n,b)
        if k not in fonts: fonts[k]=ImageFont.truetype(font_manager.findfont(font_manager.FontProperties(family='DejaVu Sans',weight='bold' if b else 'normal')),n)
        d.text((x,y),str(v),font=fonts[k],fill=c,anchor=a)
    def rect(x,y,x2,y2,c): d.rounded_rectangle((x,y,x2,y2),radius=12,fill=c)
    def val(v): return '—' if v is None else f'{v:,.0f}'.replace(',',' ')
    def color(v): return '#008344' if v is not None and v>0 else '#bd1830' if v is not None and v<0 else '#526479'
    def period(a,b): return '—' if a is None else a.strftime('%d.%m.%y') if a==b else f'{a:%d.%m.%y}–{b:%d.%m.%y}'
    def delta(p): return p[1]-p[0] if p[0] is not None and p[1] is not None else None
    def pill(x,y,p,unit):
        v=p[2]; diff=delta(p)
        label = 'Н/Д' if diff is None else f'{v:+.1f}%' if v is not None and v != 0 else '0.0%' if v == 0 else f'+{val(diff)} {unit}' if diff>0 else f'{val(diff)} {unit}'
        rect(x-77,y-4,x+77,y+33,'#ddf4e7' if diff is not None and diff>0 else '#fce3e7' if diff is not None and diff<0 else '#e8eef4')
        n=23
        while n>12:
            k=(n,True)
            if k not in fonts: fonts[k]=ImageFont.truetype(font_manager.findfont(font_manager.FontProperties(family='DejaVu Sans',weight='bold')),n)
            if fonts[k].getlength(label)<=144: break
            n-=1
        text(x,y,label,n,True,color(diff),'ma')
    rect(12,12,W-12,112,navy); text(30,25,'MOYO | ЗВЕДЕНИЙ ЗВІТ — ФОКУСИ',38,True,'white')
    text(30,77,f'РЕГІОН — ЦЕНТР  •  {period(start,end)}',24,False,'white')
    text(30,125,f'Порівняння: {period(old_start,old_end)} → {period(start,end)}' if old_start else 'Продажі за обраний період',25,True)
    ranked=[r for r in rows if r[2][2] is not None]
    up=sum(delta(r[2]) is not None and delta(r[2])>0 for r in rows); down=sum(delta(r[2]) is not None and delta(r[2])<0 for r in rows)
    same=sum(delta(r[2])==0 for r in rows); missing=len(rows)-up-down-same
    cards=[('НАПРЯМКИ',len(rows),navy),('ЗРОСТАННЯ',up,'#008344'),('ПАДІННЯ',down,'#bd1830'),('БЕЗ ЗМІН',same,'#526479'),('НЕМАЄ ДАНИХ',missing,'#526479')]
    cw=(W-40)//5
    for i,(label,v,c) in enumerate(cards):
        x=12+i*cw; rect(x,170,x+cw-8,280,'white'); text(x+18,182,label,22,True); text(x+18,217,v,39,True,c)
    text(30,295,'Динаміка напрямків: шт. або $ для фінансових показників.  Н/Д — немає даних; з нуля — абсолютний приріст.',22)
    y=340
    for title,items in groups:
        financial=title=='ФІНАНСОВІ ПОКАЗНИКИ'
        rect(12,y,W-12,y+100,navy); text(30,y+9,title,25,True,'white')
        headers=['Напрямок']; keys=[]
        for label in (['Сума, $'] if financial else ['Шт.','Сума, грн']):
            for idx,lab in [(0,period(old_start,old_end)),(1,period(start,end))]+([] if compact else [(3,'Δ')])+[(2,'Δ %')]:
                if not old_start and idx!=1: continue
                headers.append(label+' · '+lab if idx in (0,1) else label+' '+lab); keys.append((label,idx))
        xs=[350+(W-370)*(i+.5)/len(keys) for i in range(len(keys))]
        text(30,y+49,headers[0],22,True,'white')
        for x,h in zip(xs,headers[1:]):
            if " · " in h:
                label, dates = h.split(" · ", 1)
                text(x,y+34,label,17,True,"white","ma")
                if len(dates)>12:
                    first,last=dates.split('–',1)
                    text(x,y+53,first+' –',20,True,"white","ma")
                    text(x,y+76,last,20,True,"white","ma")
                else:
                    text(x,y+60,dates,20,True,"white","ma")
            else:
                text(x,y+49,h,17,True,"white","ma")
        y+=104
        for i,(name,unit,q,m) in enumerate(items):
            rect(12,y,W-12,y+50,'white' if i%2 else '#f1f8fd'); text(30,y+12,name,23,True)
            for x,(label,idx) in zip(xs,keys):
                p=q if label in ('Шт.','Сума, $') else m
                if idx==2: pill(x,y+13,p, 'шт.' if label=='Шт.' else '$' if financial else 'грн')
                else: text(x,y+12,val(delta(p) if idx==3 else p[idx]),23,idx==1,navy,'ma')
            y+=53
        y+=4
    for x,title,items in [(12,'ТОП-3 • ЗРОСТАННЯ',sorted([r for r in ranked if r[2][2]>0],key=lambda r:-r[2][2])[:3]),(W//2+5,'АНТИТОП-3 • ПАДІННЯ',sorted([r for r in ranked if r[2][2]<0],key=lambda r:r[2][2])[:3])]:
        rect(x,y,x+W//2-20,y+175,'white'); text(x+18,y+12,title,25,True)
        for j,r in enumerate(items): text(x+18,y+50+j*37,f'{r[0]}  {r[2][2]:+.1f}%',23,True,color(r[2][2]))
    y+=185
    text(30,y,'MOYO • CENTRAL REGION • АНАЛІТИКА',21,True)
    im=im.crop((0,0,W,y+40)); buf=io.BytesIO(); im.save(buf,format='PNG'); buf.seek(0); buf.name='moyo_focus.png'; return buf


async def focusreport_cmd(update, context):
    if not is_owner(update) or update.effective_chat.type != 'private': return
    await focusreport_home(update.effective_message)


async def focusreport_home(message):
    await message.reply_text('🎯 Зведений звіт — обери період:',reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton(label,callback_data='fr:list:'+mode+':0')] for label,mode in [('Конкретна дата','day'),('Тиждень','week'),('Місяць','month'),('Місяць до місяця','mom')]]+[[InlineKeyboardButton('Оновити дані',callback_data='fr:sync')]]))


async def focusreport_callback(update, context):
    q=update.callback_query
    if not is_owner(update) or update.effective_chat.type!='private':
        await q.answer('Лише особистий чат власника',show_alert=True); return
    await q.answer()
    try:
        p=q.data.split(':'); action=p[1]
        if action=='home': await focusreport_home(q.message); return
        if action=='sync':
            await q.message.reply_text(await asyncio.to_thread(sync_focus_google)); await focusreport_home(q.message); return
        data=focus_data()
        if not data: raise ValueError('Спочатку онови дані.')
        dates=sorted({datetime.fromisoformat(day).date() for _,day in data},reverse=True)
        latest=dates[0]; months=sorted({d.replace(day=1) for d in dates},reverse=True)
        mode=p[2]
        if action in ('list','old'):
            choices=dates if mode=='day' else sorted({d-timedelta(days=d.weekday()) for d in dates},reverse=True) if mode=='week' else months
            page=int(p[3]); target=p[4] if action=='old' else None
            buttons=[]
            for d in choices[page*15:(page+1)*15]:
                if target==d.isoformat(): continue
                label=week_title(d) if mode=='week' else d.strftime('%d.%m.%Y' if mode=='day' else '%m.%Y')
                cb=f'fr:run:{mode}:{d}' if mode!='mom' else f'fr:old:mom:0:{d}' if action=='list' else f'fr:run:mom:{target}:{d}'
                buttons.append([InlineKeyboardButton(label,callback_data=cb)])
            nav=[]
            for pg,label in [(page-1,'Новіші'),(page+1,'Старіші')]:
                if 0<=pg and pg*15<len(choices): nav.append(InlineKeyboardButton(label,callback_data=f'fr:{action}:{mode}:{pg}'+(f':{target}' if target else '')))
            if nav: buttons.append(nav)
            buttons.append([InlineKeyboardButton('Назад',callback_data='fr:home')]); await q.message.reply_text('Обери базовий місяць:' if action=='old' else 'Обери період:',reply_markup=InlineKeyboardMarkup(buttons)); return
        if action=='run':
            buttons=[[InlineKeyboardButton(label,callback_data='fr:render:'+':'.join(p[2:])+':'+kind)] for label,kind in [('Компактний','c'),('Розширений','e')]]
            await q.message.reply_text('Обери формат • увесь регіон:',reply_markup=InlineKeyboardMarkup(buttons)); return
        if action!='render': raise ValueError('Відкрий /focusreport знову.')
        compact=p[-1]=='c'
        start=datetime.fromisoformat(p[3]).date(); old_start=old_end=None
        if mode=='day':
            end=start; prev=start.replace(day=1)-timedelta(days=1); old_start=old_end=focus_comparison_date(start,prev.year,prev.month)
        elif mode=='week':
            end=min(start+timedelta(days=6),latest); old_start=start-timedelta(days=7); old_end=end-timedelta(days=7)
        else:
            end=min(start.replace(day=calendar.monthrange(start.year,start.month)[1]),latest)
            if mode=='mom':
                old_start=datetime.fromisoformat(p[4]).date(); n=min(end.day,calendar.monthrange(old_start.year,old_start.month)[1],(latest-old_start).days+1); end=start.replace(day=n); old_end=old_start.replace(day=n)
        pic=await asyncio.to_thread(focus_dashboard,data,start,end,old_start,old_end,compact)
        await q.message.reply_photo(pic,caption='🧪 MOYO • Фокуси')
    except Exception as exc:
        log.exception('Focus report failed'); await q.message.reply_text('❌ '+str(exc))


async def private_test_menu(update, context):
    if not is_owner(update):
        return
    if update.effective_chat.type != "private":
        await update.effective_message.reply_text("🔒 Команда /test доступна лише в особистому чаті з ботом.")
        return
    keyboard = InlineKeyboardMarkup([
        [InlineKeyboardButton("🎯 Зведений звіт по фокусах", callback_data="fr:home")],
        [InlineKeyboardButton("📊 За минулий день", callback_data="private_test:day")],
        [InlineKeyboardButton("📈 Місячний тренд", callback_data="private_test:month")],
        [InlineKeyboardButton("📊 Оборот рік до року", callback_data="private_test:yoy")],
        [InlineKeyboardButton("📅 Тижневий звіт", callback_data="private_test:week")],
        [InlineKeyboardButton("📊 Проміжковий звіт 1С", callback_data="private_test:interim")],
    ])
    await update.effective_message.reply_text(
        "🧪 Тест звітів — обери звіт. Надішлю його тільки сюди, не в групу.",
        reply_markup=keyboard,
    )


def fetch_interim_sheet_with_retry(report_day, allow_partial=False):
    """Retry transient Sheets quota errors without touching the group schedule."""
    import time
    for attempt in range(4):
        try:
            return fetch_interim_sheet(report_day, allow_partial=allow_partial)
        except Exception as exc:
            if '429' not in str(exc) or attempt == 3:
                raise
            time.sleep((2 ** attempt) * 10)

async def private_test_selected(update, context):
    query = update.callback_query
    if not is_owner(update):
        await query.answer("Немає доступу.", show_alert=True)
        return
    if update.effective_chat.type != "private":
        await query.answer("Тест доступний лише в особистому чаті.", show_alert=True)
        return
    kind = query.data.split(":", 1)[1]
    if kind not in ("day", "month", "week", "interim", "yoy"):
        await query.answer("Невідомий звіт.", show_alert=True)
        return
    await query.answer()
    chat_id = update.effective_chat.id
    today = datetime.now(REPORT_TZ).date()
    yesterday = today - timedelta(days=1)
    try:
        await context.bot.send_message(chat_id=chat_id, text="🔄 Формую тестовий звіт…")
        if kind == "yoy":
            report = await asyncio.to_thread(turnover_yoy_report, yesterday)
            for start in range(0, len(report), 3500):
                await context.bot.send_message(chat_id=chat_id, text=report[start:start+3500])
            return
        if kind == "day":
            picture = await asyncio.to_thread(digest_dashboard, yesterday)
            caption = f"🧪 ТЕСТ • МОЙО — за минулий день ({yesterday:%d.%m.%Y})"
        elif kind == "week":
            last_sunday = today - timedelta(days=today.weekday()+1)
            picture = await asyncio.to_thread(performance_dashboard, "week", last_sunday)
            caption = f"🧪 ТЕСТ • МОЙО — тижневий звіт до {last_sunday:%d.%m.%Y}"
        elif kind == "month":
            picture = await asyncio.to_thread(performance_dashboard, "month", yesterday)
            caption = f"🧪 ТЕСТ • МОЙО — місячний тренд станом на {yesterday:%d.%m.%Y}"
        else:
            # Load current month plans independently from sales/quality tabs.
            # If Google temporarily rate-limits, use existing cached plans if complete.
            try:
                await asyncio.to_thread(refresh_interim_plans, today)
            except Exception as plan_exc:
                cached = load_monthly_plans(today.strftime("%Y-%m"))
                if not set(STORE_ORDER).issubset(set(cached.index)) or cached[["sales","accessories","services"]].isna().any().any():
                    raise ValueError(f"Не вдалося завантажити плани: {plan_exc}") from plan_exc
                log.warning("Using cached monthly plans for private interim test: %s", plan_exc)
            rate, data, _ = await asyncio.to_thread(fetch_interim_sheet_with_retry, today, True)
            hour = datetime.now(REPORT_TZ).hour
            slot = 21 if hour >= 21 else 18 if hour >= 18 else 15
            picture = await asyncio.to_thread(interim_dashboard, today, slot, rate, data, None, True)
            caption = (f"🧪 ТЕСТ • МОЙО — проміжковий звіт 1С ({today:%d.%m.%Y})\n"
                       f"🕒 Перевірено: {datetime.now(REPORT_TZ):%H:%M} (Київ)\n"
                       f"Курс: {rate:g} грн/$\n"
                       f"🏬 Дані є: {len(data)}/{len(STORE_ORDER)} магазинів. Відсутні позначені на зображенні.")
        await context.bot.send_photo(chat_id=chat_id, photo=picture, caption=caption)
    except Exception as exc:
        if "429" in str(exc):
            await context.bot.send_message(chat_id=chat_id, text="⏳ Google Sheets тимчасово обмежив запити (429). Зачекай 1–2 хвилини та спробуй ще раз.")
            return
        log.exception("Private test %s failed", kind)
        await context.bot.send_message(chat_id=chat_id, text=f"❌ Не вдалося сформувати звіт: {exc}")

def schedule_background(app, coro, name):
    async def runner():
        try:
            while not app.running:
                await asyncio.sleep(0.1)
            await coro
        finally:
            coro.close()
    task = asyncio.create_task(runner(), name=name)
    app.bot_data.setdefault('_background_tasks', []).append(task)


async def stop_background(app):
    tasks = app.bot_data.pop('_background_tasks', [])
    for task in tasks:
        task.cancel()
    await asyncio.gather(*tasks, return_exceptions=True)


async def setup_group_schedule(app):
    await setup_commands(app)
    schedule_background(app, digest_loop(app), name="group-digest-12-kyiv")
    if os.getenv("AUTO_TEST_ON_START", "").strip() == "1":
        schedule_background(app, automatic_startup_test(app), name="automatic-startup-test-5min")
    schedule_background(app, extra_digest_loop(app,"week"), name="weekly-digest-kyiv")
    schedule_background(app, extra_digest_loop(app,"month"), name="monthly-trend-kyiv")
    schedule_background(app, interim_loop(app), name="interim-sales-watch-kyiv")
    schedule_background(app, focus_day_loop(app), name="focus-day-watch-kyiv")


# Category analytics extension: quarterly Power BI pivot import and navigation
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict

CATEGORY_SOURCES = {'Прямая продажа':'direct','Заказ магазина':'direct',
                    'Заказ с сайта':'pickup','Заказ приложения':'pickup',
                    'Заказ по телефону':'other','Заказ с чата':'other'}
CAT_NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'

def category_db():
    # Create the database directory just as the existing db() helper does.
    # Keep the configured DB_PATH; never silently switch to ephemeral storage.
    try:
        Path(DB_PATH).parent.mkdir(parents=True, exist_ok=True)
    except OSError as exc:
        raise RuntimeError(f"Немає доступу до папки бази {Path(DB_PATH).parent}: {exc}. Перевір Railway Volume та DB_PATH.") from exc
    try:
        conn=sqlite3.connect(DB_PATH, timeout=30)
    except sqlite3.OperationalError as exc:
        raise RuntimeError(f"Не вдалося відкрити SQLite за шляхом {DB_PATH}: {exc}. Перевір Railway Volume та DB_PATH.") from exc
    conn.execute('''CREATE TABLE IF NOT EXISTS category_sales_v2 (
       year INTEGER, month INTEGER, week INTEGER, store TEXT, category TEXT,
       subcategory TEXT, itemgroup TEXT, brand TEXT, source TEXT, amount REAL,
       PRIMARY KEY(year,month,week,store,category,subcategory,itemgroup,brand,source))''')
    conn.commit()
    return conn

def _cat_amount(v):
    try: return float(str(v).replace('\u00a0','').replace(' ','').replace(',','.'))
    except (TypeError,ValueError): return None

def _cat_column(ref):
    letters=re.match(r'[A-Z]+',ref).group()
    n=0
    for c in letters:n=n*26+ord(c)-64
    return n-1

def parse_category_workbook(raw):
    """Only leaf source rows are stored, never pivot subtotal rows."""
    month_names={'январь':1,'февраль':2,'март':3,'апрель':4,'май':5,'июнь':6,
                 'июль':7,'август':8,'сентябрь':9,'октябрь':10,'ноябрь':11,'декабрь':12}
    results=defaultdict(float)
    with zipfile.ZipFile(io.BytesIO(raw)) as z:
        if 'xl/sharedStrings.xml' in z.namelist():
            root=ET.fromstring(z.read('xl/sharedStrings.xml'))
            strings=[''.join(t.text or '' for t in el.iter(CAT_NS+'t')) for el in root.findall(CAT_NS+'si')]
        else:strings=[]
        book=ET.fromstring(z.read('xl/workbook.xml'))
        sheets=[s.attrib['name'] for s in book.iter(CAT_NS+'sheet')]
        for idx,sheet in enumerate(sheets,1):
            match=re.search(r'Квартал\s*([1-4])\s*(20\d\d)',sheet,re.I)
            if not match:continue
            quarter,year=map(int,match.groups())
            filename=f'xl/worksheets/sheet{idx}.xml'
            if filename not in z.namelist():raise ValueError(f'Немає даних вкладки {sheet}')
            month_by_col={};week_by_col={}
            store=category=subcategory=itemgroup=brand=None
            pending=None
            def cell_data(c):
                v=c.find(CAT_NS+'v')
                if v is not None:
                    return strings[int(v.text)] if c.get('t')=='s' else v.text
                inline=c.find(CAT_NS+'is')
                return ''.join(inline.itertext()) if inline is not None else None
            with z.open(filename) as stream:
                for _,row in ET.iterparse(stream,events=('end',)):
                    if row.tag!=CAT_NS+'row':continue
                    rn=int(row.attrib['r']);cells={_cat_column(c.attrib['r']):(cell_data(c),c.attrib.get('s')) for c in row.findall(CAT_NS+'c')}
                    if rn==3:
                        current=None
                        for col in sorted(cells):
                            label=str(cells[col][0] or '').strip().lower()
                            if label in month_names:current=month_names[label]
                            if col>0 and current:month_by_col[col]=current
                    elif rn==4:
                        for col,(v,_) in cells.items():
                            m=re.search(r'Неделя\s*(\d+)',str(v or ''),re.I)
                            if m and col in month_by_col:week_by_col[col]=int(m.group(1))
                    elif rn>4:
                        label=str(cells.get(0,('',None))[0] or '').strip()
                        if not label:row.clear();continue
                        # A style-18 label is ambiguous: it can be a subcategory or a brand.
                        # The NEXT structural row disambiguates it: a style-16 item group
                        # means subcategory; an order-source row means brand.
                        if pending is not None:
                            heading=pending; pending=None
                            if itemgroup is None or (cells.get(0,('',None))[1]=='16' and not re.match(r'^\d{2}\.\s',label)):
                                subcategory=heading; itemgroup=None; brand=None
                            elif label in CATEGORY_SOURCES:
                                brand=heading
                            else:
                                # A new category/store boundary must never inherit stale brand.
                                brand=None
                        if label in STORE_ORDER or ('Київ-'+label) in STORE_ORDER:
                            store=label if label in STORE_ORDER else 'Київ-'+label
                            category=subcategory=itemgroup=brand=None
                        elif re.match(r'^\d{2}\.\s',label):
                            category=label;subcategory=itemgroup=brand=None
                        elif label in CATEGORY_SOURCES:
                            if store and category and (itemgroup or subcategory):
                                source=CATEGORY_SOURCES[label]
                                for col,(v,_) in cells.items():
                                    if col not in week_by_col or col not in month_by_col:continue
                                    value=_cat_amount(v)
                                    if value is None:continue
                                    key=(year,month_by_col[col],week_by_col[col],store,category,subcategory or '',itemgroup or '',brand or '',source)
                                    results[key]+=value
                        elif store and category:
                            style=cells.get(0,('',None))[1]
                            # Pivot export: subcategory headings use style 18;
                            # product groups use style 16 (as do top categories).
                            if style=='18':pending=label
                            elif style=='16':itemgroup=label;brand=None
                            else:
                                # Never silently assign an ambiguous subtotal as a product group.
                                pass
                    row.clear()
    if not results:raise ValueError('Не знайдено продажів за джерелами замовлень у квартальних вкладках.')
    return results

def import_categories(raw):
    parsed=parse_category_workbook(raw)
    conn=category_db()
    try:
        with conn:
            # Full snapshot: updated quarter replaces old figures, not added to them.
            conn.execute('DELETE FROM category_sales_v2')
            conn.executemany('INSERT INTO category_sales_v2 VALUES (?,?,?,?,?,?,?,?,?,?)',
                             [(*k,round(v,4)) for k,v in parsed.items()])
    finally:conn.close()
    return len(parsed),len(set(k[0:3] for k in parsed)),len(set(k[3] for k in parsed))

def category_options(prefix,store,source,year=None,month=None,week=None):
    if len(prefix) >= 4:
        return []
    conn=category_db()
    try:
        clauses=['1=1'];params=[]
        if store:clauses.append('store=?');params.append(store)
        if source!='all':clauses.append('source=?');params.append(source)
        for col,val in zip(('category','subcategory','itemgroup','brand'),prefix):
            clauses.append(col+'=?');params.append(val)
        field=('category','subcategory','itemgroup','brand')[len(prefix)]
        if year:clauses.append('year=?');params.append(year)
        if month:clauses.append('month=?');params.append(month)
        if week:clauses.append('week=?');params.append(week)
        return [r[0] for r in conn.execute(f'SELECT DISTINCT {field} FROM category_sales_v2 WHERE '+ ' AND '.join(clauses)+f' AND {field}<>\'\' ORDER BY {field}',params)]
    finally:conn.close()

def category_amount(prefix,store,source,period,period_id):
    conn=category_db()
    try:
        clauses=[];params=[]
        if store:clauses.append('store=?');params.append(store)
        if source!='all':clauses.append('source=?');params.append(source)
        for col,val in zip(('category','subcategory','itemgroup','brand'),prefix):clauses.append(col+'=?');params.append(val)
        if period=='week':
            clauses+=['year=?','week=?'];params.extend(period_id)
        else:
            clauses+=['year=?','month=?'];params.extend(period_id)
        sql='SELECT COALESCE(SUM(amount),0) FROM category_sales_v2 WHERE '+' AND '.join(clauses)
        return float(conn.execute(sql,params).fetchone()[0])
    finally:conn.close()

def category_child_comparison(prefix, store, source, period, previous, current):
    """Break down the selected category by its immediate child, not by subtotals."""
    if len(prefix) >= 4:
        return []
    field = ('category', 'subcategory', 'itemgroup', 'brand')[len(prefix)]
    clauses = [f"{field} <> ''"]
    params = []
    if store:
        clauses.append('store=?'); params.append(store)
    if source != 'all':
        clauses.append('source=?'); params.append(source)
    for col, val in zip(('category', 'subcategory', 'itemgroup', 'brand'), prefix):
        clauses.append(f'{col}=?'); params.append(val)
    if period == 'week':
        period_clause = 'year=? AND week=?'
    else:
        period_clause = 'year=? AND month=?'
    conn = category_db()
    try:
        sql = (f'SELECT {field}, SUM(amount) FROM category_sales_v2 WHERE '
               + ' AND '.join(clauses) + ' AND ' + period_clause
               + f' GROUP BY {field}')
        old = dict(conn.execute(sql, [*params, *previous]).fetchall())
        new = dict(conn.execute(sql, [*params, *current]).fetchall())
    finally:
        conn.close()
    return [(name, float(old.get(name, 0)), float(new.get(name, 0)))
            for name in sorted(set(old) | set(new))]

def category_periods(period):
    conn=category_db()
    try:
        if period=='week':return conn.execute('SELECT DISTINCT year,week FROM category_sales_v2 ORDER BY year DESC,week DESC').fetchall()
        return conn.execute('SELECT DISTINCT year,month FROM category_sales_v2 ORDER BY year DESC,month DESC').fetchall()
    finally:conn.close()

def cat_keyboard(options,kind='cat',page=0):
    start=page*8
    buttons=[[InlineKeyboardButton(o[:52],callback_data=f'cat:{kind}:{i+start}')] for i,o in enumerate(options[start:start+8])]
    controls=[]
    if page>0:controls.append(InlineKeyboardButton('◀️',callback_data=f'cat:page:{page-1}'))
    if start+8<len(options):controls.append(InlineKeyboardButton('▶️',callback_data=f'cat:page:{page+1}'))
    if controls:buttons.append(controls)
    buttons.append([InlineKeyboardButton('📊 Аналіз цього рівня',callback_data='cat:report:0')])
    buttons.append([InlineKeyboardButton('🔮 Прогноз наступного тижня',callback_data='cat:forecast:week')])
    buttons.append([InlineKeyboardButton('📆 Прогноз наступного місяця',callback_data='cat:forecast:month')])
    buttons.append([InlineKeyboardButton('⬅️ Назад',callback_data='cat:back:0')])
    return InlineKeyboardMarkup(buttons)

async def categories_cmd(update,context):
    if not is_owner(update):return
    if update.effective_chat.type!='private':
        await update.effective_message.reply_text('Категорії доступні лише в особистому чаті.')
        return
    context.user_data['cat']={'store':None,'source':'all','path':[],'step':'store','page':0}
    await update.effective_message.reply_text('📊 КАТЕГОРІЇ\nОберіть магазин:',reply_markup=InlineKeyboardMarkup(
        [[InlineKeyboardButton('🌍 Весь регіон',callback_data='cat:store:all')]]+
        [[InlineKeyboardButton(s.replace('Київ-',''),callback_data=f'cat:store:{i}')] for i,s in enumerate(STORE_ORDER)]))

def valid_category_periods(mode):
    periods=category_periods('week' if mode=='week' else 'month')
    today=datetime.now(REPORT_TZ).date()
    if mode=='week':
        iso=today.isocalendar()
        return [p for p in periods if p<(iso.year,iso.week)]
    return [p for p in periods if p<(today.year,today.month)]

async def show_category_period_picker(q,state):
    mode=state.get('mode','week')
    periods=valid_category_periods(mode)
    page=max(0,int(state.get('period_page',0)))
    if page*10>=len(periods):page=max(0,(len(periods)-1)//10)
    state['period_page']=page
    buttons=[]
    for i in range(page*10,min(len(periods),(page+1)*10)):
        year,number=periods[i]
        if mode=='week':
            from datetime import date
            start=date.fromisocalendar(year,number,1)
            label=f'📅 Тиждень {number} ({start:%d.%m}–{start+timedelta(days=6):%d.%m.%Y})'
        else:
            label=f'🗓 {number:02d}.{year}'
        buttons.append([InlineKeyboardButton(label,callback_data=f'cat:periodpick:{i}')])
    nav=[]
    if page:nav.append(InlineKeyboardButton('◀️ Новіші',callback_data=f'cat:periodpage:{page-1}'))
    if (page+1)*10<len(periods):nav.append(InlineKeyboardButton('Старіші ▶️',callback_data=f'cat:periodpage:{page+1}'))
    if nav:buttons.append(nav)
    buttons.append([InlineKeyboardButton('⬅️ Назад',callback_data='cat:periodback:0')])
    await q.edit_message_text('Оберіть '+('тиждень' if mode=='week' else 'місяць')+' для порівняння:',
                              reply_markup=InlineKeyboardMarkup(buttons))

async def categories_callback(update,context):
    q=update.callback_query
    if not is_owner(update):await q.answer('Немає доступу');return
    await q.answer()
    state=context.user_data.get('cat')
    if not state:await q.message.reply_text('Почни з /categories');return
    _,kind,value=q.data.split(':',2)
    if kind=='store':
        state['store']=None if value=='all' else STORE_ORDER[int(value)]
        state['step']='source'
        await q.edit_message_text('Оберіть джерело продажів:',reply_markup=InlineKeyboardMarkup([
            [InlineKeyboardButton('💰 Усі джерела',callback_data='cat:source:all')],
            [InlineKeyboardButton('💵 Прямі',callback_data='cat:source:direct')],
            [InlineKeyboardButton('📦 Пікап',callback_data='cat:source:pickup')],
            [InlineKeyboardButton('☎️ Інші джерела',callback_data='cat:source:other')],
            [InlineKeyboardButton('⬅️ Назад',callback_data='cat:back:0')]]))
        return
    if kind=='source':
        state['source']=value;state['step']='browse';state['page']=0
    elif kind=='back':
        if state['step']=='period':
            state['step']='browse'
        if state['step']=='browse':
            if state['path']:state['path'].pop()
            else:
                state['step']='source'
                await q.edit_message_text('Оберіть джерело:',reply_markup=InlineKeyboardMarkup([
                    [InlineKeyboardButton(x,callback_data='cat:source:'+v)] for x,v in
                    [('Усі','all'),('Прямі','direct'),('Пікап','pickup'),('Інші','other')]]))
                return
        else:
            state['step']='store'
            await q.edit_message_text('Оберіть магазин:',reply_markup=InlineKeyboardMarkup(
                [[InlineKeyboardButton('🌍 Весь регіон',callback_data='cat:store:all')]]+
                [[InlineKeyboardButton(n.replace('Київ-',''),callback_data=f'cat:store:{i}')] for i,n in enumerate(STORE_ORDER)]))
            return
    elif kind=='page':state['page']=int(value)
    elif kind=='cat':
        options=category_options(state['path'],state['store'],state['source'])
        i=int(value)
        if i>=len(options):await q.message.reply_text('Список оновився. Відкрий /categories знову.');return
        state['path'].append(options[i]);state['page']=0
    elif kind=='forecast':
        report=await asyncio.to_thread(category_month_forecast_text if value=='month' else category_forecast_text,state['path'],state['store'],state['source'])
        for i in range(0,len(report),3500):await q.message.reply_text(report[i:i+3500])
        return
    elif kind=='report':
        state['step']='period'
        await q.edit_message_text('📊 '+(' → '.join(state['path']) or 'Усі категорії')+'\nОберіть порівняння:',
            reply_markup=InlineKeyboardMarkup([
                [InlineKeyboardButton('📅 Тиждень до тижня',callback_data='cat:period:week')],
                [InlineKeyboardButton('🗓 Місяць до місяця',callback_data='cat:period:month')],
                [InlineKeyboardButton('📆 Рік до року',callback_data='cat:period:year')],
                [InlineKeyboardButton('⬅️ Назад',callback_data='cat:period:back')]]))
        return
    elif kind=='period':
        if value=='back':
            state['step']='browse'
        else:
            state['mode']=value
            state['step']='pickperiod'
            state['period_page']=0
            await show_category_period_picker(q,state)
            return
    elif kind=='periodpage':
        state['period_page']=int(value)
        await show_category_period_picker(q,state)
        return
    elif kind=='periodpick':
        mode=state.get('mode','week')
        periods=valid_category_periods(mode)
        i=int(value)
        if i<0 or i>=len(periods):
            await q.message.reply_text('Список періодів змінився. Почни з /categories.')
            return
        newest=periods[i]
        if mode=='week':
            from datetime import date
            monday=date.fromisocalendar(newest[0],newest[1],1)
            prior=monday-timedelta(days=7)
            prev=(prior.isocalendar().year,prior.isocalendar().week)
        elif mode=='year':
            prev=(newest[0]-1,newest[1])
        else:
            prev=(newest[0]-1,12) if newest[1]==1 else (newest[0],newest[1]-1)
        available=set(category_periods('week' if mode=='week' else 'month'))
        if prev not in available:
            await q.message.reply_text('Немає даних за попередній період: '+str(prev)+'.')
            return
        period='week' if mode=='week' else 'month'
        a=category_amount(state['path'],state['store'],state['source'],period,prev)
        b=category_amount(state['path'],state['store'],state['source'],period,newest)
        d=b-a
        marker='🟢' if d>0 else '🔴' if d<0 else '⚪'
        percent=f'{d/a*100:+.1f}%' if a else '— (нульова база)'
        number=lambda n:f'{n:,.0f}'.replace(',',' ')
        unit='тиждень' if mode=='week' else 'місяць'
        title={'week':'ТИЖДЕНЬ ДО ТИЖНЯ','month':'МІСЯЦЬ ДО МІСЯЦЯ','year':'РІК ДО РОКУ'}[mode]
        message = (
            f'📊 КАТЕГОРІЇ | {title}\n'
            f'🏬 {html.escape(state["store"] or "Весь регіон")}\n'
            f'📁 {html.escape(" → ".join(state["path"]) or "Усі категорії")}\n'
            f'Джерело: {state["source"]}\n'
            f'{prev[0]} / {unit} {prev[1]}: {number(a)} $\n'
            f'{newest[0]} / {unit} {newest[1]}: {number(b)} $\n'
            f'{marker} <b>{number(d)} $ ({percent})</b>')
        children = category_child_comparison(
            state['path'], state['store'], state['source'], period, prev, newest)
        if children:
            message += '\n\n📂 <b>ДЕТАЛІЗАЦІЯ ПІДКАТЕГОРІЙ</b>'
            # Show every immediate child, including ones that fell to zero.
            # Split at Telegram's 4096-character message limit.
            for name, old, new in sorted(children, key=lambda x: abs(x[2]-x[1]), reverse=True):
                delta = new-old
                symbol = '🟢' if delta > 0.005 else '🔴' if delta < -0.005 else '⚪'
                change = f'{delta/old*100:+.1f}%' if old else ('нова база' if new else '—')
                line = (f'\n\n{symbol} <b>{html.escape(name)}</b>\n'
                        f'{number(old)} → {number(new)} $ | '
                        f'{"+" if delta>0 else ""}{number(delta)} $ ({change})')
                if len(message)+len(line)>3500:
                    await q.message.reply_text(message, parse_mode='HTML')
                    message='📂 <b>Деталізація (продовження)</b>'
                message+=line
        await q.message.reply_text(message,parse_mode='HTML')
        return
    elif kind=='periodback':
        state['step']='period'
        await q.edit_message_text('📊 '+(' → '.join(state['path']) or 'Усі категорії')+'\nОберіть порівняння:',
            reply_markup=InlineKeyboardMarkup([
                [InlineKeyboardButton('📅 Тиждень до тижня',callback_data='cat:period:week')],
                [InlineKeyboardButton('🗓 Місяць до місяця',callback_data='cat:period:month')],
                [InlineKeyboardButton('📆 Рік до року',callback_data='cat:period:year')],
                [InlineKeyboardButton('⬅️ Назад',callback_data='cat:period:back')]]))
        return
    if state['step']=='browse':
        options=category_options(state['path'],state['store'],state['source']) if len(state['path'])<4 else []
        await q.edit_message_text('📂 '+(' → '.join(state['path']) or 'Усі категорії')+'\nОберіть підкатегорію або аналіз:',
                                  reply_markup=cat_keyboard(options,page=state['page']))


# Category demand outlook: transparent forecast, YoY, and actual-to-date.
def _forecast_period_data(path, store, source, period):
    conn=category_db()
    try:
        clauses=['1=1']; params=[]
        if store: clauses.append('store=?');params.append(store)
        if source!='all': clauses.append('source=?');params.append(source)
        for column,value in zip(('category','subcategory','itemgroup','brand'),path):
            clauses.append(column+'=?');params.append(value)
        child=('category','subcategory','itemgroup','brand')[len(path)] if len(path)<4 else None
        group='year,'+period+(','+child if child else '')
        rows=conn.execute('SELECT '+group+',SUM(amount) FROM category_sales_v2 WHERE '+' AND '.join(clauses)+' GROUP BY '+group,params).fetchall()
        available=set(conn.execute('SELECT DISTINCT year,'+period+' FROM category_sales_v2').fetchall())
        latest=conn.execute('SELECT MAX(year),MAX(month) FROM category_sales_v2').fetchone()
    finally:conn.close()
    series=defaultdict(dict)
    for y,p,*tail in rows:
        name,amount=(tail[0],tail[1]) if child else ('Вибрана категорія',tail[0])
        series[name][(int(y),int(p))]=float(amount)
    return series,available,child

def _forecast_product_signals(path, store, source, period, historical, recent, prior, minimum):
    """Leaf-level product signals with separately labelled October/November actuals."""
    conn=category_db()
    try:
        clauses=['1=1'];params=[]
        if store:clauses.append('store=?');params.append(store)
        if source!='all':clauses.append('source=?');params.append(source)
        for column,value in zip(('category','subcategory','itemgroup','brand'),path):
            clauses.append(column+'=?');params.append(value)
        sql=('SELECT year,'+period+',category,subcategory,itemgroup,brand,SUM(amount) '
             'FROM category_sales_v2 WHERE '+' AND '.join(clauses)+
             ' GROUP BY year,'+period+',category,subcategory,itemgroup,brand')
        rows=conn.execute(sql,params).fetchall()
        # Monthly actuals must be queried independently, even for a weekly forecast.
        actual_rows=conn.execute('SELECT year,month,category,subcategory,itemgroup,brand,SUM(amount) '
            'FROM category_sales_v2 WHERE '+' AND '.join(clauses)+
            ' GROUP BY year,month,category,subcategory,itemgroup,brand',params).fetchall()
    finally:conn.close()
    values=defaultdict(lambda:defaultdict(float))
    actuals=defaultdict(lambda:defaultdict(float))
    for y,p,cat,sub,group,brand,amount in rows:
        parts=tuple(x for x in (cat,sub,group,brand) if x)
        if len(parts)<3:continue
        values[parts][(int(y),int(p))]+=float(amount)
    for y,m,cat,sub,group,brand,amount in actual_rows:
        parts=tuple(x for x in (cat,sub,group,brand) if x)
        if len(parts)<3:continue
        actuals[parts][(int(y),int(m))]+=float(amount)
    results=[]
    for parts,series in values.items():
        old_base=sum(series.get(k,0) for k in prior)/3
        current_base=sum(series.get(k,0) for k in recent)/3
        if old_base<minimum or current_base<minimum:continue
        py=series.get(historical,0)
        applied=max(.5,min(1.75,py/old_base))
        estimate=current_base*applied
        results.append((parts,estimate,py,applied,current_base,actuals[parts]))
    return results


def _forecast_action(parts):
    name=parts[-1] if parts else ''
    low=name.casefold()
    if any(x in low for x in ('playstation','ps5','ps4','консол','xbox','nintendo')):
        return 'перевірити залишки консолей, геймпадів та ігор; директорам провести коротке навчання з комплектних продажів'
    if 'tecno' in low or 'текно' in low:
        return 'перевірити доступність ходових моделей Tecno; навчити продавців порівнювати їх з аналогами у бюджетному сегменті'
    if 'samsung' in low or 'самсунг' in low:
        return 'перевірити запас популярних Samsung; провести навчання з порівняння моделей і комплектів із захистом'
    if any(x in low for x in ('iphone','смартфон','телефон')):
        return 'перевірити доступність популярних моделей і пам\'яті; відпрацювати комплекти з аксесуарами та послугами'
    if any(x in low for x in ('ноутбук','macbook','laptop')):
        return 'перевірити наявність основних конфігурацій; провести 15-хвилинне навчання з підбору та допродажу'
    if any(x in low for x in ('навушник','гарнитур','акустик')):
        return 'перевірити залишки та демозразки; відпрацювати демонстрацію і парний продаж'
    if any(x in low for x in ('аккумулятор','power bank','заряд','павербанк')):
        return 'перевірити запас популярних ємностей і сумісність; підготувати готові комплекти'
    if any(x in low for x in ('телевизор','тв','проектор')):
        return 'перевірити ходові діагоналі та демонстрацію; відпрацювати пропозицію кронштейнів і підключення'
    return 'перевірити залишки ходових позицій, доступність на полицях і провести коротке навчання продавців'



def _forecast_risk_action(parts):
    name=(parts[-1] if parts else '').casefold()
    if any(x in name for x in ('playstation','ps5','ps4','консол','xbox','nintendo','приставк')):
        return ('Звірити наявність і ціни консолей та геймпадів за аналогічний період 2025 року; '
                'директорам провести 15-хвилинне навчання з комплекту «консоль + гра + другий геймпад».')
    if 'iphone' in name or 'айфон' in name:
        return ('Перевірити наявність ходових моделей iPhone, обсягів пам’яті та причини втрати продажів; '
                'директорам відпрацювати альтернативи за бюджетом і комплекти із захистом та послугами.')
    if any(x in name for x in ('tecno','текно')):
        return ('Звірити наявність моделей Tecno у бюджетному сегменті та ціни конкурентів; '
                'директорам відпрацювати презентацію переваг Tecno й порівняння з альтернативами того самого бюджету.')
    if any(x in name for x in ('samsung','самсунг')):
        return ('Перевірити наявність ходових моделей Samsung і причини відставання; '
                'директорам відпрацювати підбір моделей за бюджетом та допродаж захисту й послуг.')
    if any(x in name for x in ('смартфон','телефон')):
        return ('Перевірити доступність смартфонів відповідного сегмента та причини відставання; '
                'директорам відпрацювати порівняння моделей, гарантійні умови й комплектні продажі.')
    if any(x in name for x in ('планшет','tablet','ipad')):
        return ('Перевірити наявність планшетів у ключових цінових сегментах; '
                'директорам провести коротке навчання зі сценаріїв використання та допродажу чохлів і стилусів.')
    if any(x in name for x in ('фотокамер','фотоаппарат','камеры системн','объектив')):
        return ('Перевірити наявність камер, об’єктивів та демонстраційних зразків; '
                'директорам відпрацювати підбір комплекту під сценарій зйомки й альтернативи відсутнім моделям.')
    if any(x in name for x in ('аккумулятор','power bank','заряд','павербанк')):
        return ('Перевірити запас павербанків за ємністю та потужністю, порівняти доступність із торішньою; '
                'директорам відпрацювати підбір за сумісністю та продаж кабелю в комплекті.')
    if any(x in name for x in ('ноутбук','macbook','laptop')):
        return ('Перевірити ходові конфігурації ноутбуків і причини втрати продажів; '
                'директорам відпрацювати підбір альтернатив і комплекти з мишею та налаштуванням.')
    if any(x in name for x in ('навушник','гарнитур','акустик')):
        return ('Перевірити демонстраційні зразки та наявність популярних моделей; '
                'директорам провести коротке навчання з порівняння характеристик і демонстрації звуку.')
    if any(x in name for x in ('телевизор','проектор')):
        return ('Перевірити ходові діагоналі, демонстрацію та доступність моделей; '
                'директорам відпрацювати пропозицію кронштейна, доставки й налаштування.')
    return ('Звірити асортимент і наявність основних позицій із минулим роком; '
            'директорам визначити причини відставання та провести коротке навчання з підбору альтернатив.')


def _forecast_store_opportunities(path, source, period, historical, recent, prior, minimum):
    """Rank store+product signals by projected positive YoY; not inventory availability."""
    conn=category_db()
    try:
        clauses=['1=1'];params=[]
        if source!='all':
            clauses.append('source=?');params.append(source)
        for column,value in zip(('category','subcategory','itemgroup','brand'),path):
            clauses.append(column+'=?');params.append(value)
        sql=('SELECT store,year,'+period+',category,subcategory,itemgroup,brand,SUM(amount) '
             'FROM category_sales_v2 WHERE '+' AND '.join(clauses)+
             ' GROUP BY store,year,'+period+',category,subcategory,itemgroup,brand')
        rows=conn.execute(sql,params).fetchall()
    finally:
        conn.close()
    series=defaultdict(lambda:defaultdict(float))
    for store,y,p,cat,sub,group,brand,amount in rows:
        parts=tuple(x for x in (cat,sub,group,brand) if x)
        if len(parts)<3 or not store:continue
        series[(store,parts)][(int(y),int(p))]+=float(amount)
    candidates=[]
    for (store,parts),v in series.items():
        old=sum(v.get(k,0) for k in prior)/3
        recent_avg=sum(v.get(k,0) for k in recent)/3
        if old<minimum or recent_avg<minimum:continue
        py=v.get(historical,0)
        if py<=0:continue
        factor=max(.5,min(1.75,py/old))
        pred=recent_avg*factor
        gain=pred-py
        if gain<=max(minimum,py*.08):continue
        candidates.append((store,parts,pred,py,gain))
    # One strongest opportunity per store, then rank stores by their
    # overall positive opportunities. This avoids listing the same store repeatedly.
    by_store=defaultdict(list)
    for item in candidates:by_store[item[0]].append(item)
    ranked=[]
    for store,items in by_store.items():
        items.sort(key=lambda r:r[4],reverse=True)
        ranked.append((store,items[0][4],items[0]))
    return sorted(ranked,key=lambda r:r[1],reverse=True)

def _forecast_report(path,store,source,mode):
    today=datetime.now(REPORT_TZ).date()
    if mode=='week':
        this_start=today-timedelta(days=today.weekday())
        target=this_start+timedelta(days=7)
        y,p,_=target.isocalendar()
        historical=(y-1,p)
        recent=[];prior=[]
        for offset in (2,3,4):
            d=target-timedelta(weeks=offset);iso=d.isocalendar()
            recent.append((iso.year,iso.week));prior.append((y-1,iso.week))
        current=(today.isocalendar().year,today.isocalendar().week)
        period='week';minimum=30
        title=f'{p}-й тиждень · {target:%d.%m}–{target+timedelta(days=6):%d.%m.%Y}'
        current_title=f'{current[1]}-й тиждень'
    else:
        y,p=(today.year+1,1) if today.month==12 else (today.year,today.month+1)
        historical=(y-1,p)
        complete=today.replace(day=1)-timedelta(days=1)
        recent=[];prior=[]
        for offset in range(3):
            yy=complete.year;mm=complete.month-offset
            while mm<=0:yy-=1;mm+=12
            recent.append((yy,mm));prior.append((yy-1,mm))
        current=(today.year,today.month)
        period='month';minimum=100
        title=f'{p:02d}.{y}'
        current_title=f'{today:%m.%Y}'
    series,available,child=_forecast_period_data(path,store,source,period)
    number=lambda v:f'{v:,.0f}'.replace(',',' ')
    heading=f'🔮 ПРОГНОЗ ПРОДАЖІВ | {title}\n🏬 {store or "Весь регіон"} · {"Прямі" if source=="direct" else "Пікап" if source=="pickup" else "Усі джерела" if source=="all" else source}\n📂 {" → ".join(path) or "Усі категорії"}'
    missing=[f'{v[0]}/{v[1]}' for v in [historical,*recent,*prior] if v not in available]
    if missing:return heading+'\n⚠️ Бракує історії: '+', '.join(dict.fromkeys(missing))+'. Онови /catsync.'
    estimates=[]
    for name,values in series.items():
        base=sum(values.get(k,0) for k in prior)/3
        recent_avg=sum(values.get(k,0) for k in recent)/3
        last_year=values.get(historical,0)
        if base<minimum or recent_avg<minimum:continue
        applied=max(.5,min(1.75,last_year/base))
        estimates.append((name,recent_avg*applied,last_year))
    if not estimates:return heading+'\n⚠️ Недостатньо історії для прогнозу.'
    total=sum(r[1] for r in estimates)
    total_py=sum(r[2] for r in estimates)
    current_values=sum(v.get(current,0) for v in series.values())
    yoy=f'{(total/total_py-1)*100:+.1f}%' if total_py else 'немає бази'
    lines=[heading,'',f'📊 Прогноз груп з історією: {number(total)} $',
        f'📅 Аналогічний період 2025: {number(total_py)} $',
        f'📈 До минулого року: {"+" if total>=total_py else ""}{number(total-total_py)} $ ({yoy})',
        f'💵 Факт {current_title}: {number(current_values)} $ (доступний зріз)']
    if child:
        lines.append('\n📂 ОСНОВНІ КАТЕГОРІЇ')
        for name,pred,py in sorted(estimates,key=lambda r:r[1],reverse=True)[:5]:
            change=f'{(pred/py-1)*100:+.0f}%' if py else 'без бази'
            lines.append(f'{"🟢" if pred>=py else "🔴"} {name}: {number(pred)} $ ({change} до 2025)')
    signals=_forecast_product_signals(path,store,source,period,historical,recent,prior,minimum)
    # Separate downside risks from credible growth opportunities. Each group
    # must be a distinct leaf; never label a negative YoY forecast as growth.
    threshold=max(minimum*2,total*.005)
    qualified=[r for r in signals if r[1]>=threshold or r[2]>=threshold]
    risks=sorted((r for r in qualified if r[2]>0 and r[1]<r[2]*.8),
                 key=lambda r:(r[2]-r[1],r[2]),reverse=True)
    growth=sorted((r for r in qualified if r[2]>0 and r[1]>r[2]*1.08 and r[3]>1.05),
                  key=lambda r:(r[1]-r[2],r[1]),reverse=True)
    # Newly appearing groups lack a 2025 comparison and should not be called
    # growth without evidence; keep them outside the growth shortlist.
    def group_line(r,numbering,kind):
        parts,pred,py,applied,base,actual=r
        name=parts[-1]
        change=f'{(pred/py-1)*100:+.1f}%' if py else 'немає бази 2025'
        october=actual.get((today.year,10),0)
        november=actual.get((today.year,11),0)
        result=(f'\n{numbering}. {name}\n'
                f'   Жовтень 2026: {number(october)} $\n'
                f'   Листопад 2026: {number(november)} $ (доступний зріз)\n'
                f'   Прогноз {title}: {number(pred)} $\n'
                f'   Аналогічний період 2025: {number(py)} $ ({change})')
        if kind=='risk':
            result+='\n   🎯 Ризик відставання: '+_forecast_risk_action(parts)
        else:
            result+='\n   🎯 Можливість посилення: '+_forecast_action(parts)+'. Збільшувати запас лише після перевірки попиту та залишків.'
        return result
    if risks:
        lines.append('\n🔴 РИЗИКИ — ЩО ПОТРЕБУЄ УВАГИ')
        seen=set();n=0
        for r in risks:
            if r[0] in seen:continue
            seen.add(r[0]);n+=1
            lines.append(group_line(r,n,'risk'))
            if n>=3:break
    if growth:
        lines.append('\n🟢 МОЖЛИВОСТІ — НА ЧОМУ ПОСИЛИТИ АКЦЕНТ')
        seen=set();n=0
        for r in growth:
            if r[0] in seen:continue
            seen.add(r[0]);n+=1
            lines.append(group_line(r,n,'growth'))
            if n>=2:break
    else:
        lines.append('\n🟢 МОЖЛИВОСТІ\nПідтверджених моделлю груп зі зростанням до 2025 року немає. Не пропоную компенсувати падіння без даних.')
    if risks and growth:
        risk_sum=sum(r[2]-r[1] for r in risks[:3])
        growth_sum=sum(r[1]-r[2] for r in growth[:2])
        lines.append(f'\n⚖️ Орієнтир: приріст двох груп можливостей +{number(growth_sum)} $ проти ризику трьох груп −{number(risk_sum)} $ до 2025 року. Це порівняння прогнозів, а не гарантована компенсація.')
    # Store-level opportunities are relevant only for the region-wide report.
    if store is None:
        try:
            opportunities=_forecast_store_opportunities(path,source,period,historical,recent,prior,minimum)
            lines.append('\n🏬 МАГАЗИНИ З ПОТЕНЦІАЛОМ ЗРОСТАННЯ')
            if opportunities:
                for shop,gain,best in opportunities[:3]:
                    _,parts,pred,py,delta=best
                    lines.append(
                        f'🟢 {shop} — {parts[-1]}: {number(pred)} $ проти '
                        f'{number(py)} $ торік (+{number(delta)} $).\n'
                        f'   🎯 {_forecast_action(parts).capitalize()}.')
            else:
                lines.append('За наявною історією підтверджених прогнозованих приростів по магазинах немає.')
        except (sqlite3.Error, ValueError, TypeError) as exc:
            log.exception('Store opportunity forecast failed: %s', exc)
            lines.append('🏬 Потенціал магазинів тимчасово недоступний.')
    return '\n'.join(lines)


def category_forecast_text(path,store,source):
    return _forecast_report(path,store,source,'week')

def category_month_forecast_text(path,store,source):
    return _forecast_report(path,store,source,'month')

async def forecast_cmd(update,context):
    if not is_owner(update):return
    if update.effective_chat.type!='private':return
    state=context.user_data.get('cat')
    if not state:
        await update.effective_message.reply_text('Спочатку вибери магазин і категорію через /categories, потім натисни 🔮 Прогноз.')
        return
    report=await asyncio.to_thread(category_month_forecast_text if context.args and context.args[0].lower() in ('month','місяць') else category_forecast_text,state['path'],state['store'],state['source'])
    for i in range(0,len(report),3500):
        await update.effective_message.reply_text(report[i:i+3500])

async def category_upload(update,context):
    if not is_owner(update):return
    if update.effective_chat.type!='private':return
    await update.effective_message.reply_text('⏳ Завантажую квартали. Це може тривати до хвилини…')
    try:
        f=await context.bot.get_file(update.message.document.file_id)
        out=io.BytesIO();await f.download_to_memory(out=out)
        count,periods,stores=await asyncio.to_thread(import_categories,out.getvalue())
        await update.effective_message.reply_text(f'✅ Категорії оновлено: {count:,} комбінацій, {periods} тижнів у межах місяців, {stores} магазинів. Відкрий /categories.'.replace(',',' '))
    except Exception as e:
        log.exception('Category import failed')
        await update.effective_message.reply_text(f'❌ Помилка імпорту категорій: {e}')



# Google Sheets — live quarterly category workbook.
CATEGORY_SHEET_ID = "1an0FtCE00ttIJEh5LI0KKIMpEXlP6GIikAMJmQdo-58"

def fetch_category_google_xlsx():
    """Fetch the original Google workbook as XLSX, preserving pivot indentation/styles."""
    import requests
    url = f"https://docs.google.com/spreadsheets/d/{CATEGORY_SHEET_ID}/export"
    errors = []
    # The user enabled link-reader access. No extra API key required.
    try:
        response = requests.get(url, params={"format": "xlsx"}, timeout=120,
                                headers={"User-Agent": "Mozilla/5.0"})
        response.raise_for_status()
        if response.content[:2] == b"PK" and zipfile.is_zipfile(io.BytesIO(response.content)):
            return response.content
        errors.append("публічне посилання повернуло не Excel")
    except Exception as exc:
        errors.append(f"публічний експорт: {exc}")

    # Private fallback for an existing service account (requires Drive API access).
    config = os.getenv("GOOGLE_SERVICE_ACCOUNT_JSON")
    if config:
        try:
            from google.oauth2.service_account import Credentials
            from google.auth.transport.requests import AuthorizedSession
            credentials = Credentials.from_service_account_info(
                json.loads(config),
                scopes=["https://www.googleapis.com/auth/drive.readonly"])
            with AuthorizedSession(credentials) as session:
                response = google_get(session, 
                    f"https://www.googleapis.com/drive/v3/files/{CATEGORY_SHEET_ID}/export",
                    params={"mimeType": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"},
                    timeout=120)
                response.raise_for_status()
                if zipfile.is_zipfile(io.BytesIO(response.content)):
                    return response.content
                errors.append("Google Drive повернув не Excel")
        except Exception as exc:
            errors.append(f"авторизований експорт: {exc}")
    raise ValueError("Не вдалося отримати таблицю категорій. " + "; ".join(errors))

def category_sync_state(conn):
    conn.execute("""CREATE TABLE IF NOT EXISTS category_sync_state
        (id INTEGER PRIMARY KEY CHECK(id=1), signature TEXT NOT NULL,
         updated_at TEXT NOT NULL, rows INTEGER NOT NULL)""")

def sync_categories_google():
    import hashlib
    raw = fetch_category_google_xlsx()
    digest = hashlib.sha256(raw).hexdigest()
    conn = category_db()
    try:
        category_sync_state(conn)
        previous = conn.execute("SELECT signature,rows FROM category_sync_state WHERE id=1").fetchone()
        populated = conn.execute("SELECT EXISTS(SELECT 1 FROM category_sales_v2 LIMIT 1)").fetchone()[0]
        if previous and previous[0] == digest and populated:
            return False, previous[1]
    finally:
        conn.close()
    # Parse fully before replacing the previous successful snapshot.
    parsed = parse_category_workbook(raw)
    conn = category_db()
    try:
        with conn:
            category_sync_state(conn)
            conn.execute("DELETE FROM category_sales_v2")
            conn.executemany("INSERT INTO category_sales_v2 VALUES (?,?,?,?,?,?,?,?,?,?)",
                             [(*key, round(value,4)) for key,value in parsed.items()])
            conn.execute("""INSERT OR REPLACE INTO category_sync_state
                (id,signature,updated_at,rows) VALUES (1,?,?,?)""",
                         (digest,datetime.now(ZoneInfo("Europe/Kyiv")).isoformat(),len(parsed)))
    finally:
        conn.close()
    return True, len(parsed)

async def categories_sync_cmd(update,context):
    if not is_owner(update):
        return
    if update.effective_chat.type != "private":
        await update.effective_message.reply_text("Оновлення категорій доступне в особистому чаті.")
        return
    await update.effective_message.reply_text("🔄 Зчитую квартали безпосередньо з Google Sheets…")
    try:
        changed,count = await asyncio.to_thread(sync_categories_google)
        message = (f"✅ Категорії оновлено: {count:,} записів. Відкрий /categories."
                   if changed else f"✅ Дані актуальні: {count:,} записів, змін у Google Sheets немає.")
        await update.effective_message.reply_text(message.replace(","," "))
    except Exception as exc:
        log.exception("Google categories sync failed")
        await update.effective_message.reply_text(
            f"❌ Не вдалося оновити категорії: {str(exc)[:600]}\n"
            "Попередні успішно збережені дані не видалено.")

async def categories_auto_loop(app):
    """Poll quarterly workbook every four hours, independently of existing report jobs."""
    await asyncio.sleep(90)
    while True:
        try:
            changed,count = await asyncio.to_thread(sync_categories_google)
            if changed:
                log.info("Category workbook updated: %s rows",count)
        except asyncio.CancelledError:
            raise
        except Exception:
            log.exception("Automatic Google category refresh failed; retaining old data")
        await asyncio.sleep(4*60*60)

_old_setup_group_schedule = setup_group_schedule
async def setup_group_schedule(app):
    await _old_setup_group_schedule(app)
    schedule_background(app, categories_auto_loop(app),name="categories-google-refresh")


# Restored handlers from original working main(8).py
def wow_metric_keyboard():
    return InlineKeyboardMarkup([
        [InlineKeyboardButton('🛠 Послуги', callback_data='wm:services'),
         InlineKeyboardButton('🎧 Аксесуари', callback_data='wm:accessories')],
        [InlineKeyboardButton('💵 Прямі', callback_data='wm:direct'),
         InlineKeyboardButton('💰 Загальний оборот', callback_data='wm:sales')],
        [InlineKeyboardButton('📦 Пікап', callback_data='wm:pickup'),
         InlineKeyboardButton('📊 КОП', callback_data='wm:conversion')],
        [InlineKeyboardButton('🧾 КТЧ', callback_data='wm:ktc'),
         InlineKeyboardButton('🛒 Середній чек', callback_data='wm:average')],
    ])

async def wow_menu(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_owner(update):
        return
    if update.effective_chat.type != 'private':
        await update.effective_message.reply_text('🔒 Доступно лише в особистому чаті.')
        return
    await update.effective_message.reply_text(
        '📊 ТИЖДЕНЬ ДО ТИЖНЯ\nОберіть показник:',
        reply_markup=wow_metric_keyboard()
    )

async def wow_choice(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    if not is_owner(update):
        await query.answer('Немає доступу.', show_alert=True)
        return
    if update.effective_chat.type != 'private':
        await query.answer('Тільки в особистому чаті.', show_alert=True)
        return
    data = query.data
    if data.startswith('wm:'):
        metric = data.split(':', 1)[1]
        if metric not in WOW_METRICS:
            await query.answer('Невідомий показник.')
            return
        context.user_data['wow_metric'] = metric
        buttons = [[InlineKeyboardButton('🌍 Весь регіон', callback_data='ws:all')]]
        buttons += [[InlineKeyboardButton(name.replace('Київ-', ''), callback_data=f'ws:{i}')]
                    for i, name in enumerate(STORE_ORDER)]
        buttons.append([InlineKeyboardButton('⬅️ Інший показник', callback_data='ws:back')])
        await query.answer()
        await query.edit_message_text(
            f'📊 {WOW_METRICS[metric][0]}\nОберіть регіон або магазин:',
            reply_markup=InlineKeyboardMarkup(buttons))
        return
    if not data.startswith('ws:'):
        await query.answer()
        return
    choice = data.split(':', 1)[1]
    await query.answer()
    if choice == 'back':
        await query.edit_message_text('📊 ТИЖДЕНЬ ДО ТИЖНЯ\nОберіть показник:',
                                      reply_markup=wow_metric_keyboard())
        return
    metric = context.user_data.get('wow_metric')
    if metric not in WOW_METRICS:
        await query.message.reply_text('Спочатку виберіть показник через /wow.')
        return
    if choice == 'all':
        store = None
    elif choice.isdigit() and int(choice) < len(STORE_ORDER):
        store = STORE_ORDER[int(choice)]
    else:
        await query.message.reply_text('Невідомий магазин.')
        return
    try:
        report = await asyncio.to_thread(weekly_metric_comparison, metric, store)
        await query.message.reply_text(report, parse_mode='HTML')
    except Exception as exc:
        log.exception('Weekly metric comparison failed: %s', metric)
        await query.message.reply_text(f'❌ Не вдалося сформувати порівняння: {exc}')


# Monthly comparisons: independent of weekly reporting.
def mom_report(frames, old_month, new_month, mode, store=None):
    starts = [datetime.strptime(m, '%Y-%m').date() for m in (old_month, new_month)]
    lengths = [calendar.monthrange(d.year, d.month)[1] for d in starts]
    cutoff = datetime.now(REPORT_TZ).date() - timedelta(days=1)
    if mode == 'equal':
        available = [max((datetime.strptime(k, '%Y-%m-%d').day for k in frames if k.startswith(m) and k <= cutoff.isoformat()), default=0) for m in (old_month,new_month)]
        lengths = [min(*available, *lengths)] * 2
    if min(lengths) <= 0:
        raise ValueError('Немає завершених днів для порівняння.')
    ends = [d + timedelta(days=n-1) for d,n in zip(starts,lengths)]
    if max(ends) > cutoff:
        raise ValueError('Повний місяць ще не завершено.')
    names = [store] if store else STORE_ORDER
    snapshots = []
    quality = []
    for start,end in zip(starts,ends):
        frame = frames.get(end.isoformat())
        if frame is None:
            raise ValueError(f'Немає зрізу за {end:%d.%m.%Y}. Виконай /sync.')
        frame = frame[frame.store.isin(names)]
        cols = ['cumulative_'+m for m in WEEK_METRICS]
        if set(frame.store) != set(names) or frame[cols].isna().any().any():
            raise ValueError(f'Неповні продажі за {end:%d.%m.%Y}.')
        snapshots.append(frame)
        parts = []
        for i in range((end-start).days+1):
            f = frames.get((start+timedelta(days=i)).isoformat())
            if f is None: break
            f = f[f.store.isin(names)]
            qcols = ['traffic','pudo','receipts','quality_sales','estimated_items']
            if set(f.store) != set(names) or any(c not in f for c in qcols) or f[qcols].isna().any().any(): break
            parts.append(f)
        quality.append(pd.concat(parts,ignore_index=True) if len(parts)==(end-start).days+1 else None)
    plans = [load_monthly_plans(m) for m in (old_month,new_month)]
    def change(label,a,b,kind='money'):
        if a is None or b is None or pd.isna(a) or pd.isna(b): return f'⚪ {label}: немає бази'
        diff=b-a; icon='🟢' if diff>0 else '🔴' if diff<0 else '⚪'
        if kind=='points': return f'{icon} {label}: {a:.2f}% → {b:.2f}% | {diff:+.2f} в.п.'
        fmtval = fmt if kind=='money' else lambda x:f'{x:.2f}'
        pct=f'{diff/a*100:+.1f}%' if a>0 else ('Вихід із мінуса' if a<0<b else 'немає бази для %')
        return f'{icon} {label}: {fmtval(a)} → {fmtval(b)} | {diff:+,.2f} ({pct})'
    def block(selected):
        fs=[f[f.store.isin(selected)] for f in snapshots]
        sums=[{m:f['cumulative_'+m].sum() for m in WEEK_METRICS} for f in fs]
        lines=[change(label,sums[0][m],sums[1][m]) for m,label in WEEK_METRICS.items()]
        for m,label in [('direct','Частка прямих'),('pickup','Частка пікап'),('accessories','Частка аксесуарів'),('services','Частка послуг')]:
            vals=[v[m]/v['sales']*100 if v['sales']>0 else None for v in sums]
            lines.append(change(label,*vals,'points'))
        if all(q is not None for q in quality):
            qs=[quality_summary(q[q.store.isin(selected)]) for q in quality]
            for key,kind in [('КОП, %','points'),('Середній чек, $','money'),('КТЧ ≈','ratio')]: lines.append(change(key,qs[0][key],qs[1][key],kind))
        else: lines.append('⚪ Якісні: бракує повних денних звітів.')
        for m,label in PLAN_COLUMNS.items():
            targets=[]
            for f,p in zip(fs,plans):
                vals=[p.loc[row.store,m] if row.store in p.index else None for _,row in f.iterrows()]
                targets.append(sum(vals) if all(v is not None and pd.notna(v) for v in vals) else None)
            lines.append(change(label,*targets))
            execution=[v[m]/t*100 if t is not None and t>0 else None for v,t in zip(sums,targets)]
            trends=[e*calendar.monthrange(d.year,d.month)[1]/d.day if e is not None else None for e,d in zip(execution,ends)]
            lines.append(change('Виконання '+label.lower(),*execution,'points'))
            lines.append(change('Тренд '+label.lower(),*trends,'points'))
        return lines
    lines=['📊 МІСЯЦЬ ДО МІСЯЦЯ',store or 'Весь регіон',*(f'{a:%d.%m.%Y}–{b:%d.%m.%Y}' for a,b in zip(starts,ends)), 'Однакові завершені дні' if mode=='equal' else 'Повні календарні місяці','',*block(names)]
    if not store:
        for name in names: lines.extend(['', '🏬 '+name,*block([name])])
    return '\n'.join(lines)

async def mom_cmd(update,context):
    if not is_owner(update) or update.effective_chat.type!='private': return
    frames=await asyncio.to_thread(daily_frames)
    months=sorted({k[:7] for k in frames},reverse=True)
    if len(months)<2:
        await update.effective_message.reply_text('Для /mom потрібні дані за два місяці. Виконай /sync після завантаження грудня.')
        return
    await update.effective_message.reply_text('📊 Місяць до місяця — обери новіший місяць:',reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton(m,callback_data='mom:new:'+m)] for m in months[:-1]]))

async def mom_choice(update,context):
    q=update.callback_query
    if not is_owner(update) or update.effective_chat.type!='private':
        await q.answer('Немає доступу',show_alert=True); return
    await q.answer()
    _,action,*args=q.data.split(':')
    if action=='new':
        new=args[0]; frames=await asyncio.to_thread(daily_frames)
        months=sorted({k[:7] for k in frames if k[:7]<new},reverse=True)
        await q.edit_message_text('Обери базовий місяць:',reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton(m,callback_data=f'mom:old:{m}:{new}')] for m in months])); return
    old,new=args[:2]
    if action=='old':
        await q.edit_message_text('Обери період:',reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton('Однакові завершені дні',callback_data=f'mom:mode:{old}:{new}:equal')],[InlineKeyboardButton('Повні місяці',callback_data=f'mom:mode:{old}:{new}:full')]])); return
    mode=args[2]
    if action=='mode':
        buttons=[[InlineKeyboardButton('Весь регіон',callback_data=f'mom:run:{old}:{new}:{mode}:all')]]
        buttons += [[InlineKeyboardButton(n,callback_data=f'mom:run:{old}:{new}:{mode}:{i}')] for i,n in enumerate(STORE_ORDER)]
        await q.edit_message_text('Обери магазин або регіон:',reply_markup=InlineKeyboardMarkup(buttons)); return
    try:
        store=None if args[3]=='all' else STORE_ORDER[int(args[3])]
        frames=await asyncio.to_thread(daily_frames)
        report=await asyncio.to_thread(mom_report,frames,old,new,mode,store)
        chunk=''
        for line in report.splitlines():
            if len(chunk)+len(line)>2800:
                await q.message.reply_text(bold_report_percentages(chunk),parse_mode='HTML'); chunk=''
            chunk+=line+'\n'
        if chunk: await q.message.reply_text(bold_report_percentages(chunk),parse_mode='HTML')
    except Exception as exc:
        log.exception('Monthly comparison failed')
        await q.message.reply_text(f'Не вдалося сформувати звіт: {exc}')


MENU_SECTIONS = {
    "reports": ("📊 Продажі та звіти", [("day", "Звіт за день"), ("weeks", "Тиждень за номером"), ("report", "Останній звіт регіону"), ("store", "Магазин за місяць")]),
    "compare": ("📈 Порівняння", [("wow", "Тиждень до тижня — 8 показників"), ("week", "Повні календарні тижні"), ("mom", "Місяць до місяця"), ("yoy", "Оборот рік до року")]),
    "plans": ("🎯 Плани та тренди", [("mini", "Міні-звіт 95/100/110%"), ("closemonth", "🎯 До закриття місяця"), ("store", "План, факт і тренд магазину"), ("forecast", "Прогноз вибраної категорії")]),
    "products": ("📦 Фокуси та категорії", [("focus_day", "Проміжковий звіт по фокусах"), ("focus", "Фокуси + категорії"), ("categories", "Аналітика категорій")]),
    "data": ("🔄 Управління даними", [("sync", "Оновити продажі, якісні, плани і фокуси"), ("catsync", "Оновити категорії"), ("status", "Статус даних"), ("dates", "Збережені дати")]),
    "tests": ("⚙️ Налаштування та тести", [("test", "Приватний перегляд звітів"), ("group_test", "Тест відправки у групу"), ("group_week_test", "Тест тижневого звіту"), ("group_month_test", "Тест місячного звіту"), ("interim_test", "Тест проміжкового звіту"), ("group_here", "ID групи"), ("help", "Допомога")]),
}


def navigation_markup(section=None):
    if section is None:
        rows = [[InlineKeyboardButton(label, callback_data="nav:section:" + key)] for key, (label, _) in MENU_SECTIONS.items()]
    else:
        rows = [[InlineKeyboardButton(label, callback_data="nav:run:" + cmd)] for cmd, label in MENU_SECTIONS[section][1]]
        rows.append([InlineKeyboardButton("⬅️ Головне меню", callback_data="nav:home")])
    return InlineKeyboardMarkup(rows)


async def navigation_menu(update, context):
    if not is_owner(update):
        return
    await update.effective_message.reply_text("📊 MOYO | Центральний регіон\nОбери розділ 👇", reply_markup=navigation_markup())


async def navigation_callback(update, context):
    q = update.callback_query
    if not is_owner(update):
        await q.answer("Доступ лише власнику.", show_alert=True)
        return
    await q.answer()
    if q.data == "nav:home":
        await q.edit_message_text("📊 MOYO | Центральний регіон\nОбери розділ 👇", reply_markup=navigation_markup())
        return
    _, action, value = q.data.split(":", 2)
    if action == "section" and value in MENU_SECTIONS:
        await q.edit_message_text(MENU_SECTIONS[value][0], reply_markup=navigation_markup(value))
        return
    handlers = {"day": day_cmd, "weeks": weeks_cmd, "report": report_cmd, "store": store_cmd,
                "wow": wow_menu, "week": week_cmd, "mom": mom_cmd, "yoy": yoy_cmd,
                "mini": mini_trend_cmd, "closemonth": closing_cmd, "forecast": forecast_cmd, "focus": focus_cmd,
                "focus_day": focus_day_cmd, "categories": categories_cmd, "sync": sync_cmd, "catsync": categories_sync_cmd,
                "status": status, "dates": dates_cmd, "test": private_test_menu,
                "group_test": group_test, "group_week_test": group_week_test,
                "group_month_test": group_month_test, "interim_test": interim_test,
                "group_here": group_here, "help": help_cmd}
    if action != "run" or value not in handlers:
        return
    proxy = SimpleNamespace(message=q.message, effective_message=q.message,
                            effective_user=update.effective_user, effective_chat=update.effective_chat,
                            callback_query=None, update_id=update.update_id)
    context.args = []
    await handlers[value](proxy, context)


async def setup_commands(app):
    await app.bot.set_my_commands([
        BotCommand("menu", "📋 Головне меню"),
        BotCommand("focus_day", "🎯 Фокуси за обрану дату"),
        BotCommand("closemonth", "🎯 До закриття місяця"),
        BotCommand("sync", "🔄 Оновити дані"),
        BotCommand("cancel", "Скасувати введення дати"),
    ])

async def handle_document(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_owner(update):
        await update.message.reply_text("Цей бот приватний і доступний лише власнику.")
        return ConversationHandler.END
    doc = update.message.document
    if not doc:
        return ConversationHandler.END
    filename = doc.file_name or "report.xlsx"
    if Path(filename).suffix.lower() not in (".xlsx", ".xls", ".csv"):
        await update.message.reply_text("Надішли файл XLSX, XLS або CSV.")
        return ConversationHandler.END

    context.user_data.pop("pending_file", None)
    caption = update.message.caption or ""
    if filename.lower().endswith(".xlsx") and "категор" in caption.lower():
        await category_upload(update, context)
        return ConversationHandler.END
    match = re.search(r"(\d{2})[./-](\d{2})[./-](\d{4})", caption)
    if not match:
        context.user_data["pending_file"] = (doc.file_id, filename)
        await update.message.reply_text(
            "Вкажи дату цього звіту у форматі ДД.ММ.РРРР. Наприклад: 16.11.2026"
        )
        return DATE_WAIT

    report_date = f"{match.group(3)}-{match.group(2)}-{match.group(1)}"
    return await process_file(update, context, doc.file_id, filename, report_date)

async def date_received(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_owner(update):
        await update.message.reply_text("Цей бот приватний і доступний лише власнику.")
        return ConversationHandler.END
    match = re.search(r"(\d{2})[./-](\d{2})[./-](\d{4})", update.message.text or "")
    if not match:
        await update.message.reply_text("Не розпізнав дату. Введи, наприклад, 16.11.2026.")
        return DATE_WAIT
    report_date = f"{match.group(3)}-{match.group(2)}-{match.group(1)}"
    pending = context.user_data.pop("pending_file", None)
    if not pending:
        await update.message.reply_text("Файл не знайдено. Надішли його ще раз.")
        return ConversationHandler.END
    return await process_file(update, context, pending[0], pending[1], report_date)

async def process_file(update, context, file_id, filename, report_date):
    await update.message.reply_text("Файл отримано. Читаю таблицю…")
    try:
        datetime.strptime(report_date, "%Y-%m-%d")
        tg_file = await context.bot.get_file(file_id)
        bio = io.BytesIO()
        await tg_file.download_to_memory(out=bio)
        raw = bio.getvalue()
        if Path(filename).suffix.lower() in (".xlsx", ".xls") and "Якісні" in [name.strip() for name in pd.ExcelFile(io.BytesIO(raw)).sheet_names]:
            current = read_daily(raw)
            conn = daily_db()
            try:
                with conn:
                    conn.execute("INSERT OR REPLACE INTO daily_reports VALUES (?, ?)", (report_date, current.to_json(orient="records", force_ascii=False)))
            finally:
                conn.close()
            await update.message.reply_text("Звіт збережено: продажі накопичувально, якісні за день. Повторне завантаження за цю дату замінює дані.")
            result = daily_summary({day: frame for day, frame in daily_frames().items() if day <= report_date})
            for offset in range(0, len(result), 3500):
                await update.message.reply_text(bold_report_percentages(result[offset:offset+3500]), parse_mode="HTML")
            return ConversationHandler.END
        current = read_report(raw, filename)
        if current.empty:
            raise ValueError("У файлі не знайшов рядків із магазинами.")
        prev_date = previous_snapshot(report_date)
        previous = get_snapshot(prev_date) if prev_date else None
        save_snapshot(report_date, current)
        report = make_report(report_date, current, previous, prev_date)
        await update.message.reply_text(bold_report_percentages(report), parse_mode="HTML")
    except Exception as exc:
        log.exception("Failed to process report")
        await update.message.reply_text(
            "Не вдалося обробити файл: " + str(exc) +
            "\nПеревір назви колонок і формат файлу."
        )
    return ConversationHandler.END

async def cancel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_owner(update):
        return ConversationHandler.END
    context.user_data.pop("pending_file", None)
    await update.message.reply_text("Скасовано.")
    return ConversationHandler.END

def group_report_text(day):
    key = day.isoformat()
    frames = daily_frames()
    if key not in frames:
        raise ValueError(f"Немає продажів за {day:%d.%m.%Y}.")
    frame = frames[key]
    if frame.empty or frame[["sales", "direct", "pickup", "accessories", "services"]].isna().any().any():
        raise ValueError("Немає повних денних продажів (перевір також попередній день).")
    plans = load_monthly_plans(day.strftime("%Y-%m"))
    days = calendar.monthrange(day.year, day.month)[1]
    metrics = (("sales", "Оборот"), ("accessories", "Аксесуари"), ("services", "Послуги"))
    lines = [f"📊 МОЙО — РЕГІОН | {day:%d.%m.%Y}", "ВИТОРГ ЗА ВЧОРА"]
    for metric, label in (("sales", "Оборот"), ("direct", "Прямі"), ("pickup", "Пікап"),
                          ("accessories", "Аксесуари"), ("services", "Послуги")):
        lines.append(f"• {label}: {fmt(frame[metric].sum())}")
    lines.extend(["", "📈 ВИКОНАННЯ ДЕННОГО ПЛАНУ — РЕГІОН"])
    for metric, label in metrics:
        missing = [store for store in frame.store if store not in plans.index or
                   pd.isna(plans.loc[store, metric])]
        if missing:
            lines.append(f"⚪ {label}: немає плану ({', '.join(missing)})")
            continue
        target = sum(float(plans.loc[store, metric]) for store in frame.store) / days
        if target <= 0:
            lines.append(f"⚪ {label}: немає додатного плану")
        else:
            value = frame[metric].sum() / target * 100
            icon = "🟢" if value >= 100 else "🟡" if value >= 90 else "🔴"
            lines.append(f"{icon} {label}: {value:.2f}%")
    lines.extend(["", "🏬 МАГАЗИНИ — ВИКОНАННЯ ПЛАНУ", "[[TABLE]]"])
    ranking = []
    for _, row in frame.iterrows():
        result = []
        raw_values = []
        for metric, _ in metrics:
            if row.store not in plans.index or pd.isna(plans.loc[row.store, metric]):
                result.append("⚪    н/д")
                raw_values.append(None)
                continue
            target = float(plans.loc[row.store, metric]) / days
            if target <= 0:
                result.append("⚪    н/д")
                raw_values.append(None)
                continue
            value = float(row[metric]) / target * 100
            icon = "🟢" if value >= 100 else "🔴"
            result.append(f"{icon} {value:6.1f}%")
            raw_values.append(value)
        ranking.append((raw_values[0] if raw_values[0] is not None else -1,
                        str(row.store), result))
    # Short names keep all three percentage columns aligned on mobile.
    aliases = {
        "Київ-Олімпійський": "Олімпійський", "Київ-Аркадія": "Аркадія",
        "Київ-Нью Вей": "Нью Вей", "Київ-Хрещатик 21": "Хрещатик",
        "Київ-Аладдін": "Аладін", "Київ-Комод": "Комод",
        "Буча-Рітейл Парк": "Буча", "Київ-Квадрат": "Квадрат",
        "Київ-Материк": "Материк", "Київ-Ретровіль": "Ретровіль",
        "Київ-Дрімтаун_new": "Дрім Таун", "Київ-Лавіна Молл": "Лавіна",
        "Київ-Республіка Парк": "Республіка", "Київ-Блокбастер": "Блокбастер",
    }
    # All three metric cells have identical display widths, including emoji.
    # Telegram HTML <pre> renders the grid with a monospaced font.
    lines.append(f"{'Магазин':<15} {'ТО':>10} {'Акс':>10} {'Посл':>10}")
    for _, store, result in sorted(ranking, key=lambda item: item[0], reverse=True):
        short = aliases.get(store, store.removeprefix("Київ-"))
        # A colored circle occupies two terminal columns; 1 separator + 6 digits + %.
        cells = [cell.ljust(9) for cell in result]
        lines.append(f"{short[:15]:<15} {cells[0]} {cells[1]} {cells[2]}")
    lines.append("[[/TABLE]]")
    data = focus_data()
    if not data or not any(d == key for _, d in data):
        raise ValueError(f"Немає фокусів за {day:%d.%m.%Y}.")
    # Group digest: daily ЕЗ and ТВ facts; /focus is unchanged.
    lines.extend(["", "🎯 ФОКУСИ ЗА ВЧОРА — ЕЗ / ТВ"])
    for category in ("ЕЗ", "ТВ"):
        unit = FOCUS_CONFIG[category][1]
        lines.extend(["", category, f"Факт: {focus_pair(data, category, unit, day, day)}"])
    return "\n".join(lines)



# Private on-demand mini report: cumulative pace required for 95/100/110%.
def mini_trend_report(store=None, closing=False):
    frames = daily_frames()
    if not frames:
        return "⚪ Немає завантажених звітів продажів. Онови дані через /sync."
    latest = max(frames)
    day = datetime.strptime(latest, "%Y-%m-%d").date()
    days = calendar.monthrange(day.year, day.month)[1]
    frame = frames[latest]
    if store is not None:
        frame = frame[frame.store == store]
    if frame.empty:
        return f"⚪ За {day:%d.%m.%Y} немає даних для {store}."
    plans = load_monthly_plans(latest[:7])
    # The same accounting rate used by the 1C interim report; never guess a rate.
    rate = None
    rate_date = None
    for candidate in (datetime.now(REPORT_TZ).date(), day):
        if candidate > datetime.now(REPORT_TZ).date():
            continue
        try:
            rate, _, _ = fetch_interim_sheet(candidate, allow_partial=True)
            rate_date = candidate
            break
        except (ValueError, KeyError, TypeError, OSError, RuntimeError) as exc:
            log.info('Mini report: 1C rate unavailable for %s: %s', candidate, exc)
        except Exception as exc:
            log.warning('Mini report: cannot fetch 1C rate for %s: %s', candidate, exc)
    def both(amount):
        usd = fmt(amount)
        if rate is None:
            return usd + ' / курс грн недоступний'
        return usd + ' / ' + f'{amount * rate:,.0f}'.replace(',', ' ') + ' грн'

    lines = [f"📍 МІНІЗВІТ — {store or 'РЕГІОН'}",
             f"📅 Дані станом на {day:%d.%m.%Y} (накопичувально)",
             f"Темп: {day.day} із {days} днів місяця.",
             "Розрив = сума, яку потрібно додати до поточного факту, щоб зараз іти за графіком на відповідний % місячного плану."]
    if closing:
        lines = [f"🎯 ДО ЗАКРИТТЯ МІСЯЦЯ — {store or 'РЕГІОН'}",
                 f"📅 Дані станом на {day:%d.%m.%Y} (накопичувально)",
                 f"Календарних днів після дати звіту: {days-day.day}."]
    totals = {}
    if rate is not None:
        lines.append(f'💱 Курс 1С: {rate:g} грн/$ (вкладка {rate_date:%d.%m.%Y})')
    else:
        lines.append('💱 Курс 1С недоступний — гривневі суми не розраховано.')
    for metric, label in (("sales", "💰 ОБОРОТ"), ("accessories", "🎧 АКСЕСУАРИ"), ("services", "🛠 ПОСЛУГИ")):
        col = "cumulative_" + metric
        if col not in frame or frame[col].isna().any():
            lines.extend(["", f"{label}: немає повного факту."])
            continue
        missing, targets = [], []
        for _, r in frame.iterrows():
            value = plans.loc[r.store, metric] if r.store in plans.index and metric in plans.columns else None
            if (value is None or pd.isna(value)) and metric == "sales":
                value = r.get("plan")
            if value is None or pd.isna(value):
                missing.append(r.store)
            else:
                targets.append(float(value))
        actual = float(frame[col].sum())
        if missing:
            lines.extend(["", f"{label}: факт {both(actual)}; відсутній план: {', '.join(missing)}. Розрив не розраховано."])
            continue
        plan = sum(targets)
        if plan <= 0:
            lines.extend(["", f"{label}: план відсутній або нульовий."])
            continue
        totals[metric] = (actual, plan)
        trend = actual * days / (day.day * plan) * 100
        lines.extend(["", f"{label}", f"Факт: {both(actual)} | План: {both(plan)}", f"Поточний тренд: {trend:.1f}%"])
        if closing:
            lines[-1] = f"Фактичне виконання: {actual / plan * 100:.2f}%"
        for threshold in (95, 100, 110):
            pace = plan * (threshold / 100) * (1 if closing else day.day / days)
            deficit = max(0.0, pace - actual)
            surplus = max(0.0, actual - pace)
            if deficit > 0.005:
                lines.append(f"До {threshold}%: бракує {both(deficit)}")
                if closing and days > day.day:
                    lines.append(f"  На день: {both(deficit / (days-day.day))}")
            else:
                lines.append(f"До {threshold}%: розрив {both(0)}" + (f" (випередження {both(surplus)})" if surplus > 0.005 else ""))
    if closing:
        lines.extend(["", "🏆 КПІ — АКСЕСУАРИ + ПОСЛУГИ"])
        if "accessories" in totals and "services" in totals:
            a, ap = totals["accessories"]
            v, vp = totals["services"]
            kpi = (a/ap + v/vp)*50
            lines.append(f"Фактичне виконання: {kpi:.2f}%")
            lines.append(f"Поточний тренд: {kpi*days/day.day:.2f}%")
            for target in (95, 100, 110):
                if kpi >= target:
                    lines.append(f"🟢 {target}% — виконано")
                else:
                    needed = max(0, (2*target/100-a/ap)*vp-v)
                    lines.append(f"До {target}%: {target-kpi:.2f} п.п.; послуг {both(needed)} за незмінного факту аксесуарів")
        else:
            lines.append("Недостатньо даних для розрахунку КПІ.")
        lines.extend(["", "ℹ️ Залишки до повного місячного плану, без прив’язки до темпу. На день — за календарними днями після дати звіту."])
        return "\n".join(lines)
    lines.extend(["", "ℹ️ Це розрив до планового темпу на дату звіту, а не сума, яку треба продати до кінця місяця."])
    return "\n".join(lines)


def mini_trend_keyboard(closing=False):
    prefix = "closemonth" if closing else "mini"
    stores = STORE_ORDER
    buttons = [[InlineKeyboardButton("🌐 Увесь регіон", callback_data=f"{prefix}:all")]]
    for i in range(0, len(stores), 2):
        buttons.append([InlineKeyboardButton(stores[j].replace("Київ-", ""), callback_data=f"{prefix}:{j}") for j in range(i, min(i+2, len(stores)))])
    return InlineKeyboardMarkup(buttons)


async def mini_trend_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_owner(update):
        await update.message.reply_text("Цей звіт доступний лише власнику бота.")
        return
    await update.message.reply_text(mini_trend_report(), reply_markup=mini_trend_keyboard())


async def closing_cmd(update, context):
    if not is_owner(update):
        await update.message.reply_text("Цей звіт доступний лише власнику бота.")
        return
    report = await asyncio.to_thread(mini_trend_report, None, True)
    await update.message.reply_text(report, reply_markup=mini_trend_keyboard(True))


async def mini_trend_choice(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    if not is_owner(update):
        await query.answer("Доступ заборонено", show_alert=True)
        return
    await query.answer()
    prefix, key = query.data.split(":", 1)
    closing = prefix == "closemonth"
    if key == "all":
        store = None
    else:
        idx = int(key)
        if idx < 0 or idx >= len(STORE_ORDER):
            return
        store = STORE_ORDER[idx]
    try:
        report = await asyncio.to_thread(mini_trend_report, store, closing)
        try:
            await query.edit_message_text(report, reply_markup=mini_trend_keyboard(closing))
        except BadRequest as exc:
            # Telegram rejects a no-op edit when the same selection is pressed twice.
            if "message is not modified" in str(exc).lower():
                return
            raise
    except Exception as exc:
        log.exception("Mini trend report failed: %s", exc)
        await query.message.reply_text(f"❌ Міні-звіт недоступний: {exc}")

def main():
    if not TOKEN:
        raise RuntimeError("BOT_TOKEN environment variable is missing")
    if not OWNER_ID:
        raise RuntimeError("OWNER_ID environment variable is missing")
    app = Application.builder().token(TOKEN).post_init(setup_group_schedule).post_stop(stop_background).build()
    conv = ConversationHandler(
        entry_points=[MessageHandler(filters.Document.ALL, handle_document)],
        states={DATE_WAIT: [MessageHandler(filters.TEXT & ~filters.COMMAND, date_received)]},
        fallbacks=[CommandHandler("cancel", cancel)],
        allow_reentry=True,
    )
    app.add_handler(CommandHandler("catsync", categories_sync_cmd, block=False))
    app.add_handler(CommandHandler("categories", categories_cmd))
    app.add_handler(CommandHandler("forecast", forecast_cmd))
    app.add_handler(CallbackQueryHandler(categories_callback, pattern=r"^cat:(store|source|cat|page|back|report|period|periodpick|periodpage|periodback|forecast):"))
    app.add_handler(CommandHandler("mini", mini_trend_cmd))
    app.add_handler(CommandHandler("closemonth", closing_cmd))
    app.add_handler(CallbackQueryHandler(mini_trend_choice, pattern=r"^(mini|closemonth):(all|[0-9]+)$"))
    app.add_handler(CommandHandler("mom", mom_cmd))
    app.add_handler(CallbackQueryHandler(mom_choice, pattern=r"^mom:(new|old|mode|run):"))
    app.add_handler(CommandHandler("wow", wow_menu))
    app.add_handler(CommandHandler("direct_wow", wow_menu))
    app.add_handler(CallbackQueryHandler(wow_choice, pattern=r"^(wm:(services|accessories|direct|sales|pickup|conversion|ktc|average)|ws:(all|back|[0-9]+))$"))
    app.add_handler(CommandHandler("yoy", yoy_cmd))
    app.add_handler(CommandHandler("focusreport", focusreport_cmd))
    app.add_handler(CallbackQueryHandler(focusreport_callback, pattern=r"^fr:"))
    app.add_handler(CommandHandler("test", private_test_menu))
    app.add_handler(CallbackQueryHandler(private_test_selected, pattern=r"^private_test:(day|month|week|interim|yoy)$"))
    app.add_handler(CommandHandler("group_here", group_here))
    app.add_handler(CommandHandler("group_test", group_test))
    app.add_handler(CommandHandler("interim_test", interim_test))
    app.add_handler(CommandHandler("focus_day", focus_day_cmd))
    app.add_handler(CallbackQueryHandler(focus_day_callback, pattern=r"^fd:"))
    app.add_handler(CommandHandler("group_week_test", group_week_test))
    app.add_handler(CommandHandler("group_month_test", group_month_test))
    app.add_handler(CommandHandler("start", navigation_menu))
    app.add_handler(CommandHandler("menu", navigation_menu))
    app.add_handler(CallbackQueryHandler(navigation_callback, pattern=r"^nav:(home$|section:|run:)"))
    app.add_handler(CommandHandler("help", help_cmd))
    app.add_handler(CommandHandler("status", status))
    app.add_handler(CommandHandler("sync", sync_cmd, block=False))
    app.add_handler(CommandHandler("focus", focus_cmd))
    app.add_handler(CallbackQueryHandler(focus_selected, pattern=r"^focus:(menu|back|dates|weeks|date|week|mtd):"))
    app.add_handler(CommandHandler("day", day_cmd))
    app.add_handler(CallbackQueryHandler(day_selected, pattern=r"^day(page|date|pick):"))
    app.add_handler(CommandHandler("weeks", weeks_cmd))
    app.add_handler(CallbackQueryHandler(weeks_selected, pattern=r"^ws(page|date|pick):"))
    app.add_handler(CommandHandler("week", week_cmd))
    app.add_handler(CommandHandler("store", store_cmd))
    app.add_handler(CommandHandler("report", report_cmd))
    app.add_handler(CommandHandler("dates", dates_cmd))
    app.add_handler(CallbackQueryHandler(store_selected, pattern=r"^pick:(store|week):"))
    app.add_handler(conv)
    app.add_handler(CommandHandler("cancel", cancel))
    app.run_polling()

if __name__ == "__main__":
    main()
