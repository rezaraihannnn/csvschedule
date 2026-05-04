import os
import re
import tempfile
from datetime import datetime, timedelta

import pytz
import requests
import openpyxl
import telebot
from flask import Flask, request
from apscheduler.schedulers.background import BackgroundScheduler

BOT_TOKEN = os.environ["BOT_TOKEN"]
WEBHOOK_URL = os.environ.get("WEBHOOK_URL")

SPREADSHEET_URL = "https://docs.google.com/spreadsheets/d/1zk6Y97K8aqendC5COn3icIZmT17oUSsw/edit?usp=sharing&ouid=110523231386063550751&rtpof=true&sd=true"
SHEET_NAME = "onschedule"

TIMEZONE = pytz.timezone("Asia/Jakarta")

TELEGRAM_IDS = {
    "Oliestha": 112233442,
    "Gustaf": 112233443,
    "Jundy": 112233444,
    "Dimas": 112233445,
    "Iman": 112233446,
    "Gede": 112233447,
    "Reza Raihan": 1004534056,
    "Devinta": 112233448,
}

ID_TO_NAME = {v: k for k, v in TELEGRAM_IDS.items()}

SHIFT_LABELS = {
    "P": "⏰ <b>PAGI</b> (07:00:00 - 15:00:00)",
    "S": "⏰ <b>SORE</b> (15:00:00 - 07:00:00)",
    "M": "⏰ <b>MALAM</b> (00:00:00 - 07:00:00)",
    "L": "⏰ <b>LIBUR</b>",
    "CT": "⏰ <b>CUTI</b>",
    "TD": "⏰ <b>TUGAS DINAS</b>",
}

SHIFT_ORDER = ["P", "S", "M", "L", "CT", "TD"]

HARI = {
    0: "SENIN",
    1: "SELASA",
    2: "RABU",
    3: "KAMIS",
    4: "JUMAT",
    5: "SABTU",
    6: "MINGGU",
}

BULAN = {
    1: "JANUARI",
    2: "FEBRUARI",
    3: "MARET",
    4: "APRIL",
    5: "MEI",
    6: "JUNI",
    7: "JULI",
    8: "AGUSTUS",
    9: "SEPTEMBER",
    10: "OKTOBER",
    11: "NOVEMBER",
    12: "DESEMBER",
}

BULAN_TO_NUMBER = {v: k for k, v in BULAN.items()}

bot = telebot.TeleBot(BOT_TOKEN, parse_mode="HTML")
app = Flask(__name__)


def get_spreadsheet_id(url):
    match = re.search(r"/d/([a-zA-Z0-9-_]+)", url)
    if not match:
        raise ValueError("Spreadsheet ID tidak ditemukan.")
    return match.group(1)


def download_workbook():
    spreadsheet_id = get_spreadsheet_id(SPREADSHEET_URL)
    export_url = f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}/export?format=xlsx"

    response = requests.get(export_url, timeout=30)
    response.raise_for_status()

    temp = tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx")
    temp.write(response.content)
    temp.close()

    return openpyxl.load_workbook(temp.name, data_only=True)


def get_sheet():
    workbook = download_workbook()

    if SHEET_NAME not in workbook.sheetnames:
        raise ValueError(f"Sheet '{SHEET_NAME}' tidak ditemukan.")

    return workbook[SHEET_NAME]


def normalize_shift(value):
    if value is None:
        return ""

    value = str(value).strip().upper()

    mapping = {
        "PAGI": "P",
        "SORE": "S",
        "MALAM": "M",
        "LIBUR": "L",
        "CUTI": "CT",
        "TUGAS DINAS": "TD",
    }

    return mapping.get(value, value)


def get_sheet_month(ws):
    month_name = str(ws["A2"].value).strip().upper()
    return BULAN_TO_NUMBER.get(month_name)


def find_column_by_day(ws, day):
    for col in range(2, 33):  # B sampai AF
        value = ws.cell(row=2, column=col).value
        if value == day or str(value).strip() == str(day):
            return col
    return None


def get_schedule_for_date(target_date):
    ws = get_sheet()

    col = find_column_by_day(ws, target_date.day)
    if not col:
        raise ValueError(f"Tanggal {target_date.day} tidak ditemukan di sheet.")

    result = {key: [] for key in SHIFT_ORDER}

    for row in range(3, 11):  # A3:A10 nama crew
        name = ws.cell(row=row, column=1).value
        shift = normalize_shift(ws.cell(row=row, column=col).value)

        if not name or not shift:
            continue

        name = str(name).strip()

        if shift in result:
            result[shift].append(name)

    return result


def format_numbered_list(names):
    if not names:
        return "1. -"

    return "\n".join(
        f"{index}. {name}"
        for index, name in enumerate(names, start=1)
    )


def format_jadwal_harian(target_date, schedule):
    hari = HARI[target_date.weekday()]
    bulan = BULAN[target_date.month]

    text = (
        "------------------------------------\n"
        f"📆  <b>{hari}, {target_date.day} {bulan} {target_date.year}</b>\n"
        "⏰  <b>JADWAL PIKET CREW CSV</b>\n"
        "------------------------------------\n\n"
        "🔵 <b>CREW CSV :</b>\n\n"
    )

    for shift in SHIFT_ORDER:
        names = schedule.get(shift, [])

        if shift in ["CT", "TD"] and not names:
            continue

        text += f"{SHIFT_LABELS[shift]} :\n"
        text += f"{format_numbered_list(names)}\n\n"

    return text


@bot.message_handler(commands=["start"])
def start(message):
    bot.reply_to(
        message,
        "Halo! Bot Jadwal Crew CSV aktif.\n\n"
        "Perintah:\n"
        "/jadwalbesok\n"
        "/jadwalbulan"
    )


@bot.message_handler(commands=["jadwalbesok"])
def jadwal_besok(message):
    try:
        tomorrow = datetime.now(TIMEZONE).date() + timedelta(days=1)
        schedule = get_schedule_for_date(tomorrow)
        text = format_jadwal_harian(tomorrow, schedule)
        bot.reply_to(message, text)
    except Exception as e:
        bot.reply_to(
            message,
            f"❌ <b>Gagal mengambil jadwal besok.</b>\n\nError: {e}"
        )


@bot.message_handler(commands=["jadwalbulan"])
def jadwal_bulan(message):
    try:
        telegram_id = message.from_user.id

        if telegram_id not in ID_TO_NAME:
            bot.reply_to(message, "❌ ID Telegram kamu belum terdaftar di bot.")
            return

        user_name = ID_TO_NAME[telegram_id]
        ws = get_sheet()

        sheet_month = get_sheet_month(ws)
        now = datetime.now(TIMEZONE)

        month_number = sheet_month if sheet_month else now.month
        month_name = BULAN[month_number]

        target_row = None

        for row in range(3, 11):
            sheet_name = ws.cell(row=row, column=1).value
            if sheet_name and str(sheet_name).strip().lower() == user_name.lower():
                target_row = row
                break

        if not target_row:
            bot.reply_to(message, "❌ Nama kamu tidak ditemukan di sheet.")
            return

        text = (
            f"📆 <b>JADWAL BULAN {month_name} {now.year}</b>\n"
            f"👤 <b>{user_name}</b>\n\n"
        )

        for col in range(2, 33):  # B sampai AF
            day = ws.cell(row=2, column=col).value

            if not day:
                continue

            shift = normalize_shift(ws.cell(row=target_row, column=col).value)

            if not shift:
                continue

            label = {
                "P": "Pagi",
                "S": "Sore",
                "M": "Malam",
                "L": "Libur",
                "CT": "Cuti",
                "TD": "Tugas Dinas",
            }.get(shift, shift)

            text += f"{day}. {label}\n"

        bot.reply_to(message, text)

    except Exception as e:
        bot.reply_to(
            message,
            f"❌ <b>Gagal mengambil jadwal bulan.</b>\n\nError: {e}"
        )


def send_reminder_vicon():
    text = (
        "🔔 <b>REMINDER VICON APEL PAGI</b>\n\n"
        "Hari ini Rabu, jam 08.00 WIB.\n"
        "Silakan join vicon apel pagi:\n"
        "https://tlkm.id/spvg"
    )

    for telegram_id in TELEGRAM_IDS.values():
        try:
            bot.send_message(telegram_id, text)
        except Exception:
            pass


scheduler = BackgroundScheduler(timezone=TIMEZONE)
scheduler.add_job(
    send_reminder_vicon,
    trigger="cron",
    day_of_week="wed",
    hour=8,
    minute=0,
)
scheduler.start()


@app.route("/", methods=["GET"])
def home():
    return "Bot Telegram Jadwal Crew CSV aktif."


@app.route(f"/{BOT_TOKEN}", methods=["POST"])
def webhook():
    update = telebot.types.Update.de_json(request.get_data().decode("utf-8"))
    bot.process_new_updates([update])
    return "OK", 200


@app.route("/setwebhook", methods=["GET"])
def set_webhook():
    if not WEBHOOK_URL:
        return "WEBHOOK_URL belum diset di Environment Variable.", 400

    bot.remove_webhook()
    bot.set_webhook(url=f"{WEBHOOK_URL}/{BOT_TOKEN}")
    return "Webhook berhasil diset.", 200


if WEBHOOK_URL:
    bot.remove_webhook()
    bot.set_webhook(url=f"{WEBHOOK_URL}/{BOT_TOKEN}")


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000)