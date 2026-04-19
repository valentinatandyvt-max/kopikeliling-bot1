import os
import json
import logging
import re
from datetime import datetime
from telegram import Update, ReplyKeyboardMarkup
from telegram.ext import Application, CommandHandler, MessageHandler, filters, ContextTypes
import gspread
from google.oauth2.service_account import Credentials
import google.generativeai as genai
import pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
import io
import base64
from PIL import Image
import openpyxl

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

# ── CONFIG ──────────────────────────────────────────────
TELEGRAM_TOKEN = os.environ.get("TELEGRAM_TOKEN")
GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY")
SHEETS_ID = os.environ.get("SHEETS_ID")
SERVICE_ACCOUNT_JSON = os.environ.get("SERVICE_ACCOUNT_JSON")

# ── GOOGLE SHEETS ────────────────────────────────────────
def get_sheet():
    creds_dict = json.loads(SERVICE_ACCOUNT_JSON)
    scopes = ["https://spreadsheets.google.com/feeds", "https://www.googleapis.com/auth/drive"]
    creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
    client = gspread.authorize(creds)
    spreadsheet = client.open_by_key(SHEETS_ID)
    try:
        sheet = spreadsheet.worksheet("Transaksi")
    except:
        sheet = spreadsheet.add_worksheet(title="Transaksi", rows="1000", cols="6")
        sheet.append_row(["Tanggal", "Kategori", "Keterangan", "Pemasukan", "Pengeluaran", "Sumber"])
    return sheet

def simpan_transaksi(tanggal, kategori, keterangan, pemasukan, pengeluaran, sumber="Bot"):
    sheet = get_sheet()
    sheet.append_row([tanggal, kategori, keterangan, pemasukan, pengeluaran, sumber])

def ambil_semua_transaksi():
    sheet = get_sheet()
    data = sheet.get_all_records()
    return data

# ── GEMINI AI ────────────────────────────────────────────
genai.configure(api_key=GEMINI_API_KEY)

def parse_transaksi_teks(teks):
    model = genai.GenerativeModel("gemini-1.5-flash")
    prompt = f"""
Kamu adalah asisten pencatat keuangan untuk usaha kopi keliling.
Dari kalimat berikut, ekstrak informasi transaksi keuangan.

Kalimat: "{teks}"

Kembalikan HANYA JSON seperti ini (tanpa markdown, tanpa penjelasan):
{{
  "tipe": "pemasukan" atau "pengeluaran",
  "nominal": angka saja tanpa titik/koma,
  "kategori": salah satu dari [Penjualan, Catering/Event, Lainnya, Bahan Baku, Gas/BBM, Kemasan, Operasional Kendaraan, Gaji Karyawan, Lain-lain],
  "keterangan": deskripsi singkat
}}

Jika kalimat tidak mengandung transaksi keuangan, kembalikan:
{{"error": "bukan transaksi"}}
"""
    response = model.generate_content(prompt)
    try:
        text = response.text.strip()
        text = re.sub(r'```json|```', '', text).strip()
        return json.loads(text)
    except:
        return {"error": "gagal parse"}

def parse_transaksi_foto(image_bytes):
    model = genai.GenerativeModel("gemini-1.5-flash")
    image_parts = [{"mime_type": "image/jpeg", "data": base64.b64encode(image_bytes).decode()}]
    prompt = """
Kamu adalah asisten pencatat keuangan untuk usaha kopi keliling.
Dari gambar struk/nota/catatan ini, ekstrak SEMUA transaksi yang ada.

Kembalikan HANYA JSON array seperti ini (tanpa markdown):
[
  {
    "tipe": "pemasukan" atau "pengeluaran",
    "nominal": angka saja,
    "kategori": salah satu dari [Penjualan, Catering/Event, Lainnya, Bahan Baku, Gas/BBM, Kemasan, Operasional Kendaraan, Gaji Karyawan, Lain-lain],
    "keterangan": deskripsi singkat
  }
]

Jika tidak ada transaksi yang bisa dibaca, kembalikan: []
"""
    response = model.generate_content([prompt] + image_parts)
    try:
        text = response.text.strip()
        text = re.sub(r'```json|```', '', text).strip()
        return json.loads(text)
    except:
        return []

def analisa_ai(data, mode="saran"):
    model = genai.GenerativeModel("gemini-1.5-flash")
    if not data:
        return "Belum ada data transaksi untuk dianalisa."
    
    total_masuk = sum(float(d.get("Pemasukan") or 0) for d in data)
    total_keluar = sum(float(d.get("Pengeluaran") or 0) for d in data)
    saldo = total_masuk - total_keluar

    ringkasan = f"Total pemasukan: Rp{total_masuk:,.0f}, Total pengeluaran: Rp{total_keluar:,.0f}, Saldo: Rp{saldo:,.0f}"
    detail = json.dumps(data[-50:], ensure_ascii=False)

    prompts = {
        "saran": f"""Kamu adalah konsultan keuangan untuk usaha kopi keliling kecil.
Berikan 3-5 saran praktis berdasarkan data keuangan berikut.
{ringkasan}
Detail transaksi: {detail}
Gunakan bahasa Indonesia yang ramah dan mudah dipahami. Tanpa markdown.""",

        "analisa": f"""Kamu adalah analis keuangan untuk usaha kopi keliling.
Analisa pola keuangan dari data berikut dan berikan insight yang berguna.
{ringkasan}
Detail: {detail}
Bahasa Indonesia, tanpa markdown."""
    }

    response = model.generate_content(prompts.get(mode, prompts["saran"]))
    return response.text

# ── LAPORAN & GRAFIK ─────────────────────────────────────
def buat_laporan_bulanan(bulan=None, tahun=None):
    data = ambil_semua_transaksi()
    if not data:
        return "Belum ada data transaksi.", None

    now = datetime.now()
    bulan = bulan or now.month
    tahun = tahun or now.year

    filtered = []
    for d in data:
        try:
            tgl = datetime.strptime(str(d["Tanggal"]), "%d/%m/%Y")
            if tgl.month == bulan and tgl.year == tahun:
                filtered.append(d)
        except:
            pass

    if not filtered:
        return f"Tidak ada data untuk bulan {bulan}/{tahun}.", None

    total_masuk = sum(float(d.get("Pemasukan") or 0) for d in filtered)
    total_keluar = sum(float(d.get("Pengeluaran") or 0) for d in filtered)
    saldo = total_masuk - total_keluar

    # Breakdown kategori pengeluaran
    kat_keluar = {}
    for d in filtered:
        if float(d.get("Pengeluaran") or 0) > 0:
            kat = d.get("Kategori", "Lain-lain")
            kat_keluar[kat] = kat_keluar.get(kat, 0) + float(d["Pengeluaran"])

    nama_bulan = ["", "Januari", "Februari", "Maret", "April", "Mei", "Juni",
                  "Juli", "Agustus", "September", "Oktober", "November", "Desember"]

    teks = f"""📊 *Laporan {nama_bulan[bulan]} {tahun}*

💰 Pemasukan: Rp{total_masuk:,.0f}
💸 Pengeluaran: Rp{total_keluar:,.0f}
💵 Saldo: Rp{saldo:,.0f}

📂 *Breakdown Pengeluaran:*"""

    for kat, jml in sorted(kat_keluar.items(), key=lambda x: -x[1]):
        pct = (jml / total_keluar * 100) if total_keluar > 0 else 0
        teks += f"\n• {kat}: Rp{jml:,.0f} ({pct:.0f}%)"

    teks += f"\n\n📝 Total transaksi: {len(filtered)}"

    # Buat grafik pie
    grafik = None
    if kat_keluar:
        fig, ax = plt.subplots(figsize=(7, 5))
        colors = ['#1D9E75', '#D85A30', '#378ADD', '#BA7517', '#D4537E', '#7F77DD', '#639922']
        wedges, texts, autotexts = ax.pie(
            kat_keluar.values(),
            labels=None,
            autopct='%1.0f%%',
            colors=colors[:len(kat_keluar)],
            startangle=90,
            pctdistance=0.75
        )
        for at in autotexts:
            at.set_fontsize(10)
            at.set_color('white')
            at.set_fontweight('bold')

        legend = ax.legend(
            wedges,
            [f"{k} (Rp{v:,.0f})" for k, v in kat_keluar.items()],
            loc="lower center",
            bbox_to_anchor=(0.5, -0.2),
            fontsize=9,
            ncol=2
        )
        ax.set_title(f"Pengeluaran {nama_bulan[bulan]} {tahun}", fontsize=13, fontweight='bold', pad=15)
        plt.tight_layout()

        buf = io.BytesIO()
        plt.savefig(buf, format='png', dpi=130, bbox_inches='tight')
        buf.seek(0)
        grafik = buf
        plt.close()

    return teks, grafik

def buat_laporan_harian():
    data = ambil_semua_transaksi()
    if not data:
        return "Belum ada data transaksi.", None

    today = datetime.now().strftime("%d/%m/%Y")
    filtered = [d for d in data if str(d.get("Tanggal", "")) == today]

    if not filtered:
        return f"Tidak ada transaksi hari ini ({today}).", None

    total_masuk = sum(float(d.get("Pemasukan") or 0) for d in filtered)
    total_keluar = sum(float(d.get("Pengeluaran") or 0) for d in filtered)
    saldo = total_masuk - total_keluar

    teks = f"""📊 *Laporan Hari Ini ({today})*

💰 Pemasukan: Rp{total_masuk:,.0f}
💸 Pengeluaran: Rp{total_keluar:,.0f}
💵 Saldo: Rp{saldo:,.0f}

📋 *Detail Transaksi:*"""

    for d in filtered:
        icon = "➕" if float(d.get("Pemasukan") or 0) > 0 else "➖"
        nominal = float(d.get("Pemasukan") or 0) or float(d.get("Pengeluaran") or 0)
        teks += f"\n{icon} {d.get('Kategori')} - {d.get('Keterangan')} | Rp{nominal:,.0f}"

    return teks, None

# ── PROSES EXCEL ADMIN ───────────────────────────────────
def proses_excel_admin(file_bytes):
    try:
        df = pd.read_excel(io.BytesIO(file_bytes))
        df.columns = [c.strip().lower() for c in df.columns]

        hasil = []
        for _, row in df.iterrows():
            tanggal = row.get("tanggal", datetime.now().strftime("%d/%m/%Y"))
            try:
                if pd.notna(tanggal):
                    tanggal = pd.to_datetime(tanggal).strftime("%d/%m/%Y")
            except:
                tanggal = datetime.now().strftime("%d/%m/%Y")

            kategori = str(row.get("kategori", "Lain-lain"))
            keterangan = str(row.get("keterangan", "-"))
            pemasukan = float(row.get("pemasukan", 0) or 0)
            pengeluaran = float(row.get("pengeluaran", 0) or 0)

            if pemasukan > 0 or pengeluaran > 0:
                simpan_transaksi(tanggal, kategori, keterangan, pemasukan, pengeluaran, "Admin Excel")
                hasil.append({"tanggal": tanggal, "kategori": kategori, "nominal": pemasukan or pengeluaran})

        return len(hasil), hasil
    except Exception as e:
        logger.error(f"Error proses excel: {e}")
        return 0, []

# ── KEYBOARD ─────────────────────────────────────────────
def main_keyboard():
    keyboard = [
        ["📊 Laporan Hari Ini", "📅 Laporan Bulan Ini"],
        ["💡 Saran AI", "🔍 Analisa Keuangan"],
        ["❓ Bantuan"]
    ]
    return ReplyKeyboardMarkup(keyboard, resize_keyboard=True)

# ── HANDLERS ─────────────────────────────────────────────
async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "👋 Halo! Aku bot pencatat keuangan *Kopi Keliling* kamu.\n\n"
        "Cara pakai:\n"
        "• Ketik transaksi natural: _'jual kopi 150000'_ atau _'beli bahan baku 80000'_\n"
        "• Kirim foto struk/nota → auto catat\n"
        "• Upload file Excel dari admin → auto gabung\n"
        "• Atau gunakan menu di bawah 👇",
        parse_mode="Markdown",
        reply_markup=main_keyboard()
    )

async def handle_text(update: Update, context: ContextTypes.DEFAULT_TYPE):
    teks = update.message.text.strip()

    # Menu buttons
    if teks == "📊 Laporan Hari Ini":
        await update.message.reply_text("⏳ Mengambil data...")
        laporan, _ = buat_laporan_harian()
        await update.message.reply_text(laporan, parse_mode="Markdown")
        return

    if teks == "📅 Laporan Bulan Ini":
        await update.message.reply_text("⏳ Membuat laporan & grafik...")
        laporan, grafik = buat_laporan_bulanan()
        await update.message.reply_text(laporan, parse_mode="Markdown")
        if grafik:
            await update.message.reply_photo(photo=grafik, caption="📈 Grafik pengeluaran bulan ini")
        return

    if teks == "💡 Saran AI":
        await update.message.reply_text("⏳ AI sedang menganalisa...")
        data = ambil_semua_transaksi()
        saran = analisa_ai(data, "saran")
        await update.message.reply_text(f"💡 *Saran AI:*\n\n{saran}", parse_mode="Markdown")
        return

    if teks == "🔍 Analisa Keuangan":
        await update.message.reply_text("⏳ AI sedang menganalisa pola keuangan...")
        data = ambil_semua_transaksi()
        analisa = analisa_ai(data, "analisa")
        await update.message.reply_text(f"🔍 *Analisa Keuangan:*\n\n{analisa}", parse_mode="Markdown")
        return

    if teks == "❓ Bantuan":
        await update.message.reply_text(
            "📖 *Cara Pakai Bot:*\n\n"
            "*Input Teks:*\n"
            "• _'jual kopi 150000'_ → catat pemasukan\n"
            "• _'beli bahan baku 80000'_ → catat pengeluaran\n"
            "• _'bensin 50000'_ → catat pengeluaran\n\n"
            "*Input Foto:*\n"
            "• Kirim foto struk/nota → auto dibaca AI\n\n"
            "*Upload Excel Admin:*\n"
            "• Kirim file .xlsx → auto digabung\n\n"
            "*Laporan:*\n"
            "• Gunakan menu tombol di bawah 👇",
            parse_mode="Markdown"
        )
        return

    # Parse transaksi dari teks
    await update.message.reply_text("⏳ Memproses...")
    hasil = parse_transaksi_teks(teks)

    if "error" in hasil:
        await update.message.reply_text(
            "❓ Aku tidak mengenali transaksi dari pesan itu.\n\n"
            "Coba ketik seperti:\n• _'jual kopi 150000'_\n• _'beli gula 25000'_\n• _'bensin 50000'_",
            parse_mode="Markdown"
        )
        return

    tanggal = datetime.now().strftime("%d/%m/%Y")
    tipe = hasil.get("tipe")
    nominal = float(hasil.get("nominal", 0))
    kategori = hasil.get("kategori", "Lain-lain")
    keterangan = hasil.get("keterangan", "-")

    pemasukan = nominal if tipe == "pemasukan" else 0
    pengeluaran = nominal if tipe == "pengeluaran" else 0

    simpan_transaksi(tanggal, kategori, keterangan, pemasukan, pengeluaran)

    icon = "💰" if tipe == "pemasukan" else "💸"
    await update.message.reply_text(
        f"✅ *Tercatat!*\n\n"
        f"{icon} {tipe.capitalize()}: Rp{nominal:,.0f}\n"
        f"📂 Kategori: {kategori}\n"
        f"📝 {keterangan}\n"
        f"📅 {tanggal}",
        parse_mode="Markdown"
    )

async def handle_photo(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text("📸 Foto diterima! AI sedang membaca struk...")
    photo = update.message.photo[-1]
    file = await context.bot.get_file(photo.file_id)
    file_bytes = await file.download_as_bytearray()

    hasil_list = parse_transaksi_foto(bytes(file_bytes))

    if not hasil_list:
        await update.message.reply_text("❌ Tidak bisa membaca transaksi dari foto ini. Coba foto yang lebih jelas ya.")
        return

    tanggal = datetime.now().strftime("%d/%m/%Y")
    pesan = f"✅ *{len(hasil_list)} transaksi berhasil dicatat dari foto:*\n"

    for h in hasil_list:
        tipe = h.get("tipe")
        nominal = float(h.get("nominal", 0))
        kategori = h.get("kategori", "Lain-lain")
        keterangan = h.get("keterangan", "-")
        pemasukan = nominal if tipe == "pemasukan" else 0
        pengeluaran = nominal if tipe == "pengeluaran" else 0
        simpan_transaksi(tanggal, kategori, keterangan, pemasukan, pengeluaran, "Foto")
        icon = "💰" if tipe == "pemasukan" else "💸"
        pesan += f"\n{icon} {kategori} - {keterangan}: Rp{nominal:,.0f}"

    await update.message.reply_text(pesan, parse_mode="Markdown")

async def handle_document(update: Update, context: ContextTypes.DEFAULT_TYPE):
    doc = update.message.document
    if not doc.file_name.endswith(('.xlsx', '.xls')):
        await update.message.reply_text("❌ Hanya file Excel (.xlsx) yang didukung ya.")
        return

    await update.message.reply_text("📊 File Excel diterima! Sedang memproses data admin...")
    file = await context.bot.get_file(doc.file_id)
    file_bytes = await file.download_as_bytearray()

    jumlah, hasil = proses_excel_admin(bytes(file_bytes))

    if jumlah == 0:
        await update.message.reply_text(
            "❌ Tidak ada data yang berhasil diproses.\n\n"
            "Pastikan format Excel memiliki kolom:\n"
            "• tanggal\n• kategori\n• keterangan\n• pemasukan\n• pengeluaran"
        )
        return

    await update.message.reply_text(
        f"✅ *{jumlah} transaksi dari admin berhasil digabung!*\n\n"
        f"Data sudah masuk ke Google Sheets dan akan muncul di laporan bulan ini.",
        parse_mode="Markdown"
    )

# ── MAIN ─────────────────────────────────────────────────
def main():
    app = Application.builder().token(TELEGRAM_TOKEN).build()
    app.add_handler(CommandHandler("start", start))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_text))
    app.add_handler(MessageHandler(filters.PHOTO, handle_photo))
    app.add_handler(MessageHandler(filters.Document.ALL, handle_document))
    logger.info("Bot started!")
    app.run_polling()

if __name__ == "__main__":
    main()
