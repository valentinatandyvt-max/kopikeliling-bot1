# Bot Keuangan Kopi Keliling 🍵

Bot Telegram untuk pencatatan keuangan usaha kopi keliling secara otomatis.

## Fitur
- Input transaksi via teks natural
- Input via foto struk/nota (OCR AI)
- Upload Excel dari admin
- Laporan harian & bulanan
- Grafik pengeluaran
- Analisa & saran dari AI

## Environment Variables (isi di Railway)

| Variable | Keterangan |
|---|---|
| TELEGRAM_TOKEN | Token dari @BotFather |
| GEMINI_API_KEY | API key dari Google AI Studio |
| SHEETS_ID | ID Google Sheets |
| SERVICE_ACCOUNT_JSON | Isi file JSON service account (copy semua isinya) |

## Format Excel Admin

File Excel yang dikirim admin harus memiliki kolom:
- tanggal (format: DD/MM/YYYY)
- kategori
- keterangan
- pemasukan (angka)
- pengeluaran (angka)

## Cara Deploy ke Railway
1. Upload semua file ini ke GitHub
2. Connect repo ke Railway
3. Isi semua environment variables
4. Deploy!
