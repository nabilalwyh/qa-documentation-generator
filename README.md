# QA Documentation Generator

Streamlit app untuk menghasilkan dokumentasi QA Excel dan Word dari template dan ZIP evidence.

## Struktur repository

```text
QA-Documentation-Generator/
├── app.py
├── requirements.txt
├── README.md
└── .streamlit/
    └── config.toml
```

## Deploy ke Streamlit Community Cloud

1. Buat repository baru di GitHub. Disarankan **Private** jika source code tidak untuk publik.
2. Upload seluruh isi folder project ini ke root repository (bukan folder ZIP-nya).
3. Buka https://share.streamlit.io/ dan sign in menggunakan GitHub.
4. Klik **Create app** → **Yup, I have an app**.
5. Pilih repository, branch `main`, dan Main file path `app.py`.
6. Klik **Deploy** dan tunggu proses build selesai.
7. Atur akses aplikasi pada **App settings → Sharing**. Batasi ke orang yang memang diizinkan.

Streamlit Community Cloud membaca `requirements.txt` untuk memasang dependency. Perubahan yang di-push ke GitHub akan memicu pembaruan aplikasi.

## Menjalankan lokal

```bash
python -m venv .venv
# Windows:
.venv\\Scripts\\activate
# macOS/Linux:
source .venv/bin/activate
pip install -r requirements.txt
streamlit run app.py
```

## Format ZIP evidence

```text
evidence.zip
└── evidence/
    ├── TC-001_Validasi_Login/
    │   ├── evidence_001.png
    │   └── evidence_002.png
    └── TC-002_Validasi_OTP/
        └── evidence_001.png
```

Nama folder harus diawali nomor test case yang cocok dengan kolom `No` di Excel. Urutan gambar mengikuti nama file secara natural. Nama file gambar tidak dicetak ke dokumen.

## Catatan keamanan dan batasan hosting

- Saat aplikasi dijalankan di Streamlit Community Cloud, file Excel, Word, dan ZIP yang di-upload diproses pada environment cloud Streamlit, bukan di laptop pengguna.
- Repository private dan aplikasi private membantu membatasi akses source code/aplikasi, tetapi **bukan** berarti file upload diproses secara lokal.
- Jangan upload dokumen, screenshot, data nasabah, kredensial, atau informasi internal Bank Muamalat ke layanan cloud publik tanpa persetujuan/izin dari pihak perusahaan dan pemeriksaan kebijakan keamanan data.
- Untuk data kerja yang bersifat rahasia, gunakan deployment internal/on-premise atau tetap jalankan aplikasi secara lokal sesuai kebijakan perusahaan.
- Template Excel yang sangat besar dan ZIP evidence berisi banyak gambar dapat membutuhkan RAM dan waktu proses yang besar. Uji dengan salinan/dummy terlebih dahulu.
- File hasil generate disimpan dalam session state aplikasi selama sesi berjalan. Jangan mengandalkan hosting sebagai penyimpanan arsip permanen; download hasilnya setelah selesai.
