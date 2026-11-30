# ANTM Bond & Financial Audit Detection

Prototype aplikasi Streamlit untuk membaca workbook laporan keuangan ANTM, menghitung rasio keuangan, dan menampilkan indikasi risiko awal.

## Menjalankan di komputer lokal

1. Install Python 3.10 atau lebih baru.
2. Buka terminal pada folder project.
3. Buat virtual environment (opsional tetapi disarankan):
   - Windows: `py -m venv .venv`
   - Windows PowerShell: `.venv\\Scripts\\Activate.ps1`
4. Install library: `pip install -r requirements.txt`
5. Jalankan: `streamlit run app.py`
6. Buka alamat lokal yang ditampilkan Streamlit (umumnya http://localhost:8501).

## File data

Letakkan `FinancialStatement-2025-II-ANTM.xlsx` di folder yang sama dengan `app.py`, atau unggah file `.xlsx` melalui sidebar aplikasi.

## Deploy melalui GitHub dan Streamlit Community Cloud

1. Buat repository baru di GitHub.
2. Upload `app.py`, `requirements.txt`, `README.md`, `.gitignore`, dan file Excel jika memang boleh dipublikasikan.
3. Buka Streamlit Community Cloud dan login menggunakan GitHub.
4. Pilih **Create app**, pilih repository, branch, dan file utama `app.py`.
5. Klik **Deploy**. Setelah proses selesai, Streamlit akan memberikan URL aplikasi.

**Keamanan data:** laporan keuangan yang bersifat rahasia jangan diunggah ke repository publik. Gunakan repository private dan pastikan ketentuan akses/privasi sesuai kebutuhan.

## Catatan metodologi

- Nilai kosong (NaN) dipertahankan sebagai tidak tersedia, bukan diubah menjadi nol.
- Aturan deteksi adalah screening sederhana dan perlu divalidasi.
- Aplikasi ini bukan opini audit, penilaian kredit, atau deteksi fraud yang definitif.
- Pemetaan akun harus ditinjau terhadap laporan asli, catatan atas laporan keuangan, periode, dan satuan penyajian.
