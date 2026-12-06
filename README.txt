AUTO FEEDBACK PIPP RS — versi awal

Persyaratan:
- Python 3.10 atau lebih baru
- Koneksi internet saat instalasi dependensi (untuk mengunduh paket)

Cara menjalankan di Windows:
1. Ekstrak folder proyek.
2. Buka Command Prompt di folder proyek.
3. Jalankan: py -m venv .venv
4. Jalankan: .venv\Scripts\activate
5. Jalankan: pip install -r requirements.txt
6. Jalankan: streamlit run app.py
7. Browser akan membuka aplikasi lokal.

Alur:
- Pilih bulan/tahun dan lengkapi metadata surat di sidebar.
- Upload Excel Capaian Feedback dan Excel BBL.
- Periksa preview, narasi, dan tabel koreksi.
- Klik Generate dokumen Word lalu download.

Catatan penting versi awal:
- Pengelompokan BBL masih memakai pencocokan nama FKRTL/kode PPK secara heuristik. Periksa tabel 7 sebelum ekspor.
- Dokumen Word dibuat ulang dengan susunan 12 indikator dan tabel, belum menyalin persis kop surat, QR/tanda tangan elektronik, footer, dan seluruh format visual template contoh.
- Penetapan daftar FKRTL dan nilai khusus (N/A, Non Ranap, Non Operatif, Non Persalinan) perlu diverifikasi sebelum surat resmi diterbitkan.
- File Excel dan Word diproses di komputer tempat aplikasi dijalankan; jangan gunakan data identitas bayi untuk dibagikan ke pihak yang tidak berwenang.
