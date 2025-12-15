# 💡 Form Ide Kaizen - Sistem Manajemen Continuous Improvement

<div align="center">

![Kaizen Logo](https://img.shields.io/badge/Kaizen-Continuous%20Improvement-blue?style=for-the-badge)
![Python](https://img.shields.io/badge/Python-3.8+-green?style=for-the-badge&logo=python)
![Streamlit](https://img.shields.io/badge/Streamlit-1.29.0-red?style=for-the-badge&logo=streamlit)
![License](https://img.shields.io/badge/License-MIT-yellow?style=for-the-badge)

**Sistem manajemen ide kaizen yang modern, efisien, dan mudah digunakan untuk mendukung budaya continuous improvement di organisasi Anda.**

[Features](#-fitur-utama) • [Installation](#-instalasi) • [Usage](#-cara-penggunaan) • [Documentation](#-dokumentasi) • [Contributing](#-kontribusi)

</div>

---

## 📋 Deskripsi

**Form Ide Kaizen** adalah aplikasi berbasis web yang dibangun dengan Streamlit untuk mengelola seluruh proses pengajuan, penilaian, dan persetujuan ide-ide perbaikan berkelanjutan (Kaizen) dalam organisasi. Aplikasi ini menyediakan antarmuka yang intuitif dan workflow yang terstruktur untuk memastikan setiap ide mendapat evaluasi yang tepat.

### 🎯 Tujuan Aplikasi

- **Digitalisasi Proses**: Mengubah proses manual pengajuan kaizen menjadi digital
- **Transparansi**: Memberikan visibilitas penuh terhadap status setiap ide
- **Standardisasi**: Menerapkan kriteria penilaian yang konsisten
- **Efisiensi**: Mempercepat proses review dan approval
- **Analytics**: Menyediakan dashboard untuk monitoring dan analisis

---

## ✨ Fitur Utama

### 📝 Form Pengajuan
- **Input Manual**: Form interaktif dengan validasi otomatis
- **Upload Excel**: Import data langsung dari template Excel
- **Auto-fill Data**: Otomatis mengisi data pengusul berdasarkan No. Registrasi
- **Attachment Support**: Upload gambar/foto pendukung ide
- **Duplicate Check**: Pencegahan duplikasi berdasarkan nama & judul

### 📊 Dashboard Monitoring
- **KPI Cards**: Visualisasi statistik utama secara real-time
- **Charts & Graphs**: Trend pengajuan, distribusi klasifikasi, dan performa departemen
- **Top Contributors**: Tracking pengusul paling aktif
- **Level Distribution**: Analisis distribusi level kaizen
- **Monthly Analytics**: Laporan bulanan yang komprehensif

### 👥 Multi-Role System

#### 🔧 TC (Technical Committee)
- Penilaian ide berdasarkan 4 kriteria standar
- Scoring system (0-100 poin)
- Klasifikasi level otomatis (Level 1, Level 2, Motivasi)
- Batch approval bulanan
- Comment & feedback

#### 📋 QA (Quality Assurance - Kadiv)
- Review ide yang sudah dinilai TC
- Additional comments
- Secondary approval
- Batch validation

#### 👔 Presdir (Presiden Direktur)
- Final review & approval
- Strategic comments
- Complete batch approval
- Decision authority

### 📈 Sistem Penilaian

Aplikasi menggunakan **Standar Evaluasi 4 Kriteria**:

1. **Keaslian Ide** (max 35 poin)
   - Asli & belum diterapkan: 35 poin
   - Modifikasi ide existing: 20 poin
   - Meniru ide reaktif: 5 poin
   - Tidak rasional: 0 poin

2. **Realisasi Keuntungan** (max 15 poin)
   - Segera direalisasikan: 15 poin
   - Sebagian dapat dijalankan: 10 poin
   - Kemungkinan bisa dilaksanakan: 5 poin

3. **Implementasi** (max 15 poin)
   - Semua departemen: 15 poin
   - Beberapa departemen: 10 poin
   - Lokasi kerja sendiri: 5 poin

4. **Estimasi Keuntungan/Bulan** (max 35 poin)
   - ≥ Rp 5.000.000: 35 poin
   - < Rp 5.000.000: 15 poin
   - Tidak dapat dimasukkan: 0 poin

**Klasifikasi Level:**
- 🏆 **Level 1**: Skor ≥ 80 (Excellent)
- ⭐ **Level 2**: Skor 50-79 (Good)
- 💡 **Motivasi**: Skor < 50 (Need Improvement)

### 📁 Manajemen Data
- **List & Filter**: Pencarian dan filter multi-kriteria
- **Export to Excel**: Generate laporan Excel otomatis
- **Bulk Download**: Download multiple files as ZIP
- **Bulk Delete**: Hapus multiple records
- **Image Gallery**: Preview lampiran gambar

---

## 🚀 Instalasi

### Prerequisites

Pastikan Anda sudah menginstall:
- Python 3.8 atau lebih tinggi
- pip (Python package manager)

### Step-by-Step Installation

1. **Clone Repository**
   ```bash
   git clone https://github.com/PrimeFox59/Project-Mido.git
   cd "Project Ide Kaizen"
   ```

2. **Buat Virtual Environment** (Opsional tapi disarankan)
   ```bash
   python -m venv venv
   
   # Windows
   .\venv\Scripts\activate
   
   # Linux/Mac
   source venv/bin/activate
   ```

3. **Install Dependencies**
   ```bash
   pip install -r requirements.txt
   ```

4. **Siapkan Template Excel**
   
   Pastikan file `FORM IDE KAIZEN.xlsx` berada di direktori yang sama dengan `app.py`. File ini adalah template untuk generate laporan Excel.

5. **Jalankan Aplikasi**
   ```bash
   streamlit run app.py
   ```

6. **Akses Aplikasi**
   
   Buka browser dan akses: `http://localhost:8501`

---

## 📖 Cara Penggunaan

### Untuk User Umum (Tanpa Login)

#### 1️⃣ Mengajukan Ide Kaizen

**Opsi A: Input Manual**
1. Buka tab "📝 Form Pengajuan"
2. Pilih subtab "✍️ Input Manual"
3. (Opsional) Gunakan fitur "🔍 Cek Data Pengusul" untuk auto-fill data
4. Isi semua field yang tersedia:
   - Tanggal Pengajuan
   - Status Ide Kaizen
   - Lokasi Kerja
   - Judul Kaizen
   - Klasifikasi (bisa multiple)
   - Data Pengusul 1 & 2
   - Latar Belakang & Tujuan
   - Kondisi Saat Ini
   - Ide Kaizen yang Akan Dilaksanakan
   - Estimasi Biaya & Keuntungan
5. Upload gambar pendukung (jika ada)
6. Klik "Simpan Ide ke Database"
7. Download file Excel yang dihasilkan
8. Print dan minta tanda tangan atasan

**Opsi B: Upload Excel**
1. Buka tab "📝 Form Pengajuan"
2. Pilih subtab "📤 Upload Excel"
3. Download template jika belum punya
4. Isi template Excel
5. Upload file yang sudah diisi
6. Review data yang terdeteksi
7. Confirm untuk menyimpan

#### 2️⃣ Melihat List Ide

1. Buka tab "📋 List Ide Kaizen Masuk"
2. Gunakan search box untuk mencari ide tertentu
3. Filter berdasarkan bulan jika diperlukan
4. Lihat statistik singkat di bagian atas

#### 3️⃣ Membaca Panduan

Buka tab "📖 Panduan Pengguna" untuk tutorial lengkap

### Untuk User dengan Akses Login

#### Login ke Sistem

1. Klik "🔐 Login" di sidebar
2. Masukkan username dan password
3. Sistem akan mengarahkan ke dashboard sesuai role

**Default Accounts:**
- **TC**: Username: `TC`, Password: `tece`
- **QA**: Username: `QA`, Password: `qa123`
- **PRESDIR**: Username: `PRESDIR`, Password: `presdir123`

⚠️ **Security Note**: Ganti password default setelah login pertama kali!

#### Dashboard Analytics

Setelah login, Anda akan melihat dashboard dengan:
- **KPI Metrics**: Total ide, rata-rata skor, distribusi level
- **Top Contributors**: Pengusul teraktif & highest scorer
- **Trend Charts**: Pengajuan per bulan, klasifikasi, departemen
- **Top 10 Ideas**: Ide dengan skor tertinggi
- **Level Distribution**: Pie chart & bar chart

#### Review & Penilaian (TC)

1. Pilih bulan review dari dropdown
2. Pilih ide dari tabel untuk direview
3. Baca detail ide dengan seksama
4. Berikan skor untuk 4 kriteria:
   - Keaslian Ide
   - Realisasi Keuntungan
   - Implementasi
   - Estimasi Keuntungan
5. Total skor dan level akan dihitung otomatis
6. Tambahkan komentar (opsional)
7. Klik "💾 Simpan Penilaian"
8. Setelah semua ide dinilai, klik "✅ Approve Batch Bulan Ini"

#### Review QA & Presdir

1. Sistem akan menampilkan batch yang sudah di-approve sebelumnya
2. Pilih batch yang ingin direview
3. Pilih ide untuk dilihat detail & skor TC
4. Tambahkan komentar tambahan
5. Klik "💾 Simpan Komentar"
6. Approve batch setelah semua direview

---

## 🗂️ Struktur Project

```
Project Ide Kaizen/
│
├── app.py                          # Main application file
├── requirements.txt                # Python dependencies
├── README.md                       # Documentation
├── LICENSE                         # MIT License
├── FORM IDE KAIZEN.xlsx           # Excel template
│
├── kaizen_db.sqlite               # SQLite database (auto-generated)
│
├── kaizen_images/                 # Uploaded images directory (auto-generated)
│   └── *.jpg, *.png, etc.
│
├── excel_kaizen/                  # Generated Excel files (auto-generated)
│   └── *.xlsx
│
└── uploads/                       # Temporary uploads (if any)
```

---

## 🗄️ Database Schema

### Table: `kaizen_ideas`
Menyimpan semua data ide kaizen yang diajukan.

| Column | Type | Description |
|--------|------|-------------|
| id | INTEGER | Primary key, auto-increment |
| submission_date | TEXT | Tanggal pengajuan |
| status | TEXT | Status ide (Ide/On Progress/Sudah Dijalankan) |
| work_location | TEXT | Lokasi kerja |
| title | TEXT | Judul ide |
| classification | TEXT | Klasifikasi (Safety, Quality, etc.) |
| proposer1_name | TEXT | Nama pengusul 1 |
| proposer2_name | TEXT | Nama pengusul 2 |
| proposer1_position | TEXT | Jabatan pengusul 1 |
| proposer2_position | TEXT | Jabatan pengusul 2 |
| proposer1_reg_no | TEXT | No. Registrasi pengusul 1 |
| proposer2_reg_no | TEXT | No. Registrasi pengusul 2 |
| proposer1_dept | TEXT | Departemen pengusul 1 |
| proposer2_dept | TEXT | Departemen pengusul 2 |
| background | TEXT | Latar belakang & tujuan |
| current_condition | TEXT | Kondisi saat ini |
| kaizen_idea | TEXT | Ide kaizen yang akan dilaksanakan |
| estimated_cost | TEXT | Estimasi biaya |
| estimated_benefit | TEXT | Estimasi keuntungan |
| image_paths | TEXT | Path gambar (comma-separated) |
| excel_path | TEXT | Path file Excel |
| tc_score_originality | INTEGER | Skor keaslian (TC) |
| tc_score_realization | INTEGER | Skor realisasi (TC) |
| tc_score_implementation | INTEGER | Skor implementasi (TC) |
| tc_score_benefit | INTEGER | Skor keuntungan (TC) |
| tc_total_score | INTEGER | Total skor (TC) |
| tc_level | TEXT | Level (Level 1/Level 2/Motivasi) |
| tc_comment | TEXT | Komentar TC |
| tc_reviewed_date | TEXT | Tanggal review TC |
| qa_comment | TEXT | Komentar QA |
| qa_reviewed_date | TEXT | Tanggal review QA |
| presdir_comment | TEXT | Komentar Presdir |
| presdir_reviewed_date | TEXT | Tanggal review Presdir |

### Table: `users`
Menyimpan data user dan credentials.

| Column | Type | Description |
|--------|------|-------------|
| username | TEXT | Primary key, username |
| password | TEXT | Password (plain text - untuk production gunakan hashing!) |
| role | TEXT | Role user (TC/QA/PRESDIR) |

### Table: `monthly_approvals`
Tracking approval batch bulanan.

| Column | Type | Description |
|--------|------|-------------|
| id | INTEGER | Primary key, auto-increment |
| month | TEXT | Month identifier (YYYY-MM) |
| tc_approved | BOOLEAN | Status approval TC |
| tc_approved_date | TEXT | Tanggal approval TC |
| qa_approved | BOOLEAN | Status approval QA |
| qa_approved_date | TEXT | Tanggal approval QA |
| presdir_approved | BOOLEAN | Status approval Presdir |
| presdir_approved_date | TEXT | Tanggal approval Presdir |

---

## 🎨 Teknologi yang Digunakan

- **[Streamlit](https://streamlit.io/)**: Framework web app untuk Python
- **[Pandas](https://pandas.pydata.org/)**: Data manipulation & analysis
- **[Openpyxl](https://openpyxl.readthedocs.io/)**: Excel file processing
- **[SQLite](https://www.sqlite.org/)**: Embedded database
- **[Pillow](https://pillow.readthedocs.io/)**: Image processing
- **[Altair](https://altair-viz.github.io/)**: Declarative visualization

---

## 🔧 Konfigurasi

### Custom Styling

Aplikasi menggunakan custom CSS untuk UI yang modern. Anda dapat memodifikasi styling di bagian `st.markdown()` dengan tag `<style>` di dalam `app.py`.

### Database Migration

Database akan otomatis dimigrate jika ada perubahan schema saat aplikasi dijalankan. Fungsi `init_db()` menangani:
- Pembuatan tabel jika belum ada
- Penambahan kolom baru jika diperlukan
- Migrasi data numerik
- Setup default users

### File Storage

- **Images**: Disimpan di folder `kaizen_images/`
- **Excel**: Disimpan di folder `excel_kaizen/`
- **Naming**: Menggunakan format `{nama}_{noreg}_{judul}.xlsx`

---

## 🛡️ Security Considerations

⚠️ **Important Security Notes:**

1. **Password Storage**: Saat ini password disimpan dalam plain text. Untuk production environment, **WAJIB** menggunakan password hashing (bcrypt, argon2, dll)

2. **Default Credentials**: Segera ganti password default setelah deployment

3. **File Upload**: Validasi file upload untuk mencegah malicious files

4. **SQL Injection**: Saat ini menggunakan parameterized queries, tapi tetap lakukan review berkala

5. **Access Control**: Implementasikan session timeout untuk keamanan tambahan

---

## 🐛 Troubleshooting

### Masalah Umum

**1. Error: "File template 'FORM IDE KAIZEN.xlsx' tidak ditemukan"**
- **Solusi**: Pastikan file template Excel ada di direktori yang sama dengan app.py

**2. Error: "File Excel sedang dibuka di program lain"**
- **Solusi**: Tutup file Excel tersebut sebelum generate/update

**3. Database initialization failed**
- **Solusi**: Hapus file `kaizen_db.sqlite` dan restart aplikasi

**4. Upload gambar gagal**
- **Solusi**: Cek permissions folder `kaizen_images/` dan pastikan format file didukung (jpg, png, jpeg)

**5. Chart tidak muncul**
- **Solusi**: Update library Altair: `pip install --upgrade altair`

---

## 🤝 Kontribusi

Kontribusi sangat diterima! Berikut cara berkontribusi:

1. **Fork** repository ini
2. **Create** branch baru (`git checkout -b feature/AmazingFeature`)
3. **Commit** changes (`git commit -m 'Add some AmazingFeature'`)
4. **Push** ke branch (`git push origin feature/AmazingFeature`)
5. **Open** Pull Request

### Development Guidelines

- Gunakan naming convention yang konsisten
- Tambahkan docstrings untuk fungsi baru
- Test fitur sebelum submit PR
- Update README jika menambah fitur baru

---

## 📝 Changelog

### Version 1.0.0 (Current)
- ✅ Form pengajuan ide (manual & upload Excel)
- ✅ Multi-role authentication system
- ✅ Dashboard analytics & monitoring
- ✅ TC review & scoring system
- ✅ QA & Presdir review workflow
- ✅ Batch approval system
- ✅ Export to Excel & ZIP
- ✅ Image attachment support
- ✅ Auto-fill user data
- ✅ Duplicate prevention
- ✅ Responsive UI design

---

## 📞 Support & Contact

**Developer**: Galih Primananda

- 📷 **Instagram**: [@glh_prima](https://instagram.com/glh_prima/)
- 💼 **LinkedIn**: [galihprime](https://linkedin.com/in/galihprime/)
- 🐙 **GitHub**: [PrimeFox59](https://github.com/PrimeFox59)
- 📁 **Portfolio**: [Google Drive](https://drive.google.com/drive/folders/11ov7TpvOZ3m7k5GLRAbE2WZFbGVK2t7i?usp=sharing)
- 💬 **Services**: [Fastwork](https://fastwork.id/user/glh_prima)

---

## 📄 License

This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.

```
MIT License

Copyright (c) 2024 Galih Primananda

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT.
```

---

## 🙏 Acknowledgments

- Terima kasih kepada tim Streamlit untuk framework yang luar biasa
- Komunitas open-source Python yang selalu supportive
- Semua kontributor yang telah membantu pengembangan aplikasi ini

---

<div align="center">

**⭐ Jika aplikasi ini bermanfaat, jangan lupa berikan star di repository ini! ⭐**

Made with ❤️ by [Galih Primananda](https://github.com/PrimeFox59)

</div>
