# Smart PDF Automation (Office PDF Automation v3.0)

Aplikasi desktop Windows berbasis Python (Tkinter) untuk mengotomatisasi pengolahan, penamaan ulang (auto-rename), pengurutan lembar tanda tangan, penggabungan dokumen PDF (Isi PK + TTD), serta audit kelengkapan berkas **SK & PK** secara real-time berdasarkan data master pegawai.

> **Evolusi dari v2.0 (`PDF Tools Master`) -> v3.0 (`Smart PDF Automation`)**  
> Seluruh alur kerja kini terintegrasi dengan pemantauan folder otomatis (*folder watcher*), OCR bahasa Indonesia, deteksi warna materai, antrean review nama kembar/sulit terbaca, dan sinkronisasi satu arah ke folder distribusi (`Share SK dan PK`).

---

## Fitur Utama

### 1. Monitor Gabung (Dashboard Real-Time)
- Pemantauan otomatis **Folder A** (Kontrak/Isi PK `.docx`/`.pdf`), **Folder B** (Scan Tanda Tangan 3 lembar `.pdf`), dan **Folder C** (Hasil Gabung).
- **Konversi Word -> PDF on-demand** langsung via Microsoft Word COM (tanpa popup terminal dan aman di `.exe` GUI tanpa console), dilengkapi cache PDF.
- **3 Mode Penggabungan:**
  - `[Salinan Bupati] Hanya Lembar Materai Bupati` -> disimpan di `Folder C\Salinan Bupati\[Dinas]\{NIP}.pdf`.
  - `[Arsip BKPSDM] Semua 3 Lembar TTD` -> disimpan di `Folder C\[Dinas]\{NIP}.pdf`.
  - `[Salinan Pegawai] Hanya Lembar Materai Pegawai` -> disimpan di `Folder C\[Dinas]\{NIP}.pdf`.
- **Auto-reorder 3 lembar TTD (`Polos -> Materai Bupati -> Materai Pegawai`)** menggunakan deteksi warna materai merah muda/magenta (`numpy`) tanpa tertipu tinta pulpen biru, dengan ekstraksi gambar cepat via `pypdf`.
- **Validasi konsistensi 3 halaman** untuk menahan file yang halamannya tertukar antar pegawai saat scan.
- **Pencarian & Filter Dashboard:** cari cepat berdasarkan `NIP`, `Nama Pegawai`, atau `Dinas`, serta filter status (`OK Lengkap`, `Menunggu TTD`, `Menunggu Kontrak`, `Error`).
- Pembersihan otomatis file output lama di Folder C bila file TTD ditarik/dihapus dari Folder B.
- **Sortable Table Headers:** seluruh tabel (8 tabel di seluruh aplikasi & dialog) dapat diklik headernya untuk mengurutkan *Ascending (`▲`)* / *Descending (`▼`)* secara cerdas (angka, persentase, ukuran file, dan teks).

### 2. Auto Rename SK
- Memantau folder scan SK secara **rekursif** (folder utama & seluruh subfolder dinas).
- Ekstraksi `NIP` (18 digit) & pencocokan nama ke data master pegawai (`master_pegawai.xlsx`).
- Penamaan otomatis & pengelompokan ke subfolder UNOR/Dinas, plus penandaan otomatis ke Excel master.
- Tombol **Buka Kunci Preview** untuk menghapus *Zone.Identifier* Windows Explorer agar pratinjau PDF dapat langsung dibuka.
- Dilengkapi **Pemeriksa Duplikasi** (duplikat NIP, hash MD5 identik, ukuran file, dan anomali folder).

### 3. Penyatuan SK & PK + Audit Kelengkapan
- Menata dan menyinkronkan berkas ke struktur folder siap-bagikan (mode salin satu arah):
  ```text
  [Folder Target Gabungan]/
  └── [Nama Dinas]/
      ├── SK/
      │   └── SK_[NIP]_[Nama].pdf
      └── PK/
          └── PK_[NIP]_[Nama].pdf
  ```
- **Sinkronisasi Otomatis (`Auto-Share`):** setiap SK yang selesai di-rename dan PK yang selesai digabung otomatis masuk ke folder target gabungan tanpa perlu klik manual (termasuk pembersihan file usang bila sumber ditarik).
- **Sinkronisasi Cerdas:** menimpa salinan lama jika file master lebih baru atau ukurannya berbeda, melewati file yang sama, serta menghapus file yatim di folder gabungan (khusus mode salin).
- **Opsi PK hanya lembar materai pegawai** di folder gabungan (tanpa lembar Bupati/Polos).
- **Audit Kelengkapan otomatis** saat membuka tab, dengan rekap per dinas, daftar pegawai belum lengkap, ekspor laporan Excel, dan tandai ke master pegawai.

### 4. Review (Nama Kembar, Tidak Terbaca & Konflik)
- Banner peringatan kuning + badge angka **`Review (N) ⚠`** untuk file yang:
  - cocok dengan lebih dari 1 NIP (nama kembar),
  - namanya tertutup tanda tangan/materai sehingga tidak terbaca OCR,
  - gagal validasi 3 halaman atau konflik/scan dobel.
- Banner peringatan merah untuk file TTD yang ditahan dengan tombol **Buka Folder TTD**.
- Indikator **`[BELUM]`** (hijau tebal) dan **`[SUDAH ADA TTD]`** (abu-abu) pada setiap kandidat NIP.
- Tombol **`👁 Buka PDF`** dan kotak **`Cari Nama / NIP Lain di Master`** yang selalu aktif sehingga pengguna tidak pernah terkunci pada saran OCR yang keliru.

### 5. Log & Pengaturan
- Log aktivitas real-time tersimpan di `logs/app_YYYYMMDD.log`.
- Pengaturan terpusat untuk seluruh lokasi folder kerja, path `Tesseract-OCR`, `poppler`, bahasa OCR (`ind`), regex NIP/Nama, dan pembuatan template `master_pegawai.xlsx`.

---

## Cara Pakai (Pengguna Windows — Tanpa Install Python)

1. Buka halaman **[Releases](https://github.com/rezaldwntr/Office-PDF-Automation/releases)**.
2. Unduh paket terbaru **`Smart_PDF_Automation-v3.0.0-win64.zip`**.
3. Ekstrak seluruh isi zip ke satu folder lokal (jangan hanya mengambil file `.exe`-nya saja, karena library berada di folder `_internal`).
4. Pastikan **Tesseract-OCR** (dengan data bahasa `ind`), **Poppler**, dan **Microsoft Word** (jika Kontrak Depan berformat `.docx`) sudah tersedia di PC.
5. Jalankan **`Smart_PDF_Automation.exe`**.
6. Pada tab **Pengaturan**, atur lokasi folder kerja, path Tesseract/Poppler, lalu siapkan file `master_pegawai.xlsx` (bisa dibuat dari tombol template di dalam aplikasi).

> **Catatan:** Jika muncul peringatan *"Windows protected your PC"*, klik **More Info** -> **Run Anyway**.

---

## Cara Install & Jalankan dari Source Code (Developer)

### Prasyarat
- Windows 10/11
- Python 3.10+ (rekomendasi Python 3.11–3.14)
- Tesseract-OCR (`ind.traineddata`)
- Poppler for Windows
- Microsoft Word (opsional, untuk konversi `.docx` -> `.pdf` via COM)

### Langkah Instalasi
```bash
git clone https://github.com/rezaldwntr/Office-PDF-Automation.git
cd Office-PDF-Automation
pip install -r requirements.txt
pip install pywin32 numpy
```
> Anda juga dapat menjalankan **`Install_Apps.bat`** untuk menginstal dependency dari `requirements.txt`.

### Konfigurasi Awal
1. Salin `config.example.json` menjadi `config.json`, lalu sesuaikan path folder kerja, `tesseract_path`, dan `poppler_path` (atau atur langsung dari tab **Pengaturan** di GUI).
2. Letakkan file **`master_pegawai.xlsx`** Anda di folder root proyek (file ini diabaikan oleh `.gitignore` demi keamanan data pribadi/PII).

### Menjalankan Aplikasi
```bash
python main_app.py
```
atau klik ganda **`Run_App.bat`**.

### Build Ulang Executable (`.exe`)
```bash
python -m pip install pyinstaller
python -m PyInstaller Smart_PDF_Automation.spec --noconfirm --clean
```
Hasil build akan tersedia di `dist/Smart_PDF_Automation/Smart_PDF_Automation.exe` beserta folder `_internal/`.

---

## Privasi & Keamanan Data (`.gitignore`)

Repository ini **tidak menyimpan** data pegawai maupun binary pihak ketiga. File/folder berikut sengaja dikecualikan melalui `.gitignore`:
- `Tesseract-OCR/`, `poppler/`, `poppler-*/` (binary eksternal)
- `master_pegawai*.xlsx`, `laporan_*.xlsx`, `*.xlsx`, `*.xls` (data pribadi/PII pegawai)
- `config.json`, `*.lnk` (konfigurasi & shortcut path lokal)
- `logs/`, `log_*.txt`, `*.log`, `temp/`, `*.tmp`, `*.reorder.tmp`
- `build/`, `dist/`, `__pycache__/`, `.venv/`, `venv/`, `.codegraph/`

---

## Author
**Husna Rezal Dewantara** (`@rezaldwntr`)  
GitHub: [https://github.com/rezaldwntr/Office-PDF-Automation](https://github.com/rezaldwntr/Office-PDF-Automation)
