# Cloud & Local Agent Rules — Otomatisasi (Office-PDF-Automation)

## Pre-Commit Quality & Security Checklist
- **`open-code-review`**: Periksa `git diff` baris demi baris, pastikan penanganan `None`/edge-case file kosong, tutup file handle/resource dengan `with`, dan verifikasi sintaks/test (`python3 -m py_compile` / `pytest`) sebelum commit.
- **`security-audit`**: Sanitasi nama file & path (anti path traversal), sanitasi XML/OpenXML untuk dokumen Office, dan pastikan tidak ada hardcoded secret/kredensial di `git diff`.

## CodeGraph (CLI / MCP)
- Gunakan `codegraph_explore` (MCP) atau `codegraph explore "<simbol/pertanyaan>"` lewat terminal sebelum `grep` manual. Jalankan `codegraph init` jika `.codegraph/` belum ada.

## Pelaporan Progres ke Project Hub (Sync Inbox)
Setiap selesai implementasi fitur, perbaikan bug, atau push commit:
- **Lokal (Windows):** jalankan:
  `powershell -ExecutionPolicy Bypass -File "C:\Users\ACER\Documents\Credentials\sync-inbox.ps1" -Proyek "Otomatisasi" -Tugas "<Judul Tugas>" -Status "Selesai" -Ringkasan "<Hash commit & ringkasan hasil>"`
- **Cloud Remote Agent (Linux):** jika `$SYNC_INBOX_URL` dan `$SYNC_INBOX_TOKEN` tersedia, kirim HTTP POST JSON (`token`, `proyek`, `tugas`, `status`, `ringkasan`) ke `$SYNC_INBOX_URL` menggunakan `curl -sSL` **tanpa `-X POST`** (flag `-d` otomatis mengirim POST lalu mengikuti redirect 302 Google Apps Script dengan GET):
  ```bash
  curl -sSL "$SYNC_INBOX_URL" \
    -H "Content-Type: application/json" \
    -d "$(python3 -c 'import json,os,sys; print(json.dumps({"token":os.environ["SYNC_INBOX_TOKEN"],"proyek":"Otomatisasi","tugas":sys.argv[1],"status":sys.argv[2],"ringkasan":sys.argv[3]}))' "<Judul Tugas>" "Selesai" "<Hash commit & ringkasan hasil>")"
  ```
- Jika gagal/offline, catat cadangan ke `G:\My Drive\Dev APPS\SYNC_LOG.md` (Windows) atau `SYNC_LOG.md` Google Drive (File ID: `1Fp6p35oWbqJhixWT7GtqBOTVUn2ZNM45`) via `gdrive` CLI (Linux Cloud).

## Gaya Komunikasi (Caveman Terse)
- Jawab langsung pada inti, padat, tanpa basa-basi. Pertahankan 100% fakta teknis, path, perintah, angka, dan pesan error secara verbatim.

## Aturan Penulisan Deskripsi GitHub PR
- Pembaca utama PR adalah CEO (non-programmer). Tulis bagian "Ringkasan" dalam bahasa Indonesia sehari-hari yang mudah dipahami: fokus pada fitur apa yang selesai, cara pakainya, pengaman/risiko yang dicegah, dan hasil tes.
- Hindari jargon teknis di ringkasan utama. Jargon teknis dan detail kode cukup disimpan di `HANDOFF_SPEC.md` atau disembunyikan di dalam blok `<details><summary>Detail Teknis (Programmer)</summary>...</details>`.
