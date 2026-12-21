import os
import sys
import re
import time
import shutil
import hashlib
import logging
import threading
from pathlib import Path
from datetime import datetime
from collections import defaultdict
from typing import Optional, List, Dict, Callable, Any

import pandas as pd
from pypdf import PdfWriter, PdfReader

logger = logging.getLogger(__name__)


class ProcessResult:
    def __init__(self, success: bool, message: str, nip: str = None, dinas: str = None):
        self.success = success
        self.message = message
        self.nip = nip
        self.dinas = dinas

    def __repr__(self):
        return f"ProcessResult(ok={self.success}, nip={self.nip}, msg={self.message})"


class PDFProcessor:

    IGNORE_PREFIXES = ('~$', '.', 'desktop', 'thumbs')
    IGNORE_SUFFIXES = ('.tmp', '.gdoc', '.gsheet', '.gdraw', '.ini', '.db', '.lnk')
    SUPPORTED_A = ('.pdf', '.docx', '.doc')
    SUPPORTED_B = ('.pdf',)

    def __init__(self, config: dict):
        self.config = config
        self._lock = threading.Lock()

        base = os.path.dirname(os.path.abspath(__file__))
        if getattr(sys, 'frozen', False):
            exe_dir = os.path.dirname(sys.executable)
            parent_dir = os.path.dirname(os.path.dirname(exe_dir))
            if os.path.exists(os.path.join(parent_dir, 'config.json')):
                base = parent_dir
            else:
                base = exe_dir
        temp_dir = config.get('temp_dir') or os.path.join(base, 'temp')
        self.temp_dir = Path(temp_dir)
        self.temp_dir.mkdir(parents=True, exist_ok=True)

        logs_dir = os.path.join(base, 'logs')
        os.makedirs(logs_dir, exist_ok=True)

        tess = config.get('tesseract_path', '').strip()
        if tess and os.path.isfile(tess):
            import pytesseract
            pytesseract.pytesseract.tesseract_cmd = tess

        self.poppler_path = config.get('poppler_path', '').strip() or None
        self.ocr_lang = config.get('ocr_lang', 'ind')
        self.regex_nip = config.get('regex_nip', r'NIP[\s.:]*([0-9]{18})')
        self.regex_nama = config.get('regex_nama', r"Nama[\s.:]*([A-Za-z\s.,\']+)")
        self.blacklist = [
            'SAHRUJANI', 'BUPATI', 'WAKIL BUPATI', 'KEPALA', 'GUBERNUR',
            'WALIKOTA', 'SEKRETARIS DAERAH', 'SEKDA', 'PEMERINTAH',
            'PEJABAT', 'PEMBINA', 'PIHAK PERTAMA', 'PIHAK KESATU', 'PIHAK I'
        ]

        master_file = config.get('master_file') or os.path.join(base, 'master_pegawai.xlsx')
        self.master_path = master_file
        self.master_df = None
        self.review_queue: List[dict] = []
        self._active_sk_tasks = set()
        self._sk_lock = threading.Lock()
        self._active_b_tasks = set()
        self._b_lock = threading.Lock()
        self._b_processed_sig = {}
        self._word_lock = threading.Lock()
        self._merge_lock = threading.Lock()
        self._master_lock = threading.Lock()
        self._pending_marks = set()

        self.on_log: Optional[Callable] = None
        self.on_status_update: Optional[Callable] = None
        self.on_review_needed: Optional[Callable] = None
        self.on_ttd_alert: Optional[Callable] = None

        self._load_master()

    def _load_master(self):
        if not os.path.exists(self.master_path):
            return
        try:
            df = pd.read_excel(self.master_path, dtype=str)
            col_map = {c: str(c).strip() for c in df.columns}
            df.rename(columns=col_map, inplace=True)

            nip_col = next((c for c in df.columns if 'NIP' in c.upper()), None)
            nama_col = next((c for c in df.columns if c.upper() in ('NAMA LENGKAP', 'NAMA', 'NAMA_LENGKAP', 'NAMA PEGAWAI')), None)
            if not nama_col:
                nama_col = next((c for c in df.columns if 'NAMA' in c.upper() and 'JABATAN' not in c.upper()), None)

            induk_col = next((c for c in df.columns if any(k in c.upper() for k in ('UNOR INDUK', 'UNOR_INDUK', 'INDUK', 'OPD INDUK', 'SKPD INDUK'))), None)
            dinas_col = next((c for c in df.columns if any(k in c.upper() for k in ('DINAS', 'UNOR NAMA', 'UNOR', 'UNIT', 'SKPD', 'OPD')) and c != induk_col), None)
            alias_col = next((c for c in df.columns if any(k in c.upper() for k in ('ALIAS', 'TTD'))), None)

            if not nip_col or not nama_col:
                self.log(f"Kolom wajib (NIP/Nama) tidak ditemukan di master pegawai. Kolom yang ada: {list(df.columns)}", 'error')
                return

            def _clean_induk(val):
                if not val or pd.isna(val) or str(val).lower() == 'nan':
                    return ''
                s = str(val).strip()
                if ' - ' in s:
                    parts = [p.strip() for p in s.split(' - ') if p.strip()]
                    if len(parts) >= 2 and 'PEMERINTAH' in parts[-1].upper():
                        return parts[-2]
                    return parts[-1]
                return s

            standard_df = pd.DataFrame()
            standard_df['NIP'] = df[nip_col].astype(str).str.strip().str.replace(r'\.0$', '', regex=True)
            standard_df['Nama Lengkap'] = df[nama_col].astype(str).str.strip().str.upper()
            standard_df['Dinas'] = df[dinas_col].astype(str).str.strip() if dinas_col else ''
            standard_df['Alias'] = df[alias_col].astype(str).str.strip().str.upper() if alias_col else standard_df['Nama Lengkap']

            if induk_col:
                standard_df['UNOR Induk'] = df[induk_col].astype(str).str.strip().replace('nan', '').replace('None', '')
                mask_empty = (standard_df['UNOR Induk'].isna()) | (standard_df['UNOR Induk'] == '') | (standard_df['UNOR Induk'].str.upper() == 'NAN')
                standard_df.loc[mask_empty, 'UNOR Induk'] = standard_df.loc[mask_empty, 'Dinas'].apply(_clean_induk)
            else:
                standard_df['UNOR Induk'] = standard_df['Dinas'].apply(_clean_induk)

            standard_df['UNOR Induk'] = [
                self._resolve_folder_unor(i, d)
                for i, d in zip(standard_df['UNOR Induk'], standard_df['Dinas'])
            ]

            self.master_df = standard_df
            self.log(f"Master pegawai dimuat: {len(standard_df)} data")
        except Exception as e:
            self.log(f"Gagal load master: {e}", 'error')

    RS_FOLDER = 'RUMAH SAKIT UMUM DAERAH PAMBALAH BATUNG'
    KEC_KEL_FOLDER = 'KECAMATAN DAN KELURAHAN'
    DINKES_FOLDER = 'DINAS KESEHATAN'
    DISPERINDAG_FOLDER = 'DINAS KOPERASI, USAHA KECIL MENENGAH, PERINDUSTRIAN DAN PERDAGANGAN'

    def _resolve_folder_unor(self, induk, sub) -> str:
        """Aturan nama subfolder berdasarkan kata kunci pada unit kerja.
        Prioritas: Rumah Sakit > Puskesmas > Pengelolaan Pasar > Kecamatan/Kelurahan > UNOR Induk asli.
        """
        induk = '' if induk is None or str(induk).lower() == 'nan' else str(induk).strip()
        sub = '' if sub is None or str(sub).lower() == 'nan' else str(sub).strip()
        text = f"{sub} {induk}".upper()
        if 'RUMAH SAKIT' in text:
            return self.RS_FOLDER
        if 'PUSKESMAS' in text:
            return self.DINKES_FOLDER
        if 'PENGELOLAAN PASAR' in text or 'PASAR WILAYAH' in text:
            return self.DISPERINDAG_FOLDER
        if 'KECAMATAN' in text or 'KELURAHAN' in text:
            return self.KEC_KEL_FOLDER
        return induk

    def reload_master(self):
        self._load_master()

    def log(self, msg: str, level: str = 'info'):
        ts = datetime.now().strftime('%H:%M:%S')
        full = f"[{ts}] {msg}"
        getattr(logger, level if level in ('info', 'warning', 'error', 'debug') else 'info')(msg)
        if getattr(self, 'on_log', None):
            self.on_log(msg, level)

    def is_temp_file(self, path: str) -> bool:
        name = os.path.basename(path).lower()
        return (
            any(name.startswith(p) for p in self.IGNORE_PREFIXES) or
            any(name.endswith(s) for s in self.IGNORE_SUFFIXES)
        )

    def is_file_ready(self, path: str, retries: int = 3, delay: float = 1.0) -> bool:
        for _ in range(retries):
            try:
                s1 = os.path.getsize(path)
                time.sleep(delay)
                s2 = os.path.getsize(path)
                if s1 != s2:
                    continue
                with open(path, 'rb') as f:
                    f.read(1)
                return True
            except (OSError, IOError):
                time.sleep(delay)
        return False

    def convert_word_to_pdf(self, docx_path: str) -> Optional[str]:
        stem = Path(docx_path).stem
        output = os.path.abspath(str(self.temp_dir / f"{stem}_{int(time.time())}_{threading.get_ident()}.pdf"))
        abs_docx = os.path.abspath(docx_path)
        self.log(f"Konversi Word -> PDF: {os.path.basename(docx_path)}")
        with self._word_lock:
            # Jalur utama: Word COM langsung (aman di .exe tanpa console, bebas error tqdm/NoneType)
            try:
                import pythoncom
                import win32com.client
                pythoncom.CoInitialize()
                word = None
                doc = None
                try:
                    word = win32com.client.DispatchEx('Word.Application')
                    word.Visible = False
                    word.DisplayAlerts = 0
                    doc = word.Documents.Open(abs_docx, ReadOnly=True)
                    doc.SaveAs(output, FileFormat=17)
                finally:
                    if doc is not None:
                        try:
                            doc.Close(False)
                        except Exception:
                            pass
                    if word is not None:
                        try:
                            word.Quit()
                        except Exception:
                            pass
                    pythoncom.CoUninitialize()
                if os.path.exists(output) and os.path.getsize(output) > 0:
                    self.log("Konversi berhasil")
                    return output
            except Exception as e:
                self.log(f"Konversi Word COM gagal ({e}), mencoba fallback docx2pdf...", 'warning')

            # Fallback: docx2pdf (pastikan sys.stderr tidak None)
            try:
                if sys.stderr is None:
                    sys.stderr = open(os.devnull, 'w', encoding='utf-8')
                from docx2pdf import convert
                convert(abs_docx, output)
                if os.path.exists(output) and os.path.getsize(output) > 0:
                    self.log("Konversi berhasil")
                    return output
                return None
            except Exception as e:
                self.log(f"Konversi Word gagal: {e}", 'error')
                return None

    def _extract_native(self, pdf_path: str) -> str:
        try:
            reader = PdfReader(pdf_path)
            text = ""
            for page in reader.pages[:3]:
                text += page.extract_text() or ""
            return text
        except Exception:
            return ""

    def _extract_ocr(self, pdf_path: str, page_num: int = 1) -> str:
        try:
            import pytesseract
            from pdf2image import convert_from_path
            kw = {'first_page': page_num, 'last_page': page_num, 'dpi': 300}
            if self.poppler_path:
                kw['poppler_path'] = self.poppler_path
            images = convert_from_path(pdf_path, **kw)
            if not images:
                return ""
            return pytesseract.image_to_string(images[0], lang=self.ocr_lang)
        except Exception as e:
            self.log(f"OCR error: {e}", 'error')
            return ""

    def _clean_nama_compare(self, name: str) -> str:
        if not name:
            return ""
        name = re.sub(r'\b(?:S\.Kom|M\.Pd|S\.Pd|S\.E|S\.H|S\.Tr|A\.Md|dr|drg|H\.|Hj\.|Drs\.|Ir\.)\b', '', name, flags=re.IGNORECASE)
        name = re.sub(r'[^A-Za-z\s]+', '', name)
        return ' '.join(name.upper().split())

    def classify_ttd_images(self, images) -> tuple:
        import numpy as np
        materai_left = []
        materai_right = []
        fallback_left = []
        fallback_right = []
        for img in images:
            # Perkecil gambar terlebih dahulu agar perhitungan < 5ms per halaman
            thumb = img.convert('RGB')
            thumb.thumbnail((400, 600))
            w, h = thumb.size
            # Zona tanda tangan & materai mencakup tengah hingga bawah halaman (0.25..0.85)
            box_l = thumb.crop((int(w * 0.05), int(h * 0.25), int(w * 0.49), int(h * 0.85)))
            box_r = thumb.crop((int(w * 0.51), int(h * 0.25), int(w * 0.95), int(h * 0.85)))

            def calc_scores(crop):
                arr = np.asarray(crop, dtype=np.int16)
                R, G, B = arr[:, :, 0], arr[:, :, 1], arr[:, :, 2]
                # Materai 10000 berwarna merah muda / magenta / merah (membedakan dari tinta pulpen biru/hitam)
                materai = int(np.sum((R - G > 18) & (R >= B - 10) & (R > 90) & (G < 210)))
                mx = arr.max(axis=2)
                mn = arr.min(axis=2)
                colored = int(np.sum(((mx - mn) > 30) & (mn < 220)))
                dark = int(np.sum((arr.sum(axis=2) // 3) < 100))
                return materai, colored * 5 + dark

            ml, fl = calc_scores(box_l)
            mr, fr = calc_scores(box_r)
            materai_left.append(ml)
            materai_right.append(mr)
            fallback_left.append(fl)
            fallback_right.append(fr)

        # Gunakan skor warna materai jika terdeteksi (akurat 100% membedakan dari tinta pulpen biru)
        if max(materai_left + materai_right) >= 20:
            scores_left, scores_right = materai_left, materai_right
        else:
            scores_left, scores_right = fallback_left, fallback_right

        idx_bupati = scores_left.index(max(scores_left))
        idx_pegawai = scores_right.index(max(scores_right))

        if idx_bupati == idx_pegawai:
            if max(scores_left) >= max(scores_right):
                sorted_r = sorted(range(len(scores_right)), key=lambda i: scores_right[i], reverse=True)
                idx_pegawai = sorted_r[1] if sorted_r[0] == idx_bupati else sorted_r[0]
            else:
                sorted_l = sorted(range(len(scores_left)), key=lambda i: scores_left[i], reverse=True)
                idx_bupati = sorted_l[1] if sorted_l[0] == idx_pegawai else sorted_l[0]

        remaining = [i for i in range(len(images)) if i not in (idx_bupati, idx_pegawai)]
        idx_polos = remaining[0] if remaining else 0

        return idx_polos, idx_bupati, idx_pegawai

    def reorder_ttd_pdf(self, file_path: str) -> bool:
        try:
            images = []
            # Jalur cepat: ambil gambar scan langsung dari PDF via pypdf (~0.3 dtk, tanpa subprocess pdftoppm)
            try:
                import io
                from PIL import Image
                r_fast = PdfReader(file_path)
                if len(r_fast.pages) != 3:
                    return False
                for pg in r_fast.pages[:3]:
                    pg_imgs = list(pg.images)
                    if pg_imgs:
                        images.append(Image.open(io.BytesIO(pg_imgs[0].data)))
                    else:
                        images = []
                        break
            except Exception:
                images = []

            if len(images) != 3:
                from pdf2image import convert_from_path
                kw = {'first_page': 1, 'last_page': 3, 'dpi': 72}
                if self.poppler_path:
                    kw['poppler_path'] = self.poppler_path
                images = convert_from_path(file_path, **kw)
            if len(images) != 3:
                return False

            idx_polos, idx_bupati, idx_pegawai = self.classify_ttd_images(images)
            new_order = [idx_polos, idx_bupati, idx_pegawai]

            if new_order == [0, 1, 2]:
                return True

            self.log(f"[RENAME] Menata susunan lembar TTD: urutan asli {new_order} -> [1:Polos, 2:Bupati, 3:Pegawai]")
            reader = PdfReader(file_path)
            writer = PdfWriter()
            for idx in new_order:
                writer.add_page(reader.pages[idx])

            temp_reorder = f"{file_path}.{os.getpid()}.{threading.get_ident()}.reorder.tmp"
            try:
                writer.write(temp_reorder)
                writer.close()
                shutil.move(temp_reorder, file_path)
            finally:
                if os.path.exists(temp_reorder):
                    try:
                        os.remove(temp_reorder)
                    except Exception:
                        pass
            self.log("[OK] Susunan lembar TTD berhasil disesuaikan")
            return True
        except Exception as e:
            self.log(f"⚠️ Gagal reorder lembar TTD: {e}", 'warning')
            return False

    def get_text(self, pdf_path: str) -> str:
        text = self._extract_native(pdf_path)
        if text and len(text.strip()) > 30:
            return text
        self.log(f"Menggunakan OCR untuk: {os.path.basename(pdf_path)}")
        return self._extract_ocr(pdf_path)

    def extract_nip(self, text: str) -> Optional[str]:
        m = re.search(self.regex_nip, text, re.IGNORECASE)
        if m:
            nip = re.sub(r'\s', '', m.group(1))
            if len(nip) == 18:
                return nip
        matches = re.findall(r'\b\d{18}\b', text)
        if matches:
            return matches[0]
        matches = re.findall(r'\b(?:\d\s*){18}\b', text)
        for raw in matches:
            nip = re.sub(r'\s', '', raw)
            if len(nip) == 18:
                return nip
        return None

    def extract_nama(self, text: str) -> Optional[str]:
        matches = re.findall(r'Nama\s*[:;.]\s*([^\r\n]+)', text, re.IGNORECASE)
        for raw in matches:
            clean_line = re.split(r'\b(?:NIP|JABATAN|TEMPAT|PANGKAT|UNIT|ALAMAT)\b', raw, flags=re.IGNORECASE)[0].strip()
            nama = re.sub(r'[^A-Za-z\s.,\']+', '', clean_line).strip().rstrip('.,;:')
            if len(nama) > 2 and not self.is_blacklisted(nama):
                return nama
        return None

    def clean_nama_tanpa_gelar(self, name: str) -> str:
        if not name:
            return ""
        front_titles = r'^(?:H\.?|Hj\.?|Dr\.?|dr\.?|drg\.?|Drs\.?|Dra\.?|Ir\.?|Prof\.?)\s+'
        name = re.sub(front_titles, '', name.strip(), flags=re.IGNORECASE)

        parts = name.split(',')
        nama_utama = parts[0].strip()

        back_titles = [
            r'\bS[\.\s]*Kom\b', r'\bM[\.\s]*Pd\b', r'\bS[\.\s]*Pd\b', r'\bS[\.\s]*E\b', r'\bM[\.\s]*E\b', r'\bS[\.\s]*H\b',
            r'\bM[\.\s]*H\b', r'\bS[\.\s]*Tr[\.\s]*[A-Za-z]+\b', r'\bS[\.\s]*Tr\b', r'\bS[\.\s]*Kep\b', r'\bNs\b',
            r'\bA[\.\s]*Md[\.\s]*[A-Za-z]+\b', r'\bA[\.\s]*Md\b', r'\bAmd\b', r'\bS[\.\s]*Si\b', r'\bM[\.\s]*Si\b',
            r'\bS[\.\s]*Sos\b', r'\bM[\.\s]*AP\b', r'\bS[\.\s]*ST\b', r'\bS[\.\s]*Psi\b', r'\bS[\.\s]*IP\b', r'\bSp[\.\s]*[A-Za-z]+\b'
        ]
        for bt in back_titles:
            nama_utama = re.sub(bt, '', nama_utama, flags=re.IGNORECASE)

        nama_clean = re.sub(r'[^A-Za-z\s]+', '', nama_utama)
        return ' '.join(nama_clean.strip().upper().split())

    @property
    def MARK_COL(self) -> str:
        """Nama kolom penanda mengikuti nama folder yang sedang dipantau."""
        folder = (self.config.get('folder_sk', '') or '').strip().rstrip('/\\')
        name = os.path.basename(folder).strip() if folder else ''
        return f"SUDAH ADA DI FOLDER {name.upper()}" if name else 'SUDAH ADA DI FOLDER SK'
    MARK_VALUE = '\u2714'

    def process_rename_sk(self, file_path: str) -> ProcessResult:
        res = self._process_rename_sk_inner(file_path)
        if res.success:
            out_p = getattr(res, 'output_path', None) or file_path
            self.unblock_file(out_p)
            if res.nip:
                try:
                    self.sync_single_to_share(str(res.nip), 'SK', src_pdf=out_p)
                except Exception as e:
                    self.log(f"Auto-sync SK ke Share gagal: {e}", 'warning')
        try:
            if (res.success and res.nip and self.config.get('sk_match_master', True)
                    and self.master_df is not None
                    and (self.master_df['NIP'] == str(res.nip)).any()):
                self._mark_master_checked(str(res.nip))
        except Exception as e:
            self.log(f"Gagal menandai master: {e}", 'warning')
        return res

    def _mark_master_checked(self, nip: str):
        """Centang kolom 'SUDAH ADA DI FOLDER A' pada master_pegawai.xlsx untuk NIP ini."""
        import openpyxl
        with self._master_lock:
            self._pending_marks.add(nip)
            try:
                wb = openpyxl.load_workbook(self.master_path)
            except Exception as e:
                self.log(f"Master tidak bisa dibuka, penandaan ditunda: {e}", 'warning')
                return
            try:
                ws = wb.active
                headers = {str(ws.cell(row=1, column=c).value or '').strip().upper(): c
                           for c in range(1, ws.max_column + 1)}
                nip_c = next((c for h, c in headers.items() if 'NIP' in h), None)
                if not nip_c:
                    return
                mark_c = headers.get(self.MARK_COL)
                new_col = not mark_c
                if new_col:
                    mark_c = ws.max_column + 1
                    ws.cell(row=1, column=mark_c, value=self.MARK_COL)
                    ws.column_dimensions[openpyxl.utils.get_column_letter(mark_c)].width = 26
                changed = 0
                for r in range(2, ws.max_row + 1):
                    v = str(ws.cell(row=r, column=nip_c).value or '').strip()
                    if v.endswith('.0'):
                        v = v[:-2]
                    if v in self._pending_marks:
                        if ws.cell(row=r, column=mark_c).value != self.MARK_VALUE:
                            ws.cell(row=r, column=mark_c, value=self.MARK_VALUE)
                            changed += 1
                if changed or new_col:
                    wb.save(self.master_path)
                self._pending_marks.clear()
                if changed:
                    self.log(f"Master ditandai '{self.MARK_COL}': {nip}")
            except PermissionError:
                self.log("Master sedang dibuka di Excel, penandaan ditunda sampai file ditutup.", 'warning')
            except Exception as e:
                self.log(f"Gagal menulis tanda ke master: {e}", 'warning')
            finally:
                wb.close()

    def _process_rename_sk_inner(self, file_path: str) -> ProcessResult:
        if self.is_temp_file(file_path):
            return ProcessResult(False, "Temp file diabaikan")
        if not os.path.exists(file_path):
            return ProcessResult(False, "File tidak ditemukan")

        abs_p = os.path.abspath(file_path)
        with self._sk_lock:
            if abs_p in self._active_sk_tasks:
                return ProcessResult(False, "Sedang diproses")
            self._active_sk_tasks.add(abs_p)

        try:
            if not self.is_file_ready(file_path):
                return ProcessResult(False, "File belum siap")

            ext = Path(file_path).suffix.lower()
            stem = Path(file_path).stem

            if ext != '.pdf':
                return ProcessResult(False, f"Format tidak didukung: {ext}")

            if re.match(r'^\d{18}_[A-Z]', stem):
                nip = stem[:18]
                unor_induk = ""
                if self.master_df is not None:
                    match = self.master_df[self.master_df['NIP'] == str(nip)]
                    if not match.empty:
                        row = match.iloc[0]
                        unor_induk = str(row.get('UNOR Induk', '')).strip()
                        if not unor_induk:
                            unor_induk = str(row.get('Dinas', '')).strip()
                group_mode = self.config.get('sk_group_folder', 'unor')
                base_folder_sk = self.config.get('folder_sk', '').strip() or os.path.dirname(file_path)
                if group_mode == 'unor' and unor_induk:
                    resolved_unor = self._resolve_folder_unor(unor_induk, "")
                    clean_unor = re.sub(r'[\\/*?:"<>|]', '', resolved_unor).strip()
                    clean_unor = ' '.join(clean_unor.split())
                    target_dir = os.path.join(base_folder_sk, clean_unor)
                    target_path = os.path.join(target_dir, f"{stem}.pdf")
                    if os.path.abspath(file_path) != os.path.abspath(target_path):
                        os.makedirs(target_dir, exist_ok=True)
                        ok = self._safe_rename(file_path, target_path)
                        if ok:
                            rel_out = os.path.relpath(target_path, base_folder_sk)
                            self.log(f"[OK] Pindah SK ke Subfolder UNOR: {stem}.pdf -> {rel_out}")
                            res = ProcessResult(True, f"Dipindahkan: {stem}.pdf", nip=nip, dinas=unor_induk)
                            res.output_path = target_path
                            res.rel_path = rel_out
                            res.filename = f"{stem}.pdf"
                            return res
                res = ProcessResult(True, f"Sudah sesuai: {stem}.pdf", nip=nip, dinas=unor_induk)
                res.output_path = file_path
                res.rel_path = os.path.relpath(file_path, base_folder_sk) if base_folder_sk else os.path.basename(file_path)
                res.filename = f"{stem}.pdf"
                return res

            self.log(f"Baca SK untuk Auto-Rename: {os.path.basename(file_path)}")
            text = self._extract_native(file_path)
            nip = self.extract_nip(text) if text else None
            nama_cands = self.extract_nama_candidates(text) if text else []

            if not (nip and nama_cands):
                self.log(f"Teks native tidak lengkap, menggunakan OCR: {os.path.basename(file_path)}")
                ocr_text = self._extract_ocr(file_path, page_num=1)
                if not nip:
                    nip = self.extract_nip(ocr_text)
                if not nama_cands:
                    nama_cands = self.extract_nama_candidates(ocr_text)

            nama = nama_cands[0] if nama_cands else None

            unor_induk = ""
            match_master = self.config.get('sk_match_master', True)

            if nip and match_master and self.master_df is not None:
                match = self.master_df[self.master_df['NIP'] == str(nip)]
                if not match.empty:
                    row = match.iloc[0]
                    nama_master = str(row['Nama Lengkap'])
                    unor_induk = str(row.get('UNOR Induk', '')).strip()
                    if not unor_induk:
                        unor_induk = str(row.get('Dinas', '')).strip()
                    self.log(f"[OK] NIP {nip} cocok di Master Pegawai: {nama_master} ({unor_induk or '-'})")
                    nama = nama_master
                else:
                    self.log(f"[INFO] NIP {nip} tidak ada di Master Pegawai, menggunakan nama dari teks SK: {nama}", 'warning')
            elif not nip and nama:
                lookup = self.lookup_nip(nama)
                if len(lookup) == 1:
                    nip = lookup[0]['nip']
                    unor_induk = lookup[0].get('dinas', '')
            elif nip and not nama:
                if self.master_df is not None:
                    match = self.master_df[self.master_df['NIP'] == str(nip)]
                    if not match.empty:
                        nama = str(match.iloc[0]['Nama Lengkap'])
                        unor_induk = str(match.iloc[0].get('UNOR Induk', '') or match.iloc[0].get('Dinas', ''))

            if not nip:
                self.log(f"[GAGAL] NIP tidak ditemukan di SK: {os.path.basename(file_path)}", 'warning')
                return ProcessResult(False, f"NIP tidak ditemukan di: {os.path.basename(file_path)}")

            if not nama:
                self.log(f"[GAGAL] Nama tidak ditemukan di SK: {os.path.basename(file_path)}", 'warning')
                return ProcessResult(False, f"Nama tidak ditemukan di: {os.path.basename(file_path)}")

            nama_clean = self.clean_nama_tanpa_gelar(nama)
            new_filename = f"{nip}_{nama_clean}.pdf"

            base_folder_sk = self.config.get('folder_sk', '').strip()
            if not base_folder_sk or not os.path.isdir(base_folder_sk):
                base_folder_sk = os.path.dirname(file_path)

            # Cek apakah NIP ini sudah ada sebelumnya di folder pantauan (selain file yang sedang diproses)
            existing_dups = self.find_files_by_nip(nip, base_folder_sk, exclude_path=file_path)
            if existing_dups:
                rel_dups = [os.path.relpath(p, base_folder_sk) for p in existing_dups]
                self.log(f"⚠️ PERINGATAN DUPLIKAT: NIP {nip} sudah ada sebelumnya di: {', '.join(rel_dups)}", 'warning')

            group_mode = self.config.get('sk_group_folder', 'unor')
            if group_mode == 'unor' and unor_induk:
                resolved_unor = self._resolve_folder_unor(unor_induk, "")
                clean_unor = re.sub(r'[\\/*?:"<>|]', '', resolved_unor).strip()
                clean_unor = ' '.join(clean_unor.split())
                target_dir = os.path.join(base_folder_sk, clean_unor)
            else:
                target_dir = base_folder_sk

            os.makedirs(target_dir, exist_ok=True)
            new_path = os.path.join(target_dir, new_filename)

            if os.path.abspath(file_path) == os.path.abspath(new_path):
                res = ProcessResult(True, f"Nama sudah sesuai: {new_filename}", nip=nip, dinas=unor_induk)
                res.output_path = new_path
                res.rel_path = os.path.relpath(new_path, base_folder_sk)
                res.filename = new_filename
                return res

            ok = self._safe_rename(file_path, new_path)
            if ok:
                rel_out = os.path.relpath(new_path, base_folder_sk)
                self.log(f"[OK] Rename SK Sukses: {os.path.basename(file_path)} -> {rel_out}")
                res = ProcessResult(True, f"Berhasil: {new_filename}", nip=nip, dinas=unor_induk)
                res.output_path = new_path
                res.rel_path = rel_out
                res.filename = new_filename
                return res
            return ProcessResult(False, f"Gagal me-rename {os.path.basename(file_path)}")
        finally:
            with self._sk_lock:
                self._active_sk_tasks.discard(abs_p)

    def scan_and_rename_sk_folder(self, folder_sk: str) -> List[dict]:
        results = []
        if not folder_sk or not os.path.isdir(folder_sk):
            self.log(f"Folder SK tidak valid: {folder_sk}", 'warning')
            return results

        files = [f for f in os.listdir(folder_sk) if f.lower().endswith('.pdf')]
        group_mode = self.config.get('sk_group_folder', 'unor')
        for f in files:
            stem = Path(f).stem
            if re.match(r'^\d{18}_[A-Z]', stem) and group_mode == 'single':
                continue
            full_path = os.path.join(folder_sk, f)
            res = self.process_rename_sk(full_path)
            if re.match(r'^\d{18}_[A-Z]', stem) and res.message.startswith('Sudah sesuai'):
                continue
            results.append({
                'file_asal': f,
                'file_baru': getattr(res, 'filename', getattr(res, 'rel_path', res.message)) if res.success else '-',
                'unor': getattr(res, 'dinas', '') or '-',
                'status': 'success' if res.success else 'error',
                'pesan': res.message
            })
        self.unblock_folder_pdfs(folder_sk)
        return results

    def find_files_by_nip(self, nip: str, folder: str, exclude_path: str = None) -> List[str]:
        """Mencari file PDF yang mengandung NIP ini di seluruh folder dan subfolder."""
        if not folder or not os.path.isdir(folder):
            return []
        results = []
        ex_abs = os.path.abspath(exclude_path) if exclude_path else None
        nip_str = str(nip).strip()
        for root, _, files in os.walk(folder):
            for f in files:
                if not f.lower().endswith('.pdf'):
                    continue
                stem = Path(f).stem
                if stem.startswith(nip_str) or stem == nip_str or f"_{nip_str}" in stem:
                    full_p = os.path.join(root, f)
                    if ex_abs and os.path.abspath(full_p) == ex_abs:
                        continue
                    results.append(full_p)
        return results

    def check_duplicates(self, target_folder: str = None, progress_callback: Optional[Callable] = None) -> dict:
        """Pemeriksaan komprehensif duplikasi file dan folder di target_folder."""
        base_dir = (target_folder or self.config.get('folder_sk', '')).strip()
        if not base_dir or not os.path.isdir(base_dir):
            return {
                'folder': base_dir,
                'error': f"Folder tidak valid atau tidak ditemukan: '{base_dir}'",
                'total_files': 0,
                'total_folders': 0,
                'dup_nips': {},
                'dup_hashes': {},
                'dup_filenames': {},
                'dup_folders': [],
                'summary': {}
            }

        all_pdf_files = []
        all_dirs = []
        for root, dirs, files in os.walk(base_dir):
            rel_root = os.path.relpath(root, base_dir)
            if rel_root != '.':
                all_dirs.append(root)
            for f in files:
                if f.lower().endswith('.pdf') and not self.is_temp_file(f):
                    all_pdf_files.append(os.path.join(root, f))

        total_files = len(all_pdf_files)
        total_folders = len(all_dirs)

        nip_map = defaultdict(list)
        name_map = defaultdict(list)
        size_map = defaultdict(list)

        for idx, p in enumerate(all_pdf_files):
            if progress_callback and (idx % 25 == 0 or idx == total_files - 1):
                progress_callback(f"Menganalisis file {idx + 1}/{total_files}...", idx + 1, total_files)

            rel_p = os.path.relpath(p, base_dir)
            fn = os.path.basename(p)
            stem = Path(p).stem

            # 1. NIP detection
            nip = None
            m = re.match(r'^(\d{18})', stem)
            if m:
                nip = m.group(1)
            else:
                m2 = re.search(r'\b\d{18}\b', stem)
                if m2:
                    nip = m2.group(0)

            # Employee name & UNOR from master if available
            nama_pegawai = '-'
            unor_pegawai = '-'
            if nip and self.master_df is not None:
                m_row = self.master_df[self.master_df['NIP'] == str(nip)]
                if not m_row.empty:
                    nama_pegawai = str(m_row.iloc[0]['Nama Lengkap'])
                    unor_pegawai = str(m_row.iloc[0].get('UNOR Induk', '') or m_row.iloc[0].get('Dinas', ''))

            try:
                sz = os.path.getsize(p)
                mt = os.path.getmtime(p)
                mt_str = datetime.fromtimestamp(mt).strftime('%Y-%m-%d %H:%M:%S')
            except Exception:
                sz = 0
                mt = 0
                mt_str = '-'

            def _fmt_size(num):
                for unit in ['B', 'KB', 'MB', 'GB']:
                    if abs(num) < 1024.0:
                        return f"{num:3.1f} {unit}"
                    num /= 1024.0
                return f"{num:.1f} TB"

            info = {
                'path': p,
                'rel_path': rel_p,
                'filename': fn,
                'folder': os.path.dirname(rel_p) or '.',
                'nip': nip,
                'nama': nama_pegawai,
                'unor': unor_pegawai,
                'size': sz,
                'size_str': _fmt_size(sz),
                'mtime': mt,
                'mtime_str': mt_str,
                'hash': None
            }

            if nip:
                nip_map[nip].append(info)
            name_map[fn.lower()].append(info)
            size_map[sz].append(info)

        # 2. Fast two-tier hash checking for duplicate content
        hash_map = defaultdict(list)
        for sz, flist in size_map.items():
            if len(flist) < 2:
                continue
            quick_map = defaultdict(list)
            for item in flist:
                try:
                    with open(item['path'], 'rb') as fp:
                        qh = hashlib.md5(fp.read(4096)).hexdigest()
                    quick_map[qh].append(item)
                except Exception:
                    pass

            for qh, qlist in quick_map.items():
                if len(qlist) < 2:
                    continue
                for item in qlist:
                    if not item['hash']:
                        item['hash'] = self.file_hash(item['path'])
                    hash_map[item['hash']].append(item)

        dup_nips = {k: v for k, v in nip_map.items() if len(v) > 1}
        dup_hashes = {k: v for k, v in hash_map.items() if len(v) > 1}
        dup_filenames = {k: v for k, v in name_map.items() if len(v) > 1}

        # 3. Folder analysis
        dup_folders = []
        folder_norm_map = defaultdict(list)

        for folder_path in all_dirs:
            rel_d = os.path.relpath(folder_path, base_dir)
            folder_name = os.path.basename(folder_path)

            norm_d = re.sub(r'\s+', ' ', folder_name.strip().upper())
            folder_norm_map[norm_d].append(folder_path)

            # Check if empty (no PDFs inside)
            has_pdf = False
            for _, _, fs in os.walk(folder_path):
                if any(f.lower().endswith('.pdf') for f in fs):
                    has_pdf = True
                    break
            if not has_pdf:
                dup_folders.append({
                    'type': 'Folder Kosong',
                    'name': folder_name,
                    'path': folder_path,
                    'rel_path': rel_d,
                    'reason': 'Folder ini tidak memiliki file PDF sama sekali.'
                })

            # Check copy keywords
            if any(k in folder_name.lower() for k in ('copy', 'salinan', 'duplikat', 'backup', 'temp', '(1)', '(2)')):
                dup_folders.append({
                    'type': 'Folder Terindikasi Duplikat/Salinan',
                    'name': folder_name,
                    'path': folder_path,
                    'rel_path': rel_d,
                    'reason': f"Nama folder mengandung kata salinan/duplikasi: '{folder_name}'"
                })

            # Check nested same-name folder
            parent_name = os.path.basename(os.path.dirname(folder_path))
            if parent_name and parent_name.upper() == folder_name.upper():
                dup_folders.append({
                    'type': 'Folder Bersarang Ganda',
                    'name': folder_name,
                    'path': folder_path,
                    'rel_path': rel_d,
                    'reason': f"Folder bersarang di dalam folder bernama sama ({parent_name})"
                })

        # Check identical normalized folder names
        for norm_name, flist in folder_norm_map.items():
            if len(flist) > 1:
                dup_folders.append({
                    'type': 'Variasi Nama Folder Serupa',
                    'name': norm_name,
                    'path': flist[0],
                    'rel_path': ', '.join(os.path.relpath(p, base_dir) for p in flist),
                    'reason': f"Terdapat {len(flist)} folder dengan variasi nama yang sama: {[os.path.basename(p) for p in flist]}"
                })

        total_dup_nip_files = sum(len(v) for v in dup_nips.values())
        total_exact_hash_files = sum(len(v) for v in dup_hashes.values())

        return {
            'folder': base_dir,
            'total_files': total_files,
            'total_folders': total_folders,
            'dup_nips': dup_nips,
            'dup_hashes': dup_hashes,
            'dup_filenames': dup_filenames,
            'dup_folders': dup_folders,
            'summary': {
                'total_dup_nip_cases': len(dup_nips),
                'total_dup_nip_files': total_dup_nip_files,
                'total_exact_hash_cases': len(dup_hashes),
                'total_exact_hash_files': total_exact_hash_files,
                'total_dup_filename_cases': len(dup_filenames),
                'total_folder_anomalies': len(dup_folders),
            }
        }

    def backup_duplicate_file(self, file_path: str, base_folder: str = None) -> Optional[str]:
        """Memindahkan file duplikat dengan aman ke folder _DUPLIKAT_BACKUP."""
        if not os.path.exists(file_path):
            return None
        base = base_folder or self.config.get('folder_sk', '') or os.path.dirname(file_path)
        ts = datetime.now().strftime('%Y%m%d_%H%M%S')
        backup_root = os.path.join(base, '_DUPLIKAT_BACKUP', ts)
        try:
            rel = os.path.relpath(file_path, base)
            if rel.startswith('..'):
                rel = os.path.basename(file_path)
        except Exception:
            rel = os.path.basename(file_path)
        dst = os.path.join(backup_root, rel)
        os.makedirs(os.path.dirname(dst), exist_ok=True)
        try:
            shutil.move(file_path, dst)
            self.log(f"📦 File duplikat diamankan ke: {os.path.relpath(dst, base)}", 'info')
            return dst
        except Exception as e:
            self.log(f"Gagal memindahkan file duplikat: {e}", 'error')
            return None

    def delete_duplicate_file(self, file_path: str) -> bool:
        """Menghapus file duplikat secara permanen."""
        if not os.path.exists(file_path):
            return True
        try:
            os.remove(file_path)
            self.log(f"🗑️ File duplikat dihapus: {os.path.basename(file_path)}", 'info')
            return True
        except Exception as e:
            self.log(f"Gagal menghapus file duplikat: {e}", 'error')
            return False

    def remove_empty_folder(self, folder_path: str) -> bool:
        """Menghapus folder kosong jika tidak berisi file penting."""
        if not os.path.isdir(folder_path):
            return False
        try:
            files = os.listdir(folder_path)
            ignorable = ('desktop.ini', 'thumbs.db', '.ds_store')
            if all(f.lower() in ignorable for f in files):
                for f in files:
                    try:
                        os.remove(os.path.join(folder_path, f))
                    except Exception:
                        pass
                os.rmdir(folder_path)
                self.log(f"🧹 Folder kosong dihapus: {os.path.basename(folder_path)}", 'info')
                return True
            return False
        except Exception as e:
            self.log(f"Gagal menghapus folder kosong: {e}", 'error')
            return False

    def is_blacklisted(self, name: str) -> bool:
        name_up = name.upper()
        return any(b in name_up for b in self.blacklist)

    def extract_nama_candidates(self, text: str) -> List[str]:
        candidates = []

        # 1. Look for PIHAK KEDUA section first
        parts = re.split(r'PIHAK\s*(?:KEDUA|KE-2|KE\s*DUA|II)\b', text, flags=re.IGNORECASE)
        search_areas = [parts[1], text] if len(parts) > 1 else [text]

        for area in search_areas:
            matches = re.findall(r'Nama\s*[:;.]\s*([^\r\n]+)', area, re.IGNORECASE)
            for raw in matches:
                clean_line = re.split(r'\b(?:NIP|JABATAN|TEMPAT|PANGKAT|UNIT|ALAMAT)\b', raw, flags=re.IGNORECASE)[0].strip()
                nama = re.sub(r'[^A-Za-z\s.,\']+', '', clean_line).strip().rstrip('.,;:')
                if len(nama) > 2 and not self.is_blacklisted(nama) and nama not in candidates:
                    candidates.append(nama)

        return candidates

    def lookup_nip(self, nama: str) -> List[dict]:
        if self.master_df is None:
            return []
        name_up = nama.upper().strip()
        mask = self.master_df['Nama Lengkap'].str.contains(name_up, na=False, regex=False)
        if 'Alias' in self.master_df.columns:
            mask |= self.master_df['Alias'].str.contains(name_up, na=False, regex=False)
        rows = self.master_df[mask]
        result = []
        for _, row in rows.iterrows():
            result.append({
                'nip': str(row['NIP']),
                'nama': row['Nama Lengkap'],
                'dinas': str(row.get('UNOR Induk', '') or row.get('Dinas', ''))
            })
        return result

    def file_hash(self, path: str) -> str:
        try:
            h = hashlib.md5()
            with open(path, 'rb') as f:
                for chunk in iter(lambda: f.read(8192), b''):
                    h.update(chunk)
            return h.hexdigest()
        except Exception:
            return ""

    def merge_pdfs(self, path_a: str, path_b: str, out: str, b_pages: Optional[List[int]] = None) -> bool:
        try:
            os.makedirs(os.path.dirname(out), exist_ok=True)
            writer = PdfWriter()
            writer.append(path_a)
            reader_b = PdfReader(path_b)
            if b_pages is not None:
                for idx in b_pages:
                    if 0 <= idx < len(reader_b.pages):
                        writer.add_page(reader_b.pages[idx])
            else:
                writer.append(path_b)
            writer.write(out)
            writer.close()
            self.unblock_file(out)
            return True
        except Exception as e:
            self.log(f"Merge gagal: {e}", 'error')
            return False

    def _dinas(self, file_path: str) -> str:
        folder_a = self.config.get('folder_a', '')
        try:
            rel = os.path.relpath(os.path.dirname(file_path), folder_a)
            parts = Path(rel).parts
            if parts and parts[0] not in ('', '.'):
                return parts[0]
        except Exception:
            pass
        return ''

    def unblock_file(self, file_path: str):
        """Menghapus Mark of the Web (:Zone.Identifier) agar file bisa langsung dipreview di Windows Explorer."""
        if sys.platform == 'win32' and file_path:
            try:
                zone_path = file_path + ':Zone.Identifier'
                if os.path.exists(zone_path):
                    os.remove(zone_path)
            except Exception:
                pass

    def unblock_folder_pdfs(self, folder: str) -> int:
        """Membuka kunci Mark of the Web untuk seluruh file PDF di dalam folder secara rekursif."""
        if not folder or not os.path.isdir(folder) or sys.platform != 'win32':
            return 0
        unblocked = 0
        for root, _, files in os.walk(folder):
            for f in files:
                if f.lower().endswith('.pdf'):
                    p = os.path.join(root, f)
                    zone_p = p + ':Zone.Identifier'
                    try:
                        if os.path.exists(zone_p):
                            os.remove(zone_p)
                            unblocked += 1
                    except Exception:
                        pass
        return unblocked

    def _safe_rename(self, src: str, dst: str) -> bool:
        os.makedirs(os.path.dirname(dst), exist_ok=True)
        if os.path.exists(dst):
            if self.file_hash(src) == self.file_hash(dst):
                os.remove(src)
                self.unblock_file(dst)
                return True
            self.log(f"{os.path.basename(dst)} sudah ada di tujuan dengan isi berbeda. Skip rename.", 'warning')
            return False
        try:
            shutil.move(src, dst)
            self.unblock_file(dst)
            return True
        except Exception as e:
            self.log(f"Rename/Pindah gagal: {e}", 'error')
            return False

    def process_folder_a(self, file_path: str) -> ProcessResult:
        if self.is_temp_file(file_path):
            return ProcessResult(False, "Temp file, diabaikan")
        if not os.path.exists(file_path):
            return ProcessResult(False, "File tidak ditemukan")
        if not self.is_file_ready(file_path):
            return ProcessResult(False, "File belum siap (sedang sync)")

        ext = Path(file_path).suffix.lower()
        stem = Path(file_path).stem

        if ext not in self.SUPPORTED_A:
            return ProcessResult(False, f"Format tidak didukung: {ext}")

        dinas = self._dinas(file_path)

        m = re.search(r'(?:^|\D)(\d{18})(?:\D|$)', stem)
        if m:
            nip = m.group(1)
            return ProcessResult(True, f"Sudah NIP: {nip}", nip=nip, dinas=dinas)

        temp_pdf = None
        if ext in ('.docx', '.doc'):
            temp_pdf = self.convert_word_to_pdf(file_path)
            if not temp_pdf:
                return ProcessResult(False, "Gagal konversi Word ke PDF")
            pdf_path = temp_pdf
        else:
            pdf_path = file_path

        self.log(f"Baca Folder A: {os.path.basename(file_path)}")
        text = self.get_text(pdf_path)
        nip = self.extract_nip(text) if text else None

        if not nip:
            if temp_pdf and os.path.exists(temp_pdf):
                try:
                    os.remove(temp_pdf)
                except Exception:
                    pass
            self.log(f"NIP tidak ditemukan: {os.path.basename(file_path)}", 'warning')
            return ProcessResult(False, f"NIP tidak ditemukan di: {os.path.basename(file_path)}")

        dir_ = os.path.dirname(file_path)
        new_pdf = os.path.join(dir_, f"{nip}.pdf")

        if temp_pdf:
            try:
                if not os.path.exists(new_pdf):
                    shutil.copy2(temp_pdf, new_pdf)
                    self.unblock_file(new_pdf)
                    self.log(f"Disimpan: {nip}.pdf (dari {os.path.basename(file_path)})")
                else:
                    self.log(f"{nip}.pdf sudah ada di {dinas}", 'warning')
            finally:
                if os.path.exists(temp_pdf):
                    try:
                        os.remove(temp_pdf)
                    except Exception:
                        pass
        else:
            ok = self._safe_rename(file_path, new_pdf)
            if ok:
                self.log(f"Renamed: {os.path.basename(file_path)} -> {nip}.pdf")

        return ProcessResult(True, f"OK: {nip}.pdf", nip=nip, dinas=dinas)

    def _extract_ttd_signature_text(self, pdf_path: str) -> str:
        """Ekstrak blok teks tanda tangan (setelah Pihak Kedua / kekuatan hukum) dari 3 halaman TTD."""
        try:
            reader = PdfReader(pdf_path)
            chunks = []
            for pg in reader.pages[:3]:
                t = pg.extract_text() or ''
                if t:
                    m = list(re.finditer(r'(?:Pihak\s+Kedua|yang\s+sa[mr]na|yang\s+sama|Kesatu\s+Pihak)', t, re.IGNORECASE))
                    tail = t[m[-1].end():] if m else t[-200:]
                    chunks.append(tail)
            return '\n'.join(chunks)
        except Exception:
            return ""

    def _match_ttd_master_name(self, sig_text: str):
        """Cocokkan teks blok tanda tangan lembar TTD langsung ke 725 nama di master_pegawai."""
        if not sig_text or self.master_df is None or self.master_df.empty:
            return "", []
        import difflib
        noise = {
            'PIHAK', 'KESATU', 'KEDUA', 'SAHRUJANI', 'RUJANI', 'JANI', 'ANI',
            'METERAI', 'MATERAI', 'TEMPEL', 'SEPULUH', 'RIBU', 'RUPIAH', 'TGL',
            'YANG', 'SAMA', 'SARNA', 'HUKUM', 'KEKUATAN', 'KEKUA', 'BUPATI',
            'PERJANJIAN', 'KERJA', 'DEMIKIAN', 'DIBUAT', 'DALAM', 'RANGKAP'
        }
        # Normalisasi typo karakter OCR umum sebelum pembersihan simbol ($->S, apostrof dihapus tanpa spasi)
        norm_sig = sig_text.upper().replace('$', 'S').replace("'", '').replace('’', '').replace('`', '')
        up = re.sub(r'[^A-Z\s]', ' ', norm_sig)
        up = ' '.join(up.split())
        words = [w for w in up.split() if len(w) >= 3 and w not in noise]
        word_set = set(words)

        groups = {}
        for _, row in self.master_df.iterrows():
            raw_n = str(row['Nama Lengkap']).strip()
            cn = self.clean_nama_tanpa_gelar(raw_n).upper().strip()
            if not cn:
                continue
            groups.setdefault(cn, []).append({
                'nip': str(row['NIP']),
                'nama': raw_n,
                'dinas': str(row.get('UNOR Induk', '') or row.get('Dinas', ''))
            })

        # Tier 1 & 2: cocok penuh atau seluruh kata nama muncul di 3 halaman (pilih nama terpanjang)
        full_matches = []
        for cn, rows in groups.items():
            if len(cn) < 4:
                continue
            is_exact = bool(re.search(rf'(?:^|\s){re.escape(cn)}(?:\s|$)', up))
            toks = [t for t in cn.split() if len(t) >= 2]
            is_all_toks = len(toks) >= 2 and all(t in word_set for t in toks)
            if is_exact or is_all_toks:
                full_matches.append((len(toks), len(cn), 1 if is_exact else 0, cn, rows))

        single_word_fallback = None
        if full_matches:
            full_matches.sort(reverse=True)
            tok_cnt, _, _, cn, rows = full_matches[0]
            if tok_cnt >= 2:
                return cn, rows
            # Jika Tier 1 hanya cocok 1 kata (mis. AHMAD), cek dulu apakah baris lengkap cocok fuzzy ke nama multi-kata (mis. AHMAD YANIR -> AHMAD YANI)
            single_word_fallback = (cn, rows)

        # Tier 1b: normalisasi khas OCR scanner huruf 'H' terbaca 'II' atau 'TI' (mis. FATMATI->FATMAH, ZUBAIDATI->ZUBAIDAH)
        up_h = re.sub(r'([AEIOU])(?:II|TI)(?=\s|$)', r'\1H', up)
        if up_h != up:
            words_h = [w for w in up_h.split() if len(w) >= 3 and w not in noise]
            word_set_h = set(words_h)
            h_matches = []
            for cn, rows in groups.items():
                if len(cn) < 4:
                    continue
                is_ex = bool(re.search(rf'(?:^|\s){re.escape(cn)}(?:\s|$)', up_h))
                toks = [t for t in cn.split() if len(t) >= 2]
                is_all = len(toks) >= 2 and all(t in word_set_h for t in toks)
                if is_ex or is_all:
                    h_matches.append((len(toks), len(cn), 1 if is_ex else 0, cn, rows))
            if h_matches:
                h_matches.sort(reverse=True)
                _, _, _, cn, rows = h_matches[0]
                return cn, rows

        # Tier 2b (prioritas): fuzzy match baris lengkap untuk typo OCR 1-2 huruf (mis. AKHMAD RATIMADANI -> AKHMAD RAHMADANI)
        best_rank = (0.0, 0, 0)
        best_score = 0.0
        best_cn = None
        lines = [re.sub(r'[^A-Z\s]', ' ', ln).strip() for ln in norm_sig.splitlines()]
        lines = [' '.join(w for w in ln.split() if w not in noise and len(w) >= 2) for ln in lines]
        # Fuzzy match hanya untuk teks >= 6 huruf agar kata pendek (mis. HADI) tidak salah cocok ke nama lain (HAIDI)
        lines = [ln for ln in lines if len(ln) >= 6]
        for ln in lines:
            for cn in groups.keys():
                if len(cn) < 6 or abs(len(ln) - len(cn)) > max(4, len(cn) // 2):
                    continue
                sc = difflib.SequenceMatcher(None, ln, cn).ratio()
                if sc >= 0.81:
                    # Utamakan kecocokan multi-kata & nama lebih panjang jika skor sangat dekat
                    rank = (round(sc + (0.04 if len(cn.split()) >= 2 else 0.0), 3), len(cn.split()), len(cn))
                    if rank > best_rank:
                        best_rank = rank
                        best_score = sc
                        best_cn = cn
        if best_score >= 0.81 and best_cn:
            # Jika sebelumnya ada 1-kata eksak (mis. AHMAD), hanya kalahkan jika fuzzy match adalah nama multi-kata (>=0.84)
            if single_word_fallback is None or (len(best_cn.split()) >= 2 and best_score >= 0.84):
                return best_cn, groups[best_cn]
        if single_word_fallback is not None:
            return single_word_fallback

        # Tier 3: kata unik (>=4 huruf) cocok tepat dengan master — utamakan kata yang paling spesifik (paling sedikit kecocokan)
        token_hits = []
        for w in word_set:
            if len(w) < 4:
                continue
            matched_rows = []
            matched_cns = []
            for cn, rows in groups.items():
                if w in cn.split():
                    matched_rows.extend(rows)
                    matched_cns.append(cn)
            if matched_rows:
                token_hits.append((len(matched_rows), -len(w), w, matched_cns, matched_rows))
        if token_hits:
            token_hits.sort()
            _, _, w, matched_cns, matched_rows = token_hits[0]
            return (matched_cns[0] if len(matched_cns) == 1 else w), matched_rows

        return "", []

    def verify_ttd_3pages_same_person(self, pdf_path: str):
        """Pastikan ke-3 lembar di dalam 1 file TTD adalah milik pegawai yang sama (cegah scan tertukar)."""
        if self.master_df is None or self.master_df.empty:
            return True, ""
        try:
            import difflib
            reader = PdfReader(pdf_path)
            page_matches = []
            for idx, pg in enumerate(reader.pages[:3], 1):
                t = pg.extract_text() or ''
                if not t.strip():
                    continue
                m = list(re.finditer(r'(?:Pihak\s+Kedua|yang\s+sa[mr]na|yang\s+sama|Kesatu\s+Pihak)', t, re.IGNORECASE))
                tail = t[m[-1].end():] if m else t[-200:]
                cn, rows = self._match_ttd_master_name(tail)
                if cn and rows:
                    nips = {row['nip'] for row in rows}
                    page_matches.append((idx, cn, nips))

            for i in range(len(page_matches)):
                for j in range(i + 1, len(page_matches)):
                    p1, cn1, nips1 = page_matches[i]
                    p2, cn2, nips2 = page_matches[j]
                    if not nips1.isdisjoint(nips2):
                        continue
                    t1, t2 = set(cn1.split()), set(cn2.split())
                    def _fuzzy_subset(sub, sup):
                        return all(any(difflib.SequenceMatcher(None, a, b).ratio() >= 0.72 for b in sup) for a in sub)
                    if t1 <= t2 or t2 <= t1 or _fuzzy_subset(t1, t2) or _fuzzy_subset(t2, t1):
                        continue
                    if difflib.SequenceMatcher(None, cn1, cn2).ratio() >= 0.75:
                        continue
                    return False, f"Hal {p1}={cn1} vs Hal {p2}={cn2}"
            return True, ""
        except Exception:
            return True, ""

    def process_folder_b(self, file_path: str) -> ProcessResult:
        if self.is_temp_file(file_path):
            return ProcessResult(False, "Temp file, diabaikan")
        if not os.path.exists(file_path):
            return ProcessResult(False, "File tidak ditemukan")

        abs_p = os.path.normcase(os.path.abspath(file_path))
        try:
            st = os.stat(file_path)
            sig = (st.st_size, int(st.st_mtime))
        except OSError:
            sig = None

        with self._b_lock:
            if abs_p in self._active_b_tasks:
                return ProcessResult(False, "Sedang diproses")
            if sig is not None and self._b_processed_sig.get(abs_p) == sig:
                return ProcessResult(False, "Sudah diproses")
            self._active_b_tasks.add(abs_p)

        try:
            return self._process_folder_b_inner(file_path, abs_p)
        finally:
            try:
                if os.path.exists(file_path):
                    st2 = os.stat(file_path)
                    self._b_processed_sig[abs_p] = (st2.st_size, int(st2.st_mtime))
                else:
                    self._b_processed_sig.pop(abs_p, None)
            except OSError:
                pass
            with self._b_lock:
                self._active_b_tasks.discard(abs_p)

    def _process_folder_b_inner(self, file_path: str, abs_p: str) -> ProcessResult:
        if not self.is_file_ready(file_path):
            return ProcessResult(False, "File belum siap")

        ext = Path(file_path).suffix.lower()
        stem = Path(file_path).stem

        if ext not in self.SUPPORTED_B:
            return ProcessResult(False, f"Format tidak didukung di Folder B: {ext}")

        # 1. Verifikasi wajib 3 lembar
        try:
            reader = PdfReader(file_path)
            page_count = len(reader.pages)
        except Exception as e:
            return ProcessResult(False, f"Gagal membaca PDF: {e}")

        if page_count != 3:
            self.log(f"[GAGAL] File TTD wajib 3 lembar, ditemukan {page_count} lembar: {os.path.basename(file_path)}", 'error')
            return ProcessResult(False, f"Wajib 3 lembar (ada {page_count} lembar)")

        dir_ = os.path.dirname(file_path)

        # 2. Jika nama file sudah 18 digit NIP murni, anggap sudah diproses & ditata — jangan reorder ulang!
        if re.fullmatch(r'\d{18}', stem):
            return ProcessResult(True, f"Sudah NIP: {stem}", nip=stem)

        # 2b. Cek konsistensi nama antar 3 halaman dalam 1 file (cegah halaman tertukar saat scan)
        same_ok, diff_detail = self.verify_ttd_3pages_same_person(file_path)
        if not same_ok:
            fname = os.path.basename(file_path)
            msg = f"Nama antar halaman berbeda ({diff_detail}) — cek di tab Review atau scan ulang!"
            self.log(f"[PERLU CEK] {fname}: {msg}", 'warning')
            if self.on_ttd_alert:
                self.on_ttd_alert(file_path, msg)
            # Masukkan juga ke tab Review agar pengguna tetap bisa konfirmasi jika setelah dicek ternyata benar
            sig_all = self._extract_ttd_signature_text(file_path)
            _, cands_all = self._match_ttd_master_name(sig_all)
            label_chk = f"[Cek 3 Hal: {diff_detail}]"
            with self._lock:
                paths = [r['file_path'] for r in self.review_queue]
                if file_path not in paths:
                    self.review_queue.append({
                        'file_path': file_path,
                        'nama': label_chk,
                        'candidates': cands_all
                    })
            if self.on_review_needed:
                self.on_review_needed(file_path, label_chk, cands_all)
            return ProcessResult(False, msg)

        # 3. Tata otomatis susunan 3 lembar (Polos -> Materai Bupati -> Materai Pegawai)
        self.reorder_ttd_pdf(file_path)

        m = re.search(r'(?:^|\D)(\d{18})(?:\D|$)', stem)
        if m:
            nip = m.group(1)
            new_pdf = os.path.join(dir_, f"{nip}.pdf")
            self._safe_rename(file_path, new_pdf)
            self.log(f"TTD rename (NIP pada nama file): {os.path.basename(file_path)} -> {nip}.pdf")
            return ProcessResult(True, f"OK: {nip}.pdf", nip=nip)

        # 4. Coba lookup nama dari stem file ke master pegawai
        cleaned_stem = re.sub(r'^(?:PK|SK|TTD|SCAN)[\s_-]+', '', stem, flags=re.IGNORECASE)
        cleaned_stem = re.sub(r'[\s_-]+(?:PK|SK|TTD|SCAN)$', '', cleaned_stem, flags=re.IGNORECASE).strip()
        candidates = self.lookup_nip(cleaned_stem)
        if len(candidates) == 1:
            nip = candidates[0]['nip']
            new_pdf = os.path.join(dir_, f"{nip}.pdf")
            self._safe_rename(file_path, new_pdf)
            self.log(f"TTD rename (nama file cocok master): {os.path.basename(file_path)} -> {nip}.pdf ({candidates[0]['nama']})")
            return ProcessResult(True, f"OK: {nip}.pdf", nip=nip)

        # 5. Baca teks file untuk ekstraksi NIP atau nama
        self.log(f"Baca Folder B: {os.path.basename(file_path)}")
        text = self.get_text(file_path)
        if not text:
            return ProcessResult(False, f"Tidak bisa baca teks: {os.path.basename(file_path)}")

        nip = self.extract_nip(text)
        if nip:
            new_pdf = os.path.join(dir_, f"{nip}.pdf")
            self._safe_rename(file_path, new_pdf)
            self.log(f"TTD rename (NIP ditemukan di teks): {os.path.basename(file_path)} -> {nip}.pdf")
            return ProcessResult(True, f"OK: {nip}.pdf", nip=nip)

        nama_list = self.extract_nama_candidates(text)
        matched_candidates = []
        matched_nama = ""
        for candidate_nama in nama_list:
            results = self.lookup_nip(candidate_nama)
            if results:
                matched_candidates = results
                matched_nama = candidate_nama
                break

        # Fallback khusus lembar tanda tangan (Pasal 13) yang tidak memiliki label 'Nama :'
        if not matched_candidates:
            sig_text = self._extract_ttd_signature_text(file_path)
            if not sig_text or len(sig_text.strip()) < 4:
                sig_text = text
            ttd_nama, ttd_cands = self._match_ttd_master_name(sig_text)
            if ttd_cands:
                matched_nama = ttd_nama
                matched_candidates = ttd_cands

        if not matched_nama and candidates:
            matched_candidates = candidates
            matched_nama = cleaned_stem
        elif not matched_nama and nama_list:
            matched_nama = nama_list[0]

        if len(matched_candidates) == 0:
            label_nf = "[Tidak Terbaca - Pilih Manual]"
            self.log(f"Nama tidak terbaca di '{os.path.basename(file_path)}' -> masuk tab Review", 'warning')
            with self._lock:
                paths = [r['file_path'] for r in self.review_queue]
                if file_path not in paths:
                    self.review_queue.append({
                        'file_path': file_path,
                        'nama': label_nf,
                        'candidates': []
                    })
            if self.on_review_needed:
                self.on_review_needed(file_path, label_nf, [])
            return ProcessResult(False, f"Nama tidak terbaca -> masuk tab Review")

        if len(matched_candidates) == 1:
            nip = matched_candidates[0]['nip']
            new_pdf = os.path.join(dir_, f"{nip}.pdf")
            ok_ren = self._safe_rename(file_path, new_pdf)
            if not ok_ren:
                msg = f"Terdeteksi {matched_nama} ({nip}), tetapi {nip}.pdf sudah ada di Folder B (scan dobel / konflik nama)!"
                self.log(f"[GAGAL] {os.path.basename(file_path)}: {msg}", 'error')
                if self.on_ttd_alert:
                    self.on_ttd_alert(file_path, msg)
                label_cf = f"[Konflik/Dobel: {matched_nama}]"
                with self._lock:
                    paths = [r['file_path'] for r in self.review_queue]
                    if file_path not in paths:
                        self.review_queue.append({
                            'file_path': file_path,
                            'nama': label_cf,
                            'candidates': []
                        })
                if self.on_review_needed:
                    self.on_review_needed(file_path, label_cf, [])
                return ProcessResult(False, msg)
            self.log(f"TTD rename (via master): {os.path.basename(file_path)} -> {nip}.pdf ({matched_nama})")
            return ProcessResult(True, f"OK: {nip}.pdf", nip=nip)

        self.log(f"Nama kembar: '{matched_nama}' cocok {len(matched_candidates)} NIP -> perlu review manual", 'warning')
        with self._lock:
            paths = [r['file_path'] for r in self.review_queue]
            if file_path not in paths:
                self.review_queue.append({
                    'file_path': file_path,
                    'nama': matched_nama,
                    'candidates': matched_candidates
                })
        if self.on_review_needed:
            self.on_review_needed(file_path, matched_nama, matched_candidates)
        return ProcessResult(False, f"Nama kembar '{matched_nama}' -> perlu review manual")

    def resolve_review(self, file_path: str, nip: str) -> bool:
        try:
            self.reorder_ttd_pdf(file_path)
        except Exception:
            pass
        dir_ = os.path.dirname(file_path)
        new_pdf = os.path.join(dir_, f"{nip}.pdf")
        ok = self._safe_rename(file_path, new_pdf)
        if ok:
            with self._lock:
                self.review_queue = [r for r in self.review_queue if r['file_path'] != file_path]
            self.log(f"Review resolved: -> {nip}.pdf")
        return ok

    def _ensure_pdf_a(self, path_a: str, nip: str):
        """Memastikan file Kontrak Depan (Folder A) berbentuk PDF.
        Jika aslinya berupa Word (.docx/.doc), gunakan cache PDF yang sudah ada atau lakukan konversi on-demand."""
        if not path_a or not os.path.exists(path_a):
            return None
        ext = Path(path_a).suffix.lower()
        if ext == '.pdf':
            return path_a

        dir_ = os.path.dirname(path_a)
        candidate_pdf = os.path.join(dir_, f"{nip}.pdf")
        if os.path.exists(candidate_pdf):
            try:
                reader = PdfReader(candidate_pdf)
                if len(reader.pages) > 0:
                    return candidate_pdf
            except Exception:
                pass

        self.log(f"Mengonversi Word ke PDF untuk NIP {nip}: {os.path.basename(path_a)}")
        temp_converted = self.convert_word_to_pdf(path_a)
        if temp_converted and os.path.exists(temp_converted):
            try:
                shutil.copy2(temp_converted, candidate_pdf)
                self.unblock_file(candidate_pdf)
                try:
                    os.remove(temp_converted)
                except Exception:
                    pass
                return candidate_pdf
            except Exception as e:
                self.log(f"Gagal menyimpan cache PDF untuk {nip}: {e}", 'warning')
                return temp_converted
        return None

    def scan_folder_a(self) -> dict:
        folder_a = self.config.get('folder_a', '')
        result = {}
        if not folder_a or not os.path.isdir(folder_a):
            return result
        for root, _, files in os.walk(folder_a):
            for f in files:
                if self.is_temp_file(f):
                    continue
                ext = Path(f).suffix.lower()
                if ext not in ('.pdf', '.docx', '.doc'):
                    continue
                m = re.search(r'(?:^|\D)(\d{18})(?:\D|$)', f)
                nip = m.group(1) if m else None
                if not nip:
                    continue
                dinas = os.path.relpath(root, folder_a)
                if dinas == '.':
                    dinas = ''
                full_path = os.path.join(root, f)
                if nip not in result or (ext == '.pdf' and result[nip]['path'].lower().endswith(('.docx', '.doc'))):
                    result[nip] = {'path': full_path, 'dinas': dinas, 'is_docx': ext in ('.docx', '.doc')}
        return result

    def scan_folder_b(self) -> dict:
        folder_b = self.config.get('folder_b', '')
        result = {}
        if not folder_b or not os.path.isdir(folder_b):
            return result
        for root, _, files in os.walk(folder_b):
            for f in files:
                if self.is_temp_file(f):
                    continue
                if not f.lower().endswith('.pdf'):
                    continue
                p = os.path.join(root, f)
                m = re.search(r'(?:^|\D)(\d{18})(?:\D|$)', f)
                nip = m.group(1) if m else None
                if not nip:
                    nip = self.extract_nip_from_file(p)
                if not nip:
                    continue

                valid_3_pages = True
                page_count = 0
                try:
                    r = PdfReader(p)
                    page_count = len(r.pages)
                    if page_count != 3:
                        valid_3_pages = False
                except Exception:
                    valid_3_pages = False

                result[nip] = {
                    'path': p,
                    'valid_3_pages': valid_3_pages,
                    'page_count': page_count
                }
        return result

    def run_full_merge(self) -> dict:
        with self._merge_lock:
            return self._run_full_merge_locked()

    def _run_full_merge_locked(self) -> dict:
        folder_c = self.config.get('folder_c', '')
        if not folder_c:
            self.log("Folder C belum dikonfigurasi", 'warning')
            return {}

        nip_a = self.scan_folder_a()
        nip_b = self.scan_folder_b()
        all_nips = set(list(nip_a.keys()) + list(nip_b.keys()))
        status = {}
        mode = self.config.get('merge_mode', 'bkpsdm').lower()
        if mode == 'both':
            mode = 'bupati'

        for nip in all_nips:
            has_a = nip in nip_a
            has_b = nip in nip_b
            dinas = nip_a[nip]['dinas'] if has_a else ''

            if has_a and has_b:
                b_info = nip_b[nip]
                if not b_info.get('valid_3_pages', True):
                    cnt = b_info.get('page_count', 0)
                    msg = f"File TTD bukan 3 lembar (ada {cnt} lembar)"
                    status[nip] = {'status': 'error', 'dinas': dinas, 'message': msg}
                    self.log(f"[GAGAL] {nip}: {msg}", 'error')
                    continue

                raw_path_a = nip_a[nip]['path']
                path_a = self._ensure_pdf_a(raw_path_a, nip)
                if not path_a:
                    msg = f"Gagal menyiapkan PDF Kontrak Depan ({os.path.basename(raw_path_a)})"
                    status[nip] = {'status': 'error', 'dinas': dinas, 'message': msg}
                    self.log(f"[GAGAL] {nip}: {msg}", 'error')
                    continue

                path_b = b_info['path']

                tasks = []
                if mode == 'bkpsdm':
                    out_p = os.path.join(folder_c, dinas, f"{nip}.pdf") if dinas else os.path.join(folder_c, f"{nip}.pdf")
                    tasks.append((out_p, [0, 1, 2], "BKPSDM"))
                elif mode == 'pegawai':
                    out_p = os.path.join(folder_c, dinas, f"{nip}.pdf") if dinas else os.path.join(folder_c, f"{nip}.pdf")
                    tasks.append((out_p, [2], "Pegawai"))
                else:  # bupati (Salinan Bupati: lembar materai Bupati)
                    out_p = os.path.join(folder_c, 'Salinan Bupati', dinas, f"{nip}.pdf") if dinas else os.path.join(folder_c, 'Salinan Bupati', f"{nip}.pdf")
                    tasks.append((out_p, [1], "Bupati"))

                all_ok = True
                main_out = tasks[0][0]
                for out_p, pgs, lbl in tasks:
                    need_merge = True
                    if os.path.exists(out_p):
                        out_mt = os.path.getmtime(out_p)
                        a_mt = os.path.getmtime(path_a)
                        b_mt = os.path.getmtime(path_b)
                        if out_mt >= max(a_mt, b_mt):
                            need_merge = False

                    if need_merge:
                        ok = self.merge_pdfs(path_a, path_b, out_p, b_pages=pgs)
                        if ok:
                            self.log(f"[OK] Merged [{lbl}]: {nip} ({dinas or '-'})")
                        else:
                            all_ok = False

                s = 'complete' if all_ok else 'error'
                status[nip] = {'status': s, 'dinas': dinas, 'output': main_out}
                if all_ok:
                    try:
                        self.sync_single_to_share(nip, 'PK', src_pdf=main_out, path_a=path_a, path_b=path_b)
                    except Exception as e:
                        self.log(f"Auto-sync PK ke Share gagal ({nip}): {e}", 'warning')

            elif has_a:
                status[nip] = {'status': 'waiting_ttd', 'dinas': dinas}
                # Bersihkan output usang di Folder C jika berkas TTD di Folder B sudah ditarik/dihapus
                candidates_out = [
                    os.path.join(folder_c, dinas, f"{nip}.pdf") if dinas else os.path.join(folder_c, f"{nip}.pdf"),
                    os.path.join(folder_c, f"{nip}.pdf"),
                    os.path.join(folder_c, 'Salinan Pegawai', dinas, f"{nip}.pdf") if dinas else '',
                    os.path.join(folder_c, 'Salinan Bupati', dinas, f"{nip}.pdf") if dinas else '',
                    os.path.join(folder_c, 'Arsip BKPSDM', dinas, f"{nip}.pdf") if dinas else '',
                ]
                for out_c in candidates_out:
                    if out_c and os.path.exists(out_c):
                        try:
                            os.remove(out_c)
                            self.log(f"Output lama di Folder C dibersihkan karena berkas TTD ditarik/dihapus: {nip}.pdf")
                        except Exception:
                            pass
                try:
                    self.remove_single_from_share(nip, 'PK')
                except Exception:
                    pass
            else:
                status[nip] = {'status': 'waiting_kontrak', 'dinas': ''}
                self.log(f"{nip}: Ada TTD tapi tidak ada Kontrak di Folder A", 'warning')

        if self.on_status_update:
            self.on_status_update(status)

        return status

    def merge_single(self, nip: str) -> bool:
        nip_a = self.scan_folder_a()
        nip_b = self.scan_folder_b()
        if nip not in nip_a or nip not in nip_b:
            return False

        b_info = nip_b[nip]
        if not b_info.get('valid_3_pages', True):
            cnt = b_info.get('page_count', 0)
            self.log(f"[GAGAL] {nip}: File TTD bukan 3 lembar (ada {cnt} lembar), batal merge", 'error')
            return False

        folder_c = self.config.get('folder_c', '')
        dinas = nip_a[nip]['dinas']
        raw_path_a = nip_a[nip]['path']
        path_a = self._ensure_pdf_a(raw_path_a, nip)
        if not path_a:
            self.log(f"[GAGAL] {nip}: Gagal menyiapkan PDF Kontrak Depan", 'error')
            return False

        path_b = b_info['path']
        mode = self.config.get('merge_mode', 'bkpsdm').lower()
        if mode == 'both':
            mode = 'bupati'

        tasks = []
        if mode == 'bkpsdm':
            out_p = os.path.join(folder_c, dinas, f"{nip}.pdf") if dinas else os.path.join(folder_c, f"{nip}.pdf")
            tasks.append((out_p, [0, 1, 2]))
        elif mode == 'pegawai':
            out_p = os.path.join(folder_c, dinas, f"{nip}.pdf") if dinas else os.path.join(folder_c, f"{nip}.pdf")
            tasks.append((out_p, [2]))
        else:  # bupati (Salinan Bupati: lembar materai Bupati)
            out_p = os.path.join(folder_c, 'Salinan Bupati', dinas, f"{nip}.pdf") if dinas else os.path.join(folder_c, 'Salinan Bupati', f"{nip}.pdf")
            tasks.append((out_p, [1]))

        all_ok = True
        for out_p, pgs in tasks:
            ok = self.merge_pdfs(path_a, path_b, out_p, b_pages=pgs)
            if not ok:
                all_ok = False
        if all_ok:
            self.log(f"[OK] Merged ({mode}): {nip}.pdf -> Folder C/{dinas or ''}/")
            try:
                self.sync_single_to_share(nip, 'PK', src_pdf=tasks[0][0], path_a=path_a, path_b=path_b)
            except Exception as e:
                self.log(f"Auto-sync PK ke Share gagal ({nip}): {e}", 'warning')
        return all_ok


    # =========================================================================
    # FITUR PENYATUAN & AUDIT BERKAS SK & PK
    # =========================================================================

    def _resolve_share_dest(self, nip: str, sub_type: str):
        """Hitung direktori & nama file tujuan di Folder Gabungan (Share SK dan PK) untuk 1 NIP."""
        target = self.config.get('folder_gabungan_sk_pk', '').strip()
        if not target or not os.path.isdir(target):
            return None, None, None
        if self.master_df is None:
            self._load_master()
        nama_clean = nip
        dinas = "UNOR LAINNYA"
        if self.master_df is not None:
            m = self.master_df[self.master_df['NIP'] == str(nip)]
            if not m.empty:
                row = m.iloc[0]
                nama_master = str(row['Nama Lengkap']).strip()
                nama_clean = self.clean_nama_tanpa_gelar(nama_master)
                dinas_raw = str(row.get('UNOR Induk', '') or row.get('Dinas', '')).strip()
                dinas = self._resolve_folder_unor(dinas_raw, "")
        clean_dinas = re.sub(r'[\\/*?:"<>|]', '', dinas).strip()
        clean_dinas = ' '.join(clean_dinas.split()) or "UNOR LAINNYA"
        clean_filename = f"{sub_type}_{nip}_{nama_clean}.pdf"
        dest_dir = os.path.join(target, clean_dinas, sub_type)
        return clean_dinas, dest_dir, os.path.join(dest_dir, clean_filename)

    def sync_single_to_share(self, nip: str, sub_type: str, src_pdf: str = None,
                             path_a: str = None, path_b: str = None) -> bool:
        """Sinkronkan otomatis 1 file SK atau PK ke Folder Target Gabungan (Share SK dan PK)."""
        clean_dinas, dest_dir, dest_path = self._resolve_share_dest(nip, sub_type)
        if not dest_path:
            return False
        os.makedirs(dest_dir, exist_ok=True)
        existed = os.path.exists(dest_path)

        # Untuk PK: jika opsi hanya lembar materai pegawai aktif & bahan A+B tersedia, buat versi materai pegawai
        if (sub_type == 'PK' and self.config.get('pk_share_pegawai_only', True)
                and path_a and path_b and os.path.exists(path_a) and os.path.exists(path_b)):
            if existed and os.path.getmtime(dest_path) >= max(os.path.getmtime(path_a), os.path.getmtime(path_b)):
                return True
            ok = self.merge_pdfs(path_a, path_b, dest_path, b_pages=[2])
            if ok:
                self.log(f"[AUTO-SHARE] PK disinkronkan: {os.path.basename(dest_path)} -> {clean_dinas}/PK/")
            return ok

        if not src_pdf or not os.path.exists(src_pdf):
            return False
        if os.path.abspath(src_pdf) == os.path.abspath(dest_path):
            return True
        if existed:
            try:
                s_st, d_st = os.stat(src_pdf), os.stat(dest_path)
                if s_st.st_size == d_st.st_size and d_st.st_mtime >= s_st.st_mtime - 2:
                    return True
            except OSError:
                pass
        shutil.copy2(src_pdf, dest_path)
        self.log(f"[AUTO-SHARE] {sub_type} disinkronkan: {os.path.basename(dest_path)} -> {clean_dinas}/{sub_type}/")
        return True

    def remove_single_from_share(self, nip: str, sub_type: str) -> bool:
        """Hapus file SK/PK usang di Folder Gabungan jika file sumbernya ditarik/dihapus."""
        clean_dinas, dest_dir, dest_path = self._resolve_share_dest(nip, sub_type)
        if not dest_dir or not os.path.isdir(dest_dir):
            return False
        removed = False
        for fn in os.listdir(dest_dir):
            if fn.lower().endswith('.pdf') and str(nip) in fn:
                try:
                    os.remove(os.path.join(dest_dir, fn))
                    self.log(f"[AUTO-SHARE] {sub_type} usang dihapus dari Share: {clean_dinas}/{sub_type}/{fn}")
                    removed = True
                except Exception:
                    pass
        return removed

    def extract_nip_from_file(self, file_path: str):
        """Mengekstrak 18 digit NIP dari nama file atau teks di dalam dokumen PDF."""
        fname = os.path.basename(file_path)
        m = re.search(r'(?:^|\D)(\d{18})(?:\D|$)', fname)
        if m:
            return m.group(1)

        if file_path.lower().endswith('.pdf') and os.path.exists(file_path):
            try:
                txt = self._extract_native(file_path)
                if not txt or len(txt.strip()) < 20:
                    txt = self._extract_ocr(file_path, page_num=1)
                nip = self.extract_nip(txt) if txt else None
                if nip:
                    return nip
            except Exception:
                pass

        stem = Path(file_path).stem
        cleaned = re.sub(r'^(?:PK|SK|SURAT|PERJANJIAN|KERJA|KONTRAK|PPPK|PARUH|WAKTU)[\s_-]+', '', stem, flags=re.IGNORECASE).strip()
        cleaned = re.sub(r'[\s_-]+(?:PK|SK|SIGNED|TTD)$', '', cleaned, flags=re.IGNORECASE).strip()
        if cleaned and self.master_df is not None:
            cands = self.lookup_nip(cleaned)
            if len(cands) == 1:
                return cands[0]['nip']

        return None

    def organize_sk_pk(self, source_sk: str, source_pk: str, target_folder: str,
                       move_files: bool = False, on_progress = None,
                       prune_orphans: bool = True, pk_pegawai_only: bool = True) -> dict:
        """Menata berkas SK dan PK ke dalam struktur baru:
        Target / [Nama Dinas] / SK / SK_[NIP]_[Nama].pdf
        Target / [Nama Dinas] / PK / PK_[NIP]_[Nama].pdf
        """
        if not target_folder:
            raise ValueError("Folder target gabungan belum ditentukan.")

        os.makedirs(target_folder, exist_ok=True)
        if self.master_df is None:
            self._load_master()

        sk_files = []
        if source_sk and os.path.isdir(source_sk):
            for root, _, files in os.walk(source_sk):
                for f in files:
                    if f.lower().endswith('.pdf') and not self.is_temp_file(f):
                        sk_files.append(os.path.join(root, f))

        pk_files = []
        if source_pk and os.path.isdir(source_pk):
            for root, _, files in os.walk(source_pk):
                for f in files:
                    if f.lower().endswith('.pdf') and not self.is_temp_file(f):
                        pk_files.append(os.path.join(root, f))

        # Mode "PK hanya lembar materai pegawai": salinan PK di folder gabungan dibuat dari
        # Kontrak Depan (Folder A) + lembar ke-3 TTD (Folder B), bukan dari arsip 3 lembar.
        # Jika Folder A/B tidak lengkap untuk NIP tsb, PK asli disalin apa adanya (fallback).
        gen_pk = {}
        if pk_pegawai_only and not move_files and pk_files:
            nip_a_map = self.scan_folder_a()
            nip_b_map = self.scan_folder_b()
            by_nip = {}
            others = []
            for p_ in pk_files:
                n_ = self.extract_nip_from_file(p_)
                if n_:
                    by_nip.setdefault(n_, []).append(p_)
                else:
                    others.append(p_)
            new_pk = list(others)
            for n_, plist in by_nip.items():
                if (n_ in nip_a_map and n_ in nip_b_map
                      and nip_b_map[n_].get('valid_3_pages', True)):
                    pa = self._ensure_pdf_a(nip_a_map[n_]['path'], n_)
                    if pa:
                        gen_pk[plist[0]] = (pa, nip_b_map[n_]['path'])
                    new_pk.append(plist[0])
                else:
                    new_pk.extend(plist[:1])
            pk_files = new_pk

        total_files = len(sk_files) + len(pk_files)
        current_idx = 0

        res = {
            'sk_copied': 0,
            'pk_copied': 0,
            'sk_skipped': 0,
            'pk_skipped': 0,
            'sk_updated': 0,
            'pk_updated': 0,
            'sk_pruned': 0,
            'pk_pruned': 0,
            'errors': [],
            'target_folder': target_folder
        }

        expected_dests = set()

        def _process_item(src_p: str, sub_type: str):
            nonlocal current_idx
            current_idx += 1
            fname = os.path.basename(src_p)
            if on_progress:
                on_progress(current_idx, total_files, f"Memproses {sub_type}: {fname}")

            nip = self.extract_nip_from_file(src_p)
            nama_clean = Path(src_p).stem
            dinas = "UNOR LAINNYA"

            if nip and self.master_df is not None:
                m = self.master_df[self.master_df['NIP'] == str(nip)]
                if not m.empty:
                    row = m.iloc[0]
                    nama_master = str(row['Nama Lengkap']).strip()
                    nama_clean = self.clean_nama_tanpa_gelar(nama_master)
                    dinas_raw = str(row.get('UNOR Induk', '') or row.get('Dinas', '')).strip()
                    dinas = self._resolve_folder_unor(dinas_raw, "")

            if nip:
                nama_clean = re.sub(r'^(?:SK|PK)[\s_-]+', '', nama_clean, flags=re.IGNORECASE)
                nama_clean = re.sub(rf'(?:^|\D){re.escape(nip)}(?:\D|$)', ' ', nama_clean)
                nama_clean = ' '.join(nama_clean.split()).strip('_- ')

            clean_dinas = re.sub(r'[\\/*?:"<>|]', '', dinas).strip()
            clean_dinas = ' '.join(clean_dinas.split()) or "UNOR LAINNYA"
            clean_filename = f"{sub_type}_{nip}_{nama_clean}.pdf" if nip else fname

            dest_dir = os.path.join(target_folder, clean_dinas, sub_type)
            os.makedirs(dest_dir, exist_ok=True)
            dest_path = os.path.join(dest_dir, clean_filename)
            expected_dests.add(os.path.normcase(os.path.abspath(dest_path)))

            # Migrasi otomatis jika file di target masih menggunakan nama lama tanpa prefix SK_/PK_
            if nip:
                old_filename = f"{nip}_{nama_clean}.pdf"
                old_dest_path = os.path.join(dest_dir, old_filename)
                if not os.path.exists(dest_path) and os.path.exists(old_dest_path):
                    try:
                        os.rename(old_dest_path, dest_path)
                        self.log(f"[MIGRASI] Nama disesuaikan: {old_filename} -> {clean_filename}")
                    except Exception as e:
                        self.log(f"Gagal migrasi nama file {old_filename}: {e}", 'warning')

            if os.path.abspath(src_p) == os.path.abspath(dest_path):
                if sub_type == 'SK':
                    res['sk_skipped'] += 1
                else:
                    res['pk_skipped'] += 1
                return

            existed = os.path.exists(dest_path)
            if sub_type == 'PK' and src_p in gen_pk:
                pa, pb = gen_pk[src_p]
                try:
                    if existed and os.path.getmtime(dest_path) >= max(os.path.getmtime(pa), os.path.getmtime(pb)):
                        res['pk_skipped'] += 1
                        return
                    if self.merge_pdfs(pa, pb, dest_path, b_pages=[2]):
                        res['pk_copied'] += 1
                        if existed:
                            res['pk_updated'] += 1
                        self.log(f"[OK] PK (materai pegawai) dibuat: {clean_filename} -> {clean_dinas}/PK/")
                    else:
                        res['errors'].append(f"{fname}: gagal membuat PK materai pegawai")
                except Exception as ex:
                    res['errors'].append(f"{fname}: {ex}")
                return

            if existed and not move_files:
                try:
                    s_st, d_st = os.stat(src_p), os.stat(dest_path)
                    if s_st.st_size == d_st.st_size and d_st.st_mtime >= s_st.st_mtime - 2:
                        res['sk_skipped' if sub_type == 'SK' else 'pk_skipped'] += 1
                        return
                except OSError:
                    pass

            try:
                if move_files:
                    ok = self._safe_rename(src_p, dest_path)
                else:
                    shutil.copy2(src_p, dest_path)
                    ok = True

                if ok:
                    if sub_type == 'SK':
                        res['sk_copied'] += 1
                        if existed:
                            res['sk_updated'] += 1
                    else:
                        res['pk_copied'] += 1
                        if existed:
                            res['pk_updated'] += 1
                    self.log(f"[OK] {sub_type} disalin: {clean_filename} -> {clean_dinas}/{sub_type}/")
                else:
                    res['errors'].append(f"{fname}: Gagal memindahkan ke {dest_path}")
            except Exception as ex:
                err_msg = f"{fname}: {ex}"
                res['errors'].append(err_msg)
                self.log(f"Error {sub_type}: {err_msg}", 'error')

        for sk_p in sk_files:
            _process_item(sk_p, 'SK')

        for pk_p in pk_files:
            _process_item(pk_p, 'PK')

        # Hapus file yatim di folder gabungan (tidak lagi ada di master).
        # Hanya untuk mode salin, hanya PDF di [Dinas]/SK atau [Dinas]/PK,
        # dan hanya jika sumber tipe tsb terbaca (cegah hapus massal saat drive offline).
        if prune_orphans and not move_files:
            prune_types = set()
            if sk_files:
                prune_types.add('SK')
            if pk_files:
                prune_types.add('PK')
            tgt_abs = os.path.abspath(target_folder)
            for dinas_name in os.listdir(tgt_abs):
                dinas_dir = os.path.join(tgt_abs, dinas_name)
                if not os.path.isdir(dinas_dir):
                    continue
                for st in prune_types:
                    sub_dir = os.path.join(dinas_dir, st)
                    if not os.path.isdir(sub_dir):
                        continue
                    for fn in os.listdir(sub_dir):
                        fp = os.path.join(sub_dir, fn)
                        if (not os.path.isfile(fp) or not fn.lower().endswith('.pdf')
                                or self.is_temp_file(fn)):
                            continue
                        if os.path.normcase(os.path.abspath(fp)) in expected_dests:
                            continue
                        try:
                            os.remove(fp)
                            res['sk_pruned' if st == 'SK' else 'pk_pruned'] += 1
                            self.log(f"[PRUNE] File yatim dihapus: {dinas_name}/{st}/{fn}", 'warning')
                        except Exception as ex:
                            res['errors'].append(f"{fn}: gagal hapus file yatim ({ex})")

        self.log(f"Penyatuan Selesai: {res['sk_copied']} SK, {res['pk_copied']} PK diproses ke {target_folder}")
        return res

    def audit_kelengkapan(self, target_folder: str = None, source_sk: str = None, source_pk: str = None) -> dict:
        """Memeriksa kelengkapan berkas SK dan PK terhadap 725 data master pegawai."""
        if self.master_df is None:
            self._load_master()
        if self.master_df is None or self.master_df.empty:
            raise ValueError("Data Master Pegawai belum dimuat.")

        sk_map = {}
        pk_map = {}
        nip_pattern = re.compile(r'(?:^|\D)(\d{18})(?:\D|$)')

        if target_folder and os.path.isdir(target_folder):
            for root, _, files in os.walk(target_folder):
                parts = [p.upper() for p in Path(root).parts]
                is_sk_dir = 'SK' in parts
                is_pk_dir = 'PK' in parts
                for f in files:
                    if f.lower().endswith('.pdf') and not self.is_temp_file(f):
                        m = nip_pattern.search(f)
                        nip = m.group(1) if m else None
                        full_p = os.path.join(root, f)
                        if is_sk_dir and nip:
                            sk_map[nip] = full_p
                        elif is_pk_dir and nip:
                            pk_map[nip] = full_p
                        elif nip:
                            if 'SK' in f.upper():
                                sk_map[nip] = full_p
                            elif 'PK' in f.upper() or 'PERJANJIAN' in f.upper():
                                pk_map[nip] = full_p

        if source_sk and os.path.isdir(source_sk):
            for root, _, files in os.walk(source_sk):
                for f in files:
                    if f.lower().endswith('.pdf') and not self.is_temp_file(f):
                        m = nip_pattern.search(f)
                        if m:
                            nip = m.group(1)
                            if nip not in sk_map:
                                sk_map[nip] = os.path.join(root, f)

        if source_pk and os.path.isdir(source_pk):
            for root, _, files in os.walk(source_pk):
                for f in files:
                    if f.lower().endswith('.pdf') and not self.is_temp_file(f):
                        m = nip_pattern.search(f)
                        if m:
                            nip = m.group(1)
                            if nip not in pk_map:
                                pk_map[nip] = os.path.join(root, f)

        from collections import defaultdict
        pegawai_details = []
        dinas_summary = defaultdict(lambda: {
            'total': 0, 'sk': 0, 'pk': 0, 'lengkap': 0, 'kurang': 0
        })

        tot_master = len(self.master_df)
        tot_sk = 0
        tot_pk = 0
        tot_lengkap = 0
        tot_kurang = 0

        for idx, row in self.master_df.iterrows():
            nip = str(row['NIP']).strip()
            nama = str(row['Nama Lengkap']).strip()
            raw_dinas = str(row.get('UNOR Induk', '') or row.get('Dinas', '')).strip()
            resolved_dinas = self._resolve_folder_unor(raw_dinas, "")

            has_sk = nip in sk_map
            sk_p = sk_map.get(nip, '')
            has_pk = nip in pk_map
            pk_p = pk_map.get(nip, '')

            if has_sk and has_pk:
                status = 'Lengkap'
                tot_lengkap += 1
            elif has_sk and not has_pk:
                status = 'Kurang PK'
                tot_kurang += 1
            elif not has_sk and has_pk:
                status = 'Kurang SK'
                tot_kurang += 1
            else:
                status = 'Belum Ada'
                tot_kurang += 1

            if has_sk:
                tot_sk += 1
            if has_pk:
                tot_pk += 1

            ds = dinas_summary[resolved_dinas]
            ds['total'] += 1
            if has_sk:
                ds['sk'] += 1
            if has_pk:
                ds['pk'] += 1
            if has_sk and has_pk:
                ds['lengkap'] += 1
            else:
                ds['kurang'] += 1

            pegawai_details.append({
                'no': len(pegawai_details) + 1,
                'nip': nip,
                'nama': nama,
                'dinas': resolved_dinas,
                'has_sk': has_sk,
                'sk_path': sk_p,
                'has_pk': has_pk,
                'pk_path': pk_p,
                'status': status
            })

        per_dinas = []
        for dname in sorted(dinas_summary.keys()):
            ds = dinas_summary[dname]
            pct = (ds['lengkap'] / ds['total'] * 100.0) if ds['total'] > 0 else 0.0
            per_dinas.append({
                'no': len(per_dinas) + 1,
                'dinas': dname,
                'total': ds['total'],
                'sk': ds['sk'],
                'pk': ds['pk'],
                'lengkap': ds['lengkap'],
                'kurang': ds['kurang'],
                'persen': f"{pct:.1f}%"
            })

        return {
            'summary': {
                'total_master': tot_master,
                'total_sk': tot_sk,
                'total_pk': tot_pk,
                'total_lengkap': tot_lengkap,
                'total_kurang': tot_kurang,
            },
            'per_dinas': per_dinas,
            'details': pegawai_details,
            'sk_map': sk_map,
            'pk_map': pk_map,
        }

    def export_audit_excel(self, audit_data: dict, out_xlsx_path: str) -> bool:
        """Mengekspor laporan audit kelengkapan SK & PK ke dalam file Excel terformat."""
        import openpyxl
        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
        from openpyxl.utils import get_column_letter

        try:
            wb = openpyxl.Workbook()

            header_fill = PatternFill(start_color='2C3E50', end_color='2C3E50', fill_type='solid')
            header_font = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
            total_fill = PatternFill(start_color='ECF0F1', end_color='ECF0F1', fill_type='solid')
            total_font = Font(name='Calibri', size=11, bold=True, color='2C3E50')
            thin_border = Border(
                left=Side(style='thin', color='BDC3C7'),
                right=Side(style='thin', color='BDC3C7'),
                top=Side(style='thin', color='BDC3C7'),
                bottom=Side(style='thin', color='BDC3C7')
            )
            center_align = Alignment(horizontal='center', vertical='center')

            # Sheet 1: Ringkasan per Dinas
            ws1 = wb.active
            ws1.title = "Ringkasan per Dinas"
            headers1 = ['No', 'Nama Dinas / UNOR Induk', 'Total Pegawai', 'SK Ada', 'PK Ada', 'Lengkap (SK & PK)', 'Kurang (Tertinggal)', 'Persentase']
            ws1.append(headers1)
            for c in range(1, len(headers1) + 1):
                cell = ws1.cell(row=1, column=c)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = center_align

            for row in audit_data.get('per_dinas', []):
                ws1.append([
                    row['no'],
                    row['dinas'],
                    row['total'],
                    row['sk'],
                    row['pk'],
                    row['lengkap'],
                    row['kurang'],
                    row['persen']
                ])
                r_idx = ws1.max_row
                for c in range(1, len(headers1) + 1):
                    ws1.cell(row=r_idx, column=c).border = thin_border
                    if c in (1, 3, 4, 5, 6, 7, 8):
                        ws1.cell(row=r_idx, column=c).alignment = center_align

            # Baris Total
            s = audit_data.get('summary', {})
            tot_master = s.get('total_master', 0)
            tot_l = s.get('total_lengkap', 0)
            tot_pct = f"{(tot_l / tot_master * 100.0):.1f}%" if tot_master > 0 else "0.0%"
            tot_row = ['TOTAL', 'SEMUA DINAS / OPD', tot_master, s.get('total_sk', 0), s.get('total_pk', 0), tot_l, s.get('total_kurang', 0), tot_pct]
            ws1.append(tot_row)
            tot_r_idx = ws1.max_row
            for c in range(1, len(headers1) + 1):
                cell = ws1.cell(row=tot_r_idx, column=c)
                cell.fill = total_fill
                cell.font = total_font
                cell.border = thin_border
                cell.alignment = center_align

            # Sheet 2: Detail 725 Pegawai
            ws2 = wb.create_sheet(title="Detail Seluruh Pegawai")
            headers2 = ['No', 'NIP', 'Nama Lengkap', 'Dinas / UNOR Induk', 'Status SK', 'Status PK', 'Kelengkapan Berkas', 'File SK', 'File PK']
            ws2.append(headers2)
            for c in range(1, len(headers2) + 1):
                cell = ws2.cell(row=1, column=c)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = center_align

            for p in audit_data.get('details', []):
                ws2.append([
                    p['no'],
                    f"'{p['nip']}",
                    p['nama'],
                    p['dinas'],
                    'Ada' if p['has_sk'] else 'Belum Ada',
                    'Ada' if p['has_pk'] else 'Belum Ada',
                    p['status'],
                    os.path.basename(p['sk_path']) if p['sk_path'] else '-',
                    os.path.basename(p['pk_path']) if p['pk_path'] else '-'
                ])
                r_idx = ws2.max_row
                for c in range(1, len(headers2) + 1):
                    ws2.cell(row=r_idx, column=c).border = thin_border
                    if c in (1, 2, 5, 6, 7):
                        ws2.cell(row=r_idx, column=c).alignment = center_align

            # Sheet 3: Khusus Pegawai yang Tertinggal
            ws3 = wb.create_sheet(title="Pegawai Belum Lengkap")
            ws3.append(headers2)
            for c in range(1, len(headers2) + 1):
                cell = ws3.cell(row=1, column=c)
                cell.fill = PatternFill(start_color='C0392B', end_color='C0392B', fill_type='solid')
                cell.font = header_font
                cell.alignment = center_align

            cur_k = 0
            for p in audit_data.get('details', []):
                if p['status'] != 'Lengkap':
                    cur_k += 1
                    ws3.append([
                        cur_k,
                        f"'{p['nip']}",
                        p['nama'],
                        p['dinas'],
                        'Ada' if p['has_sk'] else 'Belum Ada',
                        'Ada' if p['has_pk'] else 'Belum Ada',
                        p['status'],
                        os.path.basename(p['sk_path']) if p['sk_path'] else '-',
                        os.path.basename(p['pk_path']) if p['pk_path'] else '-'
                    ])
                    r_idx = ws3.max_row
                    for c in range(1, len(headers2) + 1):
                        ws3.cell(row=r_idx, column=c).border = thin_border
                        if c in (1, 2, 5, 6, 7):
                            ws3.cell(row=r_idx, column=c).alignment = center_align

            for ws in (ws1, ws2, ws3):
                for col in ws.columns:
                    col_letter = get_column_letter(col[0].column)
                    max_len = max(len(str(cell.value or '')) for cell in col)
                    ws.column_dimensions[col_letter].width = min(max(max_len + 3, 10), 50)

            os.makedirs(os.path.dirname(out_xlsx_path), exist_ok=True)
            wb.save(out_xlsx_path)
            wb.close()
            self.log(f"Laporan audit berhasil diekspor ke: {out_xlsx_path}")
            return True
        except Exception as e:
            self.log(f"Gagal ekspor laporan audit: {e}", 'error')
            return False

    def mark_audit_to_master(self, audit_data: dict) -> int:
        """Menambahkan / memperbarui kolom penanda status SK & PK pada master_pegawai.xlsx."""
        import openpyxl
        with self._master_lock:
            try:
                wb = openpyxl.load_workbook(self.master_path)
                ws = wb.active

                headers = {str(ws.cell(row=1, column=c).value or '').strip().upper(): c
                           for c in range(1, ws.max_column + 1)}
                nip_c = next((c for h, c in headers.items() if 'NIP' in h), None)
                if not nip_c:
                    wb.close()
                    return 0

                col_sk = headers.get('BERKAS SK')
                if not col_sk:
                    col_sk = ws.max_column + 1
                    ws.cell(row=1, column=col_sk, value='BERKAS SK')
                    ws.column_dimensions[openpyxl.utils.get_column_letter(col_sk)].width = 16

                col_pk = headers.get('BERKAS PK')
                if not col_pk:
                    col_pk = ws.max_column + 1
                    ws.cell(row=1, column=col_pk, value='BERKAS PK')
                    ws.column_dimensions[openpyxl.utils.get_column_letter(col_pk)].width = 16

                col_status = headers.get('KELENGKAPAN BERKAS')
                if not col_status:
                    col_status = ws.max_column + 1
                    ws.cell(row=1, column=col_status, value='KELENGKAPAN BERKAS')
                    ws.column_dimensions[openpyxl.utils.get_column_letter(col_status)].width = 22

                details_map = {p['nip']: p for p in audit_data.get('details', [])}
                updated = 0

                for r in range(2, ws.max_row + 1):
                    v = str(ws.cell(row=r, column=nip_c).value or '').strip()
                    if v.endswith('.0'):
                        v = v[:-2]
                    p = details_map.get(v)
                    if p:
                        ws.cell(row=r, column=col_sk, value='✔ Ada' if p['has_sk'] else 'Belum Ada')
                        ws.cell(row=r, column=col_pk, value='✔ Ada' if p['has_pk'] else 'Belum Ada')
                        ws.cell(row=r, column=col_status, value=p['status'])
                        updated += 1

                wb.save(self.master_path)
                wb.close()
                self.log(f"Status kelengkapan SK & PK berhasil ditandai ke master pegawai ({updated} baris)")
                return updated
            except Exception as e:
                self.log(f"Gagal menandai master: {e}", 'error')
                return 0
