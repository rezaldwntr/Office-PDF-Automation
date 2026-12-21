import os
import sys
import json
import logging
import threading
import subprocess
from datetime import datetime
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext

if sys.platform == 'win32':
    if sys.stdout is None:
        sys.stdout = open(os.devnull, 'w', encoding='utf-8')
    if sys.stderr is None:
        sys.stderr = open(os.devnull, 'w', encoding='utf-8')
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
        sys.stderr.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass
    # Cegah munculnya jendela terminal hitam (pdftoppm/pdfinfo/tesseract) di aplikasi GUI .exe
    _orig_popen = subprocess.Popen
    class _HiddenPopen(_orig_popen):
        def __init__(self, args, *pargs, **kwargs):
            cmd_str = args if isinstance(args, str) else (args[0] if args else '')
            if 'explorer' not in str(cmd_str).lower():
                kwargs['creationflags'] = kwargs.get('creationflags', 0) | getattr(subprocess, 'CREATE_NO_WINDOW', 0x08000000)
            super().__init__(args, *pargs, **kwargs)
    subprocess.Popen = _HiddenPopen


def _base():
    if getattr(sys, 'frozen', False):
        exe_dir = os.path.dirname(sys.executable)
        parent_dir = os.path.dirname(os.path.dirname(exe_dir))
        if os.path.exists(os.path.join(parent_dir, 'config.json')):
            return parent_dir
        return exe_dir
    return os.path.dirname(os.path.abspath(__file__))


BASE_DIR = _base()
CONFIG_PATH = os.path.join(BASE_DIR, 'config.json')
LOG_DIR = os.path.join(BASE_DIR, 'logs')
os.makedirs(LOG_DIR, exist_ok=True)

log_filename = os.path.join(LOG_DIR, f"app_{datetime.now().strftime('%Y%m%d')}.log")
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(name)s - %(message)s',
    handlers=[
        logging.FileHandler(log_filename, encoding='utf-8'),
        logging.StreamHandler(sys.stdout),
    ],
)
logger = logging.getLogger('main_app')

DEFAULT_CONFIG = {
    'folder_a': '',
    'folder_b': '',
    'folder_c': '',
    'folder_sk': '',
    'auto_watch_sk': True,
    'sk_match_master': True,
    'sk_group_folder': 'unor',
    'tesseract_path': '',
    'poppler_path': '',
    'ocr_lang': 'ind',
    'debounce_seconds': 3,
    'regex_nip': r'NIP[\s.:]*([0-9]{18})',
    'regex_nama': r"Nama[\s.:]*([A-Za-z\s.,\' ]+)",
    'merge_mode': 'bkpsdm',
}


def load_config():
    if os.path.exists(CONFIG_PATH):
        try:
            with open(CONFIG_PATH, 'r', encoding='utf-8') as f:
                data = json.load(f)
            cfg = DEFAULT_CONFIG.copy()
            cfg.update(data)
            return cfg
        except Exception as e:
            logger.error(f"Gagal baca config: {e}")
    return DEFAULT_CONFIG.copy()


def save_config(cfg):
    with open(CONFIG_PATH, 'w', encoding='utf-8') as f:
        json.dump(cfg, f, indent=2, ensure_ascii=False)


STATUS_LABELS = {
    'complete': ('OK Lengkap', 'green'),
    'waiting_ttd': ('Menunggu TTD', '#e67e00'),
    'waiting_kontrak': ('Menunggu Kontrak', '#c0392b'),
    'error': ('Error', 'red'),
}



def enable_treeview_sort(tree: ttk.Treeview):
    """Aktifkan klik header kolom untuk mengurutkan Ascending (▲) / Descending (▼) secara cerdas."""
    import re as _re
    orig_headers = {col: tree.heading(col, 'text') for col in tree['columns']}
    state = {'col': None, 'desc': False}

    def _parse_key(val):
        s = str(val or '').strip()
        # Persentase (mis. 95.5%)
        m_pct = _re.fullmatch(r'([+-]?\d+(?:[.,]\d+)?)\s*%', s)
        if m_pct:
            return (0, float(m_pct.group(1).replace(',', '.')))
        # Ukuran file (mis. 1.25 MB, 850 KB, 120 B)
        m_sz = _re.fullmatch(r'([+-]?\d+(?:[.,]\d+)?)\s*(B|KB|MB|GB)', s, _re.IGNORECASE)
        if m_sz:
            mult = {'B': 1, 'KB': 1024, 'MB': 1024**2, 'GB': 1024**3}[m_sz.group(2).upper()]
            return (0, float(m_sz.group(1).replace(',', '.')) * mult)
        # Angka murni (kecuali 18 digit NIP agar tetap urut teks/angka konsisten)
        if _re.fullmatch(r'[+-]?\d+(?:[.,]\d+)?', s):
            return (0, float(s.replace(',', '.')))
        return (1, s.lower())

    def _sort(col):
        desc = (not state['desc']) if state['col'] == col else False
        state['col'] = col
        state['desc'] = desc

        items = [(tree.set(iid, col), iid) for iid in tree.get_children('')]
        items.sort(key=lambda pair: _parse_key(pair[0]), reverse=desc)
        for idx, (_, iid) in enumerate(items):
            tree.move(iid, '', idx)

        for c, base_txt in orig_headers.items():
            arrow = (' ▼' if desc else ' ▲') if c == col else ''
            tree.heading(c, text=base_txt + arrow)

    for col in tree['columns']:
        tree.heading(col, command=lambda c=col: _sort(c))

class App(tk.Tk):

    def __init__(self):
        super().__init__()
        self.title('Smart PDF Automation - by rezaldwntr')
        self.geometry('980x680')
        self.minsize(820, 580)
        self.configure(bg='#f0f0f0')

        ico_file = os.path.join(BASE_DIR, 'app_icon.ico')
        if os.path.exists(ico_file):
            try:
                self.iconbitmap(ico_file)
            except Exception:
                pass

        self.config_data = load_config()
        self.processor = None
        self.watcher = None
        self._status_map = {}
        self._bg_thread = None
        self._is_refreshing = False
        self._refresh_pending = False
        self._ttd_alerts = {}

        self._build_ui()
        self._init_processor()

        if self.config_data.get('folder_a') and self.config_data.get('folder_b'):
            self.after(300, self._refresh_status)
            self.after(800, lambda: self._manual_scan(silent=True))

        if self.config_data.get('auto_watch_sk', True) and (self.config_data.get('folder_sk') or (self.config_data.get('folder_a') and self.config_data.get('folder_b'))):
            self.after(1200, self._start_watcher)

        self.protocol('WM_DELETE_WINDOW', self._on_close)

    def _build_ui(self):
        top = tk.Frame(self, bg='#2c3e50', height=52)
        top.pack(fill='x')
        top.pack_propagate(False)

        tk.Label(top, text='Smart PDF Automation',
                 bg='#2c3e50', fg='white',
                 font=('Segoe UI', 13, 'bold')).pack(side='left', padx=16, pady=12)

        self.btn_stop = tk.Button(top, text='Stop Watcher',
                                  bg='#c0392b', fg='white', font=('Segoe UI', 9, 'bold'),
                                  relief='flat', padx=10, pady=4,
                                  command=self._stop_watcher, state='disabled')
        self.btn_stop.pack(side='right', padx=6, pady=10)

        self.btn_start = tk.Button(top, text='Start Watcher',
                                   bg='#27ae60', fg='white', font=('Segoe UI', 9, 'bold'),
                                   relief='flat', padx=10, pady=4,
                                   command=self._start_watcher)
        self.btn_start.pack(side='right', padx=4, pady=10)

        self.btn_scan = tk.Button(top, text='Scan Manual',
                                  bg='#2980b9', fg='white', font=('Segoe UI', 9, 'bold'),
                                  relief='flat', padx=10, pady=4,
                                  command=self._manual_scan)
        self.btn_scan.pack(side='right', padx=4, pady=10)

        self.lbl_watcher = tk.Label(top, text='WATCHER: MATI',
                                    bg='#2c3e50', fg='#e74c3c',
                                    font=('Segoe UI', 9, 'bold'))
        self.lbl_watcher.pack(side='right', padx=10)

        # Banner peringatan nama kembar (muncul otomatis di atas semua tab saat ada antrian Review)
        self.review_banner = tk.Frame(self, bg='#fff3cd', highlightbackground='#e67e22', highlightthickness=1)
        self.lbl_review_banner = tk.Label(
            self.review_banner, text='', bg='#fff3cd', fg='#8a4b08',
            font=('Segoe UI', 9, 'bold'), anchor='w'
        )
        self.lbl_review_banner.pack(side='left', fill='x', expand=True, padx=(10, 6), pady=5)
        tk.Button(
            self.review_banner, text='Buka Tab Review →', bg='#e67e22', fg='white',
            font=('Segoe UI', 8, 'bold'), relief='flat', padx=10, pady=3,
            command=self._open_review_tab
        ).pack(side='right', padx=(0, 8), pady=4)

        # Banner peringatan merah untuk file TTD bermasalah (mis. 3 halaman beda nama / tertukar)
        self.alert_banner = tk.Frame(self, bg='#fdecea', highlightbackground='#e74c3c', highlightthickness=1)
        self.lbl_alert_banner = tk.Label(
            self.alert_banner, text='', bg='#fdecea', fg='#922b21',
            font=('Segoe UI', 9, 'bold'), anchor='w'
        )
        self.lbl_alert_banner.pack(side='left', fill='x', expand=True, padx=(10, 6), pady=5)
        tk.Button(
            self.alert_banner, text='Tutup', bg='#c0392b', fg='white',
            font=('Segoe UI', 8, 'bold'), relief='flat', padx=8, pady=3,
            command=self._clear_ttd_alerts
        ).pack(side='right', padx=(4, 8), pady=4)
        tk.Button(
            self.alert_banner, text='Buka Folder TTD', bg='#e74c3c', fg='white',
            font=('Segoe UI', 8, 'bold'), relief='flat', padx=8, pady=3,
            command=lambda: os.startfile(self.config_data.get('folder_b', '')) if os.path.isdir(self.config_data.get('folder_b', '')) else None
        ).pack(side='right', padx=(0, 4), pady=4)

        nb = ttk.Notebook(self)
        nb.pack(fill='both', expand=True, padx=8, pady=(6, 8))

        self.tab_monitor = tk.Frame(nb, bg='#f9f9f9')
        self.tab_rename_sk = tk.Frame(nb, bg='#f9f9f9')
        self.tab_gabung_sk_pk = tk.Frame(nb, bg='#f9f9f9')
        self.tab_review = tk.Frame(nb, bg='#f9f9f9')
        self.tab_log = tk.Frame(nb, bg='#f9f9f9')
        self.tab_settings = tk.Frame(nb, bg='#f9f9f9')

        nb.add(self.tab_monitor, text='  Monitor Gabung  ')
        nb.add(self.tab_rename_sk, text='  Auto Rename SK  ')
        nb.add(self.tab_gabung_sk_pk, text='  Penyatuan SK & PK  ')
        nb.add(self.tab_review, text='  Review  ')
        nb.add(self.tab_log, text='  Log  ')
        nb.add(self.tab_settings, text='  Pengaturan  ')
        self.nb = nb

        self._build_monitor_tab()
        self._build_rename_sk_tab()
        self._build_gabung_sk_pk_tab()
        self._build_review_tab()
        self._build_log_tab()
        self._build_settings_tab()

        def _on_tab_switch(event=None):
            selected = self.nb.select()
            if selected == str(self.tab_gabung_sk_pk):
                self._start_audit_kelengkapan(silent_error=True)
            elif selected == str(self.tab_monitor):
                self._refresh_status()

        self.nb.bind('<<NotebookTabChanged>>', _on_tab_switch)

    def _build_monitor_tab(self):
        parent = self.tab_monitor

        # Control Bar: Mode Selector
        ctrl_frame = tk.Frame(parent, bg='#f9f9f9', pady=6)
        ctrl_frame.pack(fill='x', padx=8, pady=(6, 0))

        tk.Label(ctrl_frame, text='Mode Penggabungan:', bg='#f9f9f9',
                 font=('Segoe UI', 9, 'bold'), fg='#2c3e50').pack(side='left', padx=(4, 6))

        mode_options = [
            '[Salinan Bupati] Hanya Lembar Materai Bupati',
            '[Arsip BKPSDM] Semua 3 Lembar TTD',
            '[Salinan Pegawai] Hanya Lembar Materai Pegawai',
        ]
        mode_map = {
            'bupati': mode_options[0],
            'both': mode_options[0],
            'bkpsdm': mode_options[1],
            'pegawai': mode_options[2],
        }
        reverse_mode_map = {v: k for k, v in mode_map.items()}

        current_mode = self.config_data.get('merge_mode', 'both')
        self.var_mode = tk.StringVar(value=mode_map.get(current_mode, mode_options[1]))

        def _on_mode_change(event=None):
            val = self.var_mode.get()
            raw_mode = reverse_mode_map.get(val, 'bkpsdm')
            self.config_data['merge_mode'] = raw_mode
            save_config(self.config_data)
            if self.processor:
                self.processor.config['merge_mode'] = raw_mode
            self._gui_log(f'Mode penggabungan diubah ke: {val}', 'info')

        self.cb_mode = ttk.Combobox(ctrl_frame, textvariable=self.var_mode,
                                    values=mode_options, state='readonly', width=45,
                                    font=('Segoe UI', 9))
        self.cb_mode.pack(side='left', padx=4)
        self.cb_mode.bind('<<ComboboxSelected>>', _on_mode_change)

        stats_frame = tk.Frame(parent, bg='#ecf0f1', pady=6)
        stats_frame.pack(fill='x', padx=8, pady=(6, 4))

        self.lbl_total = self._stat_label(stats_frame, 'Total', '0', '#7f8c8d')
        self.lbl_complete = self._stat_label(stats_frame, 'Lengkap', '0', '#27ae60')
        self.lbl_wtd = self._stat_label(stats_frame, 'Tunggu TTD', '0', '#e67e00')
        self.lbl_wk = self._stat_label(stats_frame, 'Tunggu Kontrak', '0', '#c0392b')
        self.lbl_err = self._stat_label(stats_frame, 'Error', '0', 'red')

        # Search & Filter Bar pada Dashboard Monitor Gabung
        search_bar = tk.Frame(parent, bg='#f9f9f9', pady=4)
        search_bar.pack(fill='x', padx=8, pady=(0, 2))

        tk.Label(search_bar, text='🔍 Cari NIP / Nama / Dinas:', bg='#f9f9f9',
                 font=('Segoe UI', 9, 'bold'), fg='#2c3e50').pack(side='left', padx=(2, 6))
        self.var_mon_search = tk.StringVar()
        ent_mon = tk.Entry(search_bar, textvariable=self.var_mon_search, font=('Segoe UI', 9), width=32)
        ent_mon.pack(side='left', padx=(0, 10))
        self.var_mon_search.trace_add('write', lambda *_: self._update_table())

        tk.Label(search_bar, text='Status:', bg='#f9f9f9',
                 font=('Segoe UI', 9, 'bold'), fg='#2c3e50').pack(side='left', padx=(4, 4))
        self.var_mon_status = tk.StringVar(value='Semua')
        cb_st = ttk.Combobox(
            search_bar, textvariable=self.var_mon_status, state='readonly', width=18,
            values=['Semua', 'OK Lengkap', 'Menunggu TTD', 'Menunggu Kontrak', 'Error'],
            font=('Segoe UI', 9)
        )
        cb_st.pack(side='left', padx=(0, 8))
        cb_st.bind('<<ComboboxSelected>>', lambda e: self._update_table())

        def _reset_mon_filter():
            self.var_mon_search.set('')
            self.var_mon_status.set('Semua')

        tk.Button(search_bar, text='Reset', bg='#bdc3c7', fg='#2c3e50',
                  font=('Segoe UI', 8, 'bold'), relief='flat', padx=8, pady=2,
                  command=_reset_mon_filter).pack(side='left')

        self.lbl_mon_shown = tk.Label(search_bar, text='', bg='#f9f9f9', fg='#7f8c8d',
                                      font=('Segoe UI', 8, 'italic'))
        self.lbl_mon_shown.pack(side='right', padx=4)

        cols = ('nip', 'nama', 'dinas', 'status', 'keterangan')
        frame = tk.Frame(parent)
        frame.pack(fill='both', expand=True, padx=8, pady=4)

        self.tree = ttk.Treeview(frame, columns=cols, show='headings',
                                 selectmode='browse', height=18)
        self.tree.heading('nip', text='NIP')
        self.tree.heading('nama', text='Nama Pegawai')
        self.tree.heading('dinas', text='Dinas / Sub-Folder')
        self.tree.heading('status', text='Status')
        self.tree.heading('keterangan', text='Keterangan')
        self.tree.column('nip', width=165, anchor='center')
        self.tree.column('nama', width=185)
        self.tree.column('dinas', width=200)
        self.tree.column('status', width=120, anchor='center')
        self.tree.column('keterangan', width=240)

        vsb = ttk.Scrollbar(frame, orient='vertical', command=self.tree.yview)
        hsb = ttk.Scrollbar(frame, orient='horizontal', command=self.tree.xview)
        self.tree.configure(yscroll=vsb.set, xscroll=hsb.set)
        vsb.pack(side='right', fill='y')
        hsb.pack(side='bottom', fill='x')
        self.tree.pack(side='left', fill='both', expand=True)
        enable_treeview_sort(self.tree)

        self.tree.tag_configure('complete', foreground='#1e8449')
        self.tree.tag_configure('waiting_ttd', foreground='#e67e00')
        self.tree.tag_configure('waiting_kontrak', foreground='#c0392b')
        self.tree.tag_configure('error', foreground='red')

        self.tree.bind('<Double-1>', self._open_output_file)

    def _stat_label(self, parent, title, val, color):
        f = tk.Frame(parent, bg='#ecf0f1')
        f.pack(side='left', padx=14)
        tk.Label(f, text=title, bg='#ecf0f1', fg='#555',
                 font=('Segoe UI', 8)).pack()
        lbl = tk.Label(f, text=val, bg='#ecf0f1', fg=color,
                       font=('Segoe UI', 14, 'bold'))
        lbl.pack()
        return lbl

    def _build_rename_sk_tab(self):
        parent = self.tab_rename_sk

        # Bar 1: Folder Selection
        top_sk = tk.Frame(parent, bg='#ecf0f1', pady=6, padx=12)
        top_sk.pack(fill='x', padx=8, pady=(8, 2))

        tk.Label(top_sk, text='Folder Scan SK:', bg='#ecf0f1',
                 font=('Segoe UI', 9, 'bold'), fg='#2c3e50').pack(side='left', padx=(0, 6))

        self.var_folder_sk = tk.StringVar(value=self.config_data.get('folder_sk', ''))
        e_sk = tk.Entry(top_sk, textvariable=self.var_folder_sk, font=('Segoe UI', 9))
        e_sk.pack(side='left', fill='x', expand=True, padx=4)

        def _choose_sk():
            d = filedialog.askdirectory()
            if d:
                self.var_folder_sk.set(d)
                self.config_data['folder_sk'] = d
                save_config(self.config_data)
                if hasattr(self, 'var_folder_sk_settings'):
                    self.var_folder_sk_settings.set(d)
                if self.processor:
                    self.processor.config['folder_sk'] = d
                self._gui_log(f'Folder SK diset ke: {d}', 'info')
                if self.watcher and self.watcher.is_running:
                    self.watcher.restart_if_running(self.config_data)
                    self._gui_log(f'Watcher beralih memantau: {d}', 'success')
                elif self.var_auto_watch_sk.get():
                    self._start_watcher()

        tk.Button(top_sk, text='Pilih Folder', bg='#e0e0e0', font=('Segoe UI', 9), relief='groove', padx=8,
                  command=_choose_sk).pack(side='left', padx=4)

        # Bar 2: Watcher Controls & Manual Batch
        action_bar = tk.Frame(parent, bg='#f0f4f8', pady=6, padx=12)
        action_bar.pack(fill='x', padx=8, pady=(2, 2))

        self.btn_sk_watch = tk.Button(action_bar, text='▶ Mulai Pantau Otomatis',
                                      bg='#27ae60', fg='white', font=('Segoe UI', 9, 'bold'),
                                      relief='flat', padx=12, pady=5,
                                      command=self._toggle_sk_watcher)
        self.btn_sk_watch.pack(side='left', padx=(0, 10))

        self.lbl_sk_status = tk.Label(action_bar,
                                      text='⚪ Pemantauan Otomatis: MATI (Klik tombol di samping untuk memantau)',
                                      bg='#f0f4f8', fg='#7f8c8d', font=('Segoe UI', 9, 'bold'))
        self.lbl_sk_status.pack(side='left', padx=4)

        self.btn_batch_sk = tk.Button(action_bar, text='🔄 Rename Semua File Sekarang',
                                      bg='#2980b9', fg='white', font=('Segoe UI', 9, 'bold'),
                                      relief='flat', padx=12, pady=5,
                                      command=self._manual_rename_sk)
        self.btn_batch_sk.pack(side='right', padx=4)

        self.btn_check_dup = tk.Button(action_bar, text='🔍 Cek Duplikasi File & Folder',
                                       bg='#e67e22', fg='white', font=('Segoe UI', 9, 'bold'),
                                       relief='flat', padx=12, pady=5,
                                       command=self._open_duplicate_checker)
        self.btn_check_dup.pack(side='right', padx=4)

        self.btn_unblock_sk = tk.Button(action_bar, text='🔓 Buka Kunci Preview',
                                        bg='#16a085', fg='white', font=('Segoe UI', 9, 'bold'),
                                        relief='flat', padx=10, pady=5,
                                        command=self._manual_unblock_sk)
        self.btn_unblock_sk.pack(side='right', padx=4)

        # Bar 3: Options & Guidelines
        opt_bar = tk.Frame(parent, bg='#f9f9f9', padx=12, pady=2)
        opt_bar.pack(fill='x', padx=8, pady=(0, 4))

        self.var_auto_watch_sk = tk.BooleanVar(value=self.config_data.get('auto_watch_sk', True))
        def _on_toggle_auto_watch():
            self.config_data['auto_watch_sk'] = self.var_auto_watch_sk.get()
            save_config(self.config_data)

        chk = tk.Checkbutton(opt_bar, text='Otomatis aktifkan pemantauan saat aplikasi dibuka',
                             variable=self.var_auto_watch_sk, command=_on_toggle_auto_watch,
                             bg='#f9f9f9', font=('Segoe UI', 8))
        chk.pack(side='left')

        lbl_info = tk.Label(opt_bar,
                            text='Format: [NIP]_[NAMA TANPA GELAR].pdf  •  Klik ganda baris untuk membuka file/folder',
                            bg='#f9f9f9', fg='#555', font=('Segoe UI', 8, 'italic'))
        lbl_info.pack(side='right')

        cols = ('waktu', 'asal', 'baru', 'unor', 'status')
        frame_tbl = tk.Frame(parent)
        frame_tbl.pack(fill='both', expand=True, padx=8, pady=4)

        self.tree_sk = ttk.Treeview(frame_tbl, columns=cols, show='headings', selectmode='browse', height=16)
        self.tree_sk.heading('waktu', text='Waktu')
        self.tree_sk.heading('asal', text='File Asal (Scanner)')
        self.tree_sk.heading('baru', text='Nama Baru (NIP_Nama)')
        self.tree_sk.heading('unor', text='UNOR Induk / Subfolder')
        self.tree_sk.heading('status', text='Status')

        self.tree_sk.column('waktu', width=80, anchor='center')
        self.tree_sk.column('asal', width=220)
        self.tree_sk.column('baru', width=280)
        self.tree_sk.column('unor', width=220)
        self.tree_sk.column('status', width=90, anchor='center')

        vsb = ttk.Scrollbar(frame_tbl, orient='vertical', command=self.tree_sk.yview)
        hsb = ttk.Scrollbar(frame_tbl, orient='horizontal', command=self.tree_sk.xview)
        self.tree_sk.configure(yscroll=vsb.set, xscroll=hsb.set)
        vsb.pack(side='right', fill='y')
        hsb.pack(side='bottom', fill='x')
        self.tree_sk.pack(side='left', fill='both', expand=True)
        enable_treeview_sort(self.tree_sk)

        self.tree_sk.tag_configure('success', foreground='#1e8449')
        self.tree_sk.tag_configure('error', foreground='red')
        self.tree_sk.bind('<Double-1>', self._open_sk_file)

    def _build_review_tab(self):
        parent = self.tab_review
        tk.Label(parent,
                 text='File berikut perlu konfirmasi manual (nama kembar atau tulisan tertutup tanda tangan/materai).\n'
                      'Pilih/cari NIP pegawai yang benar lalu klik Konfirmasi.',
                 bg='#f9f9f9', fg='#555', font=('Segoe UI', 9),
                 justify='left').pack(anchor='w', padx=12, pady=(10, 4))

        lf = tk.LabelFrame(parent, text='Antrian Review', bg='#f9f9f9')
        lf.pack(fill='x', padx=12, pady=4)

        self.review_listbox = tk.Listbox(lf, height=6, font=('Courier New', 9))
        self.review_listbox.pack(fill='x', padx=4, pady=4)
        self.review_listbox.bind('<<ListboxSelect>>', self._on_review_select)

        self.review_detail_frame = tk.LabelFrame(parent, text='Detail', bg='#f9f9f9')
        self.review_detail_frame.pack(fill='both', expand=True, padx=12, pady=4)

        self.review_var = tk.StringVar()
        self._review_items = []

        tk.Button(parent, text='Konfirmasi Pilihan NIP',
                  bg='#27ae60', fg='white', font=('Segoe UI', 10, 'bold'),
                  padx=10, pady=6, command=self._confirm_review).pack(pady=8)

    def _build_log_tab(self):
        parent = self.tab_log
        ctrl = tk.Frame(parent, bg='#f9f9f9')
        ctrl.pack(fill='x', padx=8, pady=6)

        tk.Button(ctrl, text='Bersihkan Log', command=self._clear_log,
                  bg='#95a5a6', fg='white', relief='flat', padx=8, pady=3).pack(side='left', padx=4)
        tk.Button(ctrl, text='Ekspor Log', command=self._export_log,
                  bg='#2980b9', fg='white', relief='flat', padx=8, pady=3).pack(side='left', padx=4)

        self.log_text = scrolledtext.ScrolledText(
            parent, height=25, font=('Courier New', 9),
            bg='#1e1e1e', fg='#dcdcdc', insertbackground='white', state='disabled'
        )
        self.log_text.pack(fill='both', expand=True, padx=8, pady=(0, 8))
        self.log_text.tag_configure('success', foreground='#2ecc71')
        self.log_text.tag_configure('warning', foreground='#f39c12')
        self.log_text.tag_configure('error', foreground='#e74c3c')
        self.log_text.tag_configure('info', foreground='#dcdcdc')

    def _build_settings_tab(self):
        parent = self.tab_settings

        canvas = tk.Canvas(parent, bg='#f9f9f9', highlightthickness=0)
        sb = ttk.Scrollbar(parent, orient='vertical', command=canvas.yview)
        canvas.configure(yscrollcommand=sb.set)

        inner = tk.Frame(canvas, bg='#f9f9f9')
        win = canvas.create_window((0, 0), window=inner, anchor='nw')

        canvas.bind('<Configure>', lambda e: canvas.itemconfig(win, width=e.width))
        inner.bind('<Configure>', lambda e: canvas.configure(scrollregion=canvas.bbox('all')))

        sb.pack(side='right', fill='y')
        canvas.pack(side='left', fill='both', expand=True)

        pad = {'padx': 20, 'pady': (10, 4)}

        # Section 1: Lokasi Folder
        tk.Label(inner, text='📁  Lokasi Folder Kerja', bg='#f9f9f9', fg='#2c3e50',
                 font=('Segoe UI', 11, 'bold')).pack(anchor='w', **pad)

        self.var_folder_a = self._folder_row(inner, 'Folder A (Kontrak Depan)', 'folder_a')
        self.var_folder_b = self._folder_row(inner, 'Folder B (Tanda Tangan - flat)', 'folder_b')
        self.var_folder_c = self._folder_row(inner, 'Folder C (Output Hasil Gabung)', 'folder_c')
        self.var_folder_sk_settings = self._folder_row(inner, 'Folder Scan SK (Auto Rename)', 'folder_sk')
        self.var_folder_pk_settings = self._folder_row(inner, 'Folder Sumber PK (Perjanjian Kerja)', 'folder_pk')
        self.var_folder_gabungan_settings = self._folder_row(inner, 'Folder Target Gabungan (SK & PK)', 'folder_gabungan_sk_pk')

        ttk.Separator(inner, orient='horizontal').pack(fill='x', padx=20, pady=16)

        # Section 2: Master Pegawai
        tk.Label(inner, text='📋  Database Master Pegawai (NIP & Nama)', bg='#f9f9f9', fg='#2c3e50',
                 font=('Segoe UI', 11, 'bold')).pack(anchor='w', **pad)

        mf = tk.Frame(inner, bg='#f9f9f9')
        mf.pack(fill='x', padx=20, pady=4)
        tk.Button(mf, text='📂  Buka master_pegawai.xlsx',
                  command=self._open_master, bg='#8e44ad', fg='white',
                  font=('Segoe UI', 9, 'bold'), relief='flat', padx=14, pady=6).pack(side='left', padx=(0, 10))
        tk.Button(mf, text='🔄  Reload Master',
                  command=self._reload_master, bg='#16a085', fg='white',
                  font=('Segoe UI', 9, 'bold'), relief='flat', padx=14, pady=6).pack(side='left')

        ttk.Separator(inner, orient='horizontal').pack(fill='x', padx=20, pady=18)

        # Section 3: Auto-Rename SK
        tk.Label(inner, text='🏷️  Pengaturan Auto-Rename SK', bg='#f9f9f9', fg='#2c3e50',
                 font=('Segoe UI', 11, 'bold')).pack(anchor='w', **pad)
        self._build_sk_options(inner)

        ttk.Separator(inner, orient='horizontal').pack(fill='x', padx=20, pady=18)

        # Section 4: Save button
        btn_save = tk.Button(inner, text='💾  Simpan Pengaturan',
                             command=self._save_settings,
                             bg='#2980b9', fg='white', font=('Segoe UI', 11, 'bold'),
                             relief='flat', padx=26, pady=8)
        btn_save.pack(anchor='w', padx=20, pady=(0, 20))

    def _build_sk_options(self, parent):
        """Opsi Auto-Rename SK (pencocokan master & pengelompokan folder) di tab Pengaturan."""
        box = tk.Frame(parent, bg='#f9f9f9')
        box.pack(fill='x', padx=20, pady=4)

        self.var_sk_match_master = tk.BooleanVar(value=self.config_data.get('sk_match_master', True))

        def _on_toggle_match_master():
            val = self.var_sk_match_master.get()
            self.config_data['sk_match_master'] = val
            save_config(self.config_data)
            if self.processor:
                self.processor.config['sk_match_master'] = val
            self._gui_log(f"Cocokkan Master Pegawai: {'AKTIF' if val else 'NONAKTIF'}", 'info')

        tk.Checkbutton(box, text='Cocokkan Data dengan Master Pegawai (Ambil Nama Resmi & UNOR)',
                       variable=self.var_sk_match_master, command=_on_toggle_match_master,
                       bg='#f9f9f9', font=('Segoe UI', 9)).pack(anchor='w')

        row = tk.Frame(box, bg='#f9f9f9')
        row.pack(fill='x', pady=(6, 0))
        tk.Label(row, text='Pengelompokan File:', bg='#f9f9f9',
                 font=('Segoe UI', 9, 'bold'), fg='#2c3e50').pack(side='left', padx=(0, 6))

        opt_unor = 'Kelompokkan ke Subfolder Berdasarkan UNOR Induk'
        opt_single = 'Gabung Semua di Satu Folder (Tanpa Subfolder)'
        curr_group = self.config_data.get('sk_group_folder', 'unor')
        self.var_sk_group = tk.StringVar(value=opt_unor if curr_group == 'unor' else opt_single)

        def _on_change_group(event=None):
            val = 'unor' if self.var_sk_group.get() == opt_unor else 'single'
            self.config_data['sk_group_folder'] = val
            save_config(self.config_data)
            if self.processor:
                self.processor.config['sk_group_folder'] = val
            mode_lbl = 'Subfolder UNOR Induk' if val == 'unor' else 'Satu Folder (Tanpa Subfolder)'
            self._gui_log(f'Mode pengelompokan SK diubah: {mode_lbl}', 'info')

        cmb = ttk.Combobox(row, textvariable=self.var_sk_group, state='readonly', width=52,
                           font=('Segoe UI', 9), values=(opt_unor, opt_single))
        cmb.bind('<<ComboboxSelected>>', _on_change_group)
        cmb.pack(side='left', padx=4)

        btn_dup_f = tk.Frame(box, bg='#f9f9f9')
        btn_dup_f.pack(fill='x', pady=(10, 2))
        tk.Button(btn_dup_f, text='🔍  Buka Alat Pemeriksa Duplikasi (File & Folder)',
                  bg='#e67e22', fg='white', font=('Segoe UI', 9, 'bold'),
                  relief='flat', padx=14, pady=5,
                  command=self._open_duplicate_checker).pack(side='left')

    def _folder_row(self, parent, label, key):
        var = tk.StringVar(value=self.config_data.get(key, ''))
        f = tk.Frame(parent, bg='#f9f9f9')
        f.pack(fill='x', padx=20, pady=4)
        tk.Label(f, text=label, bg='#f9f9f9', width=28, anchor='w',
                 font=('Segoe UI', 9, 'bold')).pack(side='left')
        tk.Button(f, text='Pilih Folder', font=('Segoe UI', 9), bg='#e0e0e0', relief='groove', padx=8,
                  command=lambda v=var: v.set(filedialog.askdirectory() or v.get())
                  ).pack(side='right', padx=(5, 0))
        tk.Entry(f, textvariable=var, font=('Segoe UI', 9)).pack(side='left', fill='x', expand=True, padx=5)
        return var

    def _init_processor(self):
        try:
            from processor import PDFProcessor
            self.processor = PDFProcessor(self.config_data)
            self.processor.on_log = self._gui_log
            self.processor.on_status_update = self._gui_update_status
            self.processor.on_review_needed = self._gui_review_needed
            self.processor.on_ttd_alert = self._gui_ttd_alert
        except Exception as e:
            messagebox.showerror('Processor Error', f'Gagal inisialisasi processor:\n{e}')

    def _update_watcher_ui(self, is_running: bool):
        if is_running:
            self.lbl_watcher.config(text='WATCHER: AKTIF', fg='#2ecc71')
            self.btn_start.config(state='disabled')
            self.btn_stop.config(state='normal')
            if hasattr(self, 'lbl_sk_status'):
                self.lbl_sk_status.config(
                    text='🟢 Pemantauan Otomatis: AKTIF (Setiap scan baru langsung di-rename)',
                    fg='#1e8449'
                )
            if hasattr(self, 'btn_sk_watch'):
                self.btn_sk_watch.config(text='⏹ Hentikan Pemantauan', bg='#c0392b')
        else:
            self.lbl_watcher.config(text='WATCHER: MATI', fg='#e74c3c')
            self.btn_start.config(state='normal')
            self.btn_stop.config(state='disabled')
            if hasattr(self, 'lbl_sk_status'):
                self.lbl_sk_status.config(
                    text='⚪ Pemantauan Otomatis: MATI (Klik tombol di samping untuk memantau)',
                    fg='#7f8c8d'
                )
            if hasattr(self, 'btn_sk_watch'):
                self.btn_sk_watch.config(text='▶ Mulai Pantau Otomatis', bg='#27ae60')

    def _toggle_sk_watcher(self):
        folder_sk = self.var_folder_sk.get().strip()
        if not self.watcher or not self.watcher.is_running:
            if not folder_sk or not os.path.isdir(folder_sk):
                messagebox.showwarning('Peringatan', 'Pilih Folder Scan SK yang valid terlebih dahulu.')
                return
            self._start_watcher()
        else:
            self._stop_watcher()

    def _start_watcher(self):
        if self.watcher and self.watcher.is_running:
            return
        try:
            from watcher import FolderWatcher
            self.watcher = FolderWatcher(self.config_data, self._on_file_event)
            ok, err = self.watcher.start()
            if ok:
                self._update_watcher_ui(True)
                self._gui_log('Watcher dimulai', 'success')
            else:
                self._update_watcher_ui(False)
                messagebox.showerror('Watcher Error', err)
        except Exception as e:
            self._update_watcher_ui(False)
            messagebox.showerror('Error', str(e))

    def _stop_watcher(self):
        if self.watcher:
            self.watcher.stop()
        self._update_watcher_ui(False)
        self._gui_log('Watcher dihentikan', 'warning')

    def _on_file_event(self, path, event_type, folder_type):
        if not self.processor:
            return
        self._gui_log(f'Event [{folder_type}] {event_type}: {os.path.basename(path)}', 'info')

        if event_type == 'deleted':
            self.after(200, lambda: self._manual_scan(silent=True))
            if hasattr(self, '_start_audit_kelengkapan'):
                self.after(500, lambda: self._start_audit_kelengkapan(silent_error=True))
            return

        def _do():
            import re
            if folder_type == 'A':
                result = self.processor.process_folder_a(path)
                if result.success and result.nip:
                    self.processor.merge_single(result.nip)
                self.after(0, self._refresh_status)
            elif folder_type == 'B':
                result = self.processor.process_folder_b(path)
                if result.success and result.nip:
                    self.processor.merge_single(result.nip)
                self.after(0, self._refresh_status)
            elif folder_type == 'SK':
                if not os.path.exists(path):
                    return
                orig_name = os.path.basename(path)
                stem = Path(path).stem
                if re.match(r'^\d{18}_[A-Z]', stem):
                    group_mode = self.config_data.get('sk_group_folder', 'unor')
                    if group_mode == 'single':
                        return
                    folder_sk_root = self.config_data.get('folder_sk', '').strip()
                    if folder_sk_root and os.path.dirname(os.path.abspath(path)) != os.path.abspath(folder_sk_root):
                        return

                self._gui_log(f'🔔 File scan baru terdeteksi: {orig_name}', 'info')
                result = self.processor.process_rename_sk(path)
                from datetime import datetime
                ts = datetime.now().strftime('%H:%M:%S')
                new_name = getattr(result, 'filename', getattr(result, 'rel_path', result.message)) if result.success else '-'
                unor_name = getattr(result, 'dinas', '') or '-'
                tag = 'success' if result.success else 'error'
                status_txt = 'Sukses' if result.success else 'Gagal'
                self.after(0, lambda: self._add_sk_tree_entry(ts, orig_name, new_name, unor_name, status_txt, tag))
                if result.success:
                    rel_info = f" -> {getattr(result, 'rel_path', new_name)}"
                    self._gui_log(f'✅ Berhasil di-rename: {orig_name}{rel_info}', 'success')
                    if hasattr(self, '_start_audit_kelengkapan'):
                        self.after(500, lambda: self._start_audit_kelengkapan(silent_error=True))
                else:
                    self._gui_log(f'❌ Gagal rename {orig_name}: {result.message}', 'error')

        threading.Thread(target=_do, daemon=True).start()

    def _add_sk_tree_entry(self, waktu, asal, baru, unor, status, tag):
        if hasattr(self, 'tree_sk'):
            self.tree_sk.insert('', 0, values=(waktu, asal, baru, unor, status), tags=(tag,))

    def _open_sk_file(self, event):
        sel = self.tree_sk.selection()
        if not sel:
            return
        item = self.tree_sk.item(sel[0])
        val = item.get('values', [])
        if len(val) >= 3 and val[2] != '-':
            folder_sk = self.var_folder_sk.get().strip()
            baru = str(val[2])
            unor = str(val[3]) if len(val) >= 4 and val[3] != '-' else ''
            candidates = [
                os.path.join(folder_sk, unor, baru) if unor else None,
                os.path.join(folder_sk, baru),
                os.path.join(folder_sk, unor) if unor else None,
                folder_sk
            ]
            for c in candidates:
                if c and os.path.exists(c):
                    os.startfile(c)
                    break

    def _manual_rename_sk(self):
        folder_sk = self.var_folder_sk.get().strip()
        if not folder_sk or not os.path.isdir(folder_sk):
            messagebox.showwarning('Peringatan', 'Pilih Folder Scan SK yang valid terlebih dahulu.')
            return

        self.btn_batch_sk.config(state='disabled', text='Memproses...')
        self._gui_log(f'Memulai rename massal SK di: {folder_sk}', 'info')

        def _run():
            from datetime import datetime
            results = self.processor.scan_and_rename_sk_folder(folder_sk)
            ts = datetime.now().strftime('%H:%M:%S')
            for r in results:
                tag = 'success' if r['status'] == 'success' else 'error'
                status_txt = 'Sukses' if r['status'] == 'success' else 'Gagal'
                self.after(0, lambda r=r, tag=tag, s=status_txt: self._add_sk_tree_entry(
                    ts, r['file_asal'], r['file_baru'], r.get('unor', '-'), s, tag
                ))
            self.after(0, lambda: self.btn_batch_sk.config(state='normal', text='🔄 Rename Semua File Sekarang'))
            success_count = sum(1 for r in results if r['status'] == 'success')
            self._gui_log(f'Selesai rename SK: {success_count} berhasil dari {len(results)} file.', 'success')
            if results:
                messagebox.showinfo('Selesai', f'Rename SK selesai!\n{success_count} file berhasil di-rename.')
            else:
                messagebox.showinfo('Info', 'Tidak ada file SK baru yang perlu di-rename.')

        threading.Thread(target=_run, daemon=True).start()

    def _manual_unblock_sk(self):
        folder_sk = self.var_folder_sk.get().strip()
        if not folder_sk or not os.path.isdir(folder_sk):
            messagebox.showwarning('Peringatan', 'Pilih Folder Scan SK yang valid terlebih dahulu.')
            return

        self.btn_unblock_sk.config(state='disabled', text='Membuka Kunci...')
        self._gui_log(f'Memulai unblock preview PDF di: {folder_sk}', 'info')

        def _run():
            count = self.processor.unblock_folder_pdfs(folder_sk)
            self._gui_log(f'🔓 Berhasil membuka kunci preview untuk {count} file PDF di: {folder_sk}', 'success')
            self.after(0, lambda: self.btn_unblock_sk.config(state='normal', text='🔓 Buka Kunci Preview'))
            self.after(0, lambda: messagebox.showinfo(
                'Buka Kunci Preview Selesai',
                f'Berhasil membuka kunci preview Windows Explorer untuk {count} file PDF!\n\n'
                f'Folder:\n{folder_sk}\n\n'
                f'Sekarang semua file PDF dapat langsung dilihat pratinjaunya di panel Preview File Explorer tanpa peringatan keamanan.'
            ))

        threading.Thread(target=_run, daemon=True).start()

    def _manual_scan(self, silent=False):
        if not self.processor:
            if not silent:
                messagebox.showerror('Error', 'Processor belum siap. Cek pengaturan.')
            return
        if self._bg_thread and self._bg_thread.is_alive():
            if not silent:
                messagebox.showinfo('Info', 'Scan sedang berjalan...')
            return

        self.btn_scan.config(state='disabled', text='Scanning...')
        self._gui_log('Memulai sinkronisasi dan scan file...', 'info')

        def _run():
            import re
            folder_b = self.config_data.get('folder_b', '')
            if folder_b and os.path.isdir(folder_b):
                self._gui_log('Memeriksa file TTD di Folder B...', 'info')
                for root, _, files in os.walk(folder_b):
                    for f in files:
                        if self.processor.is_temp_file(f):
                            continue
                        ext = Path(f).suffix.lower()
                        stem = Path(f).stem
                        if re.fullmatch(r'\d{18}', stem):
                            continue
                        if ext == '.pdf':
                            self.processor.process_folder_b(os.path.join(root, f))

            self._gui_log('Memperbarui status penggabungan...', 'info')
            status = self.processor.run_full_merge()
            self.after(0, lambda: self._refresh_status(status))
            self.after(0, lambda: self.btn_scan.config(state='normal', text='Scan Manual'))
            count_total = len(status)
            count_lengkap = sum(1 for v in status.values() if v.get('status') == 'complete')
            self._gui_log(f'Scan selesai: {count_total} pegawai terdeteksi ({count_lengkap} lengkap).', 'success')

        self._bg_thread = threading.Thread(target=_run, daemon=True)
        self._bg_thread.start()

    def _refresh_status(self, status=None):
        if status is not None:
            self._status_map = status
            self._update_table()
            return
        if not self.processor:
            return
        if self._is_refreshing:
            self._refresh_pending = True
            return
        self._is_refreshing = True
        self._refresh_pending = False

        def _bg():
            try:
                res = self.processor.run_full_merge()
                if res is not None:
                    self.after(0, lambda r=res: self._refresh_status(r))
            finally:
                def _done():
                    self._is_refreshing = False
                    if self._refresh_pending:
                        self._refresh_pending = False
                        self.after(300, self._refresh_status)
                self.after(0, _done)

        threading.Thread(target=_bg, daemon=True).start()

    def _get_nip_name_map(self):
        if getattr(self, '_nip_name_cache', None):
            return self._nip_name_cache
        mp = {}
        if self.processor and self.processor.master_df is not None:
            for _, row in self.processor.master_df.iterrows():
                mp[str(row['NIP']).strip()] = str(row.get('Nama Lengkap', '')).strip()
            self._nip_name_cache = mp
        return mp

    def _update_table(self):
        for item in self.tree.get_children():
            self.tree.delete(item)

        q = self.var_mon_search.get().strip().upper() if hasattr(self, 'var_mon_search') else ''
        st_filter = self.var_mon_status.get() if hasattr(self, 'var_mon_status') else 'Semua'
        nip_names = self._get_nip_name_map()

        total = complete = wtd = wk = err = shown = 0

        for nip, info in sorted(self._status_map.items()):
            s = info.get('status', '')
            nama = nip_names.get(nip, '-')
            dinas = info.get('dinas', '') or '-'
            lbl, _ = STATUS_LABELS.get(s, (s, ''))

            keterangan = ''
            if s == 'complete':
                keterangan = info.get('output', '')
                complete += 1
            elif s == 'waiting_ttd':
                keterangan = 'File TTD belum ada di Folder B'
                wtd += 1
            elif s == 'waiting_kontrak':
                keterangan = 'Kontrak belum ada di Folder A'
                wk += 1
            elif s == 'error':
                keterangan = info.get('message', '')
                err += 1
            total += 1

            if st_filter != 'Semua' and lbl != st_filter:
                continue
            if q and (q not in nip.upper() and q not in nama.upper() and q not in dinas.upper()):
                continue

            self.tree.insert('', 'end', iid=nip,
                             values=(nip, nama, dinas, lbl, keterangan),
                             tags=(s,))
            shown += 1

        self.lbl_total.config(text=str(total))
        self.lbl_complete.config(text=str(complete))
        self.lbl_wtd.config(text=str(wtd))
        self.lbl_wk.config(text=str(wk))
        self.lbl_err.config(text=str(err))
        if hasattr(self, 'lbl_mon_shown'):
            self.lbl_mon_shown.config(text=f'Menampilkan {shown} dari {total} pegawai' if (q or st_filter != 'Semua') else '')

    def _open_output_file(self, event):
        sel = self.tree.selection()
        if not sel:
            return
        nip = sel[0]
        info = self._status_map.get(nip, {})
        out = info.get('output', '')
        if out and os.path.exists(out):
            os.startfile(out)
        else:
            folder_c = self.config_data.get('folder_c', '')
            if folder_c and os.path.isdir(folder_c):
                os.startfile(folder_c)

    def _open_review_tab(self):
        self.nb.select(self.tab_review)
        if self.review_listbox.size() > 0:
            self.review_listbox.selection_clear(0, 'end')
            self.review_listbox.selection_set(0)
            self._on_review_select(None)

    def _update_review_badge(self):
        q = self.processor.review_queue if self.processor else []
        count = len(q)
        if count > 0:
            self.nb.tab(self.tab_review, text=f'  Review ({count}) ⚠  ')
            last = q[-1]
            fname = os.path.basename(last['file_path'])
            self.lbl_review_banner.config(
                text=f"⚠ Ada {count} file TTD perlu konfirmasi manual di tab Review (terbaru: {fname} — {last['nama']})"
            )
            if not self.review_banner.winfo_ismapped():
                self.review_banner.pack(fill='x', padx=8, pady=(6, 0), before=self.nb)
        else:
            self.nb.tab(self.tab_review, text='  Review  ')
            if self.review_banner.winfo_ismapped():
                self.review_banner.pack_forget()

    def _clear_ttd_alerts(self):
        self._ttd_alerts.clear()
        if self.alert_banner.winfo_ismapped():
            self.alert_banner.pack_forget()

    def _gui_ttd_alert(self, file_path, message):
        def _show():
            fname = os.path.basename(file_path)
            self._ttd_alerts[fname] = message
            n = len(self._ttd_alerts)
            if n == 1:
                txt = f"⛔ File TTD ditahan ({fname}): {message}"
            else:
                names = ', '.join(list(self._ttd_alerts.keys())[:4])
                extra = f" (+{n - 4} lainnya)" if n > 4 else ""
                txt = f"⛔ {n} file TTD perlu cek manual ({names}{extra}) — cek tab Log / Folder TTD"
            self.lbl_alert_banner.config(text=txt)
            if not self.alert_banner.winfo_ismapped():
                self.alert_banner.pack(fill='x', padx=8, pady=(6, 0), before=self.nb)
            try:
                self.bell()
            except Exception:
                pass
        self.after(0, _show)

    def _gui_review_needed(self, file_path, nama, candidates):
        self.after(0, lambda: self._add_review_item(file_path, nama, candidates))

    def _add_review_item(self, file_path, nama, candidates):
        display = f"{os.path.basename(file_path)}  ->  '{nama}'"
        existing = self.review_listbox.get(0, 'end')
        if display not in existing:
            self.review_listbox.insert('end', display)
        self._update_review_badge()
        try:
            self.bell()
        except Exception:
            pass

    def _on_review_select(self, event):
        sel = self.review_listbox.curselection()
        if not sel:
            return
        idx = sel[0]
        if self.processor and idx < len(self.processor.review_queue):
            item = self.processor.review_queue[idx]
            self._show_review_detail(item)

    def _show_review_detail(self, item):
        for w in self.review_detail_frame.winfo_children():
            w.destroy()

        hdr = tk.Frame(self.review_detail_frame, bg='#f9f9f9')
        hdr.pack(fill='x', padx=8, pady=4)
        tk.Label(hdr,
                 text=f"File  : {os.path.basename(item['file_path'])}\n"
                      f"Status: {item['nama']}",
                 bg='#f9f9f9', font=('Segoe UI', 9), justify='left').pack(side='left', anchor='w')
        tk.Button(
            hdr, text='👁 Buka PDF', bg='#2980b9', fg='white',
            font=('Segoe UI', 8, 'bold'), relief='flat', padx=10, pady=3,
            command=lambda p=item['file_path']: os.startfile(p) if os.path.exists(p) else None
        ).pack(side='right', padx=4)

        self.review_var.set('')
        self._review_items = item['candidates']
        folder_b = self.config_data.get('folder_b', '')

        def _ttd_tag(nip_str):
            has_ttd = bool(folder_b and os.path.exists(os.path.join(folder_b, f"{nip_str}.pdf")))
            return ('[SUDAH ADA TTD]', '#7f8c8d') if has_ttd else ('[BELUM]', '#1e8449')

        if item['candidates']:
            tk.Label(self.review_detail_frame, text='Saran Kandidat (atau cari manual di bawah jika saran salah):',
                     bg='#f9f9f9', font=('Segoe UI', 9, 'bold')).pack(anchor='w', padx=8)
            for c in item['candidates']:
                tag_txt, fg_col = _ttd_tag(c['nip'])
                tk.Radiobutton(
                    self.review_detail_frame,
                    text=f"  {tag_txt}  {c['nip']}  -  {c['nama']}  ({c.get('dinas', '')})",
                    variable=self.review_var, value=c['nip'],
                    bg='#f9f9f9', fg=fg_col, font=('Segoe UI', 9, 'bold' if tag_txt == '[BELUM]' else 'normal')
                ).pack(anchor='w', padx=16)

        # Selalu tampilkan pencarian manual ke seluruh 725 master agar tidak pernah terkunci pada saran OCR yang keliru
        sbar = tk.Frame(self.review_detail_frame, bg='#f9f9f9')
        sbar.pack(fill='x', padx=8, pady=(8, 4))
        tk.Label(sbar, text='🔍 Cari Nama / NIP Lain di Master:', bg='#f9f9f9',
                 font=('Segoe UI', 9, 'bold'), fg='#2c3e50').pack(side='left', padx=(0, 6))
        q_var = tk.StringVar()
        ent = tk.Entry(sbar, textvariable=q_var, font=('Segoe UI', 9), width=35)
        ent.pack(side='left', fill='x', expand=True)
        if not item['candidates']:
            ent.focus_set()

        res_frame = tk.Frame(self.review_detail_frame, bg='#f9f9f9')
        res_frame.pack(fill='both', expand=True, padx=8, pady=2)

        def _render_search(*_):
            for rw in res_frame.winfo_children():
                rw.destroy()
            q = q_var.get().strip().upper()
            if not q or not self.processor or self.processor.master_df is None:
                tk.Label(res_frame, text='Ketik minimal 2 huruf nama atau angka NIP jika pegawai tidak ada di saran atas...',
                         bg='#f9f9f9', fg='#7f8c8d', font=('Segoe UI', 8, 'italic')).pack(anchor='w', padx=8)
                return
            if len(q) < 2:
                return
            df = self.processor.master_df
            mask = (df['Nama Lengkap'].astype(str).str.upper().str.contains(q, na=False, regex=False)
                    | df['NIP'].astype(str).str.contains(q, na=False, regex=False))
            hits = df[mask].head(10)
            if hits.empty:
                tk.Label(res_frame, text='Tidak ditemukan di data master.',
                         bg='#f9f9f9', fg='#c0392b', font=('Segoe UI', 8, 'italic')).pack(anchor='w', padx=8)
                return
            for _, row in hits.iterrows():
                nip_v = str(row['NIP']).strip()
                nama_v = str(row['Nama Lengkap']).strip()
                dinas_v = str(row.get('UNOR Induk', '') or row.get('Dinas', '')).strip()
                tag_txt, fg_col = _ttd_tag(nip_v)
                tk.Radiobutton(
                    res_frame,
                    text=f"  {tag_txt}  {nip_v}  -  {nama_v}  ({dinas_v})",
                    variable=self.review_var, value=nip_v,
                    bg='#f9f9f9', fg=fg_col, font=('Segoe UI', 9, 'bold' if tag_txt == '[BELUM]' else 'normal')
                ).pack(anchor='w', padx=8)

        q_var.trace_add('write', _render_search)
        _render_search()

    def _confirm_review(self):
        if not self.processor:
            return
        sel = self.review_listbox.curselection()
        if not sel:
            messagebox.showwarning('Peringatan', 'Pilih item dari daftar terlebih dahulu.')
            return
        chosen_nip = self.review_var.get()
        if not chosen_nip:
            messagebox.showwarning('Peringatan', 'Pilih NIP yang benar terlebih dahulu.')
            return

        idx = sel[0]
        item = self.processor.review_queue[idx] if idx < len(self.processor.review_queue) else None
        if not item:
            return

        ok = self.processor.resolve_review(item['file_path'], chosen_nip)
        if ok:
            self.review_listbox.delete(idx)
            for w in self.review_detail_frame.winfo_children():
                w.destroy()
            self._update_review_badge()
            def _bg_merge():
                self.processor.merge_single(chosen_nip)
                self.after(0, self._refresh_status)
            threading.Thread(target=_bg_merge, daemon=True).start()
            messagebox.showinfo('Sukses', f'File berhasil di-rename ke {chosen_nip}.pdf\nPenggabungan berjalan di latar belakang.')

    def _save_settings(self):
        self.config_data.update({
            'folder_a': self.var_folder_a.get().strip(),
            'folder_b': self.var_folder_b.get().strip(),
            'folder_c': self.var_folder_c.get().strip(),
            'folder_sk': self.var_folder_sk_settings.get().strip(),
            'folder_pk': self.var_folder_pk_settings.get().strip() if hasattr(self, 'var_folder_pk_settings') else '',
            'folder_gabungan_sk_pk': self.var_folder_gabungan_settings.get().strip() if hasattr(self, 'var_folder_gabungan_settings') else '',
        })
        if hasattr(self, 'var_folder_sk'):
            self.var_folder_sk.set(self.var_folder_sk_settings.get().strip())
        if hasattr(self, 'var_pk_src') and hasattr(self, 'var_folder_pk_settings'):
            self.var_pk_src.set(self.var_folder_pk_settings.get().strip())
        if hasattr(self, 'var_target_folder') and hasattr(self, 'var_folder_gabungan_settings'):
            self.var_target_folder.set(self.var_folder_gabungan_settings.get().strip())
        save_config(self.config_data)
        self._init_processor()
        messagebox.showinfo('Tersimpan', 'Pengaturan folder berhasil disimpan!\nProcessor telah di-reload.')
        self._gui_log('Pengaturan folder disimpan.', 'success')

    def _open_master(self):
        master = os.path.join(BASE_DIR, 'master_pegawai.xlsx')
        if not os.path.exists(master):
            self._create_master_template(master)
        os.startfile(master)

    def _create_master_template(self, path):
        try:
            import openpyxl
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = 'Master Pegawai'
            ws.append(['NIP', 'Nama Lengkap', 'Alias (Nama di TTD)', 'Dinas', 'UNOR Induk'])
            ws.append(['198801012010011001', 'Ahmad Fauzi, S.Kom', 'Ahmad Fauzi', 'Dinas Kesehatan', 'DINAS KESEHATAN'])
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = 28
            wb.save(path)
            self._gui_log('Template master_pegawai.xlsx dibuat', 'success')
        except Exception as e:
            self._gui_log(f'Gagal buat template: {e}', 'error')

    def _reload_master(self):
        if self.processor:
            self.processor.reload_master()
            messagebox.showinfo('Reload', 'Master pegawai berhasil di-reload.')

    def _gui_log(self, message, level='info'):
        self.after(0, lambda: self._append_log(message, level))

    def _append_log(self, message, level):
        tag = 'success' if any(x in message for x in ('OK', 'berhasil', 'Sukses', 'Merged')) else \
              'warning' if any(x in message for x in ('Menunggu', 'Skip', 'kembar', 'dihentikan')) else \
              'error' if any(x in message for x in ('Gagal', 'Error', 'tidak')) else 'info'
        self.log_text.config(state='normal')
        ts = datetime.now().strftime('%H:%M:%S')
        self.log_text.insert('end', f'[{ts}] {message}\n', tag)
        self.log_text.see('end')
        self.log_text.config(state='disabled')

    def _gui_update_status(self, status):
        self.after(0, lambda: self._refresh_status(status))

    def _clear_log(self):
        self.log_text.config(state='normal')
        self.log_text.delete('1.0', 'end')
        self.log_text.config(state='disabled')

    def _export_log(self):
        path = filedialog.asksaveasfilename(
            defaultextension='.txt',
            filetypes=[('Text files', '*.txt')],
            initialfile=f"log_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
        )
        if path:
            self.log_text.config(state='normal')
            content = self.log_text.get('1.0', 'end')
            self.log_text.config(state='disabled')
            with open(path, 'w', encoding='utf-8') as f:
                f.write(content)
            messagebox.showinfo('Ekspor', f'Log disimpan ke:\n{path}')

    def _open_duplicate_checker(self):
        folder_sk = self.var_folder_sk.get().strip() if hasattr(self, 'var_folder_sk') else ''
        if not folder_sk and hasattr(self, 'config_data'):
            folder_sk = self.config_data.get('folder_sk', '')
        DuplicateCheckerDialog(self, self.processor, default_folder=folder_sk, config_data=self.config_data)

    def _on_close(self):
        if self.watcher and self.watcher.is_running:
            self._stop_watcher()
        self.destroy()


    # =========================================================================
    # TAB: PENYATUAN SK & PK (ORGANISASI BERKAS & AUDIT KELENGKAPAN)
    # =========================================================================

    def _create_card(self, parent, title, val, color):
        f = tk.Frame(parent, bg='white', relief='groove', bd=1, padx=10, pady=6)
        f.pack(side='left', padx=4, fill='both', expand=True)
        tk.Label(f, text=title, bg='white', fg='#7f8c8d', font=('Segoe UI', 8, 'bold')).pack(anchor='w')
        lbl = tk.Label(f, text=val, bg='white', fg=color, font=('Segoe UI', 13, 'bold'))
        lbl.pack(anchor='w')
        return lbl

    def _build_gabung_sk_pk_tab(self):
        parent = self.tab_gabung_sk_pk
        self.audit_cache = None
        self.all_audit_details = []

        # 1. Folder Selection Card
        top_frame = tk.Frame(parent, bg='#ecf0f1', pady=6, padx=12)
        top_frame.pack(fill='x', padx=8, pady=(8, 2))

        # Row 1: Sumber SK
        r1 = tk.Frame(top_frame, bg='#ecf0f1')
        r1.pack(fill='x', pady=2)
        tk.Label(r1, text='Folder Sumber SK:', bg='#ecf0f1', width=18, anchor='w',
                 font=('Segoe UI', 9, 'bold'), fg='#2c3e50').pack(side='left')
        self.var_sk_src = tk.StringVar(value=self.config_data.get('folder_sk', ''))
        tk.Entry(r1, textvariable=self.var_sk_src, font=('Segoe UI', 9)).pack(side='left', fill='x', expand=True, padx=4)
        def _choose_sk_src():
            d = filedialog.askdirectory()
            if d:
                self.var_sk_src.set(d)
        tk.Button(r1, text='Pilih...', bg='#e0e0e0', font=('Segoe UI', 8), relief='groove', padx=6, command=_choose_sk_src).pack(side='left')

        # Row 2: Sumber PK
        r2 = tk.Frame(top_frame, bg='#ecf0f1')
        r2.pack(fill='x', pady=2)
        tk.Label(r2, text='Folder Sumber PK:', bg='#ecf0f1', width=18, anchor='w',
                 font=('Segoe UI', 9, 'bold'), fg='#2c3e50').pack(side='left')
        self.var_pk_src = tk.StringVar(value=self.config_data.get('folder_pk', ''))
        tk.Entry(r2, textvariable=self.var_pk_src, font=('Segoe UI', 9)).pack(side='left', fill='x', expand=True, padx=4)
        def _choose_pk_src():
            d = filedialog.askdirectory()
            if d:
                self.var_pk_src.set(d)
                self.config_data['folder_pk'] = d
                save_config(self.config_data)
                if hasattr(self, 'var_folder_pk_settings'):
                    self.var_folder_pk_settings.set(d)
        tk.Button(r2, text='Pilih...', bg='#e0e0e0', font=('Segoe UI', 8), relief='groove', padx=6, command=_choose_pk_src).pack(side='left')

        # Row 3: Target Gabungan
        r3 = tk.Frame(top_frame, bg='#ecf0f1')
        r3.pack(fill='x', pady=2)
        tk.Label(r3, text='Folder Target Baru:', bg='#ecf0f1', width=18, anchor='w',
                 font=('Segoe UI', 9, 'bold'), fg='#1e8449').pack(side='left')
        self.var_target_folder = tk.StringVar(value=self.config_data.get('folder_gabungan_sk_pk', ''))
        tk.Entry(r3, textvariable=self.var_target_folder, font=('Segoe UI', 9)).pack(side='left', fill='x', expand=True, padx=4)
        def _choose_target():
            d = filedialog.askdirectory()
            if d:
                self.var_target_folder.set(d)
                self.config_data['folder_gabungan_sk_pk'] = d
                save_config(self.config_data)
                if hasattr(self, 'var_folder_gabungan_settings'):
                    self.var_folder_gabungan_settings.set(d)
        tk.Button(r3, text='Pilih...', bg='#e0e0e0', font=('Segoe UI', 8), relief='groove', padx=6, command=_choose_target).pack(side='left')

        # Row 4: Mode Checkbox & Helper note
        r4 = tk.Frame(top_frame, bg='#ecf0f1')
        r4.pack(fill='x', pady=(4, 2))
        self.var_pk_pegawai_only = tk.BooleanVar(value=self.config_data.get('pk_share_pegawai_only', True))
        tk.Checkbutton(r4, text='PK di folder gabungan hanya lembar materai pegawai (tanpa lembar Bupati/Polos)',
                       variable=self.var_pk_pegawai_only, bg='#ecf0f1', font=('Segoe UI', 8)).pack(side='left', padx=(0, 10))
        self.var_move_mode = tk.BooleanVar(value=False)  # selalu mode salin (Copy)
        tk.Label(r4, text='*Format: [Target] / [Dinas] / [SK atau PK] / [SK/PK]_[NIP]_[Nama].pdf',
                 bg='#ecf0f1', fg='#7f8c8d', font=('Segoe UI', 8, 'italic')).pack(side='right')

        # 2. Action Bar
        act_bar = tk.Frame(parent, bg='#f0f4f8', pady=6, padx=12)
        act_bar.pack(fill='x', padx=8, pady=(2, 2))

        self.btn_run_organize = tk.Button(act_bar, text='▶ Mulai Penataan ke Folder Baru',
                                          bg='#2980b9', fg='white', font=('Segoe UI', 9, 'bold'),
                                          relief='flat', padx=12, pady=5,
                                          command=self._start_organize_sk_pk)
        self.btn_run_organize.pack(side='left', padx=(0, 6))

        self.btn_run_audit = tk.Button(act_bar, text='🔍 Audit Kelengkapan (Data Master)',
                                       bg='#27ae60', fg='white', font=('Segoe UI', 9, 'bold'),
                                       relief='flat', padx=12, pady=5,
                                       command=self._start_audit_kelengkapan)
        self.btn_run_audit.pack(side='left', padx=6)

        self.btn_export_audit = tk.Button(act_bar, text='📊 Ekspor Laporan Excel',
                                          bg='#e67e22', fg='white', font=('Segoe UI', 9, 'bold'),
                                          relief='flat', padx=10, pady=5,
                                          command=self._export_audit_excel_action)
        self.btn_export_audit.pack(side='left', padx=6)

        self.btn_mark_master = tk.Button(act_bar, text='📝 Tandai ke Master Pegawai',
                                         bg='#8e44ad', fg='white', font=('Segoe UI', 9, 'bold'),
                                         relief='flat', padx=10, pady=5,
                                         command=self._mark_master_action)
        self.btn_mark_master.pack(side='left', padx=6)

        tk.Button(act_bar, text='📂 Buka Target',
                  bg='#34495e', fg='white', font=('Segoe UI', 9),
                  relief='flat', padx=10, pady=5,
                  command=self._open_target_folder).pack(side='right', padx=4)

        # 3. KPI Summary Cards Bar
        kpi_frame = tk.Frame(parent, bg='#f9f9f9', pady=4, padx=8)
        kpi_frame.pack(fill='x')

        self.kpi_master = self._create_card(kpi_frame, '👥 Total Pegawai Master', '-', '#2c3e50')
        self.kpi_sk = self._create_card(kpi_frame, '📄 Berkas SK Ditemukan', '-', '#2980b9')
        self.kpi_pk = self._create_card(kpi_frame, '📑 Berkas PK Ditemukan', '-', '#e67e22')
        self.kpi_lengkap = self._create_card(kpi_frame, '✅ Lengkap (SK & PK)', '-', '#27ae60')
        self.kpi_kurang = self._create_card(kpi_frame, '⚠️ Kurang / Tertinggal', '-', '#c0392b')

        # Status & Progress Bar
        self.prog_frame_gabung = tk.Frame(parent, bg='#f9f9f9', padx=12, pady=2)
        self.prog_frame_gabung.pack(fill='x')
        self.lbl_gabung_status = tk.Label(self.prog_frame_gabung,
                                          text='Siap. Tentukan folder lalu klik tombol aksi.',
                                          bg='#f9f9f9', fg='#555555', font=('Segoe UI', 9, 'italic'))
        self.lbl_gabung_status.pack(side='left')
        self.prog_gabung = ttk.Progressbar(self.prog_frame_gabung, mode='determinate', length=220)

        # 4. Notebook for Results
        self.nb_gabung = ttk.Notebook(parent)
        self.nb_gabung.pack(fill='both', expand=True, padx=8, pady=(4, 6))

        # Subtab 1: Rekap per Dinas
        tab_rekap = tk.Frame(self.nb_gabung, bg='#ffffff')
        self.nb_gabung.add(tab_rekap, text='  📊 Rekap per Dinas  ')
        self._build_subtab_rekap(tab_rekap)

        # Subtab 2: Pegawai Belum Lengkap
        self.tab_kurang = tk.Frame(self.nb_gabung, bg='#ffffff')
        self.nb_gabung.add(self.tab_kurang, text='  ⚠️ Pegawai Belum Lengkap (0)  ')
        self._build_subtab_kurang(self.tab_kurang)

        # Subtab 3: Detail Seluruh Pegawai
        tab_semua = tk.Frame(self.nb_gabung, bg='#ffffff')
        self.nb_gabung.add(tab_semua, text='  📋 Detail Seluruh Pegawai  ')
        self._build_subtab_semua(tab_semua)

    def _build_subtab_rekap(self, parent):
        cols = ('no', 'dinas', 'total', 'sk', 'pk', 'lengkap', 'kurang', 'persen')
        self.tree_rekap = ttk.Treeview(parent, columns=cols, show='headings', selectmode='browse')
        self.tree_rekap.heading('no', text='No')
        self.tree_rekap.heading('dinas', text='Nama Dinas / UNOR Induk')
        self.tree_rekap.heading('total', text='Total Pegawai')
        self.tree_rekap.heading('sk', text='SK Ada')
        self.tree_rekap.heading('pk', text='PK Ada')
        self.tree_rekap.heading('lengkap', text='Lengkap (SK+PK)')
        self.tree_rekap.heading('kurang', text='Kurang (Tertinggal)')
        self.tree_rekap.heading('persen', text='Persentase')

        self.tree_rekap.column('no', width=45, anchor='center')
        self.tree_rekap.column('dinas', width=340, anchor='w')
        self.tree_rekap.column('total', width=100, anchor='center')
        self.tree_rekap.column('sk', width=80, anchor='center')
        self.tree_rekap.column('pk', width=80, anchor='center')
        self.tree_rekap.column('lengkap', width=120, anchor='center')
        self.tree_rekap.column('kurang', width=130, anchor='center')
        self.tree_rekap.column('persen', width=95, anchor='center')

        sb = ttk.Scrollbar(parent, orient='vertical', command=self.tree_rekap.yview)
        self.tree_rekap.configure(yscrollcommand=sb.set)
        sb.pack(side='right', fill='y')
        self.tree_rekap.pack(side='left', fill='both', expand=True)
        enable_treeview_sort(self.tree_rekap)

    def _build_subtab_kurang(self, parent):
        banner = tk.Frame(parent, bg='#fcf3cf', pady=4, padx=8)
        banner.pack(fill='x')
        tk.Label(banner, text='⚠️ Menampilkan daftar pegawai yang salah satu atau kedua berkasnya (SK/PK) belum ditemukan.',
                 bg='#fcf3cf', fg='#7d6608', font=('Segoe UI', 8, 'bold')).pack(side='left')

        cols = ('no', 'nip', 'nama', 'dinas', 'sk', 'pk', 'status')
        self.tree_kurang = ttk.Treeview(parent, columns=cols, show='headings', selectmode='browse')
        self.tree_kurang.heading('no', text='No')
        self.tree_kurang.heading('nip', text='NIP')
        self.tree_kurang.heading('nama', text='Nama Pegawai')
        self.tree_kurang.heading('dinas', text='Dinas / UNOR Induk')
        self.tree_kurang.heading('sk', text='Status SK')
        self.tree_kurang.heading('pk', text='Status PK')
        self.tree_kurang.heading('status', text='Kekurangan Berkas')

        self.tree_kurang.column('no', width=45, anchor='center')
        self.tree_kurang.column('nip', width=160, anchor='center')
        self.tree_kurang.column('nama', width=220, anchor='w')
        self.tree_kurang.column('dinas', width=260, anchor='w')
        self.tree_kurang.column('sk', width=100, anchor='center')
        self.tree_kurang.column('pk', width=100, anchor='center')
        self.tree_kurang.column('status', width=130, anchor='center')

        sb = ttk.Scrollbar(parent, orient='vertical', command=self.tree_kurang.yview)
        self.tree_kurang.configure(yscrollcommand=sb.set)
        sb.pack(side='right', fill='y')
        self.tree_kurang.pack(side='left', fill='both', expand=True)
        enable_treeview_sort(self.tree_kurang)

        self.tree_kurang.tag_configure('kurang_pk', background='#fef9e7')
        self.tree_kurang.tag_configure('kurang_sk', background='#fdebd0')
        self.tree_kurang.tag_configure('belum_ada', background='#fadbd8')
        self.tree_kurang.bind('<Double-1>', lambda e: self._on_detail_double_click(e, self.tree_kurang))

    def _build_subtab_semua(self, parent):
        filter_bar = tk.Frame(parent, bg='#f9f9f9', pady=4, padx=8)
        filter_bar.pack(fill='x')

        tk.Label(filter_bar, text='Cari Pegawai:', bg='#f9f9f9', font=('Segoe UI', 8, 'bold')).pack(side='left', padx=(0, 4))
        self.var_search_detail = tk.StringVar()
        self.var_search_detail.trace_add('write', lambda *args: self._apply_filter_semua())
        tk.Entry(filter_bar, textvariable=self.var_search_detail, font=('Segoe UI', 8), width=28).pack(side='left', padx=(0, 10))

        tk.Label(filter_bar, text='Filter Status:', bg='#f9f9f9', font=('Segoe UI', 8, 'bold')).pack(side='left', padx=(0, 4))
        self.var_combo_filter = tk.StringVar(value='Semua')
        cb = ttk.Combobox(filter_bar, textvariable=self.var_combo_filter, values=('Semua', 'Lengkap', 'Kurang PK', 'Kurang SK', 'Belum Ada'), state='readonly', width=14, font=('Segoe UI', 8))
        cb.pack(side='left', padx=(0, 10))
        cb.bind('<<ComboboxSelected>>', lambda e: self._apply_filter_semua())

        tk.Label(filter_bar, text='*Tips: Klik ganda baris untuk membuka file/folder', bg='#f9f9f9', fg='#7f8c8d', font=('Segoe UI', 8, 'italic')).pack(side='right')

        cols = ('no', 'nip', 'nama', 'dinas', 'sk', 'pk', 'status')
        self.tree_semua = ttk.Treeview(parent, columns=cols, show='headings', selectmode='browse')
        self.tree_semua.heading('no', text='No')
        self.tree_semua.heading('nip', text='NIP')
        self.tree_semua.heading('nama', text='Nama Pegawai')
        self.tree_semua.heading('dinas', text='Dinas / UNOR Induk')
        self.tree_semua.heading('sk', text='Status SK')
        self.tree_semua.heading('pk', text='Status PK')
        self.tree_semua.heading('status', text='Kelengkapan Berkas')

        self.tree_semua.column('no', width=45, anchor='center')
        self.tree_semua.column('nip', width=160, anchor='center')
        self.tree_semua.column('nama', width=220, anchor='w')
        self.tree_semua.column('dinas', width=260, anchor='w')
        self.tree_semua.column('sk', width=100, anchor='center')
        self.tree_semua.column('pk', width=100, anchor='center')
        self.tree_semua.column('status', width=130, anchor='center')

        sb = ttk.Scrollbar(parent, orient='vertical', command=self.tree_semua.yview)
        self.tree_semua.configure(yscrollcommand=sb.set)
        sb.pack(side='right', fill='y')
        self.tree_semua.pack(side='left', fill='both', expand=True)
        enable_treeview_sort(self.tree_semua)

        self.tree_semua.tag_configure('lengkap', background='#eafaf1')
        self.tree_semua.tag_configure('kurang_pk', background='#fef9e7')
        self.tree_semua.tag_configure('kurang_sk', background='#fdebd0')
        self.tree_semua.tag_configure('belum_ada', background='#fadbd8')
        self.tree_semua.bind('<Double-1>', lambda e: self._on_detail_double_click(e, self.tree_semua))

    def _open_target_folder(self):
        target = self.var_target_folder.get().strip()
        if target and os.path.isdir(target):
            os.startfile(target)
        else:
            messagebox.showwarning('Perhatian', 'Folder target belum ditentukan atau tidak ditemukan.')

    def _start_organize_sk_pk(self):
        src_sk = self.var_sk_src.get().strip()
        src_pk = self.var_pk_src.get().strip()
        target = self.var_target_folder.get().strip()
        is_move = False
        pk_peg_only = self.var_pk_pegawai_only.get()
        self.config_data['pk_share_pegawai_only'] = pk_peg_only
        save_config(self.config_data)

        if not target:
            messagebox.showerror('Kesalahan', 'Silakan pilih Folder Target Baru terlebih dahulu.')
            return

        if not src_sk and not src_pk:
            messagebox.showerror('Kesalahan', 'Silakan pilih setidaknya Folder Sumber SK atau Folder Sumber PK.')
            return

        mode_str = 'Pindahkan (Move)' if is_move else 'Salin (Copy)'
        if not messagebox.askyesno('Konfirmasi Penataan',
                                   f"Apakah Anda yakin ingin menata berkas ke folder target baru:\n{target}\n\n"
                                   f"Mode: {mode_str}\n"
                                   f"Struktur: [Dinas] / SK dan PK"):
            return

        self.btn_run_organize.config(state='disabled')
        self.btn_run_audit.config(state='disabled')
        self.prog_gabung.pack(side='right', padx=10)
        self.prog_gabung['value'] = 0
        self.lbl_gabung_status.config(text="Memulai proses penataan berkas...")

        def _worker():
            try:
                def _prog_cb(cur, tot, msg):
                    pct = (cur / tot * 100.0) if tot > 0 else 0
                    self.after(0, lambda: self._update_organize_progress(cur, tot, pct, msg))

                res = self.processor.organize_sk_pk(src_sk, src_pk, target, move_files=is_move, on_progress=_prog_cb,
                                                      pk_pegawai_only=pk_peg_only)
                self.after(0, lambda: self._on_organize_done(res))
            except Exception as e:
                self.after(0, lambda: self._on_organize_error(str(e)))

        threading.Thread(target=_worker, daemon=True).start()

    def _update_organize_progress(self, cur, tot, pct, msg):
        self.prog_gabung['value'] = pct
        self.lbl_gabung_status.config(text=f"[{cur}/{tot}] {msg}")

    def _on_organize_done(self, res):
        self.btn_run_organize.config(state='normal')
        self.btn_run_audit.config(state='normal')
        self.prog_gabung.pack_forget()
        self.lbl_gabung_status.config(text=f"Penataan Selesai! Disalin: {res['sk_copied']} SK, {res['pk_copied']} PK.")
        messagebox.showinfo('Penataan Berhasil',
                            f"Proses Penataan Berkas Selesai!\n\n"
                            f"Folder Target: {res['target_folder']}\n"
                            f"Berkas SK Berhasil: {res['sk_copied']}\n"
                            f"Berkas PK Berhasil: {res['pk_copied']}\n"
                            f"Diperbarui (master lebih baru): {res.get('sk_updated', 0) + res.get('pk_updated', 0)}\n"
                            f"Dilewati (Sudah sesuai): {res['sk_skipped'] + res['pk_skipped']}\n"
                            f"File yatim dihapus: {res.get('sk_pruned', 0) + res.get('pk_pruned', 0)}\n\n"
                            f"Sekarang menjalankan audit kelengkapan data master...")
        self._start_audit_kelengkapan()

    def _on_organize_error(self, err):
        self.btn_run_organize.config(state='normal')
        self.btn_run_audit.config(state='normal')
        self.prog_gabung.pack_forget()
        self.lbl_gabung_status.config(text=f"Error: {err}")
        messagebox.showerror('Gagal Penataan', f"Terjadi kesalahan saat menata berkas:\n{err}")

    def _start_audit_kelengkapan(self, silent_error=False):
        if getattr(self, '_is_auditing', False):
            return
        target = self.var_target_folder.get().strip() if hasattr(self, 'var_target_folder') else ''
        src_sk = self.var_sk_src.get().strip() if hasattr(self, 'var_sk_src') else ''
        src_pk = self.var_pk_src.get().strip() if hasattr(self, 'var_pk_src') else ''

        if not target and not src_sk and not src_pk:
            return

        self._is_auditing = True
        self.btn_run_audit.config(state='disabled')
        self.lbl_gabung_status.config(text="Memeriksa kelengkapan data master (725 pegawai)...")

        def _worker():
            try:
                res = self.processor.audit_kelengkapan(target_folder=target, source_sk=src_sk, source_pk=src_pk)
                self.after(0, lambda: self._render_audit_results(res))
            except Exception as e:
                if not silent_error:
                    self.after(0, lambda: self._on_audit_error(str(e)))
                else:
                    self.after(0, lambda: self.btn_run_audit.config(state='normal'))
            finally:
                self._is_auditing = False

        threading.Thread(target=_worker, daemon=True).start()

    def _on_audit_error(self, err):
        self.btn_run_audit.config(state='normal')
        self.lbl_gabung_status.config(text=f"Error audit: {err}")
        messagebox.showerror('Gagal Audit', f"Gagal memeriksa kelengkapan master:\n{err}")

    def _render_audit_results(self, res):
        self.btn_run_audit.config(state='normal')
        self.audit_cache = res
        s = res.get('summary', {})

        # 1. Update KPI Cards
        self.kpi_master.config(text=str(s.get('total_master', 0)))
        self.kpi_sk.config(text=f"{s.get('total_sk', 0)} / {s.get('total_master', 0)}")
        self.kpi_pk.config(text=f"{s.get('total_pk', 0)} / {s.get('total_master', 0)}")
        self.kpi_lengkap.config(text=str(s.get('total_lengkap', 0)))
        self.kpi_kurang.config(text=str(s.get('total_kurang', 0)))

        # 2. Update Subtab 1: Rekap per Dinas
        for item in self.tree_rekap.get_children():
            self.tree_rekap.delete(item)
        for r in res.get('per_dinas', []):
            self.tree_rekap.insert('', 'end', values=(
                r['no'], r['dinas'], r['total'], r['sk'], r['pk'], r['lengkap'], r['kurang'], r['persen']
            ))

        # 3. Update Subtab 2: Pegawai Belum Lengkap
        for item in self.tree_kurang.get_children():
            self.tree_kurang.delete(item)
        kurang_count = 0
        for p in res.get('details', []):
            if p['status'] != 'Lengkap':
                kurang_count += 1
                tag = 'belum_ada' if p['status'] == 'Belum Ada' else ('kurang_pk' if p['status'] == 'Kurang PK' else 'kurang_sk')
                self.tree_kurang.insert('', 'end', values=(
                    kurang_count, p['nip'], p['nama'], p['dinas'],
                    '✔ Ada' if p['has_sk'] else '❌ Belum',
                    '✔ Ada' if p['has_pk'] else '❌ Belum',
                    p['status']
                ), tags=(tag,))

        self.nb_gabung.tab(1, text=f"  ⚠️ Pegawai Belum Lengkap ({kurang_count})  ")

        # 4. Cache details and render Subtab 3
        self.all_audit_details = res.get('details', [])
        self._apply_filter_semua()

        self.lbl_gabung_status.config(text=f"Audit Selesai. Lengkap: {s.get('total_lengkap', 0)}/{s.get('total_master', 0)}. Belum Lengkap: {s.get('total_kurang', 0)}.")

    def _apply_filter_semua(self):
        for item in self.tree_semua.get_children():
            self.tree_semua.delete(item)

        q = self.var_search_detail.get().strip().upper()
        f_status = self.var_combo_filter.get()

        visible_count = 0
        for p in self.all_audit_details:
            if f_status != 'Semua' and p['status'] != f_status:
                continue
            if q:
                target_str = f"{p['nip']} {p['nama']} {p['dinas']}".upper()
                if q not in target_str:
                    continue

            visible_count += 1
            if p['status'] == 'Lengkap':
                tag = 'lengkap'
            elif p['status'] == 'Kurang PK':
                tag = 'kurang_pk'
            elif p['status'] == 'Kurang SK':
                tag = 'kurang_sk'
            else:
                tag = 'belum_ada'

            self.tree_semua.insert('', 'end', values=(
                visible_count, p['nip'], p['nama'], p['dinas'],
                '✔ Ada' if p['has_sk'] else '❌ Belum',
                '✔ Ada' if p['has_pk'] else '❌ Belum',
                p['status']
            ), tags=(tag,))

    def _on_detail_double_click(self, event, tree):
        item = tree.selection()
        if not item:
            return
        vals = tree.item(item[0], 'values')
        if not vals or len(vals) < 2:
            return
        nip = str(vals[1]).strip()

        # Find in audit details
        for p in self.all_audit_details:
            if p['nip'] == nip:
                # Open SK or PK or target folder
                target_to_open = p['sk_path'] if p['has_sk'] else p['pk_path']
                if target_to_open and os.path.exists(target_to_open):
                    os.startfile(os.path.dirname(target_to_open))
                    return
                break
        target_f = self.var_target_folder.get().strip()
        if target_f and os.path.isdir(target_f):
            os.startfile(target_f)

    def _export_audit_excel_action(self):
        if not self.audit_cache:
            messagebox.showwarning('Perhatian', 'Silakan jalankan "Audit Kelengkapan" terlebih dahulu.')
            return

        default_name = "Laporan_Kelengkapan_SK_PK.xlsx"
        out_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialfile=default_name,
            filetypes=[("Excel Files", "*.xlsx"), ("All Files", "*.*")]
        )
        if not out_path:
            return

        ok = self.processor.export_audit_excel(self.audit_cache, out_path)
        if ok:
            if messagebox.askyesno('Ekspor Berhasil', f"Laporan audit berhasil diekspor ke:\n{out_path}\n\nBuka file sekarang?"):
                os.startfile(out_path)
        else:
            messagebox.showerror('Gagal Ekspor', 'Gagal membuat file laporan Excel. Silakan periksa log.')

    def _mark_master_action(self):
        if not self.audit_cache:
            messagebox.showwarning('Perhatian', 'Silakan jalankan "Audit Kelengkapan" terlebih dahulu.')
            return

        if not messagebox.askyesno('Konfirmasi Tandai Master',
                                   'Tindakan ini akan menambahkan kolom penanda:\n'
                                   '• BERKAS SK (✔ Ada / Belum Ada)\n'
                                   '• BERKAS PK (✔ Ada / Belum Ada)\n'
                                   '• KELENGKAPAN BERKAS (Lengkap / Kurang PK / Kurang SK)\n\n'
                                   'pada file master_pegawai.xlsx.\nLanjutkan?'):
            return

        updated = self.processor.mark_audit_to_master(self.audit_cache)
        if updated > 0:
            messagebox.showinfo('Berhasil', f"Berhasil menandai {updated} baris pegawai di master_pegawai.xlsx!")
        else:
            messagebox.showwarning('Perhatian', 'Tidak ada baris yang diperbarui atau file master terkunci.')


class DuplicateCheckerDialog(tk.Toplevel):
    """Jendela khusus untuk menganalisis dan menangani duplikasi file & folder."""

    def __init__(self, parent, processor, default_folder: str = '', config_data: dict = None):
        super().__init__(parent)
        self.processor = processor
        self.config_data = config_data or {}
        self.title('🔍 Pemeriksaan Duplikasi File & Folder - Smart PDF Automation')
        self.geometry('1060x700')
        self.minsize(880, 540)
        self.configure(bg='#f5f7fa')

        # Center on parent window
        self.update_idletasks()
        try:
            pw = parent.winfo_width()
            ph = parent.winfo_height()
            px = parent.winfo_rootx()
            py = parent.winfo_rooty()
            w = 1060
            h = 700
            x = px + max(0, (pw - w) // 2)
            y = py + max(0, (ph - h) // 2)
            self.geometry(f"{w}x{h}+{x}+{y}")
        except Exception:
            pass

        self.var_folder = tk.StringVar(value=default_folder)
        self.report_data = None
        self._is_scanning = False
        self._item_data_map = {}

        self._build_ui()

        if default_folder and os.path.isdir(default_folder):
            self.after(200, self._start_scan)

    def _build_ui(self):
        # 1. Top Bar: Folder Selection, Presets, and Scan Button
        top = tk.Frame(self, bg='#ffffff', pady=10, padx=16, relief='groove', bd=1)
        top.pack(fill='x', padx=10, pady=(10, 4))

        row1 = tk.Frame(top, bg='#ffffff')
        row1.pack(fill='x', pady=(0, 6))

        tk.Label(row1, text='Folder yang Diperiksa:', bg='#ffffff',
                 font=('Segoe UI', 9, 'bold'), fg='#2c3e50').pack(side='left', padx=(0, 6))

        e_dir = tk.Entry(row1, textvariable=self.var_folder, font=('Segoe UI', 9))
        e_dir.pack(side='left', fill='x', expand=True, padx=4)

        def _choose_dir():
            d = filedialog.askdirectory(initialdir=self.var_folder.get() or None)
            if d:
                self.var_folder.set(d)
                self._start_scan()

        tk.Button(row1, text='Pilih Folder...', bg='#e0e0e0', font=('Segoe UI', 9), relief='groove', padx=10,
                  command=_choose_dir).pack(side='left', padx=4)

        self.btn_run_scan = tk.Button(row1, text='▶  Mulai Analisis Duplikasi',
                                      bg='#27ae60', fg='white', font=('Segoe UI', 9, 'bold'),
                                      relief='flat', padx=14, pady=5,
                                      command=self._start_scan)
        self.btn_run_scan.pack(side='left', padx=(8, 0))

        tk.Button(row1, text='🔓 Buka Kunci Preview',
                  bg='#16a085', fg='white', font=('Segoe UI', 9),
                  relief='flat', padx=10, pady=5,
                  command=self._unblock_current_folder).pack(side='left', padx=(6, 0))

        # Preset Quick Buttons
        row2 = tk.Frame(top, bg='#ffffff')
        row2.pack(fill='x')

        tk.Label(row2, text='Pilih Preset:', bg='#ffffff', font=('Segoe UI', 8, 'italic'), fg='#7f8c8d').pack(side='left', padx=(0, 6))

        presets = [
            ('Folder Scan SK', self.config_data.get('folder_sk', '')),
            ('Folder A (Kontrak Depan)', self.config_data.get('folder_a', '')),
            ('Folder B (Tanda Tangan)', self.config_data.get('folder_b', '')),
            ('Folder C (Output Gabung)', self.config_data.get('folder_c', ''))
        ]

        for lbl, path_val in presets:
            if path_val and os.path.isdir(path_val):
                def _set_p(p=path_val):
                    self.var_folder.set(p)
                    self._start_scan()
                tk.Button(row2, text=f"📁 {lbl}", bg='#f0f4f8', fg='#2980b9', font=('Segoe UI', 8),
                          relief='flat', padx=8, pady=2, command=_set_p).pack(side='left', padx=3)

        # 2. KPI Cards Bar
        kpi_frame = tk.Frame(self, bg='#f5f7fa', pady=4, padx=10)
        kpi_frame.pack(fill='x')

        self.lbl_card_total = self._create_card(kpi_frame, '📁 Total File PDF', '-', '#2c3e50')
        self.lbl_card_nip = self._create_card(kpi_frame, '👥 Duplikasi NIP Pegawai', '-', '#7f8c8d')
        self.lbl_card_hash = self._create_card(kpi_frame, '📄 File Konten Kembar (MD5)', '-', '#7f8c8d')
        self.lbl_card_folder = self._create_card(kpi_frame, '📂 Anomali & Duplikasi Folder', '-', '#7f8c8d')

        # Progress / Status
        self.prog_frame = tk.Frame(self, bg='#f5f7fa', padx=12, pady=2)
        self.prog_frame.pack(fill='x')

        self.lbl_status = tk.Label(self.prog_frame, text='Klik "Mulai Analisis Duplikasi" untuk memeriksa file dan folder.',
                                   bg='#f5f7fa', fg='#555555', font=('Segoe UI', 9, 'italic'))
        self.lbl_status.pack(side='left')

        self.prog_bar = ttk.Progressbar(self.prog_frame, mode='indeterminate', length=200)

        # 3. Notebook Tabs
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill='both', expand=True, padx=10, pady=4)

        # Tab 1: Duplikasi NIP Pegawai
        tab_nip = tk.Frame(self.notebook, bg='#ffffff')
        self.notebook.add(tab_nip, text='  👥 Duplikasi NIP Pegawai (0)  ')
        self._build_tab_nip(tab_nip)

        # Tab 2: File Konten Kembar
        tab_hash = tk.Frame(self.notebook, bg='#ffffff')
        self.notebook.add(tab_hash, text='  📄 File Konten Kembar / Hash (0)  ')
        self._build_tab_hash(tab_hash)

        # Tab 3: Anomali Folder
        tab_folder = tk.Frame(self.notebook, bg='#ffffff')
        self.notebook.add(tab_folder, text='  📂 Anomali Folder (0)  ')
        self._build_tab_folder(tab_folder)

        # 4. Bottom Bar
        bottom = tk.Frame(self, bg='#f5f7fa', padx=12, pady=6)
        bottom.pack(fill='x')

        self.lbl_summary_footer = tk.Label(bottom, text='', bg='#f5f7fa', fg='#7f8c8d', font=('Segoe UI', 8))
        self.lbl_summary_footer.pack(side='left')

        tk.Button(bottom, text='Tutup', bg='#95a5a6', fg='white', font=('Segoe UI', 9),
                  relief='flat', padx=16, pady=4, command=self.destroy).pack(side='right')

    def _create_card(self, parent, title, initial_val, color):
        card = tk.Frame(parent, bg='#ffffff', relief='ridge', bd=1, padx=14, pady=8)
        card.pack(side='left', fill='x', expand=True, padx=4)
        tk.Label(card, text=title, bg='#ffffff', fg='#7f8c8d', font=('Segoe UI', 8, 'bold')).pack(anchor='w')
        lbl = tk.Label(card, text=initial_val, bg='#ffffff', fg=color, font=('Segoe UI', 13, 'bold'))
        lbl.pack(anchor='w', pady=(2, 0))
        return lbl

    def _build_tab_nip(self, parent):
        tk.Label(parent, text='Pegawai (NIP) yang memiliki lebih dari satu file SK di dalam folder yang dipantau:',
                 bg='#ffffff', fg='#555555', font=('Segoe UI', 9)).pack(anchor='w', padx=10, pady=(8, 4))

        cols = ('nip', 'nama', 'unor', 'lokasi', 'ukuran', 'waktu')
        frame_tbl = tk.Frame(parent)
        frame_tbl.pack(fill='both', expand=True, padx=10, pady=2)

        self.tree_nip = ttk.Treeview(frame_tbl, columns=cols, show='headings', selectmode='browse')
        self.tree_nip.heading('nip', text='NIP Pegawai')
        self.tree_nip.heading('nama', text='Nama Pegawai')
        self.tree_nip.heading('unor', text='UNOR Induk (Master)')
        self.tree_nip.heading('lokasi', text='Lokasi File (Subfolder / Path)')
        self.tree_nip.heading('ukuran', text='Ukuran')
        self.tree_nip.heading('waktu', text='Waktu Ubah')

        self.tree_nip.column('nip', width=140, anchor='center')
        self.tree_nip.column('nama', width=180)
        self.tree_nip.column('unor', width=200)
        self.tree_nip.column('lokasi', width=320)
        self.tree_nip.column('ukuran', width=80, anchor='center')
        self.tree_nip.column('waktu', width=130, anchor='center')

        vsb = ttk.Scrollbar(frame_tbl, orient='vertical', command=self.tree_nip.yview)
        hsb = ttk.Scrollbar(frame_tbl, orient='horizontal', command=self.tree_nip.xview)
        self.tree_nip.configure(yscroll=vsb.set, xscroll=hsb.set)
        vsb.pack(side='right', fill='y')
        hsb.pack(side='bottom', fill='x')
        self.tree_nip.pack(side='left', fill='both', expand=True)
        enable_treeview_sort(self.tree_nip)

        self.tree_nip.tag_configure('grp_even', background='#ffffff')
        self.tree_nip.tag_configure('grp_odd', background='#f8f9fa')
        self.tree_nip.bind('<Double-1>', lambda e: self._open_tree_file(self.tree_nip))

        # Action Buttons Row
        bar = tk.Frame(parent, bg='#ffffff', pady=8, padx=10)
        bar.pack(fill='x')

        tk.Button(bar, text='📄  Buka File', bg='#2980b9', fg='white', font=('Segoe UI', 9),
                  relief='flat', padx=10, pady=4, command=lambda: self._open_tree_file(self.tree_nip)).pack(side='left', padx=3)
        tk.Button(bar, text='📁  Buka di Explorer', bg='#34495e', fg='white', font=('Segoe UI', 9),
                  relief='flat', padx=10, pady=4, command=lambda: self._open_tree_explorer(self.tree_nip)).pack(side='left', padx=3)
        tk.Button(bar, text='📦  Amankan ke _DUPLIKAT_BACKUP', bg='#e67e22', fg='white', font=('Segoe UI', 9, 'bold'),
                  relief='flat', padx=12, pady=4, command=self._backup_selected_nip_file).pack(side='left', padx=6)
        tk.Button(bar, text='🗑️  Hapus File Terpilih', bg='#c0392b', fg='white', font=('Segoe UI', 9),
                  relief='flat', padx=10, pady=4, command=lambda: self._delete_tree_file(self.tree_nip)).pack(side='left', padx=3)

    def _build_tab_hash(self, parent):
        tk.Label(parent, text='File-file yang isinya 100% identik (sama persis byte demi byte):',
                 bg='#ffffff', fg='#555555', font=('Segoe UI', 9)).pack(anchor='w', padx=10, pady=(8, 4))

        cols = ('hash', 'ukuran', 'nama', 'lokasi', 'waktu')
        frame_tbl = tk.Frame(parent)
        frame_tbl.pack(fill='both', expand=True, padx=10, pady=2)

        self.tree_hash = ttk.Treeview(frame_tbl, columns=cols, show='headings', selectmode='browse')
        self.tree_hash.heading('hash', text='Hash MD5 (Identik)')
        self.tree_hash.heading('ukuran', text='Ukuran File')
        self.tree_hash.heading('nama', text='Nama File')
        self.tree_hash.heading('lokasi', text='Lokasi Relatif (Path)')
        self.tree_hash.heading('waktu', text='Waktu Ubah')

        self.tree_hash.column('hash', width=130, anchor='center')
        self.tree_hash.column('ukuran', width=90, anchor='center')
        self.tree_hash.column('nama', width=260)
        self.tree_hash.column('lokasi', width=380)
        self.tree_hash.column('waktu', width=140, anchor='center')

        vsb = ttk.Scrollbar(frame_tbl, orient='vertical', command=self.tree_hash.yview)
        hsb = ttk.Scrollbar(frame_tbl, orient='horizontal', command=self.tree_hash.xview)
        self.tree_hash.configure(yscroll=vsb.set, xscroll=hsb.set)
        vsb.pack(side='right', fill='y')
        hsb.pack(side='bottom', fill='x')
        self.tree_hash.pack(side='left', fill='both', expand=True)
        enable_treeview_sort(self.tree_hash)

        self.tree_hash.tag_configure('grp_even', background='#ffffff')
        self.tree_hash.tag_configure('grp_odd', background='#f8f9fa')
        self.tree_hash.bind('<Double-1>', lambda e: self._open_tree_file(self.tree_hash))

        # Action Buttons Row
        bar = tk.Frame(parent, bg='#ffffff', pady=8, padx=10)
        bar.pack(fill='x')

        tk.Button(bar, text='📄  Buka File', bg='#2980b9', fg='white', font=('Segoe UI', 9),
                  relief='flat', padx=10, pady=4, command=lambda: self._open_tree_file(self.tree_hash)).pack(side='left', padx=3)
        tk.Button(bar, text='📁  Buka di Explorer', bg='#34495e', fg='white', font=('Segoe UI', 9),
                  relief='flat', padx=10, pady=4, command=lambda: self._open_tree_explorer(self.tree_hash)).pack(side='left', padx=3)
        tk.Button(bar, text='⚡  Sisakan 1 File Asli, Amankan Sisanya ke Backup', bg='#d35400', fg='white', font=('Segoe UI', 9, 'bold'),
                  relief='flat', padx=12, pady=4, command=self._auto_backup_exact_duplicates).pack(side='left', padx=6)
        tk.Button(bar, text='🗑️  Hapus File Terpilih', bg='#c0392b', fg='white', font=('Segoe UI', 9),
                  relief='flat', padx=10, pady=4, command=lambda: self._delete_tree_file(self.tree_hash)).pack(side='left', padx=3)

    def _build_tab_folder(self, parent):
        tk.Label(parent, text='Folder kosong, folder dengan variasi nama serupa, atau folder duplikat:',
                 bg='#ffffff', fg='#555555', font=('Segoe UI', 9)).pack(anchor='w', padx=10, pady=(8, 4))

        cols = ('tipe', 'nama', 'lokasi', 'keterangan')
        frame_tbl = tk.Frame(parent)
        frame_tbl.pack(fill='both', expand=True, padx=10, pady=2)

        self.tree_folder = ttk.Treeview(frame_tbl, columns=cols, show='headings', selectmode='browse')
        self.tree_folder.heading('tipe', text='Tipe Anomali')
        self.tree_folder.heading('nama', text='Nama Folder')
        self.tree_folder.heading('lokasi', text='Lokasi Relatif')
        self.tree_folder.heading('keterangan', text='Keterangan / Detail')

        self.tree_folder.column('tipe', width=180)
        self.tree_folder.column('nama', width=240)
        self.tree_folder.column('lokasi', width=260)
        self.tree_folder.column('keterangan', width=340)

        vsb = ttk.Scrollbar(frame_tbl, orient='vertical', command=self.tree_folder.yview)
        hsb = ttk.Scrollbar(frame_tbl, orient='horizontal', command=self.tree_folder.xview)
        self.tree_folder.configure(yscroll=vsb.set, xscroll=hsb.set)
        vsb.pack(side='right', fill='y')
        hsb.pack(side='bottom', fill='x')
        self.tree_folder.pack(side='left', fill='both', expand=True)
        enable_treeview_sort(self.tree_folder)

        self.tree_folder.bind('<Double-1>', lambda e: self._open_tree_folder_explorer())

        # Action Buttons Row
        bar = tk.Frame(parent, bg='#ffffff', pady=8, padx=10)
        bar.pack(fill='x')

        tk.Button(bar, text='📁  Buka Folder di Explorer', bg='#34495e', fg='white', font=('Segoe UI', 9),
                  relief='flat', padx=10, pady=4, command=self._open_tree_folder_explorer).pack(side='left', padx=3)
        tk.Button(bar, text='🧹  Bersihkan Semua Folder Kosong', bg='#c0392b', fg='white', font=('Segoe UI', 9, 'bold'),
                  relief='flat', padx=12, pady=4, command=self._clean_empty_folders).pack(side='left', padx=6)

    def _start_scan(self):
        folder = self.var_folder.get().strip()
        if not folder or not os.path.isdir(folder):
            messagebox.showwarning('Peringatan', f"Folder tidak ditemukan:\n{folder}")
            return
        if self._is_scanning:
            return

        self._is_scanning = True
        self.btn_run_scan.config(state='disabled', text='Menganalisis...')
        self.lbl_status.config(text=f"Sedang menganalisis file & folder di: {folder}...", fg='#555555')
        self.prog_bar.pack(side='right', padx=10)
        self.prog_bar.start(10)

        for t in (self.tree_nip, self.tree_hash, self.tree_folder):
            for item in t.get_children():
                t.delete(item)
        self._item_data_map.clear()

        def _worker():
            def _prog(msg, cur, tot):
                self.after(0, lambda m=msg: self.lbl_status.config(text=m))

            report = self.processor.check_duplicates(folder, progress_callback=_prog)
            self.after(0, lambda: self._apply_report(report))

        threading.Thread(target=_worker, daemon=True).start()

    def _apply_report(self, report):
        self._is_scanning = False
        self.prog_bar.stop()
        self.prog_bar.pack_forget()
        self.btn_run_scan.config(state='normal', text='▶  Mulai Analisis Duplikasi')
        self.report_data = report

        if 'error' in report and report['error']:
            self.lbl_status.config(text=f"Error: {report['error']}", fg='red')
            messagebox.showerror('Error', report['error'])
            return

        total_files = report['total_files']
        s = report['summary']
        dup_nip_cases = s['total_dup_nip_cases']
        dup_nip_files = s['total_dup_nip_files']
        exact_hash_cases = s['total_exact_hash_cases']
        exact_hash_files = s['total_exact_hash_files']
        dup_folder_cases = s['total_folder_anomalies']

        # Update KPI Cards
        self.lbl_card_total.config(text=f"{total_files} File")
        if dup_nip_cases == 0:
            self.lbl_card_nip.config(text='✅ 0 (Bersih)', fg='#27ae60')
        else:
            self.lbl_card_nip.config(text=f"⚠️ {dup_nip_cases} Pegawai ({dup_nip_files} File)", fg='#c0392b')

        if exact_hash_cases == 0:
            self.lbl_card_hash.config(text='✅ 0 (Bersih)', fg='#27ae60')
        else:
            self.lbl_card_hash.config(text=f"⚠️ {exact_hash_cases} Kasus ({exact_hash_files} File)", fg='#e67e22')

        if dup_folder_cases == 0:
            self.lbl_card_folder.config(text='✅ 0 (Bersih)', fg='#27ae60')
        else:
            self.lbl_card_folder.config(text=f"⚠️ {dup_folder_cases} Anomali", fg='#8e44ad')

        # Update Notebook tab titles
        self.notebook.tab(0, text=f"  👥 Duplikasi NIP Pegawai ({dup_nip_cases})  ")
        self.notebook.tab(1, text=f"  📄 File Konten Kembar ({exact_hash_cases})  ")
        self.notebook.tab(2, text=f"  📂 Anomali Folder ({dup_folder_cases})  ")

        # 1. Populate Treeview NIP
        grp_idx = 0
        for nip, flist in report['dup_nips'].items():
            tag = 'grp_even' if grp_idx % 2 == 0 else 'grp_odd'
            for idx, item in enumerate(flist):
                lbl_nip = f"{nip} [Duplikat #{idx+1}]" if idx > 0 else nip
                iid = self.tree_nip.insert('', 'end', values=(
                    lbl_nip,
                    item['nama'],
                    item['unor'],
                    item['rel_path'],
                    item['size_str'],
                    item['mtime_str']
                ), tags=(tag,))
                self._item_data_map[iid] = item
            grp_idx += 1

        # 2. Populate Treeview Hash
        grp_idx = 0
        for h, flist in report['dup_hashes'].items():
            tag = 'grp_even' if grp_idx % 2 == 0 else 'grp_odd'
            short_h = h[:10] + '...'
            for idx, item in enumerate(flist):
                lbl_h = f"{short_h} [Salinan #{idx+1}]" if idx > 0 else short_h
                iid = self.tree_hash.insert('', 'end', values=(
                    lbl_h,
                    item['size_str'],
                    item['filename'],
                    item['rel_path'],
                    item['mtime_str']
                ), tags=(tag,))
                self._item_data_map[iid] = item
            grp_idx += 1

        # 3. Populate Treeview Folder
        for item in report['dup_folders']:
            iid = self.tree_folder.insert('', 'end', values=(
                item['type'],
                item['name'],
                item['rel_path'],
                item['reason']
            ))
            self._item_data_map[iid] = item

        # Status text
        ts_now = datetime.now().strftime('%H:%M:%S')
        if dup_nip_cases == 0 and exact_hash_cases == 0 and dup_folder_cases == 0:
            status_msg = f"[{ts_now}] Analisis Selesai: Folder bersih! Tidak ditemukan duplikasi file maupun folder."
            self.lbl_status.config(text=status_msg, fg='#27ae60')
        else:
            status_msg = f"[{ts_now}] Analisis Selesai: Ditemukan {dup_nip_cases} NIP ganda, {exact_hash_cases} file konten kembar, dan {dup_folder_cases} anomali folder."
            self.lbl_status.config(text=status_msg, fg='#c0392b')

        self.lbl_summary_footer.config(text=f"Total file dipindai: {total_files} file di {report['total_folders']} folder  •  Waktu: {ts_now}")

    def _get_selected_item(self, tree):
        sel = tree.selection()
        if not sel:
            messagebox.showinfo('Info', 'Pilih baris pada tabel terlebih dahulu.')
            return None
        return self._item_data_map.get(sel[0])

    def _open_tree_file(self, tree):
        item = self._get_selected_item(tree)
        if item and 'path' in item and os.path.exists(item['path']):
            try:
                os.startfile(item['path'])
            except Exception as e:
                messagebox.showerror('Error', f"Gagal membuka file:\n{e}")

    def _open_tree_explorer(self, tree):
        item = self._get_selected_item(tree)
        if item and 'path' in item and os.path.exists(item['path']):
            try:
                p = os.path.normpath(item['path'])
                subprocess.Popen(f'explorer /select,"{p}"')
            except Exception:
                os.startfile(os.path.dirname(item['path']))

    def _open_tree_folder_explorer(self):
        item = self._get_selected_item(self.tree_folder)
        if item and 'path' in item and os.path.exists(item['path']):
            try:
                os.startfile(item['path'])
            except Exception as e:
                messagebox.showerror('Error', f"Gagal membuka folder:\n{e}")

    def _backup_selected_nip_file(self):
        item = self._get_selected_item(self.tree_nip)
        if not item or 'path' not in item:
            return
        p = item['path']
        fn = item.get('filename', os.path.basename(p))
        if not os.path.exists(p):
            messagebox.showwarning('Peringatan', 'File tidak ditemukan di disk.')
            return

        ok = messagebox.askyesno('Konfirmasi Pengamanan',
                                 f"Pindahkan file duplikat berikut ke folder backup aman '_DUPLIKAT_BACKUP'?\n\n"
                                 f"File: {fn}\n"
                                 f"Lokasi: {item.get('rel_path', p)}\n\n"
                                 f"File tidak akan terhapus permanen dan bisa dipulihkan kapan saja.")
        if ok:
            base_f = self.var_folder.get().strip()
            dst = self.processor.backup_duplicate_file(p, base_f)
            if dst:
                messagebox.showinfo('Berhasil', f"File berhasil diamankan ke:\n{os.path.relpath(dst, base_f)}")
                self._start_scan()
            else:
                messagebox.showerror('Gagal', 'Gagal memindahkan file ke backup.')

    def _delete_tree_file(self, tree):
        item = self._get_selected_item(tree)
        if not item or 'path' not in item:
            return
        p = item['path']
        fn = item.get('filename', os.path.basename(p))
        if not os.path.exists(p):
            messagebox.showwarning('Peringatan', 'File tidak ditemukan di disk.')
            return

        ok = messagebox.askyesno('Konfirmasi Hapus',
                                 f"PERINGATAN: Anda yakin ingin MENGHAPUS PERMANEN file ini?\n\n"
                                 f"File: {fn}\n"
                                 f"Lokasi: {item.get('rel_path', p)}\n\n"
                                 f"Tindakan ini tidak dapat dibatalkan!")
        if ok:
            ok_del = self.processor.delete_duplicate_file(p)
            if ok_del:
                messagebox.showinfo('Dihapus', f"File {fn} berhasil dihapus.")
                self._start_scan()
            else:
                messagebox.showerror('Gagal', f"Gagal menghapus file {fn}.")

    def _auto_backup_exact_duplicates(self):
        if not self.report_data or not self.report_data.get('dup_hashes'):
            messagebox.showinfo('Info', 'Tidak ada file konten kembar identik yang perlu diamankan.')
            return

        dup_hashes = self.report_data['dup_hashes']
        total_to_move = sum(len(flist) - 1 for flist in dup_hashes.values())
        if total_to_move == 0:
            messagebox.showinfo('Info', 'Tidak ada salinan duplikat.')
            return

        ok = messagebox.askyesno('Konfirmasi Pengamanan Massal',
                                 f"Ditemukan {len(dup_hashes)} kelompok file identik dengan total {total_to_move} file salinan.\n\n"
                                 f"Sistem akan mempertahankan 1 file asli pertama di setiap kelompok, dan memindahkan {total_to_move} file salinan duplikat lainnya ke folder '_DUPLIKAT_BACKUP'.\n\n"
                                 f"Lanjutkan pengamanan?")
        if not ok:
            return

        base_f = self.var_folder.get().strip()
        moved = 0
        for h, flist in dup_hashes.items():
            for item in flist[1:]:
                res = self.processor.backup_duplicate_file(item['path'], base_f)
                if res:
                    moved += 1

        messagebox.showinfo('Selesai', f"Berhasil mengamankan {moved} file duplikat ke folder _DUPLIKAT_BACKUP.")
        self._start_scan()

    def _clean_empty_folders(self):
        if not self.report_data or not self.report_data.get('dup_folders'):
            messagebox.showinfo('Info', 'Tidak ada folder anomali / kosong.')
            return

        empty_folders = [f for f in self.report_data['dup_folders'] if f['type'] == 'Folder Kosong']
        if not empty_folders:
            messagebox.showinfo('Info', 'Tidak ditemukan folder kosong.')
            return

        ok = messagebox.askyesno('Konfirmasi Pembersihan Folder',
                                 f"Ditemukan {len(empty_folders)} folder kosong.\n\n"
                                 f"Hapus folder-folder kosong tersebut?")
        if not ok:
            return

        cleaned = 0
        for ef in empty_folders:
            if self.processor.remove_empty_folder(ef['path']):
                cleaned += 1

        messagebox.showinfo('Selesai', f"Berhasil membersihkan {cleaned} folder kosong.")
        self._start_scan()

    def _unblock_current_folder(self):
        target_dir = self.var_folder.get().strip()
        if not target_dir or not os.path.isdir(target_dir):
            messagebox.showwarning('Peringatan', 'Pilih folder yang valid terlebih dahulu.', parent=self)
            return

        count = self.processor.unblock_folder_pdfs(target_dir)
        messagebox.showinfo('Buka Kunci Preview Selesai',
                            f'Berhasil membuka kunci preview untuk {count} file PDF di:\n{target_dir}\n\n'
                            f'Sekarang semua file PDF dapat langsung dilihat di panel preview File Explorer tanpa peringatan keamanan.',
                            parent=self)


if __name__ == '__main__':
    app = App()
    app.mainloop()
