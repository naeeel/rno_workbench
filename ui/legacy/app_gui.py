# [F1] ui/legacy/app_gui.py — bagian GUI app_gui.py v19.2. Semua nama mesin
# (termasuk yang berawalan _) diambil dari core.legacy.engine_v19.
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from core.legacy import engine_v19 as _engine
globals().update({k: v for k, v in vars(_engine).items() if not k.startswith('__')})

class Win11Button(tk.Button):
    """Styled flat button — primary, danger, or default."""
    def __init__(self, parent, accent=False, danger=False, **kwargs):
        if accent:
            bg, ab = C['btn_acc'], C['btn_ah']
        elif danger:
            bg, ab = C['btn_dan'], C['btn_dah']
        else:
            bg, ab = C['btn'], C['btn_hov']
        defaults = dict(
            bg=bg, fg=C['wht'],
            activebackground=ab, activeforeground=C['wht'],
            relief='flat', bd=0, cursor='hand2',
            padx=14, pady=6, font=FONT_UI,
        )
        defaults.update(kwargs)
        super().__init__(parent, **defaults)
        self._bg, self._ab = bg, ab
        self.bind('<Enter>', self._on_enter)
        self.bind('<Leave>', self._on_leave)

    def _on_enter(self, _):
        if str(self['state']) != 'disabled':
            self.config(bg=self._ab)

    def _on_leave(self, _):
        self.config(bg=self._bg)


class Win11Entry(tk.Entry):
    """Single-line styled text entry."""
    def __init__(self, parent, **kwargs):
        super().__init__(
            parent,
            bg=C['card2'], fg=C['fg'],
            insertbackground=C['acc'],
            relief='flat', bd=0,
            highlightthickness=1,
            highlightbackground=C['border'],
            highlightcolor=C['acc'],
            font=FONT_UI,
            **kwargs,
        )


class Win11Text(tk.Text):
    """Multi-line styled text area."""
    def __init__(self, parent, **kwargs):
        super().__init__(
            parent,
            bg=C['card2'], fg=C['fg'],
            insertbackground=C['acc'],
            relief='flat', bd=0,
            highlightthickness=1,
            highlightbackground=C['border'],
            highlightcolor=C['acc'],
            font=FONT_UI,
            selectbackground=C['acc_bg'],
            selectforeground=C['fg'],
            **kwargs,
        )


class SectionCard(tk.Frame):
    """Raised card with 1-px border."""
    def __init__(self, parent, **kwargs):
        super().__init__(
            parent,
            bg=C['card'],
            highlightthickness=1,
            highlightbackground=C['border'],
            **kwargs,
        )


class Divider(tk.Frame):
    """Thin horizontal rule."""
    def __init__(self, parent, color=None, **kwargs):
        super().__init__(parent, bg=color or C['border'], height=1, **kwargs)


class StatusPill(tk.Label):
    """Coloured pill badge — e.g. OK / WARN / ERR."""
    _STYLES = {
        'ok'  : (C['grn_bg'], C['grn']),
        'warn': (C['yel_bg'], C['yel']),
        'err' : (C['red_bg'], C['red']),
        'info': (C['acc_bg'], C['acc']),
    }
    def __init__(self, parent, kind='info', **kwargs):
        bg, fg = self._STYLES.get(kind, (C['card2'], C['fg3']))
        super().__init__(
            parent,
            bg=bg, fg=fg,
            font=FONT_BADGE,
            padx=7, pady=2,
            relief='flat',
            **kwargs,
        )


class SectionHeader(tk.Frame):
    """Full-width section header with title and optional sub-label."""
    def __init__(self, parent, title, sub='', **kwargs):
        super().__init__(parent, bg=C['bg'], **kwargs)
        tk.Label(self, text=title, bg=C['bg'], fg=C['fg2'],
                 font=FONT_H3).pack(side='left')
        if sub:
            tk.Label(self, text=sub, bg=C['bg'], fg=C['fg3'],
                     font=FONT_TINY).pack(side='right')


class ScrollableFrame(tk.Frame):
    """Vertically scrollable container with mousewheel support."""
    def __init__(self, parent, **kwargs):
        super().__init__(parent, bg=C['bg'], **kwargs)
        self.canvas    = tk.Canvas(self, bg=C['bg'], highlightthickness=0, bd=0)
        self.scrollbar = ttk.Scrollbar(self, orient='vertical',
                                       command=self.canvas.yview)
        self.inner     = tk.Frame(self.canvas, bg=C['bg'])
        self._win_id   = self.canvas.create_window(
            (0, 0), window=self.inner, anchor='nw')
        self.canvas.configure(yscrollcommand=self.scrollbar.set)
        self.canvas.pack(side='left', fill='both', expand=True)
        self.scrollbar.pack(side='right', fill='y')
        self.inner.bind('<Configure>', self._on_frame_configure)
        self.canvas.bind('<Configure>', self._on_canvas_configure)
        self.canvas.bind_all('<MouseWheel>', self._on_mousewheel)

    def _on_frame_configure(self, _):
        self.canvas.configure(scrollregion=self.canvas.bbox('all'))

    def _on_canvas_configure(self, e):
        self.canvas.itemconfig(self._win_id, width=e.width)

    def _on_mousewheel(self, e):
        # Only scroll if this canvas is under cursor
        try:
            self.canvas.yview_scroll(int(-1 * (e.delta / 120)), 'units')
        except Exception:
            pass


# ══════════════════════════════════════════════════════════════════════════════
#  SITEREF SETUP DIALOG
# ══════════════════════════════════════════════════════════════════════════════

class SiterefSetupDialog(tk.Toplevel):
    def __init__(self, parent, on_done_callback, initial_xlsx='', initial_json=''):
        super().__init__(parent)
        self.title("Setup Siteref Cache")
        self.geometry("620x520")
        self.resizable(False, False)
        self.configure(bg=C['bg'])
        self.grab_set()
        self.transient(parent)

        self._on_done      = on_done_callback
        self._xlsx_var     = tk.StringVar(value=initial_xlsx)
        self._json_var     = tk.StringVar(value=initial_json)
        self._msg_queue    = queue.Queue()

        self._build_ui()
        self.after(80, self._poll_queue)

        self.update_idletasks()
        px = parent.winfo_x() + (parent.winfo_width()  - self.winfo_width())  // 2
        py = parent.winfo_y() + (parent.winfo_height() - self.winfo_height()) // 2
        self.geometry(f'+{max(0,px)}+{max(0,py)}')

        if self._json_var.get() and os.path.isfile(self._json_var.get()):
            self._btn_use.config(state='normal')

    def _build_ui(self):
        hdr = tk.Frame(self, bg=C['titlebar'], padx=24, pady=16)
        hdr.pack(fill='x')
        tk.Label(hdr, text="🔧  Setup Siteref Cache",
                 bg=C['titlebar'], fg=C['fg'], font=FONT_H2).pack(anchor='w')
        tk.Label(hdr, text="Upload file Excel Site Reference → dikonversi otomatis ke cache JSON",
                 bg=C['titlebar'], fg=C['fg3'], font=FONT_CAP).pack(anchor='w', pady=(4,0))
        tk.Frame(self, bg=C['acc'], height=2).pack(fill='x')

        body = tk.Frame(self, bg=C['bg'], padx=24, pady=16)
        body.pack(fill='both', expand=True)

        self._step_row(body, "1", "📊  File Excel Site Reference",
                       "Pilih file Complete_Site_Ref_All_Cluster_xxx.xlsx",
                       self._xlsx_var, "Pilih File .xlsx", self._pick_xlsx)
        Divider(body).pack(fill='x', pady=12)
        self._step_row(body, "2", "💾  Lokasi Cache JSON",
                       "File siteref_cache.json akan disimpan di sini",
                       self._json_var, "Pilih Lokasi", self._pick_json)
        Divider(body).pack(fill='x', pady=12)

        log_card = SectionCard(body)
        log_card.pack(fill='x', pady=(0, 12))
        log_hdr = tk.Frame(log_card, bg=C['card2'], padx=12, pady=6)
        log_hdr.pack(fill='x')
        tk.Label(log_hdr, text="Log Konversi", bg=C['card2'],
                 fg=C['fg3'], font=FONT_UIS).pack(side='left')
        log_inner = tk.Frame(log_card, bg=C['bg3'])
        log_inner.pack(fill='x', padx=1, pady=(0, 1))
        self._build_log = tk.Text(
            log_inner, bg=C['bg3'], fg=C['fg2'], font=FONT_MONO,
            relief='flat', bd=0, wrap='word', state='disabled', height=6)
        self._build_log.pack(fill='x', padx=10, pady=6)
        self._build_log.tag_config('ok',   foreground=C['grn'])
        self._build_log.tag_config('err',  foreground=C['red'])
        self._build_log.tag_config('warn', foreground=C['yel'])
        self._build_log.tag_config('info', foreground=C['fg2'])

        btn_row = tk.Frame(body, bg=C['bg'])
        btn_row.pack(fill='x')
        Win11Button(btn_row, accent=True, text="⚡  Konversi Excel → Cache",
                    command=self._start_build).pack(side='left')
        self._btn_use = Win11Button(btn_row, text="✓  Gunakan Cache Ini",
                                    command=self._use_existing, state='disabled')
        self._btn_use.pack(side='left', padx=(8,0))
        Win11Button(btn_row, text="Tutup", command=self.destroy).pack(side='right')

    def _step_row(self, parent, num, title, hint, var, btn_text, cmd):
        row = tk.Frame(parent, bg=C['bg']); row.pack(fill='x', pady=4)
        badge = tk.Frame(row, bg=C['btn_acc'], width=28, height=28)
        badge.pack_propagate(False)
        badge.pack(side='left', padx=(0,12), anchor='n', pady=4)
        tk.Label(badge, text=num, bg=C['btn_acc'], fg=C['wht'], font=FONT_UIB).pack(expand=True)
        col = tk.Frame(row, bg=C['bg']); col.pack(side='left', fill='x', expand=True)
        tk.Label(col, text=title, bg=C['bg'], fg=C['fg'], font=FONT_UIB, anchor='w').pack(fill='x')
        tk.Label(col, text=hint,  bg=C['bg'], fg=C['fg3'], font=FONT_UIS, anchor='w').pack(fill='x', pady=(2,4))
        entry_row = tk.Frame(col, bg=C['bg']); entry_row.pack(fill='x')
        Win11Entry(entry_row, textvariable=var).pack(side='left', fill='x', expand=True, ipady=5, padx=(0,8))
        Win11Button(entry_row, text=btn_text, command=cmd).pack(side='right')

    def _pick_xlsx(self):
        p = filedialog.askopenfilename(
            title="Pilih File Site Reference Excel",
            filetypes=[("Excel Worksheet", "*.xlsx *.xlsm"), ("Semua file", "*.*")])
        if p:
            self._xlsx_var.set(p)
            if not self._json_var.get():
                self._json_var.set(os.path.join(os.path.dirname(p), 'siteref_cache.json'))

    def _pick_json(self):
        p = filedialog.asksaveasfilename(
            title="Simpan Cache Sebagai",
            defaultextension='.json',
            filetypes=[("JSON Cache", "*.json")],
            initialfile='siteref_cache.json')
        if p:
            self._json_var.set(p)

    def _start_build(self):
        xlsx = self._xlsx_var.get().strip()
        jout = self._json_var.get().strip()
        if not xlsx or not os.path.isfile(xlsx):
            messagebox.showerror("Error", "Pilih file Excel terlebih dahulu.", parent=self)
            return
        if not jout:
            messagebox.showerror("Error", "Tentukan lokasi penyimpanan cache JSON.", parent=self)
            return
        self._btn_use.config(state='disabled')
        self._log_clear()
        self._log("Memulai konversi...\n", 'info')
        threading.Thread(target=run_build_siteref,
                         args=(xlsx, jout, self._msg_queue), daemon=True).start()

    def _use_existing(self):
        jp = self._json_var.get().strip()
        xp = self._xlsx_var.get().strip()
        if jp and os.path.isfile(jp):
            self._on_done(jp, xp)
            self.destroy()
        else:
            messagebox.showerror("Error",
                "File cache tidak ditemukan.\nLakukan konversi terlebih dahulu.", parent=self)

    def _poll_queue(self):
        try:
            while True:
                msg = self._msg_queue.get_nowait()
                t = msg['type']
                if   t == 'build_log':   self._log(msg['text'], msg.get('kind','info'))
                elif t == 'build_done':  self._on_build_done(msg)
                elif t == 'build_error': self._on_build_error(msg['text'])
        except queue.Empty:
            pass
        if self.winfo_exists():
            self.after(80, self._poll_queue)

    def _on_build_done(self, msg):
        self._btn_use.config(state='normal')
        messagebox.showinfo("Berhasil! ✓",
            f"Cache berhasil dibuat!\n\nEntries  : {msg['n_entries']:,}\n"
            f"Clusters : {msg['n_clusters']}\n\nDisimpan di:\n{msg['json_path']}", parent=self)

    def _on_build_error(self, text):
        self._log(f"\n✗ ERROR:\n{text}", 'err')
        messagebox.showerror("Konversi Gagal", text[:400], parent=self)

    def _log(self, text, kind='info'):
        self._build_log.config(state='normal')
        self._build_log.insert('end', text+'\n', kind)
        self._build_log.see('end')
        self._build_log.config(state='disabled')

    def _log_clear(self):
        self._build_log.config(state='normal')
        self._build_log.delete('1.0','end')
        self._build_log.config(state='disabled')


# ══════════════════════════════════════════════════════════════════════════════
#  TAB HELPERS
# ══════════════════════════════════════════════════════════════════════════════

def _make_log_widget(parent, height=10):
    card = SectionCard(parent)
    lh = tk.Frame(card, bg=C['card2'], padx=14, pady=8)
    lh.pack(fill='x')
    tk.Label(lh, text="📋  Log", bg=C['card2'], fg=C['fg2'], font=FONT_UIS).pack(side='left')
    li = tk.Frame(card, bg=C['bg3'])
    li.pack(fill='both', expand=True, padx=1, pady=(0,1))
    log_w = tk.Text(li, bg=C['bg3'], fg=C['fg2'], font=FONT_MONO,
                    relief='flat', bd=0, wrap='word', state='disabled',
                    selectbackground=C['border'], height=height)
    sc = ttk.Scrollbar(li, orient='vertical', command=log_w.yview)
    log_w.configure(yscrollcommand=sc.set)
    log_w.pack(side='left', fill='both', expand=True, padx=(10,0), pady=6)
    sc.pack(side='right', fill='y', pady=6)
    log_w.tag_config('ok',   foreground=C['grn'])
    log_w.tag_config('err',  foreground=C['red'])
    log_w.tag_config('warn', foreground=C['yel'])
    log_w.tag_config('info', foreground=C['fg2'])
    log_w.tag_config('head', foreground=C['acc'],
                     font=(FONT_MONO[0], FONT_MONO[1], 'bold'))
    return card, log_w


def _log_append(log_w, text, kind='info'):
    log_w.config(state='normal')
    log_w.insert('end', text+'\n', kind)
    log_w.see('end')
    log_w.config(state='disabled')


def _log_clear(log_w):
    log_w.config(state='normal')
    log_w.delete('1.0','end')
    log_w.config(state='disabled')


# ══════════════════════════════════════════════════════════════════════════════
#  MAIN APPLICATION
# ══════════════════════════════════════════════════════════════════════════════

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Cluster Siteref Processor")
        self.geometry("1000x920")
        self.minsize(900, 750)
        self.configure(bg=C['bg'])
        self.resizable(True, True)

        self._settings   = load_settings()
        self._cache_path = tk.StringVar(value=self._settings.get('cache_path',''))
        self._input_dir  = tk.StringVar(value=self._settings.get('input_dir',''))
        self._output_dir = tk.StringVar(value=self._settings.get('output_dir',''))
        self._xlsx_path  = self._settings.get('siteref_xlsx','')
        self._lib_dir    = tk.StringVar(value=self._settings.get('library_dir',''))
        # Migrate legacy date_mode values to new names
        _raw_dm = self._settings.get('date_mode', 'No Split / Keep Full Input Range')
        if _raw_dm == 'Calendar Day':
            _raw_dm = 'No Split / Keep Full Input Range'
        elif _raw_dm == 'Split Day':
            _raw_dm = 'Split by Operational Day 06:00\u201305:59'
        self._date_mode  = tk.StringVar(value=_raw_dm)
        self.no_split_var = tk.BooleanVar(value=False)
        # FIX (siteref temporal-awareness gap): toggle between the legacy
        # snapshot vendor lookup (unchanged default — always was the only
        # option) and historical MOCN-aware vendor resolution (per-row
        # Before/After via resolve_mocn_period()). Defaults to 'snapshot' so
        # existing behavior/output is 100% unchanged unless explicitly opted in.
        self._siteref_mode = tk.StringVar(
            value=self._settings.get('siteref_mode', 'snapshot'))

        self._is_running = False
        self._msg_queue  = queue.Queue()
        self._total_jobs = 0
        self._jobs_done  = 0
        self._t_start    = 0.0
        self._last_rep_data = {}

        for var in (self._cache_path, self._input_dir, self._output_dir,
                    self._lib_dir, self._date_mode, self._siteref_mode):
            var.trace_add('write', self._autosave)

        self._apply_style()
        self._build_ui()
        self.after(100, self._poll_queue)
        self._refresh_cache_status()
        init_db()
        # Show warning if there are failed files from a previous session
        self.after(500, self._check_failed_files_on_startup)

    def _autosave(self, *_):
        save_settings({
            'cache_path'  : self._cache_path.get(),
            'input_dir'   : self._input_dir.get(),
            'output_dir'  : self._output_dir.get(),
            'siteref_xlsx': self._xlsx_path,
            'library_dir' : self._lib_dir.get(),
            'date_mode'   : self._date_mode.get(),
            'siteref_mode': self._siteref_mode.get(),
        })

    def _apply_style(self):
        sty = ttk.Style(self)
        sty.theme_use('default')

        # Progress bars
        for name, color in [
            ('Horizontal.TProgressbar',         C['acc']),
            ('Overall.Horizontal.TProgressbar', C['grn']),
        ]:
            sty.configure(name,
                troughcolor=C['bg3'], background=color,
                darkcolor=color, lightcolor=color,
                borderwidth=0, relief='flat', thickness=5)
        sty.layout('Overall.Horizontal.TProgressbar',
                   sty.layout('Horizontal.TProgressbar'))

        # Notebook (tabs)
        sty.configure('TNotebook',
                      background=C['titlebar'], borderwidth=0, tabmargins=[0, 0, 0, 0])
        sty.configure('TNotebook.Tab',
                      background=C['titlebar'], foreground=C['fg3'],
                      padding=[16, 9], font=FONT_UI, borderwidth=0)
        sty.map('TNotebook.Tab',
                background=[('selected', C['tab_sel'])],
                foreground=[('selected', C['acc'])],
                expand=[('selected', [0, 0, 0, 0])])

        # Treeview
        sty.configure('Treeview',
                      background=C['card'], foreground=C['fg2'],
                      fieldbackground=C['card'], rowheight=24,
                      font=FONT_UIS, borderwidth=0)
        sty.configure('Treeview.Heading',
                      background=C['card2'], foreground=C['fg3'],
                      font=FONT_BADGE, relief='flat', borderwidth=0)
        sty.map('Treeview',
                background=[('selected', C['acc_bg'])],
                foreground=[('selected', C['acc'])])

        # Scrollbar
        sty.configure('TScrollbar',
                      background=C['card2'], troughcolor=C['bg3'],
                      borderwidth=0, arrowcolor=C['fg3'], width=10)

        # Combobox
        sty.configure('TCombobox',
                      fieldbackground=C['card2'], background=C['card2'],
                      foreground=C['fg'], arrowcolor=C['fg3'], borderwidth=0)
        sty.map('TCombobox',
                fieldbackground=[('readonly', C['card2'])],
                foreground=[('readonly', C['fg'])])

    # ── UI BUILD ──────────────────────────────────────────────────────────

    def _build_ui(self):
        # ── App Chrome ───────────────────────────────────────────────────
        self.configure(bg=C['titlebar'])

        # Titlebar
        tb = tk.Frame(self, bg=C['titlebar'], height=56)
        tb.pack(fill='x'); tb.pack_propagate(False)

        # App icon + name
        left_chrome = tk.Frame(tb, bg=C['titlebar'])
        left_chrome.pack(side='left', padx=(16, 0), fill='y')
        tk.Label(left_chrome, text='⚙', bg=C['titlebar'], fg=C['acc'],
                 font=('Segoe UI', 18)).pack(side='left', padx=(0, 10))
        name_col = tk.Frame(left_chrome, bg=C['titlebar'])
        name_col.pack(side='left', fill='y', pady=8)
        tk.Label(name_col, text='Cluster Siteref Processor',
                 bg=C['titlebar'], fg=C['fg'], font=FONT_TITLE, anchor='w').pack(anchor='w')
        tk.Label(name_col,
                 text='Process CSV  ·  TQL Generator  ·  Data Library  ·  RNO Request',
                 bg=C['titlebar'], fg=C['fg3'], font=FONT_TINY, anchor='w').pack(anchor='w')

        # Right: version badge + author
        right_chrome = tk.Frame(tb, bg=C['titlebar'])
        right_chrome.pack(side='right', padx=16, fill='y')
        tk.Label(right_chrome, text='appByNathanael',
                 bg=C['titlebar'], fg=C['fg3'], font=FONT_TINY).pack(side='right', padx=(8, 0))
        v_badge = tk.Label(right_chrome, text=f' {APP_VERSION} ',
                           bg=C['acc_bg'], fg=C['acc'], font=FONT_BADGE,
                           padx=6, pady=3, relief='flat')
        v_badge.pack(side='right')

        # Accent line under titlebar
        tk.Frame(self, bg=C['acc'], height=2).pack(fill='x')

        # ── Tab notebook ─────────────────────────────────────────────────
        nb_host = tk.Frame(self, bg=C['titlebar'])
        nb_host.pack(fill='both', expand=True)

        self._nb = ttk.Notebook(nb_host)
        self._nb.pack(fill='both', expand=True, padx=0, pady=0)

        self._tab_proc = tk.Frame(self._nb, bg=C['bg'])
        self._tab_tql  = tk.Frame(self._nb, bg=C['bg'])
        self._tab_lib  = tk.Frame(self._nb, bg=C['bg'])
        self._tab_rno  = tk.Frame(self._nb, bg=C['bg'])
        self._tab_hist = tk.Frame(self._nb, bg=C['bg'])
        self._tab_kpi  = tk.Frame(self._nb, bg=C['bg'])
        self._tab_bs   = tk.Frame(self._nb, bg=C['bg'])
        self._tab_mp   = tk.Frame(self._nb, bg=C['bg'])
        self._tab_prs  = tk.Frame(self._nb, bg=C['bg'])
        self._tab_sbr  = tk.Frame(self._nb, bg=C['bg'])

        self._nb.add(self._tab_proc, text='  ⚙  Process CSV  ')
        self._nb.add(self._tab_tql,  text='  🔍  TQL Generator  ')
        self._nb.add(self._tab_prs,  text='  📡  PRS 5G  ')
        self._nb.add(self._tab_lib,  text='  📚  Data Library  ')
        self._nb.add(self._tab_rno,  text='  📋  RNO Request  ')
        self._nb.add(self._tab_hist, text='  🕐  Export History  ')
        self._nb.add(self._tab_kpi,  text='  📖  KPI Dictionary  ')
        self._nb.add(self._tab_bs,   text='  🏗  Build SiteRef  ')
        self._nb.add(self._tab_mp,   text='  🕐  MOCN Lookup  ')
        self._nb.add(self._tab_sbr,  text='  🎯  Site by Request  ')

        self._build_tab_processor(self._tab_proc)
        self._build_tab_tql(self._tab_tql)
        self._build_tab_prs(self._tab_prs)
        self._build_tab_library(self._tab_lib)
        self._build_tab_rno(self._tab_rno)
        self._build_tab_history(self._tab_hist)
        self._build_tab_kpi(self._tab_kpi)
        self._build_tab_buildsiteref(self._tab_bs)
        self._build_tab_mocn_lookup(self._tab_mp)
        self._build_tab_site_request(self._tab_sbr)

        # ── Status footer ────────────────────────────────────────────────
        ft = tk.Frame(self, bg=C['titlebar'])
        ft.pack(fill='x', side='bottom')
        tk.Frame(ft, bg=C['border'], height=1).pack(fill='x')
        tk.Label(ft,
                 text=(f'Cluster Siteref Processor {APP_VERSION}  ·  appByNathanael  '
                       f'·  Incremental indexer  ·  Settings auto-saved'),
                 bg=C['titlebar'], fg=C['fg3'], font=FONT_TINY).pack(pady=4)

    # ═══════════════════════════════════════════════════════════════════════
    # SHARED HELPERS
    # ═══════════════════════════════════════════════════════════════════════

    def _sec_hdr(self, parent, title, sub=''):
        """Section label row."""
        row = tk.Frame(parent, bg=C['bg'])
        row.pack(fill='x', pady=(0, 4))
        tk.Label(row, text=title, bg=C['bg'], fg=C['fg2'],
                 font=FONT_H3).pack(side='left')
        if sub:
            tk.Label(row, text=sub, bg=C['bg'], fg=C['fg3'],
                     font=FONT_TINY).pack(side='right')

    def _card_inner(self, card, padx=16, pady=12):
        """Convenience: return inner frame of a SectionCard."""
        f = tk.Frame(card, bg=C['card'], padx=padx, pady=pady)
        f.pack(fill='x')
        return f

    def _log_section(self, parent, title='📋  Log', height=10):
        """Reusable log panel — returns (card, log_widget)."""
        card = SectionCard(parent)
        hdr  = tk.Frame(card, bg=C['card2'], padx=14, pady=7)
        hdr.pack(fill='x')
        tk.Label(hdr, text=title, bg=C['card2'],
                 fg=C['fg2'], font=FONT_H3).pack(side='left')
        Win11Button(hdr, text='Clear', padx=8, pady=3,
                    command=lambda: _log_clear(log_w)).pack(side='right')
        inner = tk.Frame(card, bg=C['bg3'])
        inner.pack(fill='both', expand=True, padx=1, pady=(0, 1))
        log_w = tk.Text(inner, bg=C['bg3'], fg=C['fg2'],
                        font=FONT_MONO, relief='flat', bd=0,
                        wrap='word', state='disabled',
                        selectbackground=C['border'], height=height)
        sc = ttk.Scrollbar(inner, orient='vertical', command=log_w.yview)
        log_w.configure(yscrollcommand=sc.set)
        log_w.pack(side='left', fill='both', expand=True, padx=(10, 0), pady=6)
        sc.pack(side='right', fill='y', pady=6)
        for tag, fg in [('ok', C['grn']), ('err', C['red']),
                        ('warn', C['yel']), ('info', C['fg2']),
                        ('head', C['acc'])]:
            kw = {'foreground': fg}
            if tag == 'head':
                kw['font'] = (FONT_MONO[0], FONT_MONO[1], 'bold')
            log_w.tag_config(tag, **kw)
        return card, log_w

    # ═══════════════════════════════════════════════════════════════════════
    # TAB 1 — PROCESS CSV
    # ═══════════════════════════════════════════════════════════════════════

    def _build_tab_processor(self, parent):
        # Two-column layout: LEFT = config / controls, RIGHT = log
        outer = tk.Frame(parent, bg=C['bg'])
        outer.pack(fill='both', expand=True)
        outer.columnconfigure(0, weight=5)
        outer.columnconfigure(1, weight=4)
        outer.rowconfigure(0, weight=1)

        # ── LEFT: scrollable config ──────────────────────────────────────
        lf = tk.Frame(outer, bg=C['bg'])
        lf.grid(row=0, column=0, sticky='nsew', padx=(16, 6), pady=14)
        lf.rowconfigure(0, weight=1)
        lf.columnconfigure(0, weight=1)

        scroll = ScrollableFrame(lf)
        scroll.grid(row=0, column=0, sticky='nsew')
        lf.rowconfigure(0, weight=1)
        p = scroll.inner
        p.configure(padx=2, pady=2)

        # ① Siteref Cache ────────────────────────────────────────────────
        self._sec_hdr(p, '① Siteref Cache', 'Required before processing')
        card = SectionCard(p); card.pack(fill='x', pady=(0, 12))
        inn  = self._card_inner(card)

        # Status row
        sr = tk.Frame(inn, bg=C['card']); sr.pack(fill='x', pady=(0, 8))
        self._csi = tk.Label(sr, text='○', bg=C['card'], fg=C['fg3'],
                             font=('Segoe UI', 16))
        self._csi.pack(side='left', padx=(0, 10))
        sc2 = tk.Frame(sr, bg=C['card']); sc2.pack(side='left', fill='x', expand=True)
        self._cst = tk.Label(sc2, text='Cache not configured',
                             bg=C['card'], fg=C['fg2'], font=FONT_UIB, anchor='w')
        self._cst.pack(fill='x')
        self._css = tk.Label(sc2,
                             text="Click 'Setup from Excel' to build cache from Site Reference file",
                             bg=C['card'], fg=C['fg3'], font=FONT_UIS, anchor='w',
                             wraplength=340)
        self._css.pack(fill='x')

        Divider(inn).pack(fill='x', pady=8)

        # Cache file path
        prow = tk.Frame(inn, bg=C['card']); prow.pack(fill='x', pady=(0, 8))
        tk.Label(prow, text='Cache file:', bg=C['card'], fg=C['fg3'],
                 font=FONT_UIS, width=10, anchor='w').pack(side='left')
        Win11Entry(prow, textvariable=self._cache_path).pack(
            side='left', fill='x', expand=True, ipady=5, padx=(4, 8))

        brow = tk.Frame(inn, bg=C['card']); brow.pack(fill='x')
        Win11Button(brow, accent=True, text='📊  Setup from Excel',
                    command=self._open_setup).pack(side='left')
        Win11Button(brow, text='📂  Choose .json',
                    command=self._pick_cache_json).pack(side='left', padx=(8, 0))
        Win11Button(brow, text='↺',
                    command=self._refresh_cache_status).pack(side='right')

        # ② Input / Output ───────────────────────────────────────────────
        self._sec_hdr(p, '② Input & Output')
        io_frame = tk.Frame(p, bg=C['bg']); io_frame.pack(fill='x', pady=(0, 12))
        io_frame.columnconfigure(0, weight=1); io_frame.columnconfigure(1, weight=1)

        def _folder_card(col, icon, title, hint, var, cmd):
            c2 = SectionCard(io_frame)
            c2.grid(row=0, column=col, sticky='nsew',
                    padx=(0, 5) if col == 0 else (5, 0))
            inn2 = tk.Frame(c2, bg=C['card'], padx=12, pady=10)
            inn2.pack(fill='both', expand=True)
            th = tk.Frame(inn2, bg=C['card']); th.pack(fill='x', pady=(0, 6))
            tk.Label(th, text=icon, bg=C['card'], fg=C['acc'],
                     font=('Segoe UI', 14)).pack(side='left', padx=(0, 6))
            tc = tk.Frame(th, bg=C['card']); tc.pack(side='left')
            tk.Label(tc, text=title, bg=C['card'], fg=C['fg'],
                     font=FONT_UIB, anchor='w').pack(anchor='w')
            tk.Label(tc, text=hint, bg=C['card'], fg=C['fg3'],
                     font=FONT_UIS, anchor='w').pack(anchor='w')
            Win11Entry(inn2, textvariable=var).pack(fill='x', ipady=5, pady=(0, 6))
            Win11Button(inn2, text='📂  Browse', command=cmd).pack(anchor='w')

        _folder_card(0, '📥', 'Input Folder', '2G / 4G / 5G CSV — all in one folder',
                     self._input_dir, self._pick_input)
        _folder_card(1, '📤', 'Output Folder', 'Excel per cluster saved here',
                     self._output_dir, self._pick_output)

        # ③ Source Detection ─────────────────────────────────────────────
        self._sec_hdr(p, '③ Source Files Detected')
        src_card = SectionCard(p); src_card.pack(fill='x', pady=(0, 12))
        src_inn  = self._card_inner(src_card, pady=10)

        src_grid = tk.Frame(src_inn, bg=C['card']); src_grid.pack(fill='x')
        src_grid.columnconfigure(1, weight=1)

        def _src_row(row_i, lbl_text):
            tk.Label(src_grid, text=lbl_text, bg=C['card'], fg=C['fg3'],
                     font=FONT_UIS, width=11, anchor='w').grid(
                row=row_i, column=0, sticky='w', pady=3)
            lbl = tk.Label(src_grid, text='—  (set Input Folder first)',
                           bg=C['card'], fg=C['fg3'], font=FONT_UIS, anchor='w')
            lbl.grid(row=row_i, column=1, sticky='w')
            return lbl

        self._src_2g_lbl = _src_row(0, '2G CSV')
        self._src_xl_lbl = _src_row(1, '4G XL CSV')
        self._src_sf_lbl = _src_row(2, '4G SF CSV')
        self._src_5g_lbl = _src_row(3, '5G CSV')

        sb = tk.Frame(src_inn, bg=C['card']); sb.pack(fill='x', pady=(8, 0))
        Win11Button(sb, text='🔎  Detect Files',
                    command=self._detect_source_files).pack(side='left')
        self._input_dir.trace_add('write',
                                  lambda *_: self.after(400, self._detect_source_files))

        # ③½ 5G Configuration ─────────────────────────────────────────────
        self._sec_hdr(p, '③½ 5G Processor',
                      'Auto-detected from the Input Folder — override only if needed')
        g5_card = SectionCard(p); g5_card.pack(fill='x', pady=(0, 12))
        g5_inn  = self._card_inner(g5_card)

        # 5G input CSV
        g5_r1 = tk.Frame(g5_inn, bg=C['card']); g5_r1.pack(fill='x', pady=(0, 6))
        tk.Label(g5_r1, text='5G CSV:', bg=C['card'], fg=C['fg3'],
                 font=FONT_UIS, width=14, anchor='w').pack(side='left')
        self._5g_csv_path = tk.StringVar()
        Win11Entry(g5_r1, textvariable=self._5g_csv_path).pack(
            side='left', fill='x', expand=True, ipady=5, padx=(4, 8))
        Win11Button(g5_r1, text='📂 Browse',
                    command=self._pick_5g_csv).pack(side='left')

        # Rinjani Excel
        g5_r2 = tk.Frame(g5_inn, bg=C['card']); g5_r2.pack(fill='x', pady=(0, 6))
        tk.Label(g5_r2, text='Rinjani Excel:', bg=C['card'], fg=C['fg3'],
                 font=FONT_UIS, width=14, anchor='w').pack(side='left')
        self._5g_rinjani_path = tk.StringVar()
        Win11Entry(g5_r2, textvariable=self._5g_rinjani_path).pack(
            side='left', fill='x', expand=True, ipady=5, padx=(4, 8))
        Win11Button(g5_r2, text='📂 Browse',
                    command=self._pick_5g_rinjani).pack(side='left')

        # Export level
        g5_r3 = tk.Frame(g5_inn, bg=C['card']); g5_r3.pack(fill='x', pady=(0, 4))
        tk.Label(g5_r3, text='Export Level:', bg=C['card'], fg=C['fg3'],
                 font=FONT_UIS, width=14, anchor='w').pack(side='left')
        self._5g_export_level = tk.StringVar(value='per_cluster')
        for v, lbl in (('per_cluster', 'Per Cluster (1 file/cluster)'),
                       ('per_area',    'Per Area/Kota (1 file/kota)')):
            tk.Radiobutton(g5_r3, text=lbl, variable=self._5g_export_level, value=v,
                           bg=C['card'], fg=C['fg2'], selectcolor=C['bg3'],
                           activebackground=C['card'], activeforeground=C['acc'],
                           font=FONT_UIS).pack(side='left', padx=(0, 12))

        tk.Label(g5_inn,
                 text='5G CSV and Rinjani are auto-filled from the Input Folder '
                      '(§②) when present — you normally leave these untouched. '
                      'Clear the 5G CSV to skip 5G. Rinjani is required when a 5G '
                      'CSV is set.',
                 bg=C['card'], fg=C['fg3'], font=FONT_UIS,
                 wraplength=620, anchor='w').pack(fill='x', pady=(2, 0))

        # ④ Run ──────────────────────────────────────────────────────────
        self._sec_hdr(p, '④ Run Processing')
        run_card = SectionCard(p); run_card.pack(fill='x', pady=(0, 12))
        run_inn  = self._card_inner(run_card)

        run_top = tk.Frame(run_inn, bg=C['card']); run_top.pack(fill='x', pady=(0, 10))

        self._btn_run = Win11Button(
            run_top, accent=True, text='▶  Run Processing',
            command=self._start_run,
            font=('Segoe UI', 11, 'bold'), padx=20, pady=9)
        self._btn_run.pack(side='left')
        Win11Button(run_top, text='🗂  Output',
                    command=self._open_output).pack(side='left', padx=(8, 0))
        Win11Button(run_top, text='📊  Logs',
                    command=self._open_logs).pack(side='left', padx=(8, 0))

        # Output Split Mode
        dm_f = tk.Frame(run_inn, bg=C['card']); dm_f.pack(fill='x', pady=(6, 0))
        tk.Label(dm_f, text='Output Split Mode:', bg=C['card'], fg=C['fg3'],
                 font=FONT_UIS).pack(side='left', padx=(0, 8))
        for v in ('No Split / Keep Full Input Range',
                  'Split by Operational Day 06:00\u201305:59'):
            tk.Radiobutton(dm_f, text=v, variable=self._date_mode, value=v,
                           bg=C['card'], fg=C['fg2'],
                           selectcolor=C['bg3'],
                           activebackground=C['card'],
                           activeforeground=C['acc'],
                           font=FONT_UIS).pack(side='left', padx=(0, 12))
        tk.Label(run_inn,
                 text='No Split keeps all input dates in one output file per cluster. '
                      'Split by Operational Day is only for hourly data.',
                 bg=C['card'], fg=C['fg3'], font=FONT_UIS,
                 wraplength=700, anchor='w').pack(fill='x', pady=(2, 4))

        tk.Checkbutton(
            run_inn,
            text='No Split — export all clusters to one file',
            variable=self.no_split_var,
            bg=C['card'], fg=C['fg2'],
            selectcolor=C['bg3'],
            activebackground=C['card'],
            activeforeground=C['acc'],
            font=FONT_UIS,
        ).pack(anchor='w', pady=(2, 4))

        # FIX (siteref temporal-awareness gap): Snapshot vs Historical vendor
        # resolution toggle. Snapshot = unchanged legacy behavior (default).
        # Historical = per-row Before/After MOCN vendor via resolve_mocn_period()
        # — auto-falls-back to Snapshot with a warning if the loaded cache
        # doesn't have vendor_before/vendor_after (see run_processing()).
        sr_f = tk.Frame(run_inn, bg=C['card']); sr_f.pack(fill='x', pady=(6, 2))
        tk.Label(sr_f, text='Vendor Resolution:', bg=C['card'], fg=C['fg2'],
                 font=FONT_UIS).pack(side='left', padx=(0, 8))
        for v, lbl in (('snapshot', 'Snapshot (current vendor, legacy behavior)'),
                       ('historical', 'Historical (MOCN-aware Before/After)')):
            tk.Radiobutton(sr_f, text=lbl, variable=self._siteref_mode, value=v,
                           bg=C['card'], fg=C['fg2'],
                           selectcolor=C['bg3'],
                           activebackground=C['card'],
                           activeforeground=C['acc'],
                           font=FONT_UIS).pack(side='left', padx=(0, 12))
        tk.Label(run_inn,
                 text='Historical requires a siteref cache built from the v11 CSV pipeline '
                      '(vendor_before/vendor_after/mocn_datetime) — a snapshot-only cache '
                      '(e.g. from the legacy Excel loader) will fall back to Snapshot mode '
                      'automatically for this run, with a warning in the log.',
                 bg=C['card'], fg=C['fg3'], font=FONT_UIS,
                 wraplength=700, anchor='w').pack(fill='x', pady=(0, 4))

        # ⑤ Progress ─────────────────────────────────────────────────────
        prog_card = SectionCard(p); prog_card.pack(fill='x', pady=(0, 12))
        prog_inn  = self._card_inner(prog_card, pady=10)

        pr1 = tk.Frame(prog_inn, bg=C['card']); pr1.pack(fill='x', pady=(0, 3))
        tk.Label(pr1, text='Overall', bg=C['card'], fg=C['fg3'],
                 font=FONT_UIS).pack(side='left')
        self._lbl_jobs = tk.Label(pr1, text='—', bg=C['card'],
                                   fg=C['fg3'], font=FONT_UIS)
        self._lbl_jobs.pack(side='right')
        self._pbar_overall = ttk.Progressbar(prog_inn, mode='determinate',
                                              maximum=100,
                                              style='Overall.Horizontal.TProgressbar')
        self._pbar_overall.pack(fill='x', pady=(0, 8))

        pr2 = tk.Frame(prog_inn, bg=C['card']); pr2.pack(fill='x', pady=(0, 3))
        self._lbl_task = tk.Label(pr2, text='Waiting…', bg=C['card'],
                                   fg=C['fg2'], font=FONT_UIS)
        self._lbl_task.pack(side='left')
        self._lbl_eta = tk.Label(pr2, text='', bg=C['card'],
                                  fg=C['yel'], font=FONT_UIS)
        self._lbl_eta.pack(side='right')
        self._pbar_cur = ttk.Progressbar(prog_inn, mode='determinate', maximum=100)
        self._pbar_cur.pack(fill='x')

        # ⑥ Completeness table ───────────────────────────────────────────
        self._sec_hdr(p, '⑥ Completeness', 'Updated after each run')
        comp_card = SectionCard(p); comp_card.pack(fill='x', pady=(0, 12))
        comp_inn  = self._card_inner(comp_card, pady=10)

        self._comp_summary_lbl = tk.Label(comp_inn,
            text='No processing run yet.',
            bg=C['card'], fg=C['fg3'], font=FONT_UIS, anchor='w', justify='left')
        self._comp_summary_lbl.pack(fill='x', pady=(0, 8))

        tbl_f = tk.Frame(comp_inn, bg=C['bg3'])
        tbl_f.pack(fill='x')
        cols = ('Cluster', '2G', '4G', '5G', 'Status')
        self._comp_tree = ttk.Treeview(tbl_f, columns=cols,
                                       show='headings', height=5)
        widths = {'Cluster': 200, '2G': 55, '4G': 55, '5G': 55, 'Status': 160}
        for c in cols:
            self._comp_tree.heading(c, text=c)
            self._comp_tree.column(c, width=widths[c],
                                   anchor='w' if c == 'Cluster' else 'center')
        comp_sb = ttk.Scrollbar(tbl_f, orient='vertical',
                                command=self._comp_tree.yview)
        self._comp_tree.configure(yscrollcommand=comp_sb.set)
        self._comp_tree.pack(side='left', fill='x', expand=True)
        comp_sb.pack(side='right', fill='y')
        self._comp_tree.tag_configure('ok',   background=C['grn_bg'], foreground=C['grn'])
        self._comp_tree.tag_configure('warn', background=C['yel_bg'], foreground=C['yel'])
        self._comp_tree.tag_configure('err',  background=C['red_bg'], foreground=C['red'])

        tk.Frame(p, bg=C['bg'], height=10).pack()  # bottom padding

        # ── RIGHT: process log ───────────────────────────────────────────
        rf = tk.Frame(outer, bg=C['bg'])
        rf.grid(row=0, column=1, sticky='nsew', padx=(0, 16), pady=14)
        rf.rowconfigure(0, weight=1)
        rf.columnconfigure(0, weight=1)

        tk.Label(rf, text='Process Log', bg=C['bg'],
                 fg=C['fg2'], font=FONT_H3).pack(anchor='w', pady=(0, 6))
        log_card, self._proc_log = self._log_section(rf, title='📋  Run log', height=38)
        log_card.pack(fill='both', expand=True)

    # ═══════════════════════════════════════════════════════════════════════
    # TAB 2 — TQL GENERATOR
    # ═══════════════════════════════════════════════════════════════════════

    def _build_tab_tql(self, parent):
        # Split: left (inputs + summary) | right (outputs)
        main = tk.Frame(parent, bg=C['bg'])
        main.pack(fill='both', expand=True)
        main.columnconfigure(0, weight=2)
        main.columnconfigure(1, weight=3)
        main.rowconfigure(0, weight=1)

        # ── LEFT PANEL ──────────────────────────────────────────────────
        left_outer = tk.Frame(main, bg=C['bg'])
        left_outer.grid(row=0, column=0, sticky='nsew', padx=(14, 6), pady=14)

        lscroll = ScrollableFrame(left_outer)
        lscroll.pack(fill='both', expand=True)
        lp = lscroll.inner

        tk.Label(lp, text="🔍  TQL Generator", bg=C['bg'],
                 fg=C['fg'], font=FONT_H2).pack(anchor='w', pady=(0, 4))
        tk.Label(lp, text="Generate Huawei query filters from site list",
                 bg=C['bg'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w', pady=(0, 12))

        # Cache status indicator
        self._tql_cache_card = SectionCard(lp)
        self._tql_cache_card.pack(fill='x', pady=(0, 12))
        tcc_inner = tk.Frame(self._tql_cache_card, bg=C['card'], padx=12, pady=8)
        tcc_inner.pack(fill='x')
        self._tql_cache_lbl = tk.Label(tcc_inner,
            text="ℹ  Cache status will appear here after you configure it in the Processor tab.",
            bg=C['card'], fg=C['fg3'], font=FONT_UIS, anchor='w', wraplength=300, justify='left')
        self._tql_cache_lbl.pack(fill='x')

        # Site input
        tk.Label(lp, text="Site / Tower IDs", bg=C['bg'],
                 fg=C['acc'], font=FONT_UIB).pack(anchor='w', pady=(0, 2))
        tk.Label(lp, text="Paste one per line, or comma / semicolon separated:",
                 bg=C['bg'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w')
        self._tql_sites_txt = Win11Text(lp, height=9, width=36)
        self._tql_sites_txt.pack(fill='x', pady=(4, 8))

        # Action buttons
        btn_row = tk.Frame(lp, bg=C['bg']); btn_row.pack(fill='x', pady=(0, 12))
        Win11Button(btn_row, accent=True, text="⚡  Generate TQL",
                    command=self._run_tql_generate,
                    font=('Segoe UI', 10, 'bold'), padx=18, pady=8).pack(side='left')
        Win11Button(btn_row, text="✕  Clear",
                    command=self._tql_clear_all).pack(side='left', padx=(8, 0))

        # Summary card
        tk.Label(lp, text="Summary", bg=C['bg'],
                 fg=C['acc'], font=FONT_UIB).pack(anchor='w', pady=(0, 2))
        sum_card = SectionCard(lp); sum_card.pack(fill='x', pady=(0, 8))
        sum_inner = tk.Frame(sum_card, bg=C['card'], padx=12, pady=10)
        sum_inner.pack(fill='x')
        self._tql_summary_lbl = tk.Label(sum_inner,
            text="No TQL generated yet.",
            bg=C['card'], fg=C['fg3'], font=FONT_UIS, justify='left', anchor='w')
        self._tql_summary_lbl.pack(fill='x')

        # Unmatched sites
        tk.Label(lp, text="Unmatched / Warnings", bg=C['bg'],
                 fg=C['acc'], font=FONT_UIB).pack(anchor='w', pady=(8, 2))
        self._tql_warn_txt = tk.Text(lp, bg=C['bg3'], fg=C['yel'],
                                     font=FONT_MONO, relief='flat', bd=0,
                                     height=5, state='disabled',
                                     highlightthickness=1,
                                     highlightbackground=C['border'])
        self._tql_warn_txt.pack(fill='x', pady=(0, 8))

        # Export all button (bottom of left)
        Win11Button(lp, text="💾  Export All TQL to TXT",
                    command=self._tql_export_txt).pack(anchor='w', pady=(0, 14))
        tk.Frame(lp, bg=C['bg'], height=10).pack()

        # ── RIGHT PANEL ─────────────────────────────────────────────────
        rp = tk.Frame(main, bg=C['bg'])
        rp.grid(row=0, column=1, sticky='nsew', padx=(6, 14), pady=14)
        rp.rowconfigure(0, weight=0)
        rp.rowconfigure(1, weight=1)
        rp.rowconfigure(2, weight=1)
        rp.rowconfigure(3, weight=1)

        # Inner notebook for 3 TQL outputs
        tk.Label(rp, text="TQL Outputs", bg=C['bg'],
                 fg=C['fg'], font=FONT_H2).pack(anchor='w', pady=(0, 8))

        self._tql_nb = ttk.Notebook(rp)
        self._tql_nb.pack(fill='both', expand=True)

        self._tql_tab_2g  = tk.Frame(self._tql_nb, bg=C['bg'])
        self._tql_tab_xl  = tk.Frame(self._tql_nb, bg=C['bg'])
        self._tql_tab_sf  = tk.Frame(self._tql_nb, bg=C['bg'])
        self._tql_nb.add(self._tql_tab_2g, text='  2G TQL  ')
        self._tql_nb.add(self._tql_tab_xl, text='  4G XL TQL  ')
        self._tql_nb.add(self._tql_tab_sf, text='  4G SF TQL  ')

        self._tql_text_2g  = self._make_tql_output_tab(self._tql_tab_2g,  '2G')
        self._tql_text_xl  = self._make_tql_output_tab(self._tql_tab_xl,  '4G XL')
        self._tql_text_sf  = self._make_tql_output_tab(self._tql_tab_sf,  '4G SF')

        # Store last result for export
        self._tql_last_result = None
        self._tql_last_sites  = []

        # Refresh cache label now
        self._tql_refresh_cache_label()

    def _make_tql_output_tab(self, parent, label):
        """Create a TQL output panel with text area + copy/save buttons."""
        p = tk.Frame(parent, bg=C['bg'], padx=0, pady=0)
        p.pack(fill='both', expand=True)

        # Button row
        br = tk.Frame(p, bg=C['bg'])
        br.pack(fill='x', pady=(8, 4), padx=8)
        tk.Label(br, text=f"{label} TQL", bg=C['bg'],
                 fg=C['fg3'], font=FONT_UIS).pack(side='left')

        txt = tk.Text(p, bg=C['bg3'], fg=C['acc'], font=FONT_MONO,
                      relief='flat', bd=0, wrap='word',
                      highlightthickness=1, highlightbackground=C['border'],
                      selectbackground=C['border'], padx=10, pady=8)
        sc = ttk.Scrollbar(p, orient='vertical', command=txt.yview)
        txt.configure(yscrollcommand=sc.set)
        txt.pack(side='left', fill='both', expand=True, padx=(8, 0), pady=(0, 8))
        sc.pack(side='right', fill='y', pady=(0, 8), padx=(0, 8))

        # Copy button at bottom
        bb = tk.Frame(p, bg=C['bg']); bb.pack(fill='x', padx=8, pady=(0, 8))

        def _copy(t=txt):
            content = t.get('1.0', 'end').strip()
            if content:
                self.clipboard_clear()
                self.clipboard_append(content)
                messagebox.showinfo("Copied ✓", f"{label} TQL copied to clipboard.", parent=self)

        def _save(lbl=label, t=txt):
            content = t.get('1.0', 'end').strip()
            if not content:
                messagebox.showwarning("Empty", f"No {lbl} TQL to save.", parent=self)
                return
            p_out = filedialog.asksaveasfilename(
                title=f"Save {lbl} TQL",
                defaultextension='.txt',
                filetypes=[("Text file", "*.txt")],
                initialfile=f'TQL_{lbl.replace(" ","_")}_{datetime.now().strftime("%Y%m%d_%H%M%S")}.txt')
            if p_out:
                with open(p_out, 'w', encoding='utf-8') as f:
                    f.write(content)
                messagebox.showinfo("Saved ✓", f"Saved to:\n{p_out}", parent=self)

        Win11Button(bb, text="📋  Copy", command=_copy).pack(side='left')
        Win11Button(bb, text="💾  Save TXT", command=_save).pack(side='left', padx=(8, 0))

        return txt

    def _tql_refresh_cache_label(self):
        cp = self._cache_path.get().strip()
        if cp and os.path.isfile(cp):
            try:
                _, _, _, meta = load_cache(cp)
                ne = meta.get('n_entries', '?')
                nc = meta.get('n_clusters', '?')
                ne_fmt = f"{ne:,}" if isinstance(ne, int) else str(ne)
                self._tql_cache_lbl.config(
                    text=f"✅  Cache ready — {ne_fmt} entries, {nc} clusters\n{cp}",
                    fg=C['grn'])
            except Exception as e:
                self._tql_cache_lbl.config(
                    text=f"✗  Cache invalid: {e}", fg=C['red'])
        else:
            self._tql_cache_lbl.config(
                text="⚠  No cache configured. Go to Processor tab → Setup from Excel.",
                fg=C['yel'])

    def _tql_set_text(self, widget, content):
        widget.config(state='normal')
        widget.delete('1.0', 'end')
        widget.insert('end', content)
        widget.config(state='disabled')

    def _tql_set_warn(self, lines):
        self._tql_warn_txt.config(state='normal')
        self._tql_warn_txt.delete('1.0', 'end')
        if lines:
            self._tql_warn_txt.insert('end', '\n'.join(f'⚠  {w}' for w in lines))
        else:
            self._tql_warn_txt.insert('end', '✅  No warnings.')
        self._tql_warn_txt.config(state='disabled')

    def _run_tql_generate(self):
        # Refresh cache label every time (user may have changed cache)
        self._tql_refresh_cache_label()

        raw = self._tql_sites_txt.get('1.0', 'end').strip()
        if not raw:
            messagebox.showwarning("No Input",
                "Please paste at least one site/tower ID.", parent=self)
            return

        sites = _parse_input_list(raw)
        if not sites:
            messagebox.showwarning("No Valid Sites",
                "Could not parse any valid site IDs from input.", parent=self)
            return

        cp = self._cache_path.get().strip()

        # Run synchronously (fast — pure dict lookup, no IO)
        result = generate_tql(sites, cp)
        self._tql_last_result = result
        self._tql_last_sites  = sites

        # ── Populate output text areas ──
        self._tql_set_text(self._tql_text_2g,
            result['tql_2g'] if result['tql_2g'] else '(no 2G TQL generated)')
        self._tql_set_text(self._tql_text_xl,
            result['tql_4g_xl'] if result['tql_4g_xl'] else '(no 4G XL TQL generated)')
        self._tql_set_text(self._tql_text_sf,
            result['tql_4g_sf'] if result['tql_4g_sf'] else '(no 4G SF TQL generated)')

        # ── Summary ──
        matched   = result['sites_matched']
        unmatched = result['sites_unmatched']
        summary = (
            f"Sites requested         : {result['sites_requested']}\n"
            f"Sites matched           : {len(matched)}\n"
            f"Sites unmatched         : {len(unmatched)}\n"
            f"─────────────────────────\n"
            f"4G cells found          : {result['cells_4g_found']}\n"
            f"4G XL base IDs generated: {result['xl_base_ids']}\n"
            f"4G SF full cells        : {result['sf_cells']}\n"
            f"2G site filters         : {result['2g_filters']}"
        )
        self._tql_summary_lbl.config(text=summary,
            fg=C['grn'] if not unmatched else C['yel'])

        # ── Warnings ──
        warn_lines = list(result.get('warnings', []))
        if unmatched:
            warn_lines = [f"Site not in siteref: {s}" for s in unmatched] + warn_lines
        self._tql_set_warn(warn_lines)

        # Switch to appropriate output tab automatically
        if result['tql_2g']:
            self._tql_nb.select(0)

    def _tql_clear_all(self):
        self._tql_sites_txt.delete('1.0', 'end')
        for tw in (self._tql_text_2g, self._tql_text_xl, self._tql_text_sf):
            self._tql_set_text(tw, '')
        self._tql_summary_lbl.config(text="No TQL generated yet.", fg=C['fg3'])
        self._tql_set_warn([])
        self._tql_last_result = None
        self._tql_last_sites  = []

    def _tql_export_txt(self):
        if not self._tql_last_result:
            messagebox.showwarning("Nothing to Export",
                "Generate TQL first before exporting.", parent=self)
            return
        ts      = datetime.now().strftime('%Y%m%d_%H%M%S')
        fname   = f"TQL_Request_{ts}.txt"
        out_path = os.path.join(EXPORTS_DIR, fname)
        try:
            export_tql_txt(self._tql_last_result, self._tql_last_sites, out_path)
            if messagebox.askyesno("Exported ✓",
                    f"TQL exported to:\n{out_path}\n\nOpen file location?", parent=self):
                self._open_folder(EXPORTS_DIR)
        except Exception as e:
            messagebox.showerror("Export Error", str(e), parent=self)

    # ═══════════════════════════════════════════════════════════════════════
    # TAB — PRS 5G  (Generate Input Script PRS 5G — OSS NR Cell import file)
    # ═══════════════════════════════════════════════════════════════════════

    def _build_tab_prs(self, parent):
        # Two-column: left config (scrollable) | right log
        outer = tk.Frame(parent, bg=C['bg']); outer.pack(fill='both', expand=True)
        outer.columnconfigure(0, weight=5); outer.columnconfigure(1, weight=4)
        outer.rowconfigure(0, weight=1)

        lf = tk.Frame(outer, bg=C['bg'])
        lf.grid(row=0, column=0, sticky='nsew', padx=(16, 6), pady=14)
        lf.rowconfigure(0, weight=1); lf.columnconfigure(0, weight=1)
        scroll = ScrollableFrame(lf); scroll.grid(row=0, column=0, sticky='nsew')
        p = scroll.inner; p.configure(padx=2, pady=2)

        self._sec_hdr(p, '📡  Generate Input PRS 5G',
                      'Cluster / Site / gNodeB → OSS "Input PRS 5G" file '
                      '(NE Type=5GBTS, Object Type=NR Cell)')

        # ① Source files
        self._sec_hdr(p, '① Source Files')
        sc = SectionCard(p); sc.pack(fill='x', pady=(0, 10))
        si = self._card_inner(sc)

        self._prs_master  = tk.StringVar()
        self._prs_gnbcsv  = tk.StringVar()
        self._prs_siteref = tk.StringVar()

        def _src_row(var, label, hint, cmd):
            tk.Label(si, text=label, bg=C['card'], fg=C['fg3'],
                     font=FONT_UIS).pack(anchor='w')
            r = tk.Frame(si, bg=C['card']); r.pack(fill='x', pady=(2, 2))
            Win11Entry(r, textvariable=var).pack(side='left', fill='x',
                                                 expand=True, ipady=4, padx=(0, 6))
            Win11Button(r, text='📂', command=cmd).pack(side='right')
            tk.Label(si, text=hint, bg=C['card'], fg=C['fg3'],
                     font=FONT_TINY).pack(anchor='w', pady=(0, 6))

        _src_row(self._prs_master, 'Master NR Cell *  (.csv / RAN 5G .xlsx)',
                 'Required — 5GBTS@NR Cell.csv or RAN 5G Excel.', self._prs_pick_master)
        _src_row(self._prs_gnbcsv, 'gNodeB CSV  (cluster source from OSS)',
                 'Optional — 5GBTS@gNodeB.csv. Priority 1 for cluster resolution.',
                 self._prs_pick_gnbcsv)
        _src_row(self._prs_siteref, 'Rinjani Siteref  (cluster fallback)',
                 'Optional — Rinjani_Internal_Clean_List.xlsx. Priority 2.',
                 self._prs_pick_siteref)
        Win11Button(si, text='🔎  Auto-detect from REFERENCE',
                    command=self._prs_autodetect).pack(anchor='w', pady=(2, 0))

        # ② Mode
        self._sec_hdr(p, '② Input Mode')
        self._prs_mode = tk.StringVar(value='cluster')
        mc = SectionCard(p); mc.pack(fill='x', pady=(0, 10))
        mi = self._card_inner(mc)
        mrow = tk.Frame(mi, bg=C['card']); mrow.pack(fill='x')
        for v, lbl in (('cluster', 'Per Cluster'),
                       ('manual', 'Site Code / gNodeB Name')):
            tk.Radiobutton(mrow, text=lbl, variable=self._prs_mode, value=v,
                           bg=C['card'], fg=C['fg2'], selectcolor=C['bg3'],
                           activebackground=C['card'], activeforeground=C['acc'],
                           command=self._prs_on_mode_change,
                           font=FONT_UI).pack(side='left', padx=(0, 14))

        # Cluster inputs
        self._prs_cluster_frame = tk.Frame(mi, bg=C['card'])
        tk.Label(self._prs_cluster_frame,
                 text='Cluster Name — one per line '
                      '(e.g. H_32.75_CL03_Kota Bekasi):',
                 bg=C['card'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w', pady=(8, 2))
        self._prs_cluster_txt = Win11Text(self._prs_cluster_frame, height=5, width=40)
        self._prs_cluster_txt.pack(fill='x')
        omode = tk.Frame(self._prs_cluster_frame, bg=C['card'])
        omode.pack(fill='x', pady=(6, 0))
        tk.Label(omode, text='Output:', bg=C['card'], fg=C['fg3'],
                 font=FONT_UIS).pack(side='left', padx=(0, 8))
        self._prs_cluster_mode = tk.StringVar(value='separate')
        for v, lbl in (('separate', 'File per cluster'),
                       ('combined', 'Combined (1 file)')):
            tk.Radiobutton(omode, text=lbl, variable=self._prs_cluster_mode, value=v,
                           bg=C['card'], fg=C['fg2'], selectcolor=C['bg3'],
                           activebackground=C['card'], activeforeground=C['acc'],
                           font=FONT_UIS).pack(side='left', padx=(0, 10))

        # Manual inputs
        self._prs_manual_frame = tk.Frame(mi, bg=C['card'])
        tk.Label(self._prs_manual_frame,
                 text='Site Code — one per line (e.g. JAW-JK-CKG-8213):',
                 bg=C['card'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w', pady=(8, 2))
        self._prs_site_txt = Win11Text(self._prs_manual_frame, height=4, width=40)
        self._prs_site_txt.pack(fill='x')
        tk.Label(self._prs_manual_frame,
                 text='gNodeB Name — one per line (exact match):',
                 bg=C['card'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w', pady=(6, 2))
        self._prs_gnb_txt = Win11Text(self._prs_manual_frame, height=4, width=40)
        self._prs_gnb_txt.pack(fill='x')

        # ③ Output folder
        self._sec_hdr(p, '③ Output Folder')
        oc = SectionCard(p); oc.pack(fill='x', pady=(0, 10))
        oi = self._card_inner(oc)
        self._prs_out_dir = tk.StringVar(value=os.path.join(EXPORTS_DIR, 'PRS_5G'))
        orow = tk.Frame(oi, bg=C['card']); orow.pack(fill='x')
        Win11Entry(orow, textvariable=self._prs_out_dir).pack(
            side='left', fill='x', expand=True, ipady=4, padx=(0, 6))
        Win11Button(orow, text='📂', command=self._prs_pick_outdir).pack(side='right')

        Win11Button(p, accent=True, text='▶  Generate Input PRS 5G',
                    command=self._prs_generate,
                    font=('Segoe UI', 11, 'bold'), padx=20, pady=9).pack(anchor='w', pady=(4, 10))

        # Right: log
        rf = tk.Frame(outer, bg=C['bg'])
        rf.grid(row=0, column=1, sticky='nsew', padx=(0, 16), pady=14)
        rf.rowconfigure(1, weight=1); rf.columnconfigure(0, weight=1)
        tk.Label(rf, text='Log & Status', bg=C['bg'], fg=C['fg2'],
                 font=FONT_UIB).grid(row=0, column=0, sticky='w', pady=(0, 6))
        self._prs_status = tk.Label(rf, text='Ready.', bg=C['bg'], fg=C['fg3'],
                                    font=FONT_UIS, anchor='w')
        self._prs_status.grid(row=2, column=0, sticky='ew', pady=(6, 0))
        log_c, self._prs_log = _make_log_widget(rf, height=24)
        log_c.grid(row=1, column=0, sticky='nsew')

        self._prs_last_out_dir = ''
        self._prs_on_mode_change()
        self.after(300, self._prs_autodetect)   # convenience: prefill if REFERENCE present

    def _prs_on_mode_change(self):
        if self._prs_mode.get() == 'cluster':
            self._prs_manual_frame.pack_forget()
            self._prs_cluster_frame.pack(fill='x')
        else:
            self._prs_cluster_frame.pack_forget()
            self._prs_manual_frame.pack(fill='x')

    def _prs_pick_master(self):
        p = filedialog.askopenfilename(
            title='Select Master NR Cell (CSV or RAN 5G Excel)',
            filetypes=[('CSV & Excel', '*.csv *.xlsx'), ('All', '*.*')])
        if p:
            self._prs_master.set(p)
            # auto-detect gNodeB CSV next to it
            sib = os.path.join(os.path.dirname(p), '5GBTS@gNodeB.csv')
            if os.path.isfile(sib) and not self._prs_gnbcsv.get():
                self._prs_gnbcsv.set(sib)

    def _prs_pick_gnbcsv(self):
        p = filedialog.askopenfilename(title='Select gNodeB CSV',
            filetypes=[('CSV', '*.csv'), ('All', '*.*')])
        if p: self._prs_gnbcsv.set(p)

    def _prs_pick_siteref(self):
        p = filedialog.askopenfilename(title='Select Rinjani Siteref Excel',
            filetypes=[('Excel', '*.xlsx *.xlsm'), ('All', '*.*')])
        if p: self._prs_siteref.set(p)

    def _prs_pick_outdir(self):
        p = filedialog.askdirectory(title='Select PRS 5G Output Folder')
        if p: self._prs_out_dir.set(p)

    def _prs_autodetect(self):
        """Prefill source files from REFERENCE/object_groups(5G) when present."""
        og = os.path.join(BASE_DIR, 'REFERENCE', 'object_groups(5G)')
        if not os.path.isdir(og):
            return
        master = os.path.join(og, '5GBTS@NR Cell.csv')
        gnb    = os.path.join(og, '5GBTS@gNodeB.csv')
        if not self._prs_master.get() and os.path.isfile(master):
            self._prs_master.set(master)
        if not self._prs_gnbcsv.get() and os.path.isfile(gnb):
            self._prs_gnbcsv.set(gnb)
        if not self._prs_siteref.get():
            rj = find_rinjani_xlsx(og)
            if rj:
                self._prs_siteref.set(rj)

    def _prs_generate(self):
        master  = self._prs_master.get().strip()
        gnbcsv  = self._prs_gnbcsv.get().strip()
        siteref = self._prs_siteref.get().strip()
        out_dir = self._prs_out_dir.get().strip() or os.path.join(EXPORTS_DIR, 'PRS_5G')
        mode    = self._prs_mode.get()

        if not master or not os.path.isfile(master):
            messagebox.showwarning('Master required',
                'Select a valid Master NR Cell file (CSV or RAN 5G Excel).')
            return

        if mode == 'cluster':
            clusters = prs_parse_input_list(self._prs_cluster_txt.get('1.0', 'end'))
            if not clusters:
                messagebox.showwarning('No cluster', 'Enter at least one Cluster Name.')
                return
            if not gnbcsv and not siteref:
                messagebox.showwarning('No cluster source',
                    'Cluster mode needs a gNodeB CSV and/or Rinjani siteref.')
                return
            payload = ('cluster', clusters, self._prs_cluster_mode.get())
        else:
            sites = prs_parse_input_list(self._prs_site_txt.get('1.0', 'end'))
            gnbs  = prs_parse_input_list(self._prs_gnb_txt.get('1.0', 'end'))
            if not sites and not gnbs:
                messagebox.showwarning('No input',
                    'Enter at least one Site Code or gNodeB Name.')
                return
            payload = ('manual', sites, gnbs)

        _log_clear(self._prs_log)
        self._prs_status.config(text='Processing…', fg=C['acc'])
        ts = datetime.now().strftime('%Y%m%d_%H%M%S')

        def logq(msg, kind='info'):
            self._msg_queue.put({'type': 'prs_log', 'text': msg, 'kind': kind})

        def _work():
            try:
                logq(f'[1] Loading master NR Cell: {os.path.basename(master)}')
                records = prs_load_master(master, log_fn=logq)
                logq(f'    → {len(records):,} cell records', 'ok')

                gnb_maps = None
                if gnbcsv and os.path.isfile(gnbcsv):
                    logq('[2] Loading gNodeB CSV…')
                    gnb_maps = prs_load_gnb_csv(gnbcsv, log_fn=logq)
                    logq(f'    → {len(gnb_maps[0]):,} object groups', 'ok')
                sr_maps = None
                if siteref and os.path.isfile(siteref):
                    logq('[3] Loading Rinjani siteref…')
                    sr_maps = prs_load_siteref(siteref, log_fn=logq)
                    logq(f'    → {len(sr_maps[0]):,} clusters', 'ok')

                os.makedirs(out_dir, exist_ok=True)
                out_files = []

                if payload[0] == 'manual':
                    _, sites, gnbs = payload
                    matched, rpt = prs_match_records(records, sites, gnbs)
                    for s in rpt['not_found_site_codes']:
                        logq(f'    WARN site not found: {s}', 'warn')
                    for g in rpt['not_found_gnb_names']:
                        logq(f'    WARN gNodeB not found: {g}', 'warn')
                    if not matched:
                        logq('No matching records.', 'err')
                        self._msg_queue.put({'type': 'prs_done', 'files': [],
                                             'pairs': 0, 'out_dir': out_dir})
                        return
                    ox = os.path.join(out_dir, f'Input_PRS_5G_{ts}.xlsx')
                    ot = os.path.join(out_dir, f'Input_PRS_5G_{ts}_rootcause.txt')
                    prs_write_input_prs_xlsx(matched, ox)
                    prs_write_rootcause_txt(rpt, sites, gnbs, master, ox, ot,
                                            gnb_csv_path=gnbcsv or None,
                                            siteref_path=siteref or None)
                    out_files = [ox, ot]
                    logq(f'    ✓ {rpt["total_matched_rows"]} pairs → '
                         f'{os.path.basename(ox)}', 'ok')
                else:
                    _, clusters, cmode = payload
                    is_combined = (cmode == 'combined')
                    cluster_results = []
                    total_pairs = 0
                    rc_dir = os.path.join(out_dir, 'rootcause')
                    os.makedirs(rc_dir, exist_ok=True)
                    for cn in clusters:
                        source, cl_gnbs, cl_sites = None, [], []
                        if gnb_maps is not None:
                            disp, gnbs = prs_resolve_cluster_via_gnb_csv(cn, *gnb_maps)
                            if gnbs:
                                source, cl_gnbs = f'gNodeB CSV ({disp})', gnbs
                        if not cl_gnbs and sr_maps is not None:
                            disp, sites = prs_resolve_cluster_via_siteref(cn, *sr_maps)
                            if sites:
                                source, cl_sites = f'Siteref ({disp})', sites
                        if not cl_gnbs and not cl_sites:
                            logq(f'    WARN "{cn}" not found in any source', 'warn')
                            continue
                        matched, rpt = prs_match_records(records, cl_sites, cl_gnbs)
                        n_miss = len(rpt['not_found_site_codes']) + len(rpt['not_found_gnb_names'])
                        src_short = 'gNodeB CSV' if 'gNodeB' in (source or '') else 'Siteref'
                        logq(f'    [{src_short}] {cn}: {rpt["total_matched_rows"]} pairs, '
                             f'{rpt["total_unique_gnb"]} gNodeB'
                             + (f' | {n_miss} miss' if n_miss else ''),
                             'warn' if n_miss else 'ok')
                        total_pairs += rpt['total_matched_rows']
                        safe = re.sub(r'[/\\:*?"<>|]', '_', cn)
                        otxt = os.path.join(rc_dir, f'{safe}_rootcause.txt')
                        prs_write_rootcause_txt(rpt, cl_sites, cl_gnbs, master,
                                                out_dir, otxt, cluster_name=cn,
                                                cluster_source=source,
                                                cluster_gnbs=cl_gnbs,
                                                cluster_sites=cl_sites,
                                                gnb_csv_path=gnbcsv or None,
                                                siteref_path=siteref or None)
                        if is_combined:
                            cluster_results.append({'cluster_name': cn,
                                                    'matched_rows': matched,
                                                    'report': rpt, 'source': source or ''})
                        else:
                            oxlsx = os.path.join(out_dir, f'{safe}.xlsx')
                            prs_write_input_prs_xlsx(matched, oxlsx)
                            out_files.append(oxlsx)
                    if is_combined and cluster_results:
                        oc = os.path.join(out_dir, f'Input_PRS_5G_AllCluster_{ts}.xlsx')
                        prs_write_combined_xlsx(cluster_results, oc)
                        out_files.append(oc)
                        logq(f'    ✓ combined {len(cluster_results)} clusters → '
                             f'{os.path.basename(oc)}', 'ok')

                self._msg_queue.put({'type': 'prs_done', 'files': out_files,
                                     'pairs': None, 'out_dir': out_dir})
            except Exception as e:
                self._msg_queue.put({'type': 'prs_error',
                                     'text': f'{e}\n{traceback.format_exc()}'})

        threading.Thread(target=_work, daemon=True).start()

    def _on_prs_done(self, msg):
        files   = msg.get('files') or []
        out_dir = msg.get('out_dir', '')
        self._prs_last_out_dir = out_dir     # picked up by the Backup feature
        xlsx = [f for f in files if f.lower().endswith('.xlsx')]
        if not files:
            self._prs_status.config(text='⚠ No output produced', fg=C['yel'])
            return
        self._prs_status.config(
            text=f'✓ Done — {len(xlsx)} xlsx in {os.path.basename(out_dir)}',
            fg=C['grn'])
        _log_append(self._prs_log,
                    f'\n✓ Selesai. {len(xlsx)} file → {out_dir}', 'ok')

    # ═══════════════════════════════════════════════════════════════════════
    # TAB 3 — DATA LIBRARY
    # ═══════════════════════════════════════════════════════════════════════

    def _build_tab_library(self, parent):
        # FIX (missing scrollbar mirror bug — found via Site by Request
        # audit): stacked SectionCards, no Treeview/Listbox of its own, no
        # ScrollableFrame — same root cause as Site by Request / Build
        # SiteRef / MOCN Lookup tabs.
        parent.rowconfigure(0, weight=1)
        parent.columnconfigure(0, weight=1)
        scroll = ScrollableFrame(parent)
        scroll.grid(row=0, column=0, sticky='nsew')

        p = tk.Frame(scroll.inner, bg=C['bg'], padx=20, pady=14); p.pack(fill='both', expand=True)
        self._sec_hdr(p, "📚  Data Library", "Index processed Excel files for RNO Request Builder")

        # Folder select
        card = SectionCard(p); card.pack(fill='x', pady=(0, 10))
        inn  = tk.Frame(card, bg=C['card'], padx=16, pady=12); inn.pack(fill='x')
        row  = tk.Frame(inn, bg=C['card']); row.pack(fill='x', pady=(0, 10))
        tk.Label(row, text="Processed Excel Folder:", bg=C['card'],
                 fg=C['fg3'], font=FONT_UIS).pack(side='left', padx=(0, 8))
        Win11Entry(row, textvariable=self._lib_dir).pack(
            side='left', fill='x', expand=True, ipady=5, padx=(0, 8))
        Win11Button(row, text="📂 Browse", command=self._pick_lib_dir).pack(side='right')

        # Action buttons — clearly separated purposes
        btn_outer = tk.Frame(inn, bg=C['card']); btn_outer.pack(fill='x')

        # Row 1: Scan + Import
        row1 = tk.Frame(btn_outer, bg=C['card']); row1.pack(fill='x', pady=(0, 6))
        Win11Button(row1, text="🔍  Scan Folder",
                    command=self._start_scan).pack(side='left')
        tk.Label(row1, text="  ← compare disk vs indexed (no data change)",
                 bg=C['card'], fg=C['fg3'], font=FONT_TINY).pack(side='left')

        row2 = tk.Frame(btn_outer, bg=C['card']); row2.pack(fill='x', pady=(0, 6))
        Win11Button(row2, accent=True, text="⬆  Import New / Changed",
                    command=self._start_import_new).pack(side='left')
        tk.Label(row2, text="  ← imports only new or changed files",
                 bg=C['card'], fg=C['fg3'], font=FONT_TINY).pack(side='left')

        # Row 2: Retry failed + Reindex All + Clear + Open DB
        row3 = tk.Frame(btn_outer, bg=C['card']); row3.pack(fill='x')
        Win11Button(row3, text="↺  Retry Failed",
                    command=self._retry_failed).pack(side='left')
        Win11Button(row3, text="🔄  Reindex All",
                    command=self._start_reindex_all).pack(side='left', padx=(8, 0))
        Win11Button(row3, danger=True, text="🗑  Clear Index",
                    command=self._clear_index).pack(side='left', padx=(8, 0))
        Win11Button(row3, text="📂  Open DB Folder",
                    command=lambda: self._open_folder(STORAGE_DIR)).pack(side='right')

        # Scan result panel (hidden until scan runs)
        self._scan_result_card = SectionCard(p)
        self._scan_result_card.pack(fill='x', pady=(0, 8))
        sr_hdr = tk.Frame(self._scan_result_card, bg=C['card2'], padx=12, pady=6)
        sr_hdr.pack(fill='x')
        tk.Label(sr_hdr, text="Scan Result", bg=C['card2'], fg=C['fg3'],
                 font=FONT_UIS).pack(side='left')
        sr_inner = tk.Frame(self._scan_result_card, bg=C['card'], padx=12, pady=8)
        sr_inner.pack(fill='x')
        self._scan_result_lbl = tk.Label(sr_inner,
            text="Run 'Scan Folder' to compare disk files against the indexed database.",
            bg=C['card'], fg=C['fg3'], font=FONT_UIS, justify='left', anchor='w', wraplength=700)
        self._scan_result_lbl.pack(fill='x')
        self._scan_result = None  # store last scan result

        # Index progress
        self._lib_prog_frame = tk.Frame(p, bg=C['bg']); self._lib_prog_frame.pack(fill='x', pady=(0, 6))
        self._lib_pbar = ttk.Progressbar(self._lib_prog_frame, mode='determinate', maximum=100)
        self._lib_pbar.pack(fill='x')
        self._lib_lbl = tk.Label(self._lib_prog_frame, text="", bg=C['bg'],
                                  fg=C['fg3'], font=FONT_UIS, anchor='w')
        self._lib_lbl.pack(fill='x', pady=(4, 0))

        # Stats
        self._sec_hdr(p, "📈  Index Statistics")
        stats_card = SectionCard(p); stats_card.pack(fill='x', pady=(0, 10))
        self._lib_stats_frame = tk.Frame(stats_card, bg=C['card'], padx=16, pady=12)
        self._lib_stats_frame.pack(fill='x')
        self._lib_stats_lbl = tk.Label(self._lib_stats_frame,
            text="No index available. Select a folder and click 'Scan Folder', then 'Import New / Changed'.",
            bg=C['card'], fg=C['fg3'], font=FONT_UIS, justify='left', anchor='w')
        self._lib_stats_lbl.pack(fill='x')
        self._refresh_lib_stats()

        # Log
        log_c, self._lib_log = _make_log_widget(p, height=9)
        log_c.pack(fill='both', expand=True)

    def _refresh_lib_stats(self):
        cache_path = self._cache_path.get().strip() if hasattr(self, '_cache_path') else ''
        stats = get_index_stats(cache_path=cache_path)
        if not stats or not stats.get('total_rows_actual', 0):
            self._lib_stats_lbl.config(
                text="No index data. Select a folder, Scan, then Import New / Changed.",
                fg=C['fg3'])
            return
        n        = stats.get('total_rows_actual', 0)
        techs    = ', '.join(stats.get('technologies', [])) or '—'
        nclus    = stats.get('n_clusters', '?')
        nsite    = stats.get('n_sites', '?')
        nmo      = stats.get('n_moentities', '?')
        dmin     = stats.get('date_min', '?')
        dmax     = stats.get('date_max', '?')
        last     = stats.get('last_imported', stats.get('last_indexed', '—'))
        mf_done  = stats.get('mf_done', '?')
        mf_fail  = stats.get('mf_failed', 0)
        mf_pend  = stats.get('mf_pending', 0)
        fail_str = f"   ⚠ {mf_fail} file(s) FAILED" if mf_fail else ''
        pend_str = f"   ⏳ {mf_pend} PENDING/INDEXING" if mf_pend else ''
        match_pct = stats.get('cache_match_pct')
        # cache_match_pct = % of MOEntity actually in the library that the
        # SiteRef cache can map to a cluster. Low value here is the same root
        # cause as an RNO Request query silently returning 0 rows.
        cache_line = ''
        if match_pct is not None:
            warn = C['yel'] if match_pct < 90 else C['grn']
            cache_line = (f"\nSiteRef cache match: {match_pct}% of imported MOEntity "
                          f"recognized" + ("  ⚠ cache may be stale for RNO Request filters"
                          if match_pct < 90 else ""))
        text = (
            f"Total rows      : {n:,}\n"
            f"Files indexed   : {mf_done}{fail_str}{pend_str}\n"
            f"Technologies    : {techs}\n"
            f"Clusters (via SiteRef cache) : {nclus}\n"
            f"Sites / Towers  : {nsite}\n"
            f"MOEntities      : {nmo}\n"
            f"Date range      : {dmin}  →  {dmax}\n"
            f"Last import     : {last}"
            f"{cache_line}"
        )
        fg = C['yel'] if (mf_fail or (match_pct is not None and match_pct < 90)) else C['fg2']
        self._lib_stats_lbl.config(text=text, fg=fg)

    def _pick_lib_dir(self):
        p = filedialog.askdirectory(title="Select Processed Excel Folder")
        if p: self._lib_dir.set(p)

    def _start_scan(self):
        d = self._lib_dir.get().strip()
        if not d or not os.path.isdir(d):
            messagebox.showerror("Error", "Please select a valid folder containing processed Excel files.")
            return
        _log_clear(self._lib_log)
        _log_append(self._lib_log, f"Scanning: {d}", 'info')
        self._lib_pbar['value'] = 0
        self._scan_result_lbl.config(text="Scanning...", fg=C['acc'])
        self._scan_result = None
        threading.Thread(target=scan_excel_folder,
                         args=(d, self._msg_queue), daemon=True).start()

    def _start_import_new(self):
        d = self._lib_dir.get().strip()
        if not d or not os.path.isdir(d):
            messagebox.showerror("Error", "Please select a valid folder first.")
            return
        if self._scan_result is None:
            if not messagebox.askyesno("Scan Not Run",
                    "You haven't scanned the folder yet.\n\n"
                    "Run a scan first to detect new/changed files, "
                    "or proceed with a fresh scan + import now?"):
                return
            # Run scan inline then import
            self._scan_result = {'new': [], 'changed': [], 'unchanged': [], 'missing': [], 'folder': d}
        _log_clear(self._lib_log)
        _log_append(self._lib_log, "Importing new / changed files...", 'info')
        self._lib_pbar['value'] = 0
        threading.Thread(target=import_new_changed,
                         args=(d, self._scan_result, self._msg_queue), daemon=True).start()

    def _retry_failed(self):
        d = self._lib_dir.get().strip()
        if not d or not os.path.isdir(d):
            messagebox.showerror("Error", "Please select a valid folder first.")
            return
        # Use empty scan_result; import_new_changed will pick up FAILED files from DB
        empty_result = {'new': [], 'changed': [], 'unchanged': [], 'missing': [], 'folder': d}
        _log_clear(self._lib_log)
        _log_append(self._lib_log, "Retrying failed files...", 'info')
        self._lib_pbar['value'] = 0
        threading.Thread(target=import_new_changed,
                         args=(d, empty_result, self._msg_queue), daemon=True).start()

    def _start_reindex_all(self):
        d = self._lib_dir.get().strip()
        if not d or not os.path.isdir(d):
            messagebox.showerror("Error", "Please select a valid folder first.")
            return
        if not messagebox.askyesno("Confirm Reindex All",
                "This will DELETE all indexed data and re-import everything from scratch.\n\n"
                "This may take a long time for large libraries.\n\n"
                "Continue?"):
            return
        _log_clear(self._lib_log)
        _log_append(self._lib_log, "Starting full reindex...", 'warn')
        self._lib_pbar['value'] = 0
        self._scan_result = None
        threading.Thread(target=reindex_all_files,
                         args=(d, self._msg_queue), daemon=True).start()

    def _clear_index(self):
        # FIX (post-Sprint-8 audit): this used to only clear the legacy SQLite
        # rno_index tables, which do nothing for actual users since Sprint 3
        # (real storage is Parquet, see import_to_parquet()). It now clears the
        # Parquet store + library_index.json — the data that Data Library /
        # RNO Request actually read via query_library(). The legacy SQLite
        # tables are still cleared too, for rollback safety, but that is no
        # longer the primary effect of this button.
        if not messagebox.askyesno("Confirm Clear Index",
                "Delete the local index (Parquet store + library index)?\n\n"
                "Source Excel/CSV files are NOT deleted. You can re-import later."):
            return
        try:
            _clear_parquet_store()
            try:
                conn = _get_db_conn()
                conn.execute("DELETE FROM rno_index")
                conn.execute("DELETE FROM indexed_files")
                conn.execute("DELETE FROM index_meta")
                conn.commit()
                conn.close()
            except Exception:
                pass  # legacy SQLite tables are best-effort only, not the primary store
            self._scan_result = None
            self._scan_result_lbl.config(
                text="Index cleared. Select a folder and Scan to start fresh.", fg=C['yel'])
            _log_append(self._lib_log, "Index cleared (Parquet store + library index).", 'warn')
            self._refresh_lib_stats()
        except Exception as e:
            messagebox.showerror("Error", str(e))

    # ═══════════════════════════════════════════════════════════════════════
    # TAB 3 — RNO REQUEST BUILDER
    # ═══════════════════════════════════════════════════════════════════════

    def _build_tab_rno(self, parent):
        # Left panel (inputs) + Right panel (log)
        main = tk.Frame(parent, bg=C['bg']); main.pack(fill='both', expand=True)
        main.columnconfigure(0, weight=3); main.columnconfigure(1, weight=2)
        main.rowconfigure(0, weight=1)

        left = ScrollableFrame(main)
        left.grid(row=0, column=0, sticky='nsew', padx=(14,6), pady=14)
        lp = left.inner

        right = tk.Frame(main, bg=C['bg']); right.grid(row=0, column=1, sticky='nsew', padx=(6,14), pady=14)

        self._build_rno_inputs(lp)
        self._build_rno_right(right)

    def _build_rno_inputs(self, p):
        tk.Label(p, text="📋  RNO Request Builder", bg=C['bg'],
                 fg=C['fg'], font=FONT_H2).pack(anchor='w', pady=(0,12))

        def section(title):
            f = tk.Frame(p, bg=C['bg']); f.pack(fill='x', pady=(8,2))
            tk.Label(f, text=title, bg=C['bg'], fg=C['acc'], font=FONT_UIB).pack(side='left')
            return f

        # tech_var mapping: _rno_tech '4G'/'5G'/'All'
        # is mapped to query_library '4g'/'5g' in
        # the query button handler → _run_query
        # Technology
        section("Technology")
        self._rno_tech = tk.StringVar(value='4G')
        tf = tk.Frame(p, bg=C['bg']); tf.pack(fill='x', pady=(0,8))
        for v in ('2G','4G','5G','All'):
            tk.Radiobutton(tf, text=v, variable=self._rno_tech, value=v,
                           bg=C['bg'], fg=C['fg2'], selectcolor=C['card'],
                           activebackground=C['bg'], activeforeground=C['acc'],
                           command=self._refresh_rno_kpi_checkboxes,
                           font=FONT_UI).pack(side='left', padx=(0,12))

        # Sites
        section("Site / Tower IDs")
        tk.Label(p, text="Paste multiple (newline, comma, semicolon):",
                 bg=C['bg'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w')
        self._rno_sites_txt = Win11Text(p, height=4, width=40)
        self._rno_sites_txt.pack(fill='x', pady=(4,2))
        self._rno_sites_status = tk.Label(p, text="", bg=C['bg'],
                                           fg=C['fg3'], font=FONT_TINY)
        self._rno_sites_status.pack(anchor='w')
        Win11Button(p, text="✓ Validate Sites",
                    command=self._validate_rno_sites).pack(anchor='w', pady=(4,8))

        # MOEntity (optional)
        section("MOEntity (optional)")
        tk.Label(p, text="Filter by specific MOEntity (optional):",
                 bg=C['bg'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w')
        self._rno_mo_txt = Win11Text(p, height=3, width=40)
        self._rno_mo_txt.pack(fill='x', pady=(4,8))

        # ── Cluster Filter (2G/4G) ──────────────────────────────────────────
        section("Cluster Filter  (2G / 4G)")
        tk.Label(p,
                 text=("Pick one or more clusters from the SiteRef. The library is "
                       "queried by the MOEntity of every cell in those clusters — "
                       "no need to paste raw IDs. Leave empty to use Site/MOEntity "
                       "above (backward compatible)."),
                 bg=C['bg'], fg=C['fg3'], font=FONT_UIS,
                 wraplength=380, justify='left').pack(anchor='w', pady=(0, 4))

        # Search box
        srow = tk.Frame(p, bg=C['bg']); srow.pack(fill='x', pady=(0, 4))
        tk.Label(srow, text="🔍", bg=C['bg'], fg=C['fg3'], font=FONT_UI).pack(side='left')
        self._rno_cluster_search = tk.StringVar()
        self._rno_cluster_search.trace_add('write', lambda *_: self._rno_filter_clusters())
        Win11Entry(srow, textvariable=self._rno_cluster_search).pack(
            side='left', fill='x', expand=True, ipady=3, padx=(6, 0))

        # Listbox + scrollbar (multi-select)
        lbrow = tk.Frame(p, bg=C['bg']); lbrow.pack(fill='x', pady=(0, 4))
        self._rno_cluster_listbox = tk.Listbox(
            lbrow, selectmode='extended', height=7, activestyle='none',
            bg=C['card'], fg=C['fg2'], selectbackground=C['acc'],
            selectforeground='#0b1a24', highlightthickness=0, bd=0,
            font=('Segoe UI', 9), exportselection=False)
        self._rno_cluster_listbox.pack(side='left', fill='x', expand=True)
        cl_sb = ttk.Scrollbar(lbrow, orient='vertical',
                              command=self._rno_cluster_listbox.yview)
        self._rno_cluster_listbox.configure(yscrollcommand=cl_sb.set)
        cl_sb.pack(side='right', fill='y')

        # State: all clusters (full, short, count) + currently displayed subset
        self._rno_cluster_data     = []   # full list from cache
        self._rno_cluster_filtered = []   # index-aligned with listbox rows

        cbtn = tk.Frame(p, bg=C['bg']); cbtn.pack(fill='x', pady=(0, 2))
        Win11Button(cbtn, text="↻ Load from SiteRef",
                    command=self._rno_load_clusters).pack(side='left')
        Win11Button(cbtn, text="Select shown",
                    command=lambda: self._rno_cluster_listbox.select_set(
                        0, 'end')).pack(side='left', padx=(6, 0))
        Win11Button(cbtn, text="Clear",
                    command=lambda: self._rno_cluster_listbox.selection_clear(
                        0, 'end')).pack(side='left', padx=(6, 0))
        self._rno_cluster_status = tk.Label(
            p, text="Not loaded — click 'Load from SiteRef'.",
            bg=C['bg'], fg=C['fg3'], font=FONT_TINY)
        self._rno_cluster_status.pack(anchor='w', pady=(2, 8))
        self._rno_load_clusters()   # auto-load if a cache is already configured

        # KPI selector
        section("KPI Selection")
        tk.Label(p, text="Filter by technology above to narrow the list.",
                 bg=C['bg'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w', pady=(0,4))
        self._rno_kpi_frame = tk.Frame(p, bg=C['bg'])
        self._rno_kpi_frame.pack(fill='x', pady=(0,8))
        self._rno_kpi_vars = {}
        # Initial render — call helper
        self._refresh_rno_kpi_checkboxes()

        # Date range
        section("Date Range")
        dr_f = tk.Frame(p, bg=C['bg']); dr_f.pack(fill='x', pady=(4,4))
        self._rno_date_preset = tk.StringVar(value='Last 7 days')
        for v in ('Last 7 days', 'Last 14 days', 'Last 30 days', 'Custom range'):
            tk.Radiobutton(dr_f, text=v, variable=self._rno_date_preset, value=v,
                           bg=C['bg'], fg=C['fg2'], selectcolor=C['card'],
                           activebackground=C['bg'], command=self._on_date_preset_change,
                           font=FONT_UI).pack(side='left', padx=(0,10))

        cust_f = tk.Frame(p, bg=C['bg']); cust_f.pack(fill='x', pady=(4,8))
        tk.Label(cust_f, text="Start:", bg=C['bg'], fg=C['fg3'], font=FONT_UIS).pack(side='left')
        self._rno_start_var = tk.StringVar()
        self._rno_end_var   = tk.StringVar()
        Win11Entry(cust_f, textvariable=self._rno_start_var, width=12).pack(side='left', ipady=4, padx=(4,12))
        tk.Label(cust_f, text="End:", bg=C['bg'], fg=C['fg3'], font=FONT_UIS).pack(side='left')
        Win11Entry(cust_f, textvariable=self._rno_end_var, width=12).pack(side='left', ipady=4, padx=(4,0))
        tk.Label(cust_f, text="(YYYY-MM-DD)", bg=C['bg'], fg=C['fg3'], font=FONT_TINY).pack(side='left', padx=(8,0))
        self._on_date_preset_change()

        # Granularity
        section("Granularity")
        self._rno_gran = tk.StringVar(value='Raw Hourly')
        gf = tk.Frame(p, bg=C['bg']); gf.pack(fill='x', pady=(4,8))
        for v in ('Raw Hourly', 'Daily'):
            tk.Radiobutton(gf, text=v, variable=self._rno_gran, value=v,
                           bg=C['bg'], fg=C['fg2'], selectcolor=C['card'],
                           activebackground=C['bg'], font=FONT_UI).pack(side='left', padx=(0,12))

        # Date Filter Mode — controls which date column is used for filtering
        section("Date Filter Mode")
        tk.Label(p, text='Controls which date column is used when filtering by date range.',
                 bg=C['bg'], fg=C['fg3'], font=FONT_UIS,
                 wraplength=380, anchor='w').pack(fill='x', pady=(0, 4))
        self._rno_date_mode = tk.StringVar(value='Calendar Date')
        dmf = tk.Frame(p, bg=C['bg']); dmf.pack(fill='x', pady=(0, 8))
        for v in ('Calendar Date', 'Operational Date 06:00\u201305:59'):
            tk.Radiobutton(dmf, text=v, variable=self._rno_date_mode, value=v,
                           bg=C['bg'], fg=C['fg2'], selectcolor=C['card'],
                           activebackground=C['bg'], font=FONT_UI).pack(side='left', padx=(0, 12))

        # Generate button
        tk.Frame(p, bg=C['border'], height=1).pack(fill='x', pady=12)

        # ── Parquet period selector (v11-S3-T5) ──
        section("Parquet Query — Period")
        pf = tk.Frame(p, bg=C['bg']); pf.pack(fill='x', pady=(4, 4))
        self.period_var = tk.StringVar(value='hourly')
        for val, lbl in (('hourly', 'Hourly'), ('daily', 'Daily')):
            tk.Radiobutton(pf, text=lbl, variable=self.period_var, value=val,
                           bg=C['bg'], fg=C['fg2'], selectcolor=C['card'],
                           activebackground=C['bg'],
                           font=FONT_UI).pack(side='left', padx=(0, 12))

        self.convert_var = tk.BooleanVar(value=False)
        tk.Checkbutton(p,
                       text='Convert Hourly → Daily grain (correct KPI formulas — 4G only)',
                       variable=self.convert_var,
                       bg=C['bg'], fg=C['fg2'],
                       selectcolor=C['bg3'],
                       activebackground=C['bg'],
                       activeforeground=C['acc'],
                       font=FONT_UIS).pack(anchor='w', pady=(0, 8))

        # ── Export Mode ──────────────────────────────────────────────────
        section("Export Mode")
        tk.Label(p, text=('Combined = one Excel for the whole selection.  '
                          'Per-cluster = one Excel per cluster.'),
                 bg=C['bg'], fg=C['fg3'], font=FONT_UIS,
                 wraplength=380, justify='left').pack(anchor='w', pady=(0, 4))
        self._rno_export_mode = tk.StringVar(value='Combined')
        emf = tk.Frame(p, bg=C['bg']); emf.pack(fill='x', pady=(0, 8))
        for v in ('Combined', 'Per-cluster'):
            tk.Radiobutton(emf, text=v, variable=self._rno_export_mode, value=v,
                           bg=C['bg'], fg=C['fg2'], selectcolor=C['card'],
                           activebackground=C['bg'], activeforeground=C['acc'],
                           font=FONT_UI).pack(side='left', padx=(0, 12))

        Win11Button(p, accent=True, text="📊  Generate RNO Excel",
                    command=self._generate_rno,  # calls query_library() via _run_query
                    font=('Segoe UI', 11, 'bold'), padx=24, pady=10).pack(anchor='w')
        tk.Frame(p, bg=C['bg'], height=20).pack()

    def _refresh_rno_kpi_checkboxes(self, *_):
        """Rebuild KPI checkboxes filtered by the selected technology."""
        tech       = self._rno_tech.get()
        all_aliases = load_kpi_aliases()
        # Filter by technology; unknown-tech aliases show under 'All'
        if tech == 'All':
            filtered = all_aliases
        else:
            filtered = {k: v for k, v in all_aliases.items()
                        if v.get('technology', 'All') == tech or
                           v.get('technology', '') == ''}

        # Fallback: if tech filter returns nothing, show all
        if not filtered:
            filtered = all_aliases

        # Preserve currently ticked aliases
        was_checked = {alias for alias, var in self._rno_kpi_vars.items() if var.get()}

        # Clear old checkboxes
        for w in self._rno_kpi_frame.winfo_children():
            w.destroy()
        self._rno_kpi_vars.clear()

        if not filtered:
            tk.Label(self._rno_kpi_frame,
                     text="No KPI aliases found. Check config/kpi_aliases.json.",
                     bg=C['bg'], fg=C['red'], font=FONT_UIS).grid(row=0, column=0, sticky='w')
            return

        for i, alias in enumerate(sorted(filtered.keys())):
            var = tk.BooleanVar(value=(alias in was_checked))
            self._rno_kpi_vars[alias] = var
            col_idx = i % 3
            row_idx = i // 3
            cb = tk.Checkbutton(self._rno_kpi_frame, text=alias, variable=var,
                                bg=C['bg'], fg=C['fg2'],
                                selectcolor=C['card'],
                                activebackground=C['bg'], activeforeground=C['acc'],
                                font=FONT_UI)
            cb.grid(row=row_idx, column=col_idx, sticky='w', padx=4, pady=2)

    def _build_rno_right(self, p):
        tk.Label(p, text="Log & Status", bg=C['bg'],
                 fg=C['fg2'], font=FONT_UIB).pack(anchor='w', pady=(0,6))
        self._rno_pbar = ttk.Progressbar(p, mode='determinate', maximum=100)
        self._rno_pbar.pack(fill='x', pady=(0,6))
        self._rno_status = tk.Label(p, text="Waiting...", bg=C['bg'],
                                     fg=C['fg3'], font=FONT_UIS, anchor='w')
        self._rno_status.pack(fill='x', pady=(0,8))

        log_c, self._rno_log = _make_log_widget(p, height=20)
        log_c.pack(fill='both', expand=True)

        # Result
        self._rno_result_frame = tk.Frame(p, bg=C['bg']); self._rno_result_frame.pack(fill='x', pady=8)

    def _on_date_preset_change(self):
        preset = self._rno_date_preset.get()
        today  = date.today()
        if preset == 'Last 7 days':
            self._rno_start_var.set(str(today - timedelta(days=6)))
            self._rno_end_var.set(str(today))
        elif preset == 'Last 14 days':
            self._rno_start_var.set(str(today - timedelta(days=13)))
            self._rno_end_var.set(str(today))
        elif preset == 'Last 30 days':
            self._rno_start_var.set(str(today - timedelta(days=29)))
            self._rno_end_var.set(str(today))

    def _validate_rno_sites(self):
        raw   = self._rno_sites_txt.get('1.0', 'end').strip()
        items = _parse_input_list(raw)
        if not items:
            self._rno_sites_status.config(text="No sites entered.", fg=C['fg3'])
            return
        # Validate against the SiteRef cache (the authoritative site/tower list),
        # falling back to the legacy index only if no cache is configured.
        cache_path = self._cache_path.get().strip()
        matched, unmatched = [], []
        try:
            if cache_path and os.path.isfile(cache_path):
                res = resolve_rno_identifiers(cache_path, sites=items, tech='4g')
                unmatched = res.get('unmatched_sites', [])
                matched   = res.get('matched_sites', [])
                n_ids     = len(res.get('identifiers', []))
            else:
                all_s     = set(get_all_sites())
                matched   = [s for s in items if s in all_s]
                unmatched = [s for s in items if s not in all_s]
                n_ids     = None
        except Exception as e:
            self._rno_sites_status.config(text=f"Validation error: {e}", fg=C['red'])
            return
        txt = f"✓ {len(matched)} site(s) matched"
        if n_ids is not None:
            txt += f" → {n_ids:,} MOEntity"
        if unmatched:
            txt += f"   ✗ {len(unmatched)} not in siteref: {', '.join(unmatched[:5])}"
        self._rno_sites_status.config(
            text=txt, fg=(C['grn'] if not unmatched else C['yel']))

    def _rno_load_clusters(self):
        """Load the cluster list from the SiteRef cache into the listbox."""
        cache_path = self._cache_path.get().strip()
        data = get_cache_clusters(cache_path)
        self._rno_cluster_data = data
        if not data:
            self._rno_cluster_status.config(
                text=("No clusters — set the SiteRef cache first (Tab 1 / Tab 7)."
                      if not (cache_path and os.path.isfile(cache_path))
                      else "SiteRef cache has no clusters."),
                fg=C['yel'])
        else:
            # FIX (MOCN-awareness gap): surface a summary the moment clusters
            # load, instead of staying silent until a stale query "just doesn't
            # work" — see _build_mocn_cluster_summary().
            n_transition = sum(1 for *_, flag in data if flag == 'transition')
            n_recent     = sum(1 for *_, flag in data if flag == 'done_recent')
            n_old        = sum(1 for *_, flag in data if flag == 'done_old')
            txt = f"{len(data)} clusters loaded. Ctrl/Shift-click to multi-select."
            fg = C['fg3']
            if n_transition:
                txt += (f"   ⚠ {n_transition} cluster(s) in MOCN TRANSITION "
                        f"(mocn_datetime set, status not yet DONE — data ambiguous)")
                fg = C['red']
            elif n_recent:
                txt += (f"   🔶 {n_recent} cluster(s) completed MOCN in the last "
                        f"{MOCN_RECENT_DAYS_THRESHOLD} days — double-check you're "
                        f"not still using pre-MOCN steps")
                fg = C['yel']
            elif n_old:
                txt += f"   ℹ {n_old} cluster(s) already MOCN (>{MOCN_RECENT_DAYS_THRESHOLD}d ago)"
            self._rno_cluster_status.config(text=txt, fg=fg)
        self._rno_filter_clusters()

    def _rno_filter_clusters(self):
        """Re-render the listbox from the current search text."""
        if not hasattr(self, '_rno_cluster_listbox'):
            return
        q = self._rno_cluster_search.get().strip().lower()
        self._rno_cluster_listbox.delete(0, 'end')
        shown = []
        # FIX (MOCN-awareness gap): mark clusters with a visible badge right in
        # the picker, since this is the moment a stale workflow gets chosen.
        badge = {'transition': '⚠ ', 'done_recent': '🔶 ', 'done_old': 'ℹ '}
        for full, short, count, flag in self._rno_cluster_data:
            if not q or q in full.lower() or q in short.lower():
                shown.append((full, short, count, flag))
                mark = badge.get(flag, '')
                self._rno_cluster_listbox.insert(
                    'end', f"{mark}{short}   ({count:,} cells)")
        self._rno_cluster_filtered = shown

    def _generate_rno(self):
        # ── Collect ALL inputs on the main thread (Tk widgets are not
        #    thread-safe — never read them from the worker thread) ──
        raw_sites = self._rno_sites_txt.get('1.0', 'end').strip()
        sites     = _parse_input_list(raw_sites) if raw_sites else []
        raw_mo    = self._rno_mo_txt.get('1.0', 'end').strip()
        mo_list   = _parse_input_list(raw_mo) if raw_mo else []
        kpis      = [a for a, v in self._rno_kpi_vars.items() if v.get()]
        d_start   = self._rno_start_var.get().strip()
        d_end     = self._rno_end_var.get().strip()

        rno_tech    = self._rno_tech.get().upper()
        tech        = '5g' if rno_tech == '5G' else ('2g' if rno_tech == '2G' else '4g')
        period      = self.period_var.get()
        convert     = self.convert_var.get()
        export_mode = self._rno_export_mode.get()
        cache_path  = self._cache_path.get().strip()

        # Selected clusters from the multi-select listbox (full canonical names)
        sel_clusters = []
        try:
            for i in self._rno_cluster_listbox.curselection():
                full = self._rno_cluster_filtered[i][0]
                sel_clusters.append(full)
        except Exception:
            sel_clusters = []

        # ── Validation (clear, actionable feedback) ──
        if not d_start or not d_end:
            messagebox.showwarning("Date range required",
                "Please set a Start and End date (YYYY-MM-DD).")
            return
        if not (sel_clusters or sites or mo_list):
            messagebox.showinfo("Nothing selected",
                "Select at least one cluster, or enter Site/Tower IDs, or paste "
                "MOEntity/Cell Name.\n\nThe library is queried by identifier, so a "
                "filter is required (there is no 'export everything' mode).")
            return
        if tech == '5g' and sel_clusters:
            messagebox.showinfo("5G cluster filter",
                "Cluster filtering is available for 2G/4G only (the cell-level "
                "SiteRef has no 5G rows). For 5G, paste Cell Names directly.\n\n"
                "The selected clusters will be ignored.")

        # FIX (MOCN-awareness gap): last line of defense before actually running
        # a query — if any selected cluster is mid-MOCN-transition, confirm with
        # the user rather than silently generating a report against ambiguous
        # vendor/cluster data. done_recent is a softer, non-blocking notice.
        # BUG FIX (self-audit): only check this for 2G/4G — for 5G, sel_clusters
        # is ignored entirely (see message above), so warning about MOCN status
        # of clusters that won't even be used was a confusing, contradictory
        # second dialog.
        if sel_clusters and tech != '5g':
            flag_by_cluster = {full: flag for full, _, _, flag in self._rno_cluster_data}
            transitioning = [c for c in sel_clusters if flag_by_cluster.get(c) == 'transition']
            recent        = [c for c in sel_clusters if flag_by_cluster.get(c) == 'done_recent']
            if transitioning:
                proceed = messagebox.askyesno(
                    "MOCN transition in progress",
                    f"{len(transitioning)} selected cluster(s) are mid-MOCN-transition "
                    f"(mocn_datetime is set but status isn't DONE yet):\n\n"
                    + ", ".join(transitioning[:5]) + ("..." if len(transitioning) > 5 else "") +
                    "\n\nVendor/cluster mapping for these is ambiguous right now. "
                    "Continue anyway?")
                if not proceed:
                    return
            elif recent:
                messagebox.showinfo(
                    "Recently completed MOCN",
                    f"{len(recent)} selected cluster(s) completed MOCN within the last "
                    f"{MOCN_RECENT_DAYS_THRESHOLD} days:\n\n"
                    + ", ".join(recent[:5]) + ("..." if len(recent) > 5 else "") +
                    "\n\nDouble-check you're using the post-MOCN workflow/config for these "
                    "before relying on this report.")

        _log_clear(self._rno_log)
        self._rno_pbar['value'] = 0
        self._rno_status.config(text="Resolving...", fg=C['acc'])

        def logboth(text, kind='info'):
            self._msg_queue.put({'type': 'rno_log', 'text': text, 'kind': kind})

        def prog(pct, label=''):
            self._msg_queue.put({'type': 'rno_prog', 'pct': pct, 'label': label})

        def _run_query():
            try:
                # ── Step 1: resolve human-readable filters → identifiers ──
                prog(10, "Resolving filters...")
                res = resolve_rno_identifiers(
                    cache_path, clusters=sel_clusters, sites=sites,
                    mo_list=mo_list, tech=tech)
                for w in res.get('warnings', []):
                    logboth(w, 'warn')

                identifiers = res['identifiers']
                mo_cluster  = res.get('mo_to_cluster', {})

                if sel_clusters or sites:
                    logboth(
                        f"Resolved {len(identifiers):,} identifier(s) from "
                        f"{len(res.get('matched_clusters', []))} cluster(s) + "
                        f"{len(res.get('matched_sites', []))} site(s)"
                        + (f" + {len(mo_list)} explicit MOEntity" if mo_list else ""),
                        'ok')

                if not identifiers:
                    logboth('No identifiers to query after resolution.', 'warn')
                    self._msg_queue.put({'type': 'rno_done', 'filepath': None,
                                         'row_count': 0,
                                         'warning': 'No identifiers resolved.'})
                    return

                # ── Step 2: query the Parquet library ──
                prog(40, f"Querying {tech.upper()} {period}...")
                logboth(
                    f'Querying [{tech.upper()} {period}]: {len(identifiers):,} '
                    f'identifiers, {d_start} → {d_end}', 'info')

                q_tech = '5g' if tech == '5g' else '4g'   # 2G shares 4G parquet path
                df = query_library(
                    identifiers=identifiers, date_start=d_start, date_end=d_end,
                    parquet_base=PARQUET_BASE, tech=q_tech, period=period,
                    convert_to_daily=convert)

                if df is None or df.empty:
                    # FIX (post-Sprint-8 audit): don't just say "no rows" — figure out
                    # *why*, since RNO's cluster/site resolution depends on the SiteRef
                    # cache while the actual data lives in Parquet, and those two can
                    # drift out of sync (see diagnose_library_query()).
                    diag = diagnose_library_query(
                        identifiers=identifiers, date_start=d_start, date_end=d_end,
                        parquet_base=PARQUET_BASE, tech=q_tech, period=period)
                    logboth(f'Query returned no rows. {diag["detail"]}', 'warn')
                    self._msg_queue.put({'type': 'rno_done', 'filepath': None,
                                         'row_count': 0,
                                         'warning': diag['detail']})
                    return

                logboth(f'Query OK: {len(df):,} rows, {len(df.columns)} cols.', 'ok')

                # ── Step 3: enrich with Cluster context (human-readable) ──
                id_col = 'Cell Name' if q_tech == '5g' else 'MOEntity'
                if id_col in df.columns and mo_cluster:
                    df.insert(0, 'Cluster',
                              df[id_col].astype(str).str.strip()
                                .map(lambda x: mo_cluster.get(x, 'UNCLUSTERED')))

                os.makedirs(EXPORTS_DIR, exist_ok=True)
                ts_str = datetime.now().strftime('%Y%m%d_%H%M%S')

                base_meta = {
                    'Generated at':  datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                    'Technology':    tech.upper(),
                    'Period':        period + (' → Daily' if convert else ''),
                    'Date range':    f'{d_start} → {d_end}',
                    'Clusters':      ', '.join(res.get('matched_clusters', [])) or '(none)',
                    'Sites':         ', '.join(res.get('matched_sites', [])) or '(none)',
                    'Explicit MOEntity/Cell': ', '.join(mo_list[:20]) or '(none)',
                    'Identifiers resolved':   len(identifiers),
                    'SiteRef cache':          cache_path or '(not set)',
                }

                # ── Step 4: export (per-cluster or combined) ──
                out_files = []
                if export_mode == 'Per-cluster' and 'Cluster' in df.columns:
                    prog(70, "Writing per-cluster files...")
                    groups = list(df.groupby('Cluster', sort=True))
                    for gi, (cl, sub) in enumerate(groups):
                        short = cluster_to_short(str(cl))
                        safe  = re.sub(r'[^A-Za-z0-9]+', '_', short).strip('_') or 'cluster'
                        fname = (f"RNO_{tech.upper()}_{period}_{safe}_"
                                 f"{d_start}_{d_end}_{ts_str}.xlsx")
                        fpath = os.path.join(EXPORTS_DIR, fname)
                        meta  = dict(base_meta)
                        meta['This file cluster'] = cl
                        meta['Rows in this file']  = len(sub)
                        _write_rno_excel(sub.reset_index(drop=True), fpath, kpis, meta=meta)
                        out_files.append(fpath)
                        logboth(f'  ✓ {cl}: {len(sub):,} rows → {fname}', 'info')
                        prog(70 + int(25 * (gi + 1) / max(1, len(groups))),
                             f"Wrote {gi+1}/{len(groups)} cluster files")
                    self._record_rno_history(out_files, tech, sel_clusters,
                                             sites, kpis, d_start, d_end, len(df))
                    prog(100, "Done")
                    self._msg_queue.put({
                        'type': 'rno_done', 'filepath': out_files[0] if out_files else None,
                        'files': out_files, 'row_count': len(df),
                        'warning': '' if out_files else 'No cluster groups to export.'})
                else:
                    prog(80, "Writing Excel...")
                    n_cl  = len(res.get('matched_clusters', []))
                    tag   = (re.sub(r'[^A-Za-z0-9]+', '_',
                                    cluster_to_short(res['matched_clusters'][0])).strip('_')
                             if n_cl == 1 else (f'{n_cl}clusters' if n_cl else 'custom'))
                    fname = (f"RNO_{tech.upper()}_{period}_{tag}_"
                             f"{d_start}_{d_end}_{ts_str}.xlsx")
                    fpath = os.path.join(EXPORTS_DIR, fname)
                    meta  = dict(base_meta)
                    meta['Rows'] = len(df)
                    _write_rno_excel(df.reset_index(drop=True), fpath, kpis, meta=meta)
                    out_files = [fpath]
                    logboth(f'Exported: {fpath}', 'ok')
                    self._record_rno_history(out_files, tech, sel_clusters,
                                             sites, kpis, d_start, d_end, len(df))
                    prog(100, "Done")
                    self._msg_queue.put({
                        'type': 'rno_done', 'filepath': fpath,
                        'files': out_files, 'row_count': len(df), 'warning': ''})

            except Exception as e:
                self._msg_queue.put({'type': 'rno_error',
                                     'text': f'{e}\n{traceback.format_exc()}'})

        threading.Thread(target=_run_query, daemon=True).start()

    def _record_rno_history(self, files, tech, clusters, sites, kpis,
                            d_start, d_end, row_count):
        """Append RNO export(s) to the export-history JSON (Tab 5)."""
        try:
            hist = load_export_history()
            for fp in files:
                hist.insert(0, {
                    'generated_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                    'filename':     os.path.basename(fp),
                    'technology':   tech.upper(),
                    'sites':        (clusters or []) + (sites or []),
                    'kpis':         kpis or [],
                    'date_start':   d_start,
                    'date_end':     d_end,
                    'row_count':    row_count,
                    'output_path':  fp,
                })
            save_export_history(hist[:500])
        except Exception:
            pass

    # ═══════════════════════════════════════════════════════════════════════
    # TAB 4 — EXPORT HISTORY
    # ═══════════════════════════════════════════════════════════════════════

    def _build_tab_history(self, parent):
        p = tk.Frame(parent, bg=C['bg'], padx=20, pady=14); p.pack(fill='both', expand=True)
        tk.Label(p, text="🕐  Export History", bg=C['bg'],
                 fg=C['fg'], font=FONT_H2).pack(anchor='w', pady=(0,10))

        btns = tk.Frame(p, bg=C['bg']); btns.pack(fill='x', pady=(0,10))
        Win11Button(btns, text="↺  Refresh", command=self._refresh_history).pack(side='left')
        Win11Button(btns, text="Open Exports Folder",
                    command=lambda: self._open_folder(EXPORTS_DIR)).pack(side='left', padx=(8,0))

        # ── Backup / merge all built outputs ──────────────────────────────
        bk = SectionCard(p); bk.pack(fill='x', pady=(0, 10))
        bk_inn = self._card_inner(bk, pady=10)
        self._sec_hdr(bk_inn, '🗜  Backup all built outputs',
                      'Bundle exports, logs, config, siteref cache (+ optional '
                      'Parquet library) into one folder or .zip')
        bkr = tk.Frame(bk_inn, bg=C['card']); bkr.pack(fill='x', pady=(4, 4))
        self._bk_as_zip = tk.StringVar(value='zip')
        for val, lbl in (('zip', 'Zip (single .zip)'), ('folder', 'Folder (copy)')):
            tk.Radiobutton(bkr, text=lbl, variable=self._bk_as_zip, value=val,
                           bg=C['card'], fg=C['fg2'], selectcolor=C['bg3'],
                           activebackground=C['card'], activeforeground=C['acc'],
                           font=FONT_UIS).pack(side='left', padx=(0, 12))
        self._bk_heavy = tk.BooleanVar(value=False)
        tk.Checkbutton(bk_inn,
                       text='Include heavy stores (Parquet library + rno_index.db) '
                            '— larger backup',
                       variable=self._bk_heavy, bg=C['card'], fg=C['fg2'],
                       selectcolor=C['bg3'], activebackground=C['card'],
                       activeforeground=C['acc'], font=FONT_UIS).pack(anchor='w', pady=(0, 6))
        bkb = tk.Frame(bk_inn, bg=C['card']); bkb.pack(fill='x')
        Win11Button(bkb, accent=True, text='🗜  Create Backup',
                    command=self._run_backup).pack(side='left')
        self._bk_status = tk.Label(bkb, text='', bg=C['card'], fg=C['fg3'],
                                   font=FONT_UIS, anchor='w')
        self._bk_status.pack(side='left', padx=(12, 0))

        cols = ('Generated','Filename','Technology','Sites','KPIs','DateRange','Rows')
        self._hist_tree = ttk.Treeview(p, columns=cols, show='headings', height=20)
        widths = {'Generated':140,'Filename':260,'Technology':80,'Sites':100,'KPIs':140,'DateRange':130,'Rows':60}
        for c in cols:
            self._hist_tree.heading(c, text=c)
            self._hist_tree.column(c, width=widths.get(c,100), anchor='w')

        hs = ttk.Scrollbar(p, orient='vertical', command=self._hist_tree.yview)
        self._hist_tree.configure(yscrollcommand=hs.set)
        hs_h = ttk.Scrollbar(p, orient='horizontal', command=self._hist_tree.xview)
        self._hist_tree.configure(xscrollcommand=hs_h.set)
        self._hist_tree.pack(side='left', fill='both', expand=True)
        hs.pack(side='right', fill='y')
        hs_h.pack(side='bottom', fill='x')

        self._hist_tree.bind('<Double-1>', self._on_hist_double_click)
        self._refresh_history()

    def _refresh_history(self):
        for row in self._hist_tree.get_children():
            self._hist_tree.delete(row)
        hist = load_export_history()
        for h in hist:
            sites_str = ', '.join(h.get('sites',[])[:3])
            if len(h.get('sites',[])) > 3:
                sites_str += f" +{len(h['sites'])-3}"
            kpis_str  = ', '.join(h.get('kpis',[]))[:40]
            dr = f"{h.get('date_start','')} → {h.get('date_end','')}"
            self._hist_tree.insert('', 'end', values=(
                h.get('generated_at',''),
                h.get('filename',''),
                h.get('technology',''),
                sites_str,
                kpis_str,
                dr,
                h.get('row_count',''),
            ), tags=(h.get('output_path',''),))

    def _on_hist_double_click(self, e):
        item = self._hist_tree.focus()
        if not item: return
        tags = self._hist_tree.item(item, 'tags')
        if tags:
            fpath = tags[0]
            if os.path.isfile(fpath):
                if sys.platform == 'win32': os.startfile(fpath)
                else: os.system(f'xdg-open "{fpath}"')
            else:
                messagebox.showwarning("File not found", f"File not found:\n{fpath}")

    def _run_backup(self):
        """Bundle all built outputs into one folder/zip for backup."""
        dest = filedialog.askdirectory(title="Choose where to save the backup")
        if not dest:
            return
        sources = [
            ('exports',        EXPORTS_DIR),
            ('logs',           LOGS_DIR),
            ('config',         CONFIG_DIR),
            ('app_settings',   SETTINGS_PATH),
            ('export_history', HISTORY_PATH),
        ]
        cache = self._cache_path.get().strip()
        if cache and os.path.isfile(cache):
            sources.append(('siteref_cache', cache))
            # include the siteref CSV/XLSX sitting next to the cache, if any
            cdir = os.path.dirname(cache)
            for sib in ('safe_siteref_cell_level.csv', 'safe_siteref_cell_level.xlsx',
                        'qc_report.xlsx'):
                sp = os.path.join(cdir, sib)
                if os.path.isfile(sp):
                    sources.append(('siteref', sp))
        # PRS 5G outputs, if that tab has produced any this session
        prs_dir = getattr(self, '_prs_last_out_dir', '')
        if prs_dir and os.path.isdir(prs_dir):
            sources.append(('prs_5g', prs_dir))
        if self._bk_heavy.get():
            sources.append(('storage', STORAGE_DIR))

        as_zip = (self._bk_as_zip.get() == 'zip')
        self._bk_status.config(text='Backing up…', fg=C['acc'])
        self.update_idletasks()

        ts = datetime.now().strftime('%Y%m%d_%H%M%S')

        def _work():
            res = create_backup_bundle(dest, sources, as_zip=as_zip, timestamp=ts)
            self._msg_queue.put({'type': 'backup_done', 'res': res})

        threading.Thread(target=_work, daemon=True).start()

    def _on_backup_done(self, res):
        if not res.get('ok'):
            self._bk_status.config(text=f"✗ {res.get('error', 'Backup failed')}",
                                   fg=C['red'])
            messagebox.showerror("Backup failed",
                                 res.get('error', 'Unknown error'))
            return
        mb = res['total_bytes'] / (1024 * 1024)
        skipped = res.get('skipped', [])
        self._bk_status.config(
            text=f"✓ {res['n_files']} files, {mb:,.1f} MB", fg=C['grn'])
        msg = (f"Backup created:\n{res['output']}\n\n"
               f"{res['n_files']} files  ({mb:,.1f} MB)")
        if skipped:
            msg += "\n\nSkipped (not present): " + \
                   ', '.join(lbl for lbl, _ in skipped)
        if messagebox.askyesno("Backup complete", msg + "\n\nOpen folder?"):
            self._open_folder(os.path.dirname(res['output']))

    # ═══════════════════════════════════════════════════════════════════════
    # TAB 5 — KPI DICTIONARY
    # ═══════════════════════════════════════════════════════════════════════

    def _build_tab_kpi(self, parent):
        p = tk.Frame(parent, bg=C['bg'], padx=20, pady=14); p.pack(fill='both', expand=True)
        tk.Label(p, text="📖  KPI Dictionary", bg=C['bg'],
                 fg=C['fg'], font=FONT_H2).pack(anchor='w', pady=(0,10))

        btns = tk.Frame(p, bg=C['bg']); btns.pack(fill='x', pady=(0,10))
        Win11Button(btns, text="↺  Refresh", command=self._refresh_kpi_tab).pack(side='left')
        Win11Button(btns, text="📂  Open kpi_aliases.json",
                    command=lambda: self._open_file(KPI_JSON_PATH)).pack(side='left', padx=(8,0))
        Win11Button(btns, text="✓  Check vs Index",
                    command=self._check_kpi_vs_index).pack(side='left', padx=(8,0))

        cols = ('Alias','Technology','Aggregation','Unit','Direct Column(s)','Num Column(s)','In Index')
        self._kpi_tree = ttk.Treeview(p, columns=cols, show='headings', height=22)
        ws2 = {'Alias':100,'Technology':80,'Aggregation':110,'Unit':60,
               'Direct Column(s)':240,'Num Column(s)':200,'In Index':70}
        for c in cols:
            self._kpi_tree.heading(c, text=c)
            self._kpi_tree.column(c, width=ws2.get(c,100), anchor='w')
        ks = ttk.Scrollbar(p, orient='vertical', command=self._kpi_tree.yview)
        self._kpi_tree.configure(yscrollcommand=ks.set)
        ksh = ttk.Scrollbar(p, orient='horizontal', command=self._kpi_tree.xview)
        self._kpi_tree.configure(xscrollcommand=ksh.set)
        self._kpi_tree.pack(side='left', fill='both', expand=True)
        ks.pack(side='right', fill='y')
        ksh.pack(side='bottom', fill='x')

        self._kpi_tree.tag_configure('ok',  foreground=C['grn'])
        self._kpi_tree.tag_configure('na',  foreground=C['fg3'])
        self._kpi_tree.tag_configure('unk', foreground=C['yel'])
        self._refresh_kpi_tab()

    # ═══════════════════════════════════════════════════════════════════════
    # TAB 7 — BUILD SITEREF
    # ═══════════════════════════════════════════════════════════════════════

    def _build_tab_buildsiteref(self, parent):
        """Tab 7: Run build_safe_mocn_siteref_zmg_v11.py as subprocess."""
        # Per-tab message queue and state
        self._bs_msg_queue = queue.Queue()
        self._bs_last_output_dir = ''

        # FIX (missing scrollbar mirror bug — found via Site by Request audit):
        # this tab has 4 stacked SectionCards + a log widget, no Treeview/
        # Listbox providing its own scroll, and no ScrollableFrame — content
        # below the fold was unreachable on typical window sizes, same root
        # cause as the Site by Request tab.
        parent.rowconfigure(0, weight=1)
        parent.columnconfigure(0, weight=1)
        scroll = ScrollableFrame(parent)
        scroll.grid(row=0, column=0, sticky='nsew')

        p = tk.Frame(scroll.inner, bg=C['bg'], padx=20, pady=14)
        p.pack(fill='both', expand=True)
        self._sec_hdr(p, "🏗  Build SiteRef",
                      "Run v11 SiteRef builder → safe_siteref_cell_level.csv")

        # ── Input directory ──────────────────────────────────────────────
        card_in = SectionCard(p); card_in.pack(fill='x', pady=(0, 8))
        inn = self._card_inner(card_in)

        row_in = tk.Frame(inn, bg=C['card']); row_in.pack(fill='x', pady=(0, 8))
        tk.Label(row_in, text="Input Dir  (EP JABO + GCell + Pairing files):",
                 bg=C['card'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w', pady=(0, 4))
        row_in2 = tk.Frame(inn, bg=C['card']); row_in2.pack(fill='x', pady=(0, 4))
        self._bs_input_dir = tk.StringVar()
        Win11Entry(row_in2, textvariable=self._bs_input_dir).pack(
            side='left', fill='x', expand=True, ipady=5, padx=(0, 8))
        Win11Button(row_in2, text="📂 Browse",
                    command=self._bs_pick_input).pack(side='right')

        row_out = tk.Frame(inn, bg=C['card']); row_out.pack(fill='x', pady=(0, 4))
        tk.Label(row_out, text="Output Dir  (siteref CSV/XLSX written here):",
                 bg=C['card'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w', pady=(0, 4))
        row_out2 = tk.Frame(inn, bg=C['card']); row_out2.pack(fill='x')
        self._bs_output_dir = tk.StringVar()
        Win11Entry(row_out2, textvariable=self._bs_output_dir).pack(
            side='left', fill='x', expand=True, ipady=5, padx=(0, 8))
        Win11Button(row_out2, text="📂 Browse",
                    command=self._bs_pick_output).pack(side='right')

        # ── Options ──────────────────────────────────────────────────────
        card_opt = SectionCard(p); card_opt.pack(fill='x', pady=(0, 8))
        opt_inn = self._card_inner(card_opt)
        self._sec_hdr(opt_inn, "Options")

        self._bs_write_xlsx        = tk.BooleanVar(value=False)
        self._bs_all_clusters      = tk.BooleanVar(value=False)
        self._bs_write_intermediate = tk.BooleanVar(value=False)

        for var, label in [
            (self._bs_write_xlsx,        "Write SiteRef XLSX  (in addition to CSV)"),
            (self._bs_all_clusters,      "All Clusters  (disable cluster filter)"),
            (self._bs_write_intermediate,"Write Intermediate Files  (debug norm CSVs)"),
        ]:
            tk.Checkbutton(opt_inn, text=label, variable=var,
                           bg=C['card'], fg=C['fg2'],
                           selectcolor=C['bg3'],
                           activebackground=C['card'],
                           activeforeground=C['acc'],
                           font=FONT_UIS).pack(anchor='w', pady=(2, 0))

        # ── Detect files panel ───────────────────────────────────────────
        card_det = SectionCard(p); card_det.pack(fill='x', pady=(0, 8))
        det_inn = self._card_inner(card_det)
        det_top = tk.Frame(det_inn, bg=C['card']); det_top.pack(fill='x', pady=(0, 6))
        self._sec_hdr(det_top, "Detected Input Files")
        Win11Button(det_top, text="🔍 Detect Input Files",
                    command=self._bs_detect_files).pack(side='right')

        self._bs_detect_lbl = tk.Label(
            det_inn,
            text="Click 'Detect Input Files' to preview what v11 will use.",
            bg=C['card'], fg=C['fg3'], font=FONT_UIS,
            justify='left', anchor='w', wraplength=800)
        self._bs_detect_lbl.pack(fill='x')

        # ── Action buttons ───────────────────────────────────────────────
        card_act = SectionCard(p); card_act.pack(fill='x', pady=(0, 8))
        act_inn = self._card_inner(card_act)
        btn_row = tk.Frame(act_inn, bg=C['card']); btn_row.pack(fill='x')

        self._bs_run_btn = Win11Button(
            btn_row, accent=True,
            text="▶  Run Builder",
            command=self._bs_run_builder)
        self._bs_run_btn.pack(side='left')

        self._bs_load_btn = Win11Button(
            btn_row,
            text="📥  Load Result into App",
            command=self._bs_load_result)
        self._bs_load_btn.pack(side='left', padx=(12, 0))
        self._bs_load_btn.config(state='disabled')

        Win11Button(btn_row, text="📂 Open Output Folder",
                    command=lambda: self._open_folder(
                        self._bs_output_dir.get() or BASE_DIR)
                    ).pack(side='right')

        # ── Progress bar ─────────────────────────────────────────────────
        prog_frame = tk.Frame(p, bg=C['bg']); prog_frame.pack(fill='x', pady=(0, 6))
        self._bs_progress = ttk.Progressbar(
            prog_frame, mode='determinate', maximum=100)
        self._bs_progress.pack(fill='x')
        self._bs_status_lbl = tk.Label(
            prog_frame, text="", bg=C['bg'],
            fg=C['fg3'], font=FONT_UIS, anchor='w')
        self._bs_status_lbl.pack(fill='x', pady=(4, 0))

        # ── Log ──────────────────────────────────────────────────────────
        log_card, self._bs_log = self._log_section(p, "📋  Builder Log", height=14)
        log_card.pack(fill='both', expand=True)

    def _bs_pick_input(self):
        d = filedialog.askdirectory(title="Select Input Directory (EP JABO + GCell)")
        if d:
            self._bs_input_dir.set(d)

    def _bs_pick_output(self):
        d = filedialog.askdirectory(title="Select Output Directory")
        if d:
            self._bs_output_dir.set(d)

    def _bs_log_write(self, text, kind='info'):
        """Append text to the builder log widget."""
        _log_append(self._bs_log, text.rstrip('\n'), kind)

    def _bs_detect_files(self):
        """Preview which files v11's detect_files() would pick up — no subprocess needed."""
        input_dir = self._bs_input_dir.get().strip()
        if not os.path.isdir(input_dir):
            self._bs_log_write('Input directory not found.', 'err')
            return

        patterns = {
            '4G GCell': [['4G', 'GCell'], ['4GGcell'], '4G Gcell'],
            '2G GCell': [['2G', 'GCell'], ['2G_GCell'], '2G GCell'],
            'EP JABO':  [['EP JABO', 'Complete'], 'EP JABO', 'Complete All Month'],
            'Pairing':  [['PAIRING JABO', 'SITELIST_ISD'], 'Pairing Jabo'],
        }

        try:
            files = os.listdir(input_dir)
        except Exception as e:
            self._bs_log_write(f'Cannot list directory: {e}', 'err')
            return

        lines = [f'\n--- Detected files in {input_dir} ---']
        found_all = True
        for label, pats in patterns.items():
            found = None
            for fname in files:
                fl = fname.upper()
                for pat in pats:
                    if isinstance(pat, list):
                        if all(p.upper() in fl for p in pat):
                            found = fname; break
                    else:
                        if pat.upper() in fl:
                            found = fname; break
                if found:
                    break
            status = found if found else 'NOT FOUND ⚠'
            if not found:
                found_all = False
            lines.append(f'  {label:12s}: {status}')
        lines.append('')

        summary = '\n'.join(lines)
        self._bs_detect_lbl.config(
            text='\n'.join(lines[1:]),
            fg=C['fg2'] if found_all else C['yel'])
        _log_clear(self._bs_log)
        self._bs_log_write(summary, 'info' if found_all else 'warn')

    def _bs_run_builder(self):
        """Launch v11 as subprocess, stream output to log in real time."""
        input_dir  = self._bs_input_dir.get().strip()
        output_dir = self._bs_output_dir.get().strip()

        if not os.path.isdir(input_dir):
            messagebox.showerror('Error', 'Input directory not found.')
            return
        if not output_dir:
            messagebox.showerror('Error', 'Output directory is required.')
            return
        if not os.path.isfile(BUILDER_SCRIPT):
            messagebox.showerror(
                'Error',
                f'Builder script not found:\n{BUILDER_SCRIPT}\n\n'
                'Ensure build_safe_mocn_siteref_zmg_v11.py is in the same '
                'folder as app_gui.py.')
            return

        cmd = [sys.executable, BUILDER_SCRIPT,
               '--input-dir',  input_dir,
               '--output-dir', output_dir]
        if self._bs_all_clusters.get():
            cmd.append('--all-clusters')
        if self._bs_write_xlsx.get():
            cmd.append('--write-siteref-xlsx')
        if self._bs_write_intermediate.get():
            cmd.append('--write-intermediate')

        _log_clear(self._bs_log)
        self._bs_log_write(f'Running: {" ".join(cmd)}\n', 'head')
        self._bs_progress['value'] = 0
        self._bs_status_lbl.config(text='Running...', fg=C['acc'])
        self._bs_run_btn.config(state='disabled')
        self._bs_load_btn.config(state='disabled')
        self._bs_last_output_dir = output_dir

        def _worker():
            try:
                proc = subprocess.Popen(
                    cmd,
                    stdout=subprocess.PIPE,
                    stderr=subprocess.STDOUT,
                    text=True, bufsize=1)
                for line in proc.stdout:
                    self._bs_msg_queue.put(('log', line))
                proc.wait()
                if proc.returncode == 0:
                    self._bs_msg_queue.put(('done', output_dir))
                else:
                    self._bs_msg_queue.put(
                        ('error', f'Builder exited with code {proc.returncode}'))
            except Exception as e:
                self._bs_msg_queue.put(('error', str(e)))

        threading.Thread(target=_worker, daemon=True).start()
        self.after(100, self._bs_poll_queue)

    def _bs_poll_queue(self):
        """Drain _bs_msg_queue and update UI. Reschedule until done/error."""
        running = True
        try:
            while True:
                kind, payload = self._bs_msg_queue.get_nowait()
                if kind == 'log':
                    # Stream each line; detect progress hints from v11 output
                    line = payload.rstrip('\n')
                    tag = 'ok'  if line.startswith('✓') or '[OK]' in line else \
                          'err' if ('[ERROR]' in line or 'FAILED' in line) else \
                          'warn' if '[WARN]' in line else 'info'
                    _log_append(self._bs_log, line, tag)
                    # Rough progress: advance bar while running
                    cur = self._bs_progress['value']
                    if cur < 90:
                        self._bs_progress['value'] = cur + 0.5
                elif kind == 'done':
                    self._bs_progress['value'] = 100
                    self._bs_status_lbl.config(
                        text=f'✓ Build complete → {payload}', fg=C['grn'])
                    self._bs_run_btn.config(state='normal')
                    self._bs_load_btn.config(state='normal')   # AC-31
                    self._bs_log_write(
                        f'\n✓ Build finished. Output: {payload}', 'ok')
                    running = False
                elif kind == 'error':
                    self._bs_progress['value'] = 0
                    self._bs_status_lbl.config(
                        text=f'✗ Error: {payload}', fg=C['red'])
                    self._bs_run_btn.config(state='normal')
                    # Load button stays disabled on failure (AC-32)
                    self._bs_log_write(f'\n✗ {payload}', 'err')
                    running = False
        except Exception:
            pass  # queue empty
        if running:
            self.after(100, self._bs_poll_queue)

    def _bs_load_result(self):
        """Load v11 CSV into app: build JSON cache → set self._cache_path (AC-33–36)."""
        output_dir = self._bs_last_output_dir or self._bs_output_dir.get().strip()
        csv_path   = os.path.join(output_dir, 'safe_siteref_cell_level.csv')

        if not os.path.exists(csv_path):
            messagebox.showerror(
                'Error',
                f'safe_siteref_cell_level.csv not found in:\n{output_dir}')
            return

        self._bs_log_write(f'\nLoading siteref from: {csv_path}', 'info')
        try:
            result = load_safe_siteref_csv(csv_path, self._bs_msg_queue)
        except ValueError as e:
            self._bs_log_write(f'ERROR: {e}', 'err')
            messagebox.showerror('Schema Error', str(e))
            return
        except Exception as e:
            self._bs_log_write(f'ERROR reading CSV: {e}', 'err')
            messagebox.showerror('Load Error', str(e))
            return

        # Write JSON cache in same format as run_build_siteref() — AC-36
        cache = {
            '_meta': {
                'source':      os.path.basename(csv_path),
                'built_at':    time.strftime('%Y-%m-%d %H:%M:%S'),
                'n_entries':   result['n_rows'],
                'n_clusters':  len(result['clusters']),
                'n_aliases':   result['n_aliases'],
                'vendor_fallback': result['vendor_fallback_count'],
                'loader':      'load_safe_siteref_csv / v11',
                # FIX (MOCN-awareness gap): carry the per-cluster MOCN rollup
                # into the cache _meta so any tab that loads this cache (RNO
                # Request, Data Library, ...) can warn without needing Tab 8.
                'mocn_summary': result.get('mocn_summary', {}),
            },
            'lookup':        result['lookup'],
            'mo_to_cluster': result['mo_to_cluster'],
            'clusters':      result['clusters'],
        }
        cache_path = os.path.join(output_dir, 'safe_siteref_cache.json')
        try:
            with open(cache_path, 'w', encoding='utf-8') as f:
                # NOTE: No default= handler needed here.
                # load_safe_siteref_csv() reads CSV with
                # dtype=str + explicit pd.isna() guards, so
                # only str/int/None reach this dict.
                # If load_safe_siteref_csv is ever changed to
                # pass pd.Timestamp/set/ndarray into the
                # record dict, add default=str here.
                json.dump(cache, f, ensure_ascii=False,
                          separators=(',', ':'))
        except Exception as e:
            self._bs_log_write(f'ERROR writing cache: {e}', 'err')
            messagebox.showerror('Write Error', str(e))
            return

        # Point Tab 1 (Process CSV) at the new cache — AC-36
        self._cache_path.set(cache_path)

        vf = result['vendor_fallback_count']
        summary = (
            f"SiteRef loaded: {result['n_rows']} rows, "
            f"{len(result['lookup'])} lookup keys "
            f"({result['n_aliases']} aliases)"
            + (f", {vf} vendor_after fallback rows" if vf else "")
        )
        self._bs_log_write(f'\n✓ {summary}', 'ok')
        if vf:
            self._bs_log_write(
                f'  ⚠ {vf} rows: vendor_before blank → used vendor_after', 'warn')
        self._bs_log_write(
            f'  Cache: {cache_path}', 'info')
        self._bs_log_write(
            f'  Tab 1 cache_path updated → ready to run Process CSV.', 'ok')

        messagebox.showinfo(
            'SiteRef Loaded',
            f'{summary}\n\nCache written to:\n{cache_path}\n\n'
            f'Tab 1 Process CSV is now ready.')

    def _refresh_kpi_tab(self):
        for row in self._kpi_tree.get_children():
            self._kpi_tree.delete(row)
        kpis = load_kpi_aliases()
        for alias, cfg in kpis.items():
            direct = ', '.join(cfg.get('preferred_direct',[]))[:60]
            num    = ', '.join(cfg.get('fallback_numerator',[]))[:60]
            self._kpi_tree.insert('', 'end', values=(
                alias,
                cfg.get('technology',''),
                cfg.get('aggregation',''),
                cfg.get('unit',''),
                direct or '—',
                num or '—',
                '?',
            ), tags=('unk',))

    def _check_kpi_vs_index(self):
        try:
            conn   = _get_db_conn()
            sample = conn.execute("SELECT kpi_json FROM rno_index LIMIT 100").fetchall()
            conn.close()
            all_cols = set()
            for (kj,) in sample:
                try:
                    all_cols.update(json.loads(kj).keys())
                except Exception:
                    pass
            kpis = load_kpi_aliases()
            for item in self._kpi_tree.get_children():
                alias = self._kpi_tree.item(item, 'values')[0]
                cfg   = kpis.get(alias, {})
                direct = cfg.get('preferred_direct', [])
                num    = cfg.get('fallback_numerator', [])
                found  = any(c in all_cols for c in direct) or any(c in all_cols for c in num)
                tag    = 'ok' if found else 'na'
                status = 'Yes' if found else 'No'
                vals   = list(self._kpi_tree.item(item, 'values'))
                vals[-1] = status
                self._kpi_tree.item(item, values=vals, tags=(tag,))
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def _check_failed_files_on_startup(self):
        """Warn user about failed/interrupted imports from previous sessions."""
        try:
            conn = _get_db_conn()
            failed = conn.execute(
                "SELECT COUNT(*) FROM indexed_files WHERE status IN ('FAILED','INDEXING')"
            ).fetchone()[0]
            conn.close()
            if failed:
                _log_append(self._lib_log,
                    f"⚠  {failed} file(s) are in FAILED or interrupted INDEXING state "
                    f"from a previous session.\n"
                    f"   → Click 'Retry Failed' on the Data Library tab to re-import.", 'warn')
                self._scan_result_lbl.config(
                    text=(f"⚠  {failed} file(s) failed or were interrupted last session. "
                          f"Click  'Retry Failed'  to re-import."),
                    fg=C['yel'])
                # Populate lib stats so the user sees what's already indexed
                self._refresh_lib_stats()
        except Exception:
            pass

    # ═══════════════════════════════════════════════════════════════════════
    # CACHE STATUS
    # ═══════════════════════════════════════════════════════════════════════

    def _refresh_cache_status(self):
        cp = self._cache_path.get().strip()
        if cp and os.path.isfile(cp):
            try:
                _, _, _, meta = load_cache(cp)
                ne = meta.get('n_entries','?')
                nc = meta.get('n_clusters','?')
                ba = meta.get('built_at','?')
                sr = meta.get('source','')
                ne_fmt = f"{ne:,}" if isinstance(ne, int) else str(ne)
                self._csi.config(text="✓", fg=C['grn'])
                self._cst.config(text=f"Cache ready  —  {ne_fmt} entries, {nc} clusters", fg=C['grn'])
                self._css.config(text=f"Source: {sr}  •  Built: {ba}", fg=C['fg3'])
            except Exception as e:
                self._csi.config(text="✗", fg=C['red'])
                self._cst.config(text="Cache invalid!", fg=C['red'])
                self._css.config(text=str(e)[:120], fg=C['fg3'])
        else:
            self._csi.config(text="○", fg=C['fg3'])
            self._cst.config(text="Cache not configured", fg=C['fg2'])
            self._css.config(text="Click 'Setup from Excel' to build cache", fg=C['fg3'])
        # Keep TQL tab cache label in sync
        self._tql_refresh_cache_label()

    # ── Pickers ───────────────────────────────────────────────────────────

    def _open_setup(self):
        def on_done(json_path, xlsx_path):
            self._cache_path.set(json_path)
            self._xlsx_path = xlsx_path
            self._autosave()
            self._refresh_cache_status()
        SiterefSetupDialog(self, on_done, self._xlsx_path, self._cache_path.get())

    def _pick_cache_json(self):
        p = filedialog.askopenfilename(
            title="Select siteref_cache.json",
            filetypes=[("JSON Cache", "*.json"), ("All files", "*.*")])
        if p:
            self._cache_path.set(p)
            self._refresh_cache_status()

    def _pick_input(self):
        p = filedialog.askdirectory(title="Select Input Folder")
        if p: self._input_dir.set(p)

    def _pick_output(self):
        p = filedialog.askdirectory(title="Select Output Folder")
        if p: self._output_dir.set(p)

    def _pick_5g_csv(self):
        p = filedialog.askopenfilename(
            title="Select 5G Raw CSV File",
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")])
        if p:
            self._5g_csv_path.set(p)
            self._detect_source_files()

    def _pick_5g_rinjani(self):
        p = filedialog.askopenfilename(
            title="Select Rinjani Excel File",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")])
        if p: self._5g_rinjani_path.set(p)

    def _detect_source_files(self):
        input_dir = self._input_dir.get().strip()
        no_folder = not input_dir or not os.path.isdir(input_dir)
        if no_folder:
            self._src_2g_lbl.config(text='—  (set Input Folder first)', fg=C['fg3'])
            self._src_xl_lbl.config(text='—  (set Input Folder first)', fg=C['fg3'])
            self._src_sf_lbl.config(text='—  (set Input Folder first)', fg=C['fg3'])
            self._src_5g_lbl.config(text='—  (set Input Folder first)', fg=C['fg3'])
            return

        csvs = find_csvs(input_dir)  # no log_fn needed for UI scan

        def _period_hint(fpath):
            """Quick period detection for display — peek first 20 rows only."""
            if not fpath:
                return ''
            try:
                s = pd.read_csv(fpath, nrows=20, usecols=['Time'],
                                encoding='utf-8', on_bad_lines='skip')
            except Exception:
                try:
                    s = pd.read_csv(fpath, nrows=20, usecols=['Time'],
                                    encoding='latin-1', on_bad_lines='skip')
                except Exception:
                    return ''
            pt = detect_period_type(s, filename=fpath)
            return f'  [{pt}]'

        # Update 2G label
        if csvs['2g']:
            hint = _period_hint(csvs['2g'])
            self._src_2g_lbl.config(
                text=f"✓  {os.path.basename(csvs['2g'])}{hint}", fg=C['grn'])
        else:
            self._src_2g_lbl.config(text='✗  Not found', fg=C['red'])

        # Update 4G XL label
        if csvs['4g_xl']:
            hint = _period_hint(csvs['4g_xl'])
            self._src_xl_lbl.config(
                text=f"✓  {os.path.basename(csvs['4g_xl'])}{hint}", fg=C['grn'])
        else:
            self._src_xl_lbl.config(text='✗  Not found', fg=C['red'])

        # Update 4G SF label
        if csvs['4g_sf']:
            hint = _period_hint(csvs['4g_sf'])
            self._src_sf_lbl.config(
                text=f"✓  {os.path.basename(csvs['4g_sf'])}{hint}", fg=C['grn'])
        else:
            self._src_sf_lbl.config(text='✗  Not found', fg=C['red'])

        # Update 5G label — auto-detect from the SAME input folder unless the
        # user set an explicit override in ③½.
        csv_5g = self._5g_csv_path.get().strip()
        auto_5g = None
        if not csv_5g:
            auto_5g = find_5g_csv(input_dir)
            if auto_5g:
                self._5g_csv_path.set(auto_5g)   # unify: one folder for 2G/4G/5G
        csv_5g = self._5g_csv_path.get().strip()
        if csv_5g and os.path.isfile(csv_5g):
            tag = '  (auto from folder)' if auto_5g else ''
            self._src_5g_lbl.config(
                text=f"✓  {os.path.basename(csv_5g)}{tag}", fg=C['grn'])
        elif csv_5g:
            self._src_5g_lbl.config(text='✗  File not found', fg=C['red'])
        else:
            self._src_5g_lbl.config(text='—  (no 5G CSV in folder)', fg=C['fg3'])

        # Auto-detect Rinjani workbook (input folder first, then REFERENCE) if
        # 5G data is present and the user hasn't chosen one yet.
        if csv_5g and os.path.isfile(csv_5g) and not self._5g_rinjani_path.get().strip():
            ref_dir  = os.path.join(BASE_DIR, 'REFERENCE')
            og5_dir  = os.path.join(ref_dir, 'object_groups(5G)')
            rj = find_rinjani_xlsx(input_dir, og5_dir, ref_dir)
            if rj:
                self._5g_rinjani_path.set(rj)

    def _open_output(self):
        d = self._output_dir.get().strip()
        if not d or not os.path.isdir(d):
            _log_append(self._proc_log, "⚠ Output folder not selected or doesn't exist.", 'warn')
            return
        self._open_folder(d)

    # ═══════════════════════════════════════════════════════════════════════
    # TAB 8 — PRE/POST MOCN LOOKUP
    # ═══════════════════════════════════════════════════════════════════════

    def _build_tab_mocn_lookup(self, parent):
        """Tab 8: Vectorized Pre/Post MOCN period resolution against v11 siteref."""
        self._mp_msg_queue = queue.Queue()

        # FIX (missing scrollbar mirror bug — found via Site by Request
        # audit): this is the exact layout Site by Request was modeled
        # after (5 stacked SectionCards + log), so it had the identical gap.
        parent.rowconfigure(0, weight=1)
        parent.columnconfigure(0, weight=1)
        scroll = ScrollableFrame(parent)
        scroll.grid(row=0, column=0, sticky='nsew')

        p = tk.Frame(scroll.inner, bg=C['bg'], padx=20, pady=14)
        p.pack(fill='both', expand=True)
        self._sec_hdr(p, "📡  Pre/Post MOCN Lookup",
                      "Resolve vendor/cluster by temporal period against safe_siteref_cell_level.csv")

        # ── Input CSV ────────────────────────────────────────────────────
        card_csv = SectionCard(p); card_csv.pack(fill='x', pady=(0, 8))
        inn_csv  = self._card_inner(card_csv)

        tk.Label(inn_csv, text="Raw CSV  (2G / 4G XL / 4G SF — same format as Tab 1):",
                 bg=C['card'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w', pady=(0, 4))
        row_csv = tk.Frame(inn_csv, bg=C['card']); row_csv.pack(fill='x', pady=(0, 8))
        self._mp_csv_path = tk.StringVar()
        Win11Entry(row_csv, textvariable=self._mp_csv_path).pack(
            side='left', fill='x', expand=True, ipady=5, padx=(0, 8))
        Win11Button(row_csv, text="📂 Browse",
                    command=self._mp_pick_csv).pack(side='right')

        tk.Label(inn_csv, text="SiteRef CSV  (safe_siteref_cell_level.csv from v11 builder):",
                 bg=C['card'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w', pady=(0, 4))
        row_sr = tk.Frame(inn_csv, bg=C['card']); row_sr.pack(fill='x', pady=(0, 4))
        self._mp_siteref_path = tk.StringVar()
        Win11Entry(row_sr, textvariable=self._mp_siteref_path).pack(
            side='left', fill='x', expand=True, ipady=5, padx=(0, 8))
        Win11Button(row_sr, text="📂 Browse",
                    command=self._mp_pick_siteref).pack(side='right')

        # Autofill from Tab 7's last successful build
        tk.Label(inn_csv,
                 text="💡 'Browse' SiteRef defaults to Tab 7 output — or paste path directly.",
                 bg=C['card'], fg=C['fg3'], font=FONT_TINY).pack(anchor='w', pady=(2, 0))

        # ── Output dir ───────────────────────────────────────────────────
        card_out = SectionCard(p); card_out.pack(fill='x', pady=(0, 8))
        inn_out  = self._card_inner(card_out)
        tk.Label(inn_out, text="Output Dir:",
                 bg=C['card'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w', pady=(0, 4))
        row_out = tk.Frame(inn_out, bg=C['card']); row_out.pack(fill='x')
        self._mp_output_dir = tk.StringVar(value=str(EXPORTS_DIR))
        Win11Entry(row_out, textvariable=self._mp_output_dir).pack(
            side='left', fill='x', expand=True, ipady=5, padx=(0, 8))
        Win11Button(row_out, text="📂 Browse",
                    command=self._mp_pick_output).pack(side='right')

        # ── Period legend ────────────────────────────────────────────────
        card_leg = SectionCard(p); card_leg.pack(fill='x', pady=(0, 8))
        leg_inn  = self._card_inner(card_leg)
        self._sec_hdr(leg_inn, "Period Assignment Rules")
        legend = (
            "before            Time < mocn_datetime  →  vendor_before, old_cluster,  qc_flag=–\n"
            "after             Time ≥ mocn_datetime AND status=DONE  →  vendor_after, cluster,  qc_flag=–\n"
            "transition        Time ≥ mocn_datetime AND status≠DONE  →  vendor_after, cluster,  qc_flag=TRANSITION_UNCONFIRMED\n"
            "no_mocn_date      In siteref but mocn_datetime blank  →  vendor_before (fallback),  qc_flag=NO_MOCN_DATE\n"
            "unresolved        MOEntity not in siteref  →  None, None,  qc_flag=NO_SITEREF"
        )
        tk.Label(leg_inn, text=legend, bg=C['card'], fg=C['fg3'],
                 font=FONT_MONO, justify='left', anchor='w').pack(fill='x')

        # ── Run button + progress ─────────────────────────────────────────
        card_act = SectionCard(p); card_act.pack(fill='x', pady=(0, 8))
        act_inn  = self._card_inner(card_act)
        btn_row  = tk.Frame(act_inn, bg=C['card']); btn_row.pack(fill='x', pady=(0, 6))

        self._mp_run_btn = Win11Button(
            btn_row, accent=True,
            text="▶  Run MOCN Lookup",
            command=self._mp_run)
        self._mp_run_btn.pack(side='left')

        Win11Button(btn_row, text="📂 Open Output Folder",
                    command=lambda: self._open_folder(
                        self._mp_output_dir.get() or EXPORTS_DIR)
                    ).pack(side='right')

        prog_frame = tk.Frame(p, bg=C['bg']); prog_frame.pack(fill='x', pady=(0, 6))
        self._mp_progress = ttk.Progressbar(
            prog_frame, mode='determinate', maximum=100)
        self._mp_progress.pack(fill='x')
        self._mp_status_lbl = tk.Label(
            prog_frame, text="", bg=C['bg'], fg=C['fg3'],
            font=FONT_UIS, anchor='w')
        self._mp_status_lbl.pack(fill='x', pady=(4, 0))

        # ── Log ──────────────────────────────────────────────────────────
        log_card, self._mp_log = self._log_section(p, "📋  MOCN Lookup Log", height=12)
        log_card.pack(fill='both', expand=True)

    # ── Tab 8 helpers ────────────────────────────────────────────────────

    def _mp_pick_csv(self):
        p = filedialog.askopenfilename(
            title="Select Raw CSV",
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")])
        if p:
            self._mp_csv_path.set(p)

    def _mp_pick_siteref(self):
        # Default to Tab 7's last output dir if available
        init_dir = (
            self._bs_last_output_dir
            if hasattr(self, '_bs_last_output_dir') and
               os.path.isdir(self._bs_last_output_dir)
            else str(EXPORTS_DIR)
        )
        p = filedialog.askopenfilename(
            title="Select safe_siteref_cell_level.csv",
            initialdir=init_dir,
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")])
        if p:
            self._mp_siteref_path.set(p)

    def _mp_pick_output(self):
        d = filedialog.askdirectory(title="Select Output Directory")
        if d:
            self._mp_output_dir.set(d)

    def _mp_run(self):
        """Validate inputs then launch worker thread."""
        csv_path    = self._mp_csv_path.get().strip()
        siteref_path= self._mp_siteref_path.get().strip()
        output_dir  = self._mp_output_dir.get().strip()

        if not csv_path or not os.path.isfile(csv_path):
            messagebox.showerror('Error', 'Raw CSV not found.'); return
        if not siteref_path or not os.path.isfile(siteref_path):
            messagebox.showerror('Error',
                'safe_siteref_cell_level.csv not found.\n'
                'Run Tab 7 Build SiteRef first, or browse to the file.'); return
        if not output_dir:
            messagebox.showerror('Error', 'Output directory required.'); return

        _log_clear(self._mp_log)
        self._mp_progress['value'] = 0
        self._mp_status_lbl.config(text='Running...', fg=C['acc'])
        self._mp_run_btn.config(state='disabled')

        threading.Thread(
            target=_mp_run_worker,
            args=(csv_path, siteref_path, output_dir, self._mp_msg_queue),
            daemon=True).start()
        self.after(150, self._mp_poll_queue)

    def _mp_poll_queue(self):
        """Drain _mp_msg_queue and update UI. Reschedule until done/error."""
        running = True
        try:
            while True:
                msg = self._mp_msg_queue.get_nowait()
                mtype = msg.get('type', '')
                if mtype == 'mp_log':
                    _log_append(self._mp_log,
                                msg.get('text', ''), msg.get('kind', 'info'))
                elif mtype == 'mp_prog':
                    self._mp_progress['value'] = msg.get('pct', 0)
                    lbl = msg.get('label', '')
                    if lbl:
                        self._mp_status_lbl.config(text=lbl, fg=C['fg2'])
                elif mtype == 'mp_done':
                    self._mp_progress['value'] = 100
                    rows = msg.get('rows', 0)
                    path = msg.get('path', '')
                    self._mp_status_lbl.config(
                        text=f'✓ Done — {rows:,} rows → {os.path.basename(path)}',
                        fg=C['grn'])
                    self._mp_run_btn.config(state='normal')
                    running = False
                elif mtype == 'mp_error':
                    self._mp_progress['value'] = 0
                    self._mp_status_lbl.config(text='✗ Error — see log', fg=C['red'])
                    _log_append(self._mp_log,
                                msg.get('text', 'Unknown error'), 'err')
                    self._mp_run_btn.config(state='normal')
                    running = False
        except Exception:
            pass  # queue empty
        if running:
            self.after(150, self._mp_poll_queue)

    def _build_tab_site_request(self, parent):
        """Tab 9: ad-hoc RNO 'Site by Request' — see run_site_request_processing()
        docstring. NOT part of the daily Tab 1 pipeline: for sites RNO asks
        about that XL Smartfren may not even operate (e.g. site pairing),
        so they're legitimately absent from siteref rather than a data gap
        to fix. Backfills '(4G eNodeB FDD)MSC' for 4G XL only, from a
        manually-identified MOEntity→Site mapping — output schema is
        otherwise identical to Tab 1 (HEADERS_4G / 2G headers unchanged)."""
        self._sbr_msg_queue = queue.Queue()

        # FIX (missing scrollbar): this tab's content (explanation + paste
        # box + label + cache + input/output + run + log) is taller than
        # most window sizes — everything below the fold was previously
        # unreachable. Same ScrollableFrame used by other tall tabs (RNO
        # Request, Build SiteRef, ...).
        parent.rowconfigure(0, weight=1)
        parent.columnconfigure(0, weight=1)
        scroll = ScrollableFrame(parent)
        scroll.grid(row=0, column=0, sticky='nsew')

        p = tk.Frame(scroll.inner, bg=C['bg'], padx=20, pady=14)
        p.pack(fill='both', expand=True)
        self._sec_hdr(p, "🎯  Site by Request",
                      "Ad-hoc RNO request for sites outside the daily pipeline — "
                      "fills in Site (MSC) manually for 4G XL rows siteref can't resolve")

        # ── Explanation ──
        card_info = SectionCard(p); card_info.pack(fill='x', pady=(0, 8))
        info_inn  = self._card_inner(card_info)
        tk.Label(info_inn, bg=C['card'], fg=C['fg3'], font=FONT_UIS,
                 justify='left', anchor='w', wraplength=800, text=(
            "Use this when RNO asks for KPI on a site that Tab 1/2 reports "
            "\"Site not in siteref\" for (often site pairing — not operated by "
            "XL Smartfren, so it's genuinely out of scope for the master "
            "siteref, not a bug to fix there). Pull the raw data by MSC "
            "filter in PMOWS as usual, identify which MOEntity belong to "
            "each requested Site, and paste the mapping below. This only "
            "fills '(4G eNodeB FDD)MSC' for 4G XL rows siteref left blank — "
            "2G and 4G SF already get their Site from elsewhere and are "
            "untouched. Every row is kept regardless of match status; there "
            "is no cluster grouping — output is one combined file per tech."
        )).pack(fill='x')

        # ── Site → MOEntity paste ──
        card_paste = SectionCard(p); card_paste.pack(fill='both', pady=(0, 8))
        paste_inn  = self._card_inner(card_paste)
        tk.Label(paste_inn, bg=C['card'], fg=C['fg3'], font=FONT_UIS, anchor='w',
                 text="Paste Site + MOEntity (one Site code per line, followed by its MOEntity lines):"
                 ).pack(anchor='w', pady=(0, 4))
        tk.Label(paste_inn, bg=C['card'], fg=C['fg3'], font=FONT_TINY, anchor='w', justify='left',
                 text=("Example:\n"
                       "JAW-JB-CBI-0568\nJK4G18_4438379E_4\nJK4G18_4438379E_5\n\n"
                       "JAW-JB-CBI-0130\n...\n"
                       "(no special \"Site:\" label needed — a line matching the "
                       "XX-XX-XXX-#### pattern is auto-detected as a Site header)")
                 ).pack(anchor='w', pady=(0, 6))
        self._sbr_paste_text = tk.Text(paste_inn, height=10, bg=C['bg2'], fg=C['fg'],
                                       insertbackground=C['fg'], font=FONT_MONO,
                                       relief='flat', wrap='none')
        self._sbr_paste_text.pack(fill='both', expand=True, pady=(0, 6))
        self._sbr_parse_lbl = tk.Label(paste_inn, text="Not parsed yet.",
                                       bg=C['card'], fg=C['fg3'], font=FONT_UIS, anchor='w')
        self._sbr_parse_lbl.pack(anchor='w')
        Win11Button(paste_inn, text="🔎 Parse mapping",
                    command=self._sbr_parse_mapping).pack(anchor='w', pady=(6, 0))

        # ── Request label ──
        card_lbl = SectionCard(p); card_lbl.pack(fill='x', pady=(0, 8))
        lbl_inn  = self._card_inner(card_lbl)
        tk.Label(lbl_inn, text="Request Label  (used in output filename):",
                 bg=C['card'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w', pady=(0, 4))
        self._sbr_request_label = tk.StringVar(value='SiteRequest')
        Win11Entry(lbl_inn, textvariable=self._sbr_request_label).pack(
            fill='x', ipady=5)

        # ── SiteRef cache ──
        card_cache = SectionCard(p); card_cache.pack(fill='x', pady=(0, 8))
        cache_inn  = self._card_inner(card_cache)
        tk.Label(cache_inn, text="SiteRef Cache  (normal lookup still runs for matched sites):",
                 bg=C['card'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w', pady=(0, 4))
        row_cache = tk.Frame(cache_inn, bg=C['card']); row_cache.pack(fill='x')
        self._sbr_cache_path = tk.StringVar(value=self._cache_path.get())
        Win11Entry(row_cache, textvariable=self._sbr_cache_path).pack(
            side='left', fill='x', expand=True, ipady=5, padx=(0, 8))
        Win11Button(row_cache, text="📂 Browse",
                    command=self._sbr_pick_cache).pack(side='right')

        # ── Input / Output dirs ──
        card_io = SectionCard(p); card_io.pack(fill='x', pady=(0, 8))
        io_inn  = self._card_inner(card_io)
        tk.Label(io_inn, text="Input Folder  (raw 2G / 4G XL / 4G SF CSV for this request):",
                 bg=C['card'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w', pady=(0, 4))
        row_in = tk.Frame(io_inn, bg=C['card']); row_in.pack(fill='x', pady=(0, 8))
        self._sbr_input_dir = tk.StringVar()
        Win11Entry(row_in, textvariable=self._sbr_input_dir).pack(
            side='left', fill='x', expand=True, ipady=5, padx=(0, 8))
        Win11Button(row_in, text="📂 Browse",
                    command=self._sbr_pick_input).pack(side='right')

        tk.Label(io_inn, text="Output Folder:",
                 bg=C['card'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w', pady=(0, 4))
        row_out = tk.Frame(io_inn, bg=C['card']); row_out.pack(fill='x')
        self._sbr_output_dir = tk.StringVar(value=str(EXPORTS_DIR))
        Win11Entry(row_out, textvariable=self._sbr_output_dir).pack(
            side='left', fill='x', expand=True, ipady=5, padx=(0, 8))
        Win11Button(row_out, text="📂 Browse",
                    command=self._sbr_pick_output).pack(side='right')

        # ── Run ──
        card_act = SectionCard(p); card_act.pack(fill='x', pady=(0, 8))
        act_inn  = self._card_inner(card_act)
        btn_row  = tk.Frame(act_inn, bg=C['card']); btn_row.pack(fill='x', pady=(0, 6))
        self._sbr_run_btn = Win11Button(
            btn_row, accent=True, text="▶  Process Site Request",
            command=self._sbr_run)
        self._sbr_run_btn.pack(side='left')
        Win11Button(btn_row, text="📂 Open Output Folder",
                    command=lambda: self._open_folder(
                        self._sbr_output_dir.get() or EXPORTS_DIR)
                    ).pack(side='right')

        prog_frame = tk.Frame(p, bg=C['bg']); prog_frame.pack(fill='x', pady=(0, 6))
        self._sbr_progress = ttk.Progressbar(prog_frame, mode='determinate', maximum=100)
        self._sbr_progress.pack(fill='x')
        self._sbr_status_lbl = tk.Label(prog_frame, text="", bg=C['bg'], fg=C['fg3'],
                                        font=FONT_UIS, anchor='w')
        self._sbr_status_lbl.pack(fill='x', pady=(4, 0))

        # ── Log ──
        log_card, self._sbr_log = self._log_section(p, "📋  Site Request Log", height=10)
        log_card.pack(fill='both', expand=True)

        self._sbr_mapping = {}

    # ── Tab 9 helpers ────────────────────────────────────────────────────

    def _sbr_parse_mapping(self):
        text = self._sbr_paste_text.get('1.0', 'end')
        mapping = parse_site_moentity_paste(text)
        self._sbr_mapping = mapping
        if not mapping:
            self._sbr_parse_lbl.config(
                text="⚠ No MOEntity parsed — check the paste format.", fg=C['yel'])
            return
        n_sites = len(set(mapping.values()))
        self._sbr_parse_lbl.config(
            text=f"✓ Parsed {len(mapping):,} MOEntity across {n_sites} site(s).",
            fg=C['grn'])

    def _sbr_pick_cache(self):
        p = filedialog.askopenfilename(
            title="Select SiteRef Cache (.json)",
            filetypes=[("JSON files", "*.json"), ("All files", "*.*")])
        if p:
            self._sbr_cache_path.set(p)

    def _sbr_pick_input(self):
        d = filedialog.askdirectory(title="Select Input Folder")
        if d:
            self._sbr_input_dir.set(d)

    def _sbr_pick_output(self):
        d = filedialog.askdirectory(title="Select Output Folder")
        if d:
            self._sbr_output_dir.set(d)

    def _sbr_run(self):
        # Always re-parse right before running, so an edited paste that was
        # never re-clicked through "Parse mapping" doesn't silently run stale.
        self._sbr_parse_mapping()

        cache_path = self._sbr_cache_path.get().strip()
        input_dir  = self._sbr_input_dir.get().strip()
        output_dir = self._sbr_output_dir.get().strip()
        label      = self._sbr_request_label.get().strip() or 'SiteRequest'

        if not cache_path or not os.path.isfile(cache_path):
            messagebox.showerror('Error', 'SiteRef cache (.json) not found.'); return
        if not input_dir or not os.path.isdir(input_dir):
            messagebox.showerror('Error', 'Input folder not found.'); return
        if not output_dir:
            messagebox.showerror('Error', 'Output folder required.'); return
        if not self._sbr_mapping:
            if not messagebox.askyesno(
                'No manual mapping parsed',
                "No Site/MOEntity mapping was parsed from the paste box.\n\n"
                "Processing will still run normally (siteref lookup only) — "
                "any 4G XL row siteref can't resolve will be left blank, same "
                "as Tab 1. Continue without a manual mapping?"):
                return

        _log_clear(self._sbr_log)
        self._sbr_progress['value'] = 0
        self._sbr_status_lbl.config(text='Running...', fg=C['acc'])
        self._sbr_run_btn.config(state='disabled')

        threading.Thread(
            target=run_site_request_processing,
            args=(cache_path, input_dir, output_dir, self._sbr_msg_queue,
                 label, dict(self._sbr_mapping)),
            daemon=True).start()
        self.after(150, self._sbr_poll_queue)

    def _sbr_poll_queue(self):
        running = True
        try:
            while True:
                msg = self._sbr_msg_queue.get_nowait()
                mtype = msg.get('type', '')
                if mtype == 'log':
                    _log_append(self._sbr_log, msg.get('text', ''), msg.get('kind', 'info'))
                elif mtype == 'progress':
                    self._sbr_progress['value'] = msg.get('pct', 0)
                    lbl = msg.get('label', '')
                    if lbl:
                        self._sbr_status_lbl.config(text=lbl, fg=C['fg2'])
                elif mtype == 'done':
                    self._sbr_progress['value'] = 100
                    summary = msg.get('summary', [])
                    total_rows = sum(s.get('rows', 0) for s in summary)
                    self._sbr_status_lbl.config(
                        text=f"✓ Done — {total_rows:,} rows across {len(summary)} file(s)",
                        fg=C['grn'])
                    self._sbr_run_btn.config(state='normal')
                    running = False
                elif mtype == 'error':
                    self._sbr_progress['value'] = 0
                    self._sbr_status_lbl.config(text='✗ Error — see log', fg=C['red'])
                    _log_append(self._sbr_log, msg.get('text', 'Unknown error'), 'err')
                    self._sbr_run_btn.config(state='normal')
                    running = False
        except Exception:
            pass
        if running:
            self.after(150, self._sbr_poll_queue)

    def _open_logs(self):
        self._open_folder(LOGS_DIR)

    def _open_folder(self, d):
        if sys.platform == 'win32': os.startfile(d)
        elif sys.platform == 'darwin': os.system(f'open "{d}"')
        else: os.system(f'xdg-open "{d}"')

    def _open_file(self, fpath):
        if not os.path.isfile(fpath):
            messagebox.showwarning("File not found", f"{fpath}")
            return
        self._open_folder(os.path.dirname(fpath))

    # ── Validation ────────────────────────────────────────────────────────

    def _validate(self):
        errors = []
        cp = self._cache_path.get().strip()
        ip = self._input_dir.get().strip()
        op = self._output_dir.get().strip()
        if not cp:
            errors.append("• Siteref Cache not configured (Step 1)\n  → Click 'Setup from Excel'")
        elif not os.path.isfile(cp):
            errors.append(f"• Cache file not found:\n  {cp}")
        elif not cp.lower().endswith('.json'):
            errors.append("• Cache file must be .json format")
        if not ip:
            errors.append("• Input Folder not selected (Step 2)")
        elif not os.path.isdir(ip):
            errors.append(f"• Input folder not found:\n  {ip}")
        if not op:
            errors.append("• Output Folder not selected (Step 3)")
        # 5G validation — only if 5G CSV is set
        csv5 = self._5g_csv_path.get().strip()
        if csv5:
            if not os.path.isfile(csv5):
                errors.append(f"• 5G CSV file not found:\n  {csv5}")
            rj5 = self._5g_rinjani_path.get().strip()
            if not rj5:
                errors.append("• Rinjani Excel path is required when 5G CSV is set (Step ③½)")
            elif not os.path.isfile(rj5):
                errors.append(f"• Rinjani Excel not found:\n  {rj5}")
        return errors

    # ── Run ───────────────────────────────────────────────────────────────

    def _start_run(self):
        if self._is_running: return
        errors = self._validate()
        if errors:
            messagebox.showerror("Complete Configuration",
                "Some fields are not filled:\n\n" + "\n".join(errors))
            return
        self._is_running = True
        self._jobs_done  = 0
        self._total_jobs = 0
        self._t_start    = time.time()
        self._btn_run.config(text="⏳  Processing...", state='disabled')
        self._pbar_cur['value'] = 0
        self._pbar_overall['value'] = 0
        self._lbl_task.config(text="Starting...", fg=C['acc'])
        self._lbl_jobs.config(text="0 / 0 jobs")
        _log_clear(self._proc_log)
        _log_append(self._proc_log, "═" * 64, 'head')
        _log_append(self._proc_log,
            f"  Run: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}  |  "
            f"Output Split Mode: {self._date_mode.get()}", 'head')
        _log_append(self._proc_log, "═" * 64, 'head')

        # ── 2G/4G thread ──
        threading.Thread(
            target=run_processing,
            args=(self._cache_path.get().strip(),
                  self._input_dir.get().strip(),
                  self._output_dir.get().strip(),
                  self._msg_queue,
                  self._date_mode.get()),
            kwargs={'no_split': self.no_split_var.get(),
                    'siteref_mode': self._siteref_mode.get()},
            daemon=True).start()

        # ── 5G thread (only if configured) ──
        csv5  = self._5g_csv_path.get().strip()
        rj5   = self._5g_rinjani_path.get().strip()
        lv5   = self._5g_export_level.get()
        out5  = self._output_dir.get().strip()
        if csv5 and rj5 and os.path.isfile(csv5) and os.path.isfile(rj5):
            threading.Thread(
                target=run_5g_processing,
                args=(csv5, rj5, out5, lv5, self._msg_queue),
                daemon=True).start()

    # ── Queue polling ─────────────────────────────────────────────────────

    def _poll_queue(self):
        try:
            while True:
                msg = self._msg_queue.get_nowait()
                t = msg['type']

                # ── Processor messages ──
                if t == 'log':
                    _log_append(self._proc_log, msg['text'], msg.get('kind','info'))
                elif t == 'progress':
                    self._pbar_cur['value'] = msg['pct']
                    self._lbl_task.config(text=msg.get('label',''))
                    elapsed = time.time() - self._t_start
                    if msg['pct'] > 3:
                        rem = max(0, elapsed/(msg['pct']/100) - elapsed)
                        m, s = divmod(int(rem), 60)
                        self._lbl_eta.config(text=f"ETA {m}m {s:02d}s" if m else f"ETA {s}s")
                elif t == 'total_jobs':
                    self._total_jobs = msg['count']
                    self._pbar_overall.config(maximum=max(1, self._total_jobs))
                    self._lbl_jobs.config(text=f"0 / {self._total_jobs} jobs")
                elif t == 'job_done':
                    self._jobs_done += 1
                    self._pbar_overall['value'] = self._jobs_done
                    self._lbl_jobs.config(text=f"{self._jobs_done} / {self._total_jobs} jobs")
                elif t == 'done':
                    self._on_done(msg)
                elif t == 'error':
                    self._on_error(msg['text'])

                # ── Library messages ──
                elif t == 'lib_log':
                    _log_append(self._lib_log, msg['text'], msg.get('kind','info'))
                elif t == 'lib_prog':
                    self._lib_pbar['value'] = msg['pct']
                    self._lib_lbl.config(text=msg.get('label',''))
                elif t == 'lib_scan_done':
                    result = msg['result']
                    self._scan_result = result
                    nn = len(result.get('new', []))
                    nc = len(result.get('changed', []))
                    nu = len(result.get('unchanged', []))
                    nm = len(result.get('missing', []))
                    scan_txt = (
                        f"✓ Scan complete   "
                        f"New: {nn}   Changed: {nc}   "
                        f"Unchanged: {nu}   Missing/deleted: {nm}\n"
                    )
                    if nn + nc > 0:
                        scan_txt += f"→ Click 'Import New / Changed' to import {nn+nc} file(s)."
                        self._scan_result_lbl.config(text=scan_txt, fg=C['yel'])
                    else:
                        scan_txt += "→ All files are up to date. Nothing to import."
                        self._scan_result_lbl.config(text=scan_txt, fg=C['grn'])
                    self._lib_lbl.config(text=f"Scan done: {nn} new, {nc} changed, {nu} unchanged")
                elif t == 'lib_done':
                    nf = msg['total_files']
                    nr = msg['total_rows']
                    ns = msg.get('skipped', 0)
                    nfail = msg.get('failed', 0)
                    summary = f"✓ Import done: {nf} imported, {ns} skipped"
                    if nfail:
                        summary += f", {nfail} failed"
                    _log_append(self._lib_log, f"\n{summary}  ({nr:,} rows)", 'ok')
                    self._lib_lbl.config(text=f"Done: {nf} files, {nr:,} rows")
                    self._refresh_lib_stats()
                elif t == 'lib_error':
                    _log_append(self._lib_log, f"✗ Error: {msg['text']}", 'err')

                # ── RNO messages ──
                elif t == 'rno_log':
                    _log_append(self._rno_log, msg['text'], msg.get('kind','info'))
                elif t == 'rno_prog':
                    self._rno_pbar['value'] = msg['pct']
                    self._rno_status.config(text=msg.get('label',''))
                elif t == 'rno_done':
                    self._on_rno_done(msg)
                elif t == 'rno_error':
                    _log_append(self._rno_log, f"✗ Error:\n{msg['text']}", 'err')
                    self._rno_status.config(text="Error", fg=C['red'])
                    self._rno_pbar['value'] = 0

                # ── Backup message ──
                elif t == 'backup_done':
                    self._on_backup_done(msg['res'])

                # ── 5G messages ──
                elif t == '5g_done':
                    report = msg.get('report', {})
                    n_files = report.get('n_output_files', 0)
                    n_unmat = report.get('n_unmatched', 0)
                    lv      = report.get('export_level', '')
                    _log_append(self._proc_log,
                        f"\n✓ 5G Processing done: {n_files} file(s) exported  "
                        f"[{lv}]  |  Rinjani misses: {n_unmat:,} rows", 'ok')
                    self._lbl_task.config(text="✓  5G Done!", fg=C['grn'])
                    # Update completeness summary with 5G info
                    rep_data = getattr(self, '_last_rep_data', {}) or {}
                    rep_data['n_5g_files']     = n_files
                    rep_data['n_5g_unmatched'] = n_unmat
                    self._last_rep_data = rep_data
                    self._update_completeness_gui(rep_data)
                elif t == '5g_error':
                    _log_append(self._proc_log,
                        f"\n✗ 5G Processing error:\n{msg['text']}", 'err')

        except queue.Empty:
            pass
        self.after(80, self._poll_queue)

    def _on_done(self, msg):
        elapsed  = msg['elapsed']
        summary  = msg['summary']
        out_dir  = msg.get('out_dir', self._output_dir.get())
        rep_data = msg.get('report_data', {})
        m, s     = divmod(int(elapsed), 60)
        ok_count = sum(1 for r in summary if r['status'] == 'OK')
        fail_cnt = len(summary) - ok_count

        self._pbar_cur['value']     = 100
        self._pbar_overall['value'] = self._total_jobs
        self._lbl_task.config(text="✓  Done!", fg=C['grn'])
        self._lbl_eta.config(text=f"{m}m {s:02d}s")

        _log_append(self._proc_log, "\n" + "═" * 64, 'head')
        _log_append(self._proc_log, "  PROCESSING SUMMARY", 'head')
        _log_append(self._proc_log, "═" * 64, 'head')
        _log_append(self._proc_log, f"  {'Cluster':<30} {'Type':<5} {'Rows':>9}  {'Days':>4}  {'Status'}", 'info')
        _log_append(self._proc_log, f"  {'─'*28} {'─'*3} {'─'*9}  {'─'*4}  {'─'*6}", 'info')
        for r in summary:
            tag = 'ok' if r['status']=='OK' else ('warn' if r['status']=='SKIP' else 'err')
            days_str = str(r.get('days', '-')) if r['status'] == 'OK' else '-'
            _log_append(self._proc_log,
                f"  {r['cluster']:<30} {r['type']:<5} {r['rows']:>9,}  {days_str:>4}  {r['status']}", tag)

        _log_append(self._proc_log, f"\n  Output  : {out_dir}", 'info')
        _log_append(self._proc_log, f"  Split Mode : {self._date_mode.get()}", 'info')
        if msg.get('comp_path'):
            _log_append(self._proc_log, f"  Report  : {msg['comp_path']}", 'info')
        if msg.get('unmatch_path'):
            _log_append(self._proc_log, f"  Unmatched: {msg['unmatch_path']}", 'warn')
        _log_append(self._proc_log, f"  Success : {ok_count} / {len(summary)}" +
                     (f"  ← {fail_cnt} failed" if fail_cnt else ""), 'ok')
        _log_append(self._proc_log, f"  Time    : {m}m {s:02d}s", 'info')
        _log_append(self._proc_log, "═" * 64, 'head')

        # Update completeness summary GUI
        self._last_rep_data = rep_data
        self._update_completeness_gui(rep_data)

        self._is_running = False
        self._btn_run.config(text="▶  Run Processing", state='normal')
        if ok_count > 0:
            comp_msg = ""
            if msg.get('comp_path'):
                comp_msg = f"\n\nCompleteness report:\n{msg['comp_path']}"
            messagebox.showinfo("Processing Complete ✓",
                f"Successfully processed {ok_count} clusters!\n\n"
                f"Output: {out_dir}\nTime: {m}m {s:02d}s{comp_msg}")

    def _update_completeness_gui(self, rep_data):
        if not rep_data:
            return
        n2  = rep_data.get('n_2g_ok', 0)
        n4  = rep_data.get('n_4g_ok', 0)
        n5  = rep_data.get('n_5g_files', 0)
        nc  = rep_data.get('n_complete', 0)
        nm  = rep_data.get('n_missing_4g_sf', 0)
        n2m = rep_data.get('n_missing_2g', 0)
        nun = rep_data.get('n_unmatched', 0)
        n5u = rep_data.get('n_5g_unmatched', 0)

        summary_txt = (
            f"2G clusters: {n2}   |   4G clusters: {n4}   |   "
            f"5G output files: {n5}   |   Complete: {nc}   |   "
            f"Missing 4G SF: {nm}   |   Missing 2G: {n2m}   |   "
            f"Unmatched MOEntity: {nun} rows"
        )
        if n5u:
            summary_txt += f"   |   5G Rinjani misses: {n5u} rows"
        self._comp_summary_lbl.config(text=summary_txt, fg=C['fg2'])

        for row in self._comp_tree.get_children():
            self._comp_tree.delete(row)

        for cr in rep_data.get('cluster_rows', []):
            status = cr.get('status', '')
            has2   = '✅' if cr.get('has_2g_output') == 'Yes' else '—'
            has4   = '✅' if cr.get('has_4g_output') == 'Yes' else '—'
            has5   = '✅' if cr.get('has_5g_output') == 'Yes' else '—'
            tag    = 'ok' if status == 'COMPLETE' else ('err' if status in ('NO_VALID_ROWS',) else 'warn')
            self._comp_tree.insert('', 'end',
                values=(cr.get('cluster', ''), has2, has4, has5, status),
                tags=(tag,))

    def _on_error(self, text):
        self._is_running = False
        self._btn_run.config(text="▶  Run Processing", state='normal')
        self._lbl_task.config(text="✗  Error", fg=C['red'])
        _log_append(self._proc_log, "\n✗ ERROR:\n" + text, 'err')
        messagebox.showerror("Processing Error", text[:600])

    def _on_rno_done(self, msg):
        fp    = msg.get('filepath')
        files = msg.get('files') or ([fp] if fp else [])
        cnt   = msg.get('row_count', 0)
        wrn   = msg.get('warning', '')
        self._rno_pbar['value'] = 100
        if fp:
            n = len(files)
            self._rno_status.config(
                text=f"✓ Done — {cnt:,} rows, {n} file(s)", fg=C['grn'])
            # Clear old result widgets
            for w in self._rno_result_frame.winfo_children():
                w.destroy()
            rf = self._rno_result_frame
            if n == 1:
                tk.Label(rf, text=f"✓ {os.path.basename(fp)}",
                         bg=C['bg'], fg=C['grn'], font=FONT_UIB).pack(anchor='w')
                tk.Label(rf, text=f"   {cnt:,} rows  →  {fp}",
                         bg=C['bg'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w')
            else:
                tk.Label(rf, text=f"✓ {n} cluster files ({cnt:,} rows total)",
                         bg=C['bg'], fg=C['grn'], font=FONT_UIB).pack(anchor='w')
                for f in files[:8]:
                    tk.Label(rf, text=f"   • {os.path.basename(f)}",
                             bg=C['bg'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w')
                if n > 8:
                    tk.Label(rf, text=f"   … +{n-8} more",
                             bg=C['bg'], fg=C['fg3'], font=FONT_UIS).pack(anchor='w')
            br = tk.Frame(rf, bg=C['bg']); br.pack(anchor='w', pady=(6,0))
            Win11Button(br, accent=True, text="📂  Open File",
                        command=lambda p=fp: self._open_folder(os.path.dirname(p)) if os.path.isfile(p) else None).pack(side='left')
            Win11Button(br, text="📁  Open Exports Folder",
                        command=lambda: self._open_folder(EXPORTS_DIR)).pack(side='left', padx=(8,0))
            self._refresh_history()
        else:
            self._rno_status.config(text="⚠ No data exported", fg=C['yel'])
            if wrn:
                _log_append(self._rno_log, f"⚠ {wrn}", 'warn')


# ══════════════════════════════════════════════════════════════════════════════
#  ENTRY POINT
# ══════════════════════════════════════════════════════════════════════════════

def main():
    app = App()
    app.mainloop()


if __name__ == '__main__':
    main()