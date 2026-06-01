"""
Z-Finder - Windows NTFS
Ricerca veloce con supporto wildcard, multi-thread, dark mode

NOTA: Questo programma è progettato esclusivamente per Windows.
  - st_ctime viene usato come "data di creazione": su Windows corrisponde
    alla data di creazione del file; su Linux/Mac indica invece l'ultima
    modifica dei metadati e avrebbe significato diverso.
  - os.startfile() è una API Windows-only e non funziona su altri sistemi.
"""

import os
import string
import ctypes
import fnmatch
import threading
import tkinter as tk
from tkinter import ttk, filedialog
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from queue import Queue, Empty
import time


# ── Palette dark ─────────────────────────────────────────────────────────────
BG       = "#1e1e1e"
BG2      = "#252526"
BG3      = "#2d2d30"
ACCENT   = "#0078d4"
ACCENT2  = "#005a9e"
FG       = "#d4d4d4"
FG2      = "#a0a0a0"
FG_HEAD  = "#ffffff"
SEL_BG   = "#094771"
BORDER   = "#3c3c3c"
WARN     = "#dcdcaa"

MAX_WORKERS  = 16
MAX_RESULTS  = 50_000   # Limite massimo risultati mostrati nel Treeview
QUEUE_MAXSIZE = 5_000   # Back-pressure: il produttore si blocca se la coda è piena

# ── Estensioni per filtri tipo ────────────────────────────────────────────────
EXT_DOCUMENTI = {
    ".pdf", ".doc", ".docx", ".xls", ".xlsx", ".xlsm",
    ".ppt", ".pptx", ".odt", ".ods", ".odp",
    ".txt", ".rtf", ".csv", ".xml", ".json",
    ".dwg", ".dxf", ".dgn",
}
EXT_IMMAGINI = {
    ".jpg", ".jpeg", ".png", ".gif", ".bmp", ".tiff", ".tif",
    ".webp", ".svg", ".ico", ".raw", ".cr2", ".nef", ".arw",
    ".heic", ".heif", ".psd", ".ai",
}
EXT_VIDEO = {
    ".mp4", ".avi", ".mkv", ".mov", ".wmv", ".flv",
    ".webm", ".m4v", ".mpg", ".mpeg", ".ts", ".mts",
    ".m2ts", ".vob", ".3gp", ".ogv",
}
EXT_AUDIO = {
    ".mp3", ".wav", ".flac", ".aac", ".ogg", ".wma",
    ".m4a", ".opus", ".aiff", ".ape", ".alac",
}
EXT_EXE = {
    ".exe", ".dll", ".sys", ".bat", ".cmd", ".msi",
    ".com", ".scr", ".ps1",
}


def _file_icon(name: str, is_dir: bool) -> str:
    """Restituisce l'emoji icona per il file/cartella dato il nome."""
    if is_dir:
        return "📁"
    ext = os.path.splitext(name)[1].lower()
    if ext in EXT_IMMAGINI:  return "🖼️"
    if ext in EXT_VIDEO:     return "🎬"
    if ext in EXT_AUDIO:     return "🎵"
    if ext in EXT_EXE:       return "⚙️"
    return "📄"


# ── Scansione unità disponibili (locale + rete) ───────────────────────────────
def get_available_drives() -> list[tuple[str, str]]:
    """
    Enumera le unità tramite GetLogicalDrives(), recupera etichetta volume
    e, per le unità di rete, il percorso UNC tramite WNetGetConnectionW().
    Salta CD/DVD.
    """
    drives  = []
    k32     = ctypes.windll.kernel32
    bitmask = k32.GetLogicalDrives()

    DRIVE_REMOVABLE = 2
    DRIVE_FIXED     = 3
    DRIVE_REMOTE    = 4
    DRIVE_CDROM     = 5

    for i, letter in enumerate(string.ascii_uppercase):
        if not (bitmask >> i & 1):
            continue

        path  = f"{letter}:\\"
        dtype = k32.GetDriveTypeW(path)

        if dtype == DRIVE_CDROM:
            continue

        # Etichetta volume
        vol_buf = ctypes.create_unicode_buffer(261)
        k32.GetVolumeInformationW(path, vol_buf, 261, None, None, None, None, 0)
        vol_label = vol_buf.value

        if dtype == DRIVE_REMOTE:
            # Percorso UNC
            unc_buf  = ctypes.create_unicode_buffer(1024)
            unc_size = ctypes.c_ulong(1024)
            try:
                ret = ctypes.windll.mpr.WNetGetConnectionW(
                    f"{letter}:", unc_buf, ctypes.byref(unc_size)
                )
                unc = unc_buf.value if ret == 0 else ""
            except Exception:
                unc = ""

            if vol_label and unc:
                label = f"{letter}:\\ — {vol_label}  ({unc})"
            elif unc:
                label = f"{letter}:\\ — {unc}"
            elif vol_label:
                label = f"{letter}:\\ — {vol_label}  [rete]"
            else:
                label = f"{letter}:\\ — Unità di rete"

        elif dtype == DRIVE_FIXED:
            label = (f"{letter}:\\ — {vol_label}"
                     if vol_label else f"{letter}:\\ — Disco locale")

        elif dtype == DRIVE_REMOVABLE:
            label = (f"{letter}:\\ — {vol_label} (rimovibile)"
                     if vol_label else f"{letter}:\\ — Rimovibile")
        else:
            label = f"{letter}:\\"

        drives.append((path, label))

    return drives


# ════════════════════════════════════════════════════════════════════════════
class FileSearcher(tk.Tk):

    def __init__(self):
        super().__init__()
        self.title("Z-Finder")
        self.geometry("1150x700")
        self.minsize(1080, 520)
        self.configure(bg=BG)

        self._stop_event    = threading.Event()
        self._search_thread = None
        self._result_queue  = Queue(maxsize=QUEUE_MAXSIZE)
        self._found         = 0
        self._scanned       = 0
        self._errors        = 0
        self._row_idx       = 0
        self._custom_path   = ""
        self._poll_interval = 80   # ms, aggiustato dinamicamente dal backoff

        # Ordinamento colonne
        self._sort_col = None
        self._sort_rev = False

        # Unità disponibili (scansione live al lancio)
        self._drives = get_available_drives()

        self._poll_active = True   # diventa False quando la finestra viene chiusa
        self.protocol("WM_DELETE_WINDOW", self._on_closing)

        self._build_ui()
        self._poll_results()

    def _on_closing(self):
        """Chiusura pulita: ferma la ricerca e blocca il polling prima di distruggere."""
        self._poll_active = False
        self._stop_event.set()
        self.destroy()


    # ── Costruzione UI ───────────────────────────────────────────────────────
    def _build_ui(self):
        self._style_ttk()

        top = tk.Frame(self, bg=BG2, pady=10, padx=14)
        top.pack(fill=tk.X, side=tk.TOP)

        # ── Layout toolbar: colonna keyword espandibile, resto fisso ─────────────
        #
        #  col: 0          1          2      3       4(exp)  5       6         7       8
        #       Percorso:  [combobox] Sfoglia  Cerca:  [___]   Tipo:  [combobox]  [▶Cerca]
        #  row1:           ☑Sottoc.                            ☐Maiusc.

        # col 0 — label Percorso
        tk.Label(top, text="Percorso:", bg=BG2, fg=FG,
                 font=("Segoe UI", 10)).grid(row=0, column=0, sticky="w", padx=(0, 6))

        # col 1 — combobox percorso + checkbox sottocartelle
        labels = [lbl for _, lbl in self._drives]
        self._drive_cb = ttk.Combobox(top, width=22, state="normal",
                                       style="Dark.TCombobox", values=labels)
        if labels:
            self._drive_cb.current(0)
        self._drive_cb.grid(row=0, column=1, sticky="w", padx=(0, 6), ipady=2)
        self._drive_cb.bind("<<ComboboxSelected>>", self._on_drive_selected)

        self._recurse_var = tk.BooleanVar(value=True)
        tk.Checkbutton(top, text="Sottocartelle", variable=self._recurse_var,
                       bg=BG2, fg=FG2, selectcolor=BG3,
                       activebackground=BG2, activeforeground=FG,
                       font=("Segoe UI", 10)
                       ).grid(row=1, column=1, sticky="w", pady=(2, 0))

        # col 2 — pulsante Sfoglia
        tk.Button(top, text="📁 Sfoglia", command=self._browse_folder,
                  bg=BG3, fg=FG, relief="flat", font=("Segoe UI", 10),
                  padx=10, pady=4, cursor="hand2",
                  activebackground=BORDER, activeforeground=FG_HEAD,
                  highlightthickness=1, highlightbackground=BORDER
                  ).grid(row=0, column=2, padx=(0, 20))

        # col 3 — label Cerca
        tk.Label(top, text="Cerca:", bg=BG2, fg=FG,
                 font=("Segoe UI", 10)).grid(row=0, column=3, sticky="w", padx=(0, 6))

        # col 4 — entry keyword (espandibile)
        self._kw_var = tk.StringVar()
        kw_entry = tk.Entry(top, textvariable=self._kw_var,
                            bg=BG3, fg=FG, insertbackground=FG,
                            relief="flat", font=("Segoe UI", 10),
                            highlightthickness=1, highlightcolor=ACCENT,
                            highlightbackground=BORDER)
        kw_entry.grid(row=0, column=4, sticky="ew", padx=(0, 20), ipady=4)
        kw_entry.bind("<Return>", lambda e: self._toggle_search())
        kw_entry.focus_set()

        # col 5 — label Tipo
        tk.Label(top, text="Tipo:", bg=BG2, fg=FG,
                 font=("Segoe UI", 10)).grid(row=0, column=5, sticky="w", padx=(0, 6))

        # col 6 — combobox tipo + checkbox maiusc.
        self._type_var = tk.StringVar(value="Tutti")
        ttk.Combobox(top, textvariable=self._type_var, width=13,
                     state="readonly", style="Dark.TCombobox",
                     values=["Tutti", "Solo file", "Solo cartelle",
                             "Documenti", "Immagini", "Video"]
                     ).grid(row=0, column=6, sticky="w", padx=(0, 20), ipady=2)

        self._case_var = tk.BooleanVar(value=False)  # False = ignora maiusc./minusc. (default)
        tk.Checkbutton(top, text="Maiusc./minusc.", variable=self._case_var,
                       bg=BG2, fg=FG2, selectcolor=BG3,
                       activebackground=BG2, activeforeground=FG,
                       font=("Segoe UI", 10)
                       ).grid(row=1, column=6, sticky="w", pady=(2, 0))

        # col 7 — pulsante ▶ Cerca
        self._btn_var = tk.StringVar(value="▶  Cerca")
        self._btn = tk.Button(top, textvariable=self._btn_var,
                              command=self._toggle_search,
                              bg=ACCENT, fg=FG_HEAD, relief="flat",
                              font=("Segoe UI", 10, "bold"),
                              padx=22, pady=6, cursor="hand2",
                              activebackground=ACCENT2, activeforeground=FG_HEAD)
        self._btn.grid(row=0, column=7, rowspan=2, sticky="ns", padx=(0, 0))

        # Solo la colonna del campo Cerca si espande con la finestra
        top.columnconfigure(4, weight=1)

        self._path_label_var = tk.StringVar()

        self._refresh_path_label()

        # ── Pannello filtri avanzati (espandibile) ────────────────────────────
        self._adv_open = False

        # Contenitore unico: header + pannello espandibile + separatore
        adv_container = tk.Frame(self, bg=BG)
        adv_container.pack(fill=tk.X, padx=14, pady=(6, 0))

        adv_header = tk.Frame(adv_container, bg=BG)
        adv_header.pack(fill=tk.X)

        self._adv_arrow_var = tk.StringVar(value="▶  Filtri avanzati")
        tk.Button(adv_header, textvariable=self._adv_arrow_var,
                  command=self._toggle_advanced,
                  bg=BG, fg=FG2, relief="flat", font=("Segoe UI", 10),
                  padx=0, pady=2, cursor="hand2",
                  activebackground=BG, activeforeground=FG,
                  bd=0).pack(side=tk.LEFT)

        # Il pannello filtri è figlio del container, non di self
        self._adv_frame = tk.Frame(adv_container, bg=BG2, padx=14, pady=8)
        # non viene pack-ato finché non si espande

        # Il separatore è sempre l'ultimo elemento del container
        self._adv_separator = tk.Frame(adv_container, bg=BORDER, height=1)
        self._adv_separator.pack(fill=tk.X, pady=(4, 0))

        inner = tk.Frame(self._adv_frame, bg=BG2)
        inner.pack(fill=tk.X)

        # Tipo data
        tk.Label(inner, text="Tipo data:", bg=BG2, fg=FG,
                 font=("Segoe UI", 10)).grid(row=0, column=0, sticky="w", padx=(0, 6))
        self._date_type_var = tk.StringVar(value="Modifica")
        ttk.Combobox(inner, textvariable=self._date_type_var, width=12,
                     state="readonly", style="Dark.TCombobox",
                     values=["Modifica", "Creazione", "Accesso"]
                     ).grid(row=0, column=1, padx=(0, 18), ipady=2)

        # Modalità: esatta o periodo
        tk.Label(inner, text="Modalità:", bg=BG2, fg=FG,
                 font=("Segoe UI", 10)).grid(row=0, column=2, sticky="w", padx=(0, 6))
        self._date_mode_var = tk.StringVar(value="Data esatta")
        mode_cb = ttk.Combobox(inner, textvariable=self._date_mode_var, width=12,
                                state="readonly", style="Dark.TCombobox",
                                values=["Data esatta", "Periodo"])
        mode_cb.grid(row=0, column=3, padx=(0, 18), ipady=2)
        mode_cb.bind("<<ComboboxSelected>>", self._on_date_mode_changed)

        # Campo data 1 (sempre visibile)
        self._lbl_date1 = tk.Label(inner, text="Data:", bg=BG2, fg=FG2,
                                    font=("Segoe UI", 10))
        self._lbl_date1.grid(row=0, column=4, sticky="w", padx=(0, 4))
        self._date_from_var = tk.StringVar()
        self._entry_date1 = tk.Entry(inner, textvariable=self._date_from_var, width=12,
                                      bg=BG3, fg=FG, insertbackground=FG, relief="flat",
                                      font=("Segoe UI", 10), highlightthickness=1,
                                      highlightcolor=ACCENT, highlightbackground=BORDER)
        self._entry_date1.grid(row=0, column=5, padx=(0, 2), ipady=3)
        tk.Label(inner, text="gg/mm/aaaa", bg=BG2, fg=FG2,
                 font=("Segoe UI", 10)).grid(row=1, column=5, sticky="w")

        # Campo data 2 (solo in modalità Periodo)
        self._lbl_date2 = tk.Label(inner, text="A:", bg=BG2, fg=FG2,
                                    font=("Segoe UI", 10))
        self._date_to_var = tk.StringVar()
        self._entry_date2 = tk.Entry(inner, textvariable=self._date_to_var, width=12,
                                      bg=BG3, fg=FG, insertbackground=FG, relief="flat",
                                      font=("Segoe UI", 10), highlightthickness=1,
                                      highlightcolor=ACCENT, highlightbackground=BORDER)
        self._lbl_date2_hint = tk.Label(inner, text="gg/mm/aaaa", bg=BG2, fg=FG2,
                                         font=("Segoe UI", 10))
        # inizialmente nascosti
        self._date2_col = 6   # colonna base per i widget del secondo campo

        # Separatore verticale — ipadx per garantire larghezza visibile su tutti i sistemi
        tk.Frame(inner, bg=BORDER).grid(row=0, column=9, rowspan=2,
                                         sticky="ns", padx=(18, 18), ipadx=1)

        # Filtro dimensione
        tk.Label(inner, text="Dimensione:", bg=BG2, fg=FG,
                 font=("Segoe UI", 10)).grid(row=0, column=10, sticky="w", padx=(0, 6))

        self._size_op_var = tk.StringVar(value="≥")
        ttk.Combobox(inner, textvariable=self._size_op_var, width=4,
                     state="readonly", style="Dark.TCombobox",
                     values=["≥", "≤", "="]).grid(row=0, column=11, padx=(0, 6), ipady=2)

        self._size_val_var = tk.StringVar()
        tk.Entry(inner, textvariable=self._size_val_var, width=8,
                 bg=BG3, fg=FG, insertbackground=FG, relief="flat",
                 font=("Segoe UI", 10), highlightthickness=1,
                 highlightcolor=ACCENT, highlightbackground=BORDER
                 ).grid(row=0, column=12, padx=(0, 6), ipady=3)

        self._size_unit_var = tk.StringVar(value="MB")
        ttk.Combobox(inner, textvariable=self._size_unit_var, width=5,
                     state="readonly", style="Dark.TCombobox",
                     values=["B", "KB", "MB", "GB", "TB"]
                     ).grid(row=0, column=13, padx=(0, 18), ipady=2)

        # Reset globale (date + dimensione)
        tk.Button(inner, text="✕ Reset tutto", command=self._reset_filters,
                  bg=BG3, fg=FG2, relief="flat", font=("Segoe UI", 10),
                  padx=8, pady=2, cursor="hand2",
                  activebackground=BORDER, activeforeground=FG,
                  bd=0).grid(row=0, column=14, padx=(0, 0))

        # ── Treeview ─────────────────────────────────────────────────────────
        tree_frame = tk.Frame(self, bg=BG, padx=14, pady=8)
        tree_frame.pack(fill=tk.BOTH, expand=True)

        cols = ("icona", "nome", "percorso", "tipo", "dimensione", "modificato")
        self._tree = ttk.Treeview(tree_frame, columns=cols,
                                   show="headings", style="Dark.Treeview",
                                   selectmode="extended")

        col_defs = [
            ("icona",      "",              32,  "c"),
            ("nome",       "Nome",          220, "w"),
            ("percorso",   "Percorso",      390, "w"),
            ("tipo",       "Tipo",           90, "w"),
            ("dimensione", "Dimensione",     90, "e"),
            ("modificato", "Data modifica", 140, "w"),
        ]
        for cid, ctext, cwidth, anchor in col_defs:
            if cid == "icona":
                self._tree.heading(cid, text=ctext, anchor=anchor)
                self._tree.column(cid, width=cwidth, minwidth=32, stretch=False, anchor=anchor)
            else:
                self._tree.heading(cid, text=ctext, anchor=anchor,
                                   command=lambda c=cid: self._sort_by(c))
                self._tree.column(cid, width=cwidth, minwidth=60, anchor=anchor)

        vsb = ttk.Scrollbar(tree_frame, orient="vertical",
                             command=self._tree.yview,
                             style="Dark.Vertical.TScrollbar")
        hsb = ttk.Scrollbar(tree_frame, orient="horizontal",
                             command=self._tree.xview,
                             style="Dark.Horizontal.TScrollbar")
        self._tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self._tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        tree_frame.rowconfigure(0, weight=1)
        tree_frame.columnconfigure(0, weight=1)

        self._tree.tag_configure("odd",  background=BG3)
        self._tree.tag_configure("even", background=BG2)
        self._tree.tag_configure("dir",  foreground=WARN)
        self._tree.tag_configure("file", foreground=FG)

        self._tree.bind("<Double-1>", self._on_double_click)

        # Menu contestuale
        self._ctx_menu = tk.Menu(self, tearoff=0, bg=BG3, fg=FG,
                                  activebackground=ACCENT, activeforeground=FG_HEAD,
                                  bd=0, relief="flat")
        self._ctx_menu.add_command(label="📂  Apri",              command=self._ctx_open)
        self._ctx_menu.add_command(label="📁  Apri cartella",     command=self._ctx_open_folder)
        self._ctx_menu.add_separator()
        self._ctx_menu.add_command(label="📋  Copia percorso",    command=self._ctx_copy_path)
        self._tree.bind("<Button-3>", self._show_context_menu)

        # ── Status bar ───────────────────────────────────────────────────────
        sb = tk.Frame(self, bg=BG3, pady=4, padx=14)
        sb.pack(fill=tk.X, side=tk.BOTTOM)
        self._status_var = tk.StringVar(value="Pronto.")
        tk.Label(sb, textvariable=self._status_var, bg=BG3, fg=FG2,
                 font=("Segoe UI", 10), anchor="w").pack(side=tk.LEFT)
        self._progress = ttk.Progressbar(sb, mode="indeterminate", length=120,
                                          style="Dark.Horizontal.TProgressbar")
        self._progress.pack(side=tk.RIGHT, padx=(10, 0))
        tk.Label(sb, textvariable=self._path_label_var, bg=BG3, fg=ACCENT,
                 font=("Segoe UI", 10), anchor="e").pack(side=tk.RIGHT, padx=(0, 10))


    # ── Stile TTK ────────────────────────────────────────────────────────────
    def _style_ttk(self):
        s = ttk.Style(self)
        s.theme_use("clam")
        s.configure("Dark.Treeview",
                     background=BG2, foreground=FG, fieldbackground=BG2,
                     borderwidth=0, rowheight=26, font=("Segoe UI", 11))
        s.configure("Dark.Treeview.Heading",
                     background=BG3, foreground=FG_HEAD,
                     borderwidth=0, font=("Segoe UI", 11, "bold"), relief="flat")
        s.map("Dark.Treeview",
              background=[("selected", SEL_BG)],
              foreground=[("selected", FG_HEAD)])
        s.map("Dark.Treeview.Heading",
              background=[("active", ACCENT2)])
        s.configure("Dark.TCombobox",
                     fieldbackground=BG3, background=BG3, foreground=FG,
                     arrowcolor=FG, bordercolor=BORDER,
                     lightcolor=BG3, darkcolor=BG3, relief="flat")
        s.map("Dark.TCombobox",
              fieldbackground=[("readonly", BG3)],
              foreground=[("readonly", FG)])
        s.configure("Dark.Vertical.TScrollbar",
                     background=BG3, troughcolor=BG2,
                     bordercolor=BG2, arrowcolor=FG2)
        s.configure("Dark.Horizontal.TScrollbar",
                     background=BG3, troughcolor=BG2,
                     bordercolor=BG2, arrowcolor=FG2)
        s.configure("Dark.Horizontal.TProgressbar",
                     troughcolor=BG3, background=ACCENT, bordercolor=BG3)


    # ── Percorso di ricerca ──────────────────────────────────────────────────


    # ── Filtri avanzati ──────────────────────────────────────────────────────
    def _toggle_advanced(self):
        if self._adv_open:
            self._adv_frame.pack_forget()
            self._adv_arrow_var.set("▶  Filtri avanzati")
        else:
            # Inserisce il pannello tra l'header e il separatore
            self._adv_frame.pack(fill=tk.X, before=self._adv_separator)
            self._adv_arrow_var.set("▼  Filtri avanzati")
        self._adv_open = not self._adv_open

    def _on_date_mode_changed(self, event=None):
        """Mostra/nasconde il secondo datepicker in base alla modalità scelta."""
        if self._date_mode_var.get() == "Periodo":
            self._lbl_date1.config(text="Da:")
            self._lbl_date2.grid(row=0, column=6, sticky="w", padx=(14, 4))
            self._entry_date2.grid(row=0, column=7, padx=(0, 2), ipady=3)
            self._lbl_date2_hint.grid(row=1, column=7, sticky="w")
        else:
            self._lbl_date1.config(text="Data:")
            self._date_to_var.set("")
            self._lbl_date2.grid_remove()
            self._entry_date2.grid_remove()
            self._lbl_date2_hint.grid_remove()

    def _reset_dates(self):
        self._date_from_var.set("")
        self._date_to_var.set("")

    def _reset_filters(self):
        self._date_from_var.set("")
        self._date_to_var.set("")
        self._size_val_var.set("")
        self._size_op_var.set("≥")
        self._size_unit_var.set("MB")

    def _parse_date(self, s: str):
        s = s.strip()
        if not s:
            return None
        try:
            return datetime.strptime(s, "%d/%m/%Y")
        except ValueError:
            return None

    def _parse_size_bytes(self) -> int | None:
        """Converte valore+unità in byte. None se vuoto o non valido."""
        s = self._size_val_var.get().strip().replace(",", ".")
        if not s:
            return None
        try:
            val = float(s)
        except ValueError:
            return None
        unit = self._size_unit_var.get()
        mult = {"B": 1, "KB": 1024, "MB": 1024**2,
                "GB": 1024**3, "TB": 1024**4}.get(unit, 1)
        return int(val * mult)

    def _get_search_root(self) -> str:
        """Restituisce la cartella di ricerca:
        1. percorso scelto con Sfoglia (_custom_path)
        2. unità selezionata dal menu
        3. testo digitato/incollato manualmente nel combobox
        """
        if self._custom_path:
            return self._custom_path
        # Prova prima tramite indice (selezione dal menu)
        idx = self._drive_cb.current()
        if 0 <= idx < len(self._drives):
            return self._drives[idx][0]
        # Fallback: testo digitato manualmente
        typed = self._drive_cb.get().strip()
        return os.path.normpath(typed) if typed else ""

    def _refresh_path_label(self):
        root = self._get_search_root()
        self._path_label_var.set(f"📍 {root}" if root else "")

    def _on_drive_selected(self, event=None):
        """Reset cartella personalizzata quando l'utente sceglie un'unità."""
        selected = self._drive_cb.get()
        drive_labels = [lbl for _, lbl in self._drives]
        if selected in drive_labels:
            self._custom_path = ""
        else:
            # È un percorso personalizzato aggiunto via Sfoglia
            self._custom_path = selected
        self._refresh_path_label()

    def _browse_folder(self):
        """Dialogo per scegliere una sottocartella specifica."""
        start = self._get_search_root() or "C:\\"
        folder = filedialog.askdirectory(
            title="Scegli cartella di ricerca",
            initialdir=start,
            mustexist=True,
        )
        if folder:
            self._custom_path = os.path.normpath(folder)
            # Aggiorna la combobox con il percorso scelto
            current_values = list(self._drive_cb["values"])
            if self._custom_path not in current_values:
                current_values.append(self._custom_path)
                self._drive_cb["values"] = current_values
            self._drive_cb.set(self._custom_path)
            self._refresh_path_label()


    # ── Start / Stop ─────────────────────────────────────────────────────────
    def _toggle_search(self):
        if self._search_thread and self._search_thread.is_alive():
            self._stop_event.set()
            self._btn_var.set("▶  Cerca")
            self._progress.stop()
            return

        keyword = self._kw_var.get().strip()
        if not keyword:
            self._status_var.set("⚠  Inserisci un testo da cercare.")
            return

        root = self._get_search_root()
        if not root:
            self._status_var.set("⚠  Nessuna unità selezionata.")
            return
        if not os.path.exists(root):
            self._status_var.set(f"✖  Percorso non raggiungibile: {root}")
            return

        self._tree.delete(*self._tree.get_children())
        self._found   = 0
        self._scanned = 0
        self._errors  = 0
        self._row_idx = 0
        self._stop_event.clear()
        self._poll_interval = 80   # reset backoff ad ogni nuova ricerca
        self._btn_var.set("■  Stop")
        self._progress.start(12)
        self._status_var.set("Ricerca in corso…")

        # Reset frecce ordinamento
        for cid, ctext, *_ in [
            ("nome", "Nome"), ("percorso", "Percorso"), ("tipo", "Tipo"),
            ("dimensione", "Dimensione"), ("modificato", "Data modifica")
        ]:
            self._tree.heading(cid, text=ctext)
        self._sort_col = None
        self._sort_rev = False

        # Validazione date — feedback immediato se formato errato
        raw_from = self._date_from_var.get().strip()
        raw_to   = self._date_to_var.get().strip()
        date_from = self._parse_date(raw_from)
        date_to   = self._parse_date(raw_to)
        if raw_from and date_from is None:
            self._status_var.set("⚠  Data 'Da' non valida — usa il formato gg/mm/aaaa")
            return
        if raw_to and date_to is None:
            self._status_var.set("⚠  Data 'A' non valida — usa il formato gg/mm/aaaa")
            return
        if date_to:
            date_to = date_to.replace(hour=23, minute=59, second=59)
        # In modalità "Data esatta" date_to coincide con date_from (tutto il giorno)
        if date_from and self._date_mode_var.get() == "Data esatta":
            date_to = date_from.replace(hour=23, minute=59, second=59)
        date_type  = self._date_type_var.get()   # "Modifica" | "Creazione" | "Accesso"

        # Validazione dimensione — feedback immediato se valore non numerico
        raw_size   = self._size_val_var.get().strip()
        size_bytes = self._parse_size_bytes()
        if raw_size and size_bytes is None:
            self._status_var.set("⚠  Dimensione non valida — inserisci un numero (es. 10 oppure 1.5)")
            return
        size_op    = self._size_op_var.get()      # "≥" | "≤" | "="

        self._search_thread = threading.Thread(
            target=self._run_search,
            args=(root, keyword, self._type_var.get(), self._case_var.get(),
                  date_from, date_to, date_type, size_bytes, size_op,
                  self._recurse_var.get()),
            daemon=True,
        )
        self._search_thread.start()


    # ── Thread di ricerca ────────────────────────────────────────────────────
    def _run_search(self, root: str, keyword: str,
                     search_type: str, case_sens: bool,
                     date_from=None, date_to=None, date_type="Modifica",
                     size_bytes=None, size_op="≥", recurse=True):
        """
        Scansione parallela con ThreadPoolExecutor e os.scandir().
        Protezione loop su junction point / reparse point NTFS tramite
        tracciamento degli ID file (st_dev + st_ino).
        """
        pending      = Queue()
        pending.put(root)
        lock         = threading.Lock()
        active       = [0]
        visited_ids  = set()

        def _file_id(path: str):
            try:
                st = os.stat(path)
                return (st.st_dev, st.st_ino)
            except OSError:
                return None

        fid = _file_id(root)
        if fid:
            visited_ids.add(fid)

        # Mappa filtro tipo → set estensioni (None = nessun filtro ext)
        ext_filter = {
            "Documenti": EXT_DOCUMENTI,
            "Immagini":  EXT_IMMAGINI,
            "Video":     EXT_VIDEO,
        }.get(search_type)          # None per Tutti / Solo file / Solo cartelle

        # pat calcolato una volta sola — non dentro scan_dir che gira N volte in parallelo
        raw = keyword if case_sens else keyword.lower()

        # ── Suggerimenti ricerca ────────────────────────────────────────────
        # 1. Ricerca semplice: digita una parola (es. "relazione") e il
        #    programma trova tutti i file che la contengono nel nome.
        #    Equivale automaticamente a "*relazione*".
        #
        # 2. Wildcard * — sostituisce qualsiasi sequenza di caratteri:
        #    es. "report_202*"  trova  report_2023.xlsx, report_2024.pdf …
        #    es. "*.pdf"        trova tutti i file PDF nella cartella.
        #
        # 3. Wildcard ? — sostituisce esattamente un carattere:
        #    es. "dis?gno*"  trova  disegno.dwg, disugno_v2.pdf …
        # ───────────────────────────────────────────────────────────────────
        # Aggiunge *...* automaticamente se il pattern non inizia/finisce già con *
        # Così "micr?soft" trova "Microsoft Excel.lnk" e non solo "micr?soft" esatto
        has_start = raw.startswith("*")
        has_end   = raw.endswith("*")
        if not has_start and not has_end:
            pat = f"*{raw}*"
        elif not has_start:
            pat = f"*{raw}"
        elif not has_end:
            pat = f"{raw}*"
        else:
            pat = raw

        def scan_dir(dirpath: str):
            if self._stop_event.is_set():
                active[0] -= 1   # fuori dal lock: operazione atomica nel GIL, evita deadlock
                return
            try:
                it = os.scandir(dirpath)
            except (PermissionError, OSError):
                with lock:
                    self._errors += 1
                active[0] -= 1   # fuori dal lock: evita deadlock con submit_pending
                return

            with lock:
                self._scanned += 1

            new_dirs = []

            with it:
                entries = list(it)   # materializza subito: chiude il descrittore e libera il lock sul filesystem

            for entry in entries:
                if self._stop_event.is_set():
                    break
                try:
                    is_dir = entry.is_dir(follow_symlinks=False)
                    name   = entry.name

                    # Protezione junction point NTFS
                    if is_dir:
                        if recurse:
                            fid = _file_id(entry.path)
                            if fid:
                                with lock:
                                    if fid in visited_ids:
                                        continue
                                    visited_ids.add(fid)
                            new_dirs.append(entry.path)

                    # Match wildcard
                    target = name if case_sens else name.lower()
                    match  = fnmatch.fnmatchcase(target, pat)  # fnmatchcase: case gestito da noi via target/pat

                    if match:
                        if search_type == "Solo file" and is_dir:
                            match = False
                        elif search_type == "Solo cartelle" and not is_dir:
                            match = False
                        elif ext_filter is not None:
                            # Documenti / Immagini / Video: solo file con ext giusta
                            if is_dir:
                                match = False
                            else:
                                ext = os.path.splitext(name)[1].lower()
                                match = ext in ext_filter

                    if match:
                        st   = None
                        size = 0
                        mtime = "—"
                        try:
                            st    = entry.stat(follow_symlinks=False)
                            size  = st.st_size
                            mtime = datetime.fromtimestamp(st.st_mtime).strftime(
                                "%d/%m/%Y  %H:%M")
                        except OSError:
                            with lock:
                                self._errors += 1

                        # Filtro data — riusa st già letto, evita seconda syscall
                        if date_from or date_to:
                            if st is None:
                                continue   # stat fallita, non possiamo filtrare
                            try:
                                if date_type == "Creazione":
                                    ts = st.st_ctime
                                elif date_type == "Accesso":
                                    ts = st.st_atime
                                else:
                                    ts = st.st_mtime
                                file_dt = datetime.fromtimestamp(ts)
                                if date_from and file_dt < date_from:
                                    continue
                                if date_to and file_dt > date_to:
                                    continue
                            except (OSError, ValueError):
                                with lock:
                                    self._errors += 1
                                continue

                        # Filtro dimensione (solo file)
                        if size_bytes is not None and not is_dir:
                            if size_op == "≥" and size < size_bytes:
                                continue
                            elif size_op == "≤" and size > size_bytes:
                                continue
                            elif size_op == "=" and size != size_bytes:
                                continue

                        self._result_queue.put({
                            "name":   name,
                            "path":   entry.path,
                            "is_dir": is_dir,
                            "size":   size,
                            "mtime":  mtime,
                        })
                        with lock:
                            self._found += 1   # lock garantisce visibilità cross-thread

                except OSError:
                    with lock:
                        self._errors += 1

            with lock:
                for sd in new_dirs:
                    pending.put(sd)
            active[0] -= 1   # fuori dal lock: evita deadlock con submit_pending

        def submit_pending(executor):
            while not pending.empty() and not self._stop_event.is_set():
                try:
                    d = pending.get_nowait()
                except Empty:
                    break
                with lock:
                    active[0] += 1
                executor.submit(scan_dir, d)

        with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
            submit_pending(executor)
            while True:
                with lock:
                    rem = active[0]
                if rem == 0 and pending.empty():
                    break
                if self._stop_event.is_set():
                    break
                submit_pending(executor)
                time.sleep(0.03)

        self._result_queue.put(None)   # sentinella fine


    # ── Polling coda risultati (UI thread) ───────────────────────────────────
    #
    # Backoff progressivo: l'intervallo di polling si adatta dinamicamente
    # alla velocità di produzione dei risultati.
    #
    #   Coda vuota  → pochi risultati in arrivo → intervallo aumenta (fino a 300ms)
    #                 evita di consumare CPU inutilmente mentre si aspetta
    #
    #   Coda piena  → risultati in arrivo velocemente → intervallo diminuisce (fino a 30ms)
    #                 svuota la coda più spesso per liberare memoria e aggiornare la UI
    #
    #   Dimensione batch: proporzionale al riempimento della coda (50–400 elementi)
    #                 più la coda è piena, più elementi vengono inseriti in un colpo solo
    #
    POLL_MIN_MS   =  30    # intervallo minimo (coda satura)
    POLL_MAX_MS   = 300    # intervallo massimo (coda vuota, ricerca lenta o finita)
    POLL_IDLE_MS  =  80    # intervallo a riposo (nessuna ricerca attiva)
    BATCH_MIN     =  50    # elementi per ciclo quando la coda è quasi vuota
    BATCH_MAX     = 400    # elementi per ciclo quando la coda è quasi piena

    def _poll_results(self):
        if not self._poll_active:
            return   # finestra chiusa: nessun altro scheduling

        q        = self._result_queue
        q_size   = q.qsize()
        capacity = QUEUE_MAXSIZE

        # Dimensione batch proporzionale al riempimento della coda
        fill_ratio  = q_size / capacity if capacity > 0 else 0
        batch_limit = int(self.BATCH_MIN + (self.BATCH_MAX - self.BATCH_MIN) * fill_ratio)

        batch    = 0
        got_item = False

        while batch < batch_limit:
            try:
                item = q.get_nowait()
            except Empty:
                break

            got_item = True

            if item is None:
                # Sentinella fine ricerca: svuota prima tutti gli elementi rimasti
                remaining = []
                while True:
                    try:
                        leftover = q.get_nowait()
                        if leftover is not None:
                            remaining.append(leftover)
                    except Empty:
                        break
                for leftover in remaining:
                    q.put(leftover)   # rimette in coda per il prossimo ciclo
                # Ora la coda è svuotata dei reali risultati rimasti — li processiamo
                # nel prossimo giro se presenti, altrimenti chiudiamo
                if remaining:
                    q.put(None)   # rimette la sentinella in fondo
                    self._poll_interval = self.POLL_MIN_MS
                    self.after(self._poll_interval, self._poll_results)
                    return
                self._progress.stop()
                self._btn_var.set("▶  Cerca")
                stopped = self._stop_event.is_set()
                self._status_var.set(
                    f"{'Interrotta. ' if stopped else ''}"
                    f"Trovati {self._found} risultati  |  "
                    f"Cartelle scansionate: {self._scanned}  |  "
                    f"Errori accesso: {self._errors}")
                self._poll_interval = self.POLL_IDLE_MS
                self.after(self._poll_interval, self._poll_results)
                return

            is_dir   = item["is_dir"]
            tipo     = "Cartella" if is_dir else self._ext_label(item["name"])
            size_str = "—" if is_dir else self._fmt_size(item["size"])
            tag_type = "dir" if is_dir else "file"

            self._row_idx += 1
            row_tag = "odd" if self._row_idx % 2 else "even"

            # iid = percorso completo; gestisce rarissimi duplicati
            iid = item["path"]
            if self._tree.exists(iid):
                iid = f"{item['path']}::{self._row_idx}"

            # Cap risultati: oltre MAX_RESULTS interrompe e avvisa
            if self._row_idx > MAX_RESULTS:
                self._stop_event.set()
                self._progress.stop()
                self._btn_var.set("▶  Cerca")
                self._status_var.set(
                    f"⚠  Limite di {MAX_RESULTS:,} risultati raggiunto — "
                    f"affina la ricerca per ridurre i risultati.")
                self._poll_interval = self.POLL_IDLE_MS
                self.after(self._poll_interval, self._poll_results)
                return

            self._tree.insert("", "end",
                               values=(_file_icon(item["name"], is_dir),
                                       item["name"],
                                       os.path.dirname(item["path"]),
                                       tipo, size_str, item["mtime"]),
                               tags=(tag_type, row_tag),
                               iid=iid)
            batch += 1

        # Aggiorna status se la ricerca è ancora in corso
        if self._search_thread and self._search_thread.is_alive():
            self._status_var.set(
                f"Ricerca in corso…  trovati {self._found}  |  "
                f"cartelle: {self._scanned}  |  errori: {self._errors}")

        # Calcola prossimo intervallo con backoff adattivo
        if not got_item:
            # Coda vuota: rallenta gradualmente
            self._poll_interval = min(self._poll_interval + 20, self.POLL_MAX_MS)
        else:
            # Elementi ricevuti: accelera in proporzione al riempimento
            self._poll_interval = max(
                int(self.POLL_MIN_MS + (self.POLL_IDLE_MS - self.POLL_MIN_MS) * (1 - fill_ratio)),
                self.POLL_MIN_MS)

        self.after(self._poll_interval, self._poll_results)


    # ── Ordinamento colonne ──────────────────────────────────────────────────
    def _sort_by(self, col: str):
        items = [(self._tree.set(iid, col), iid)
                 for iid in self._tree.get_children("")]

        reverse = (self._sort_col == col) and not self._sort_rev
        self._sort_col = col
        self._sort_rev = reverse

        if col == "dimensione":
            def _key(val):
                v = val[0].strip()
                if v == "—" or not v:
                    return -1.0
                try:
                    num, unit = v.split()
                    return float(num) * {"B": 1, "KB": 1024,
                                         "MB": 1024**2, "GB": 1024**3}.get(unit, 1)
                except Exception:
                    return 0.0
            items.sort(key=_key, reverse=reverse)
        else:
            items.sort(key=lambda x: x[0].lower(), reverse=reverse)

        for idx, (_, iid) in enumerate(items):
            self._tree.move(iid, "", idx)
            tag_type = "dir" if "dir" in self._tree.item(iid, "tags") else "file"
            row_tag  = "odd" if idx % 2 else "even"
            self._tree.item(iid, tags=(tag_type, row_tag))

        # Aggiorna frecce intestazione
        labels = {"nome": "Nome", "percorso": "Percorso", "tipo": "Tipo",
                  "dimensione": "Dimensione", "modificato": "Data modifica"}
        # "icona" non ha comando di sort, non va aggiornata
        for cid, lbl in labels.items():
            arrow = (" ▲" if not reverse else " ▼") if cid == col else ""
            self._tree.heading(cid, text=lbl + arrow)


    # ── Helpers ──────────────────────────────────────────────────────────────
    @staticmethod
    def _fmt_size(b: int) -> str:
        if b < 1024:      return f"{b} B"
        if b < 1024**2:   return f"{b / 1024:.1f} KB"
        if b < 1024**3:   return f"{b / 1024**2:.1f} MB"
        if b < 1024**4:   return f"{b / 1024**3:.2f} GB"
        return                   f"{b / 1024**4:.2f} TB"

    @staticmethod
    def _ext_label(name: str) -> str:
        ext = os.path.splitext(name)[1]
        return ext.upper().lstrip(".") + " file" if ext else "File"


    # ── Azioni sui risultati ─────────────────────────────────────────────────
    def _selected_path(self) -> str | None:
        sel = self._tree.selection()
        if not sel:
            return None
        iid  = sel[0]
        nome = self._tree.set(iid, "nome")
        perc = self._tree.set(iid, "percorso")
        return os.path.join(perc, nome)

    def _on_double_click(self, _event):
        path = self._selected_path()
        if path and os.path.exists(path):
            os.startfile(path)

    def _show_context_menu(self, event):
        iid = self._tree.identify_row(event.y)
        if iid:
            self._tree.selection_set(iid)
            self._ctx_menu.tk_popup(event.x_root, event.y_root)

    def _ctx_open(self):
        path = self._selected_path()
        if path and os.path.exists(path):
            os.startfile(path)

    def _ctx_open_folder(self):
        path = self._selected_path()
        if path:
            folder = path if os.path.isdir(path) else os.path.dirname(path)
            os.startfile(folder)

    def _ctx_copy_path(self):
        path = self._selected_path()
        if path:
            self.clipboard_clear()
            self.clipboard_append(path)
            self._status_var.set(f"Percorso copiato: {path}")


# ════════════════════════════════════════════════════════════════════════════
if __name__ == "__main__":
    app = FileSearcher()
    app.mainloop()
