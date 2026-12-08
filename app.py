"""Aplikasi desktop Perkiraan Gaji Tahun Berikutnya (data SIMDA/Taspen)."""
import dataclasses
import json
import os
import sys
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import engine as E
import datetime
import excel_io
import import_dump
import laporan
import slim
import lisensi
import tempfile

APP_DIR = os.path.dirname(sys.executable if getattr(sys, "frozen", False) else os.path.abspath(__file__))
DB_PATH = os.path.join(APP_DIR, "gaji.db")      # database ringkas (dipakai aplikasi)
FULL_DB = os.path.join(APP_DIR, "data.db")      # hasil impor penuh (opsional, hanya sumber)
SETTINGS_PATH = os.path.join(APP_DIR, "pengaturan.json")
CHANGES_PATH = os.path.join(APP_DIR, "perubahan.json")
LIC_PATH = os.path.join(APP_DIR, "lisensi.key")
BRAND_PATH = os.path.join(APP_DIR, "tampilan.json")
BRAND_LOGO = os.path.join(APP_DIR, "logo_kustom.png")
DEFAULT_BRAND = {
    "nama": "SI Gapok",
    "panjang": "(Aplikasi Perkiraan Perhitungan Gaji Tahun Yang Akan Datang)",
    "footer": "Kabupaten Blitar - Badan Pengelolaan Keuangan dan Aset Daerah",
}


def res_path(name):
    base = getattr(sys, "_MEIPASS", None) or os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, name)


def rp(v):
    return "{:,}".format(int(v)).replace(",", ".")


def num(s):
    try:
        return float(str(s).replace(".", "").replace(",", "."))
    except ValueError:
        return None


# kolom ringkasan: (judul, fungsi(a) dengan a = list jumlah per kolom E.COLS + [jumlah pegawai])
def _c(a, *names):
    return sum(a[E.CI[n]] for n in names)


SUM_COLS = [
    ("Gaji Pokok", lambda a: _c(a, "GAPOK")),
    ("Tunj. Keluarga", lambda a: _c(a, "TJISTRI", "TJANAK")),
    ("Tunj. Jabatan", lambda a: _c(a, "TJJABATAN")),
    ("Tunj. Fungsional", lambda a: _c(a, "TJFUNGSI")),
    ("Tunj. Fungsional Umum", lambda a: _c(a, "TJUMUM")),
    ("Tunj. Beras", lambda a: _c(a, "TJBERAS")),
    ("Tunj. PPh/Khusus", lambda a: _c(a, "TJPAJAK", "TJKHUSUS")),
    ("Pembulatan", lambda a: _c(a, "TBULAT")),
    ("Iuran JKN", lambda a: _c(a, "TJASKES")),
    ("Iuran JKK", lambda a: _c(a, "TJKK")),
    ("Iuran JKM", lambda a: _c(a, "TJKM")),
    ("Gaji DPRD", lambda a: _c(a, "LAIN")),
    ("TOTAL", lambda a: _c(a, "TOTAL")),
    ("(memo) THR", lambda a: _c(a, "THR")),
    ("(memo) Gaji ke-13", lambda a: _c(a, "GAJI13")),
]


def tahun_otomatis():
    """Tahun anggaran = tahun berjalan + 1 (2026 -> 2027, 2027 -> 2028, dst.)."""
    return datetime.date.today().year + 1


class SortTree(ttk.Frame):
    def __init__(self, master, columns, widths=None, anchors=None, height=18):
        super().__init__(master)
        self.columns = columns
        self.tree = ttk.Treeview(self, columns=columns, show="headings", height=height)
        vs = ttk.Scrollbar(self, orient="vertical", command=self.tree.yview)
        hs = ttk.Scrollbar(self, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vs.grid(row=0, column=1, sticky="ns")
        hs.grid(row=1, column=0, sticky="ew")
        self.rowconfigure(0, weight=1)
        self.columnconfigure(0, weight=1)
        self._rev = {}
        for i, c in enumerate(columns):
            self.tree.heading(c, text=c, command=lambda c=c: self.sort(c))
            w = (widths or {}).get(c, 110)
            self.tree.column(c, width=w, minwidth=50, anchor="w" if i == 0 or (anchors or {}).get(c) == "w" else "e")
        self.tree.tag_configure("total", background="#dcebe1", font=("Segoe UI Semibold", 10))
        self.tree.tag_configure("odd", background="#f5faf6")

    def clear(self):
        self.tree.delete(*self.tree.get_children())

    def add(self, values, tag=""):
        n = len(self.tree.get_children())
        self.tree.insert("", "end", values=values, tags=(tag or ("odd" if n % 2 else ""),))

    def sort(self, col):
        rev = self._rev.get(col, False)
        items = [(self.tree.set(k, col), k) for k in self.tree.get_children("") if "total" not in self.tree.item(k, "tags")]
        tot = [k for k in self.tree.get_children("") if "total" in self.tree.item(k, "tags")]
        items.sort(key=lambda t: (num(t[0]) is None, num(t[0]) if num(t[0]) is not None else t[0]), reverse=rev)
        for i, (_, k) in enumerate(items):
            self.tree.move(k, "", i)
        for k in tot:
            self.tree.move(k, "", "end")
        self._rev[col] = not rev


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.lic_ok, self.lic_info, self.lic_msg = False, {}, ""
        self._check_lic()
        self.brand = self._load_brand()
        self._set_title()
        self.geometry("1280x760")
        self.minsize(1000, 640)
        self.D = None
        self.D0 = None
        self.D_eff = None
        self.excel_paths = []
        self.results = {}
        self.override = {}
        self.item_naik = {}
        self.item_override = {}
        self.changes = self._load_json(CHANGES_PATH, [])
        self.warns = []
        self.res = None
        self.notes = None
        self.P = None
        self._build()
        self.restore_settings()
        self.after(100, self.load_data)

    @staticmethod
    def _load_json(path, default):
        try:
            with open(path, encoding="utf-8") as f:
                return json.load(f)
        except (OSError, ValueError):
            return default

    @staticmethod
    def _save_json(path, obj):
        try:
            with open(path, "w", encoding="utf-8") as f:
                json.dump(obj, f, ensure_ascii=False, indent=1)
        except OSError:
            pass

    def save_settings(self):
        d = {k: (v.get() if hasattr(v, "get") else v) for k, v in self.v.items()}
        d["override"] = {str(y): list(r) for y, r in self.override.items()}
        d["item_naik"] = dict(self.item_naik)
        d["item_override"] = {str(y): dict(r) for y, r in self.item_override.items()}
        d.pop("tahun", None)
        d.pop("tahun_akhir", None)
        d["source"] = self.D.source if self.D else "db"
        d["excel_paths"] = list(self.excel_paths)
        self._save_json(SETTINGS_PATH, d)

    def restore_settings(self):
        d = self._load_json(SETTINGS_PATH, {})
        for k, v in d.items():
            if k in self.v and k not in ("tahun", "tahun_akhir"):
                try:
                    self.v[k].set(v)
                except tk.TclError:
                    pass
        self.override = {int(y): tuple(r) for y, r in d.get("override", {}).items()}
        self.item_naik = {k: float(v) for k, v in d.get("item_naik", {}).items()}
        self.item_override = {int(y): {k: float(v) for k, v in r.items()} for y, r in d.get("item_override", {}).items()}
        paths = d.get("excel_paths") or ([d["excel_path"]] if d.get("excel_path") else [])
        self._want_excel = paths if d.get("source") in ("excel", "simda") and paths else None

    def _style(self):
        import tkinter.font as tkfont
        BG, NAVY, BLUE, LINE = "#f4f8f5", "#1e4d3b", "#2d8659", "#cddbd2"
        self.configure(bg=BG)
        self.option_add("*Toplevel.background", BG)
        self.option_add("*Listbox.font", ("Segoe UI", 10))
        for nm in ("TkDefaultFont", "TkTextFont", "TkMenuFont", "TkHeadingFont"):
            try:
                tkfont.nametofont(nm).configure(family="Segoe UI", size=10)
            except tk.TclError:
                pass
        st = ttk.Style(self)
        st.theme_use("clam")
        st.configure(".", background=BG, foreground=NAVY, font=("Segoe UI", 10), bordercolor=LINE, lightcolor=BG, darkcolor=BG,
                     troughcolor="#e4eee7", focuscolor=BG)
        st.configure("TFrame", background=BG)
        st.configure("TLabel", background=BG, foreground=NAVY)
        st.configure("TCheckbutton", background=BG, foreground=NAVY)
        st.map("TCheckbutton", background=[("active", BG)], indicatorcolor=[("selected", "#d5eadc"), ("!selected", "white")])
        st.configure("TLabelframe", background=BG, bordercolor=LINE, relief="solid", borderwidth=1)
        st.configure("TLabelframe.Label", background=BG, foreground=BLUE, font=("Segoe UI Semibold", 10))
        st.configure("TEntry", fieldbackground="white", bordercolor=LINE, lightcolor=LINE, darkcolor=LINE, padding=4)
        st.map("TEntry", bordercolor=[("focus", BLUE)], lightcolor=[("focus", BLUE)], darkcolor=[("focus", BLUE)])
        st.configure("TCombobox", fieldbackground="white", background="white", bordercolor=LINE, lightcolor=LINE, darkcolor=LINE,
                     arrowcolor=NAVY, padding=3)
        st.map("TCombobox", fieldbackground=[("readonly", "white")], bordercolor=[("focus", BLUE)])
        # tombol
        st.configure("TButton", background="white", foreground=NAVY, bordercolor=LINE, lightcolor="white", darkcolor="white",
                     padding=(12, 6), relief="flat", focusthickness=0)
        st.map("TButton", background=[("active", "#e5f2ea"), ("disabled", "#eff4f0")], bordercolor=[("active", BLUE)],
               foreground=[("disabled", "#8fa396")])
        st.configure("Accent.TButton", background=BLUE, foreground="white", bordercolor=BLUE, lightcolor=BLUE, darkcolor=BLUE,
                     font=("Segoe UI Semibold", 10), padding=(12, 8))
        st.map("Accent.TButton", background=[("active", "#236b47"), ("disabled", "#9fcfb4")], foreground=[("disabled", "white")])
        st.configure("Top.TButton", background="#2d6a4f", foreground="white", bordercolor="#40916c", lightcolor="#2d6a4f",
                     darkcolor="#2d6a4f", padding=(10, 5))
        st.map("Top.TButton", background=[("active", "#3b8061")], bordercolor=[("active", "#86d0a4")])
        # tab
        st.configure("TNotebook", background=BG, borderwidth=0, tabmargins=(0, 4, 0, 0))
        st.configure("TNotebook.Tab", background="#dde9e1", foreground=NAVY, padding=(16, 8), borderwidth=0,
                     font=("Segoe UI Semibold", 10))
        st.map("TNotebook.Tab", background=[("selected", "white"), ("active", "#ebf4ee")],
               foreground=[("selected", BLUE)])
        # tabel
        st.configure("Treeview", background="white", fieldbackground="white", foreground=NAVY, rowheight=27, borderwidth=0,
                     font=("Segoe UI", 10))
        st.map("Treeview", background=[("selected", "#cfe8d8")], foreground=[("selected", NAVY)])
        st.configure("Treeview.Heading", background="#2d6a4f", foreground="white", relief="flat", padding=(6, 8),
                     font=("Segoe UI Semibold", 10), borderwidth=0)
        st.map("Treeview.Heading", background=[("active", "#3b8061")])
        for o in ("Vertical", "Horizontal"):
            st.configure(o + ".TScrollbar", background="#bdd0c3", troughcolor="#e9f1ec", bordercolor="#e9f1ec",
                         arrowcolor=NAVY, relief="flat", gripcount=0)
            st.map(o + ".TScrollbar", background=[("active", "#92b8a0")])
        st.configure("Status.TLabel", background="#e4eee7", foreground=NAVY, padding=(12, 5))

    # ---------- UI ----------
    def _build(self):
        self._style()
        self.ws = ws = ttk.Frame(self)
        topbar = tk.Frame(ws, bg="#1e4d3b")
        topbar.pack(fill="x")
        top = tk.Frame(topbar, bg="#1e4d3b", padx=12, pady=9)
        top.pack(fill="x")
        ttk.Button(top, text="<  Dashboard", style="Top.TButton", command=self.show_dash).pack(side="left", padx=(0, 14))
        self._logo_top = self._logo_img(34)
        self._top_logo = tk.Label(top, image=self._logo_top, bg="#1e4d3b")
        self._top_logo.pack(side="left", padx=(0, 8))
        self._top_name = tk.Label(top, text=self.brand["nama"], font=("Segoe UI Semibold", 15), fg="white", bg="#1e4d3b")
        self._top_name.pack(side="left", padx=(0, 14))
        self.lbl_db = tk.Label(topbar, text="Database: -", font=("Segoe UI", 9), fg="#c3dccb", bg="#1e4d3b", anchor="w", padx=14)
        self.lbl_db.pack(fill="x", pady=(0, 8))
        for txt_, cmd_ in (("Impor dari file .sql...", self.import_sql), ("Muat ulang data", self.reload),
                           ("Pakai data database", self.use_db), ("Impor Data Pegawai...", self.import_excel),
                           ("Download Data / Template", self.download_dialog),
                           ("Pengaturan", self.settings_dialog)):
            ttk.Button(top, text=txt_, style="Top.TButton", command=cmd_).pack(side="right", padx=3)

        pf = ttk.LabelFrame(ws, text=" Asumsi perhitungan ", padding=(12, 8))
        pf.pack(fill="x", padx=14, pady=(12, 0))
        self.v = {
            "tahun": tk.StringVar(value=str(tahun_otomatis())),
            "tahun_akhir": tk.StringVar(value=str(tahun_otomatis())),
            "naik_pns": tk.StringVar(value="0"),
            "naik_pppk": tk.StringVar(value="0"),
            "naik_tunj": tk.StringVar(value="0"),
            "naik_dprd": tk.StringVar(value="0"),
            "bulan_naik": tk.StringVar(value="Jan"),
            "bulan_thr": tk.StringVar(value="Mar"),
            "bulan_g13": tk.StringVar(value="Jun"),
            "cpns_bulan": tk.StringVar(value="12"),
            "thr_on": tk.BooleanVar(value=True),
            "g13_on": tk.BooleanVar(value=True),
            "pppk_kgb": tk.BooleanVar(value=False),
            "pensiun_on": tk.BooleanVar(value=True),
        }

        def ent(r, c, label, key, w=7):
            ttk.Label(pf, text=label).grid(row=r, column=c * 2, sticky="e", padx=(8, 3), pady=2)
            ttk.Entry(pf, textvariable=self.v[key], width=w).grid(row=r, column=c * 2 + 1, sticky="w")

        def cmb(r, c, label, key):
            ttk.Label(pf, text=label).grid(row=r, column=c * 2, sticky="e", padx=(8, 3), pady=2)
            ttk.Combobox(pf, textvariable=self.v[key], values=E.BULAN, width=5, state="readonly").grid(row=r, column=c * 2 + 1, sticky="w")

        ent(0, 0, "Tahun mulai", "tahun")
        ent(0, 1, "Naik gapok PNS %", "naik_pns")
        ent(0, 2, "Naik gapok PPPK %", "naik_pppk")
        ent(0, 3, "Naik tunjangan %", "naik_tunj")
        ent(0, 4, "Naik DPRD %", "naik_dprd")
        cmb(0, 5, "Berlaku mulai", "bulan_naik")
        ttk.Checkbutton(pf, text="Hitung THR", variable=self.v["thr_on"]).grid(row=1, column=0, columnspan=2, sticky="w", padx=8)
        cmb(1, 1, "bulan THR", "bulan_thr")
        ttk.Checkbutton(pf, text="Hitung gaji ke-13", variable=self.v["g13_on"]).grid(row=1, column=4, columnspan=2, sticky="w", padx=8)
        cmb(1, 3, "bulan gaji 13", "bulan_g13")
        ttk.Checkbutton(pf, text="Keluarkan pegawai pensiun (BUP)", variable=self.v["pensiun_on"]).grid(row=2, column=0, columnspan=3, sticky="w", padx=8)
        ttk.Checkbutton(pf, text="PPPK naik berkala (tabel masa kerja)", variable=self.v["pppk_kgb"]).grid(row=2, column=3, columnspan=3, sticky="w", padx=8)
        ent(2, 5, "CPNS jadi PNS (bln)", "cpns_bulan", 5)
        ent(3, 0, "Sampai tahun", "tahun_akhir")
        ttk.Label(pf, foreground="#5d7366", text="Tahun anggaran otomatis = tahun sekarang + 1 (%d). Ubah 'Sampai tahun' untuk proyeksi beberapa tahun." % tahun_otomatis()
                  ).grid(row=4, column=0, columnspan=12, sticky="w", padx=8)
        ttk.Label(pf, text="Tahun ditampilkan").grid(row=3, column=2, sticky="e", padx=(8, 3))
        self.sel_year = tk.StringVar()
        self.cb_year = ttk.Combobox(pf, textvariable=self.sel_year, values=[], width=7, state="readonly")
        self.cb_year.grid(row=3, column=3, sticky="w")
        self.cb_year.bind("<<ComboboxSelected>>", lambda _e: self.show_year())
        ttk.Button(pf, text="Kenaikan per tahun...", command=self.edit_rates).grid(row=3, column=4, columnspan=2, sticky="w", padx=8)
        bf = ttk.Frame(pf)
        bf.grid(row=0, column=12, rowspan=5, padx=(20, 0))
        self.btn = ttk.Button(bf, text="HITUNG", command=self.hitung_klik, width=17, style="Accent.TButton")
        self.btn.pack(pady=2)
        ttk.Button(bf, text="Ekspor Excel", command=self.export, width=17).pack(pady=2)
        ttk.Button(bf, text="Ekspor per SKPD", command=self.export_per_skpd, width=17).pack(pady=2)
        ttk.Button(bf, text="Kenaikan per item", command=self.edit_items, width=17).pack(pady=2)

        self.nb = ttk.Notebook(ws)
        self.nb.pack(fill="both", expand=True, padx=14, pady=(10, 8))
        hdr = ["Pegawai"] + [c for c, _ in SUM_COLS]
        w = {c: 118 for c in hdr}
        w["Pegawai"] = 70
        gcols = ["Pegawai awal", "Masuk", "Keluar/Pensiun", "Pegawai akhir"]
        gw = {"Pegawai awal": 85, "Masuk": 60, "Keluar/Pensiun": 100, "Pegawai akhir": 90}
        self.t_bulan = SortTree(self.nb, ["Bulan"] + hdr, {**w, "Bulan": 70})
        self.t_year = SortTree(self.nb, ["Tahun"] + gcols + hdr[1:] + ["Naik thd tahun lalu"],
                               {**w, **gw, "Tahun": 70, "Naik thd tahun lalu": 120})
        self.t_jenis = SortTree(self.nb, ["Jenis"] + gcols + hdr[1:], {**w, **gw, "Jenis": 130})
        self.t_opd = SortTree(self.nb, ["SKPD"] + gcols + hdr[1:], {**w, **gw, "SKPD": 330})
        rk = ttk.Frame(self.nb)
        rf = ttk.Frame(rk)
        rf.pack(fill="x", pady=4)
        ttk.Label(rf, text="SKPD:").pack(side="left")
        self.f_rek = tk.StringVar(value="Semua SKPD")
        self.cb_rek = ttk.Combobox(rf, textvariable=self.f_rek, values=["Semua SKPD"], width=60, state="readonly")
        self.cb_rek.pack(side="left", padx=6)
        self.cb_rek.bind("<<ComboboxSelected>>", lambda _e: self.fill_rekening())
        ttk.Button(rf, text="Ekspor seluruh SKPD...", command=lambda: self.export_rekening("semua")).pack(side="right", padx=3)
        ttk.Button(rf, text="Ekspor SKPD terpilih...", command=lambda: self.export_rekening("pilih")).pack(side="right", padx=3)
        ttk.Label(rf, text="Format sama dengan Laporan Realisasi (rekening belanja PNS/PPPK per bulan).").pack(side="left", padx=10)
        rcols = ["Rekening belanja", "ANGGARAN"] + [b.upper() for b in E.BULAN_PANJANG] if hasattr(E, "BULAN_PANJANG") else None
        if rcols is None:
            rcols = ["Rekening belanja", "ANGGARAN"] + ["JANUARI", "FEBRUARI", "MARET", "APRIL", "MEI", "JUNI", "JULI", "AGUSTUS",
                                                       "SEPTEMBER", "OKTOBER", "NOVEMBER", "DESEMBER"]
        self.rek_cols = rcols
        self.t_rek = SortTree(rk, rcols, {**{c: 110 for c in rcols}, "Rekening belanja": 380, "ANGGARAN": 125}, height=18)
        self.t_rek.pack(fill="both", expand=True)
        self.skx = ttk.Frame(self.nb)
        self.t_skx = None
        pg = ttk.Frame(self.nb)
        sf = ttk.Frame(pg)
        sf.pack(fill="x", pady=4)
        ttk.Label(sf, text="SKPD:").pack(side="left")
        self.f_skpd = tk.StringVar(value="Semua SKPD")
        self.cb_skpd = ttk.Combobox(sf, textvariable=self.f_skpd, values=["Semua SKPD"], width=45, state="readonly")
        self.cb_skpd.pack(side="left", padx=(4, 12))
        self.cb_skpd.bind("<<ComboboxSelected>>", lambda _e: self.fill_pegawai())
        ttk.Label(sf, text="Cari (NIP / nama / unit):").pack(side="left")
        self.q = tk.StringVar()
        self.q.trace_add("write", lambda *_: self.fill_pegawai())
        ttk.Entry(sf, textvariable=self.q, width=40).pack(side="left", padx=6)
        ttk.Label(sf, text="Klik ganda baris untuk rincian per bulan").pack(side="left", padx=12)
        self.t_peg = SortTree(pg, ["NIP", "Nama", "Jenis", "SKPD", "Unit Kerja", "Pangkat", "Masker", "Mulai", "Keluar/Pensiun", "Kotor Jan", "Total Setahun"],
                              {"NIP": 150, "Nama": 220, "Jenis": 90, "SKPD": 230, "Unit Kerja": 230, "Pangkat": 60, "Masker": 80, "Mulai": 70, "Keluar/Pensiun": 100,
                               "Kotor Jan": 100, "Total Setahun": 120}, height=16)
        self.t_peg.pack(fill="both", expand=True)
        self.t_peg.tree.bind("<Double-1>", self.detail)
        self.t_opd.tree.bind("<Double-1>", self.goto_skpd)
        mp = ttk.Frame(self.nb)
        ttk.Label(mp, text="Partisi gaji SIMDA (puskesmas, sekolah, dll.) digabung ke SKPD induk. Klik ganda baris untuk mengubah SKPD induknya.",
                  padding=4).pack(anchor="w")
        self.t_map = SortTree(mp, ["Kode", "Partisi gaji / unit", "Pegawai", "SKPD induk"],
                              {"Kode": 60, "Partisi gaji / unit": 380, "Pegawai": 70, "SKPD induk": 380}, height=16)
        self.t_map.pack(fill="both", expand=True)
        self.t_map.tree.bind("<Double-1>", self.edit_parent)
        self.pg_frame = pg
        # tab perubahan pegawai
        pc = ttk.Frame(self.nb)
        bar = ttk.Frame(pc)
        bar.pack(fill="x", pady=4)
        for txt_, cmd in (("Tambah pegawai...", self.add_pegawai), ("Keluarkan pegawai...", self.add_keluar), ("Mutasi pegawai...", self.add_mutasi),
                          ("Hapus baris terpilih", self.del_change), ("Impor perubahan Excel...", self.import_changes),
                          ("Ekspor data pegawai (untuk diperbarui)...", self.export_data)):
            ttk.Button(bar, text=txt_, command=cmd).pack(side="left", padx=3)
        ttk.Label(pc, text="Catat penambahan (CPNS/PPPK baru, formasi) dan pengurangan (keluar/pindah/meninggal) pegawai. "
                           "Tersimpan otomatis dan dipakai setiap perhitungan. Pensiun BUP dihitung otomatis.",
                  padding=4, wraplength=1100).pack(anchor="w")
        self.t_chg = SortTree(pc, ["No", "Aksi", "TMT", "Jumlah", "NIP", "Nama", "Jenis", "SKPD", "Unit Kerja", "Golongan", "Keterangan"],
                              {"No": 40, "Aksi": 70, "TMT": 70, "Jumlah": 60, "NIP": 150, "Nama": 200, "Jenis": 90, "SKPD": 230,
                               "Unit Kerja": 200, "Golongan": 70, "Keterangan": 260}, height=14)
        self.t_chg.pack(fill="both", expand=True)
        cat = ttk.Frame(self.nb)
        self.txt = tk.Text(cat, wrap="word", font=("Segoe UI", 10), padx=10, pady=8)
        self.txt.pack(fill="both", expand=True)
        for name, w_ in (("Per Tahun", self.t_year), ("Per Bulan", self.t_bulan), ("Per Jenis Pegawai", self.t_jenis),
                         ("Per SKPD", self.t_opd), ("Per Rekening", rk), ("SKPD x Tahun", self.skx), ("Per Pegawai", pg),
                         ("Perubahan Pegawai", pc), ("Pemetaan SKPD", mp), ("Catatan & Validasi", cat)):
            self.nb.add(w_, text=name)
        self.status = tk.StringVar(value="Siap.")
        ttk.Label(ws, textvariable=self.status, style="Status.TLabel", anchor="w").pack(fill="x", side="bottom")
        self._build_dash()
        self.dash.pack(fill="both", expand=True)


    # ---------- dashboard ----------
    def _build_dash(self):
        navy, grey = "#1e4d3b", "#2a4a3a"
        c = self.dash = tk.Canvas(self, highlightthickness=0, bg="#bfe3cd")
        self.dv = {"pegawai": tk.StringVar(value="-"), "data": tk.StringVar(value="-"), "paruh": tk.StringVar(value="")}
        self.dv_label = {"pegawai": "Pegawai aktif", "data": "Data dasar", "paruh": "PPPK paruh waktu (belanja barang jasa)"}
        for v in self.dv.values():
            v.trace_add("write", lambda *_: self.after_idle(self._dash_layout))
        self._bg_size = None
        self._logo_big = self._logo_img(96)
        self._set_icon()
        self._tiles = [
            ("Perhitungan Gaji", "asumsi, hasil per tahun, bulan, jenis, SKPD", "\uE8EF", lambda: self.show_work("Per Tahun")),
            ("Anggaran per Rekening", "format Laporan Realisasi per SKPD", "\uE9D9", lambda: self.show_work("Per Rekening")),
            ("Perubahan Pegawai", "tambah, keluar, mutasi", "\uE716", lambda: self.show_work("Perubahan Pegawai")),
            ("Impor Data Pegawai", "dari file Excel (.xls / .xlsx)", "\uE896", self._dash_import),
            ("Impor Data SQL / PSC", "perbarui database dari .sql atau .psc TASPEN", "\uE895", self.import_sql),
            ("Download Data & Template", "data pegawai saat ini atau template kosong", "\uE898", self.download_dialog),
            ("Pemetaan SKPD", "partisi gaji ke SKPD induk", "\uE707", lambda: self.show_work("Pemetaan SKPD")),
            ("Catatan & Validasi", "asumsi dan pengecekan model", "\uE946", lambda: self.show_work("Catatan & Validasi")),
        ]
        c.bind("<Configure>", self._dash_layout)

    @staticmethod
    def _rr(c, x1, y1, x2, y2, r, **kw):
        pts = [x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r, x2, y2 - r, x2, y2, x2 - r, y2, x1 + r, y2,
               x1, y2, x1, y2 - r, x1, y1 + r, x1, y1]
        return c.create_polygon(pts, smooth=True, **kw)

    def _dash_layout(self, _e=None):
        c = self.dash
        W, H = c.winfo_width(), c.winfo_height()
        if W < 50 or H < 50:
            return
        navy, grey, blue = "#1e4d3b", "#2a4a3a", "#2d8659"
        if self._bg_size != (W, H):
            c.delete("bg")
            top, bot = (0x7f, 0xc4, 0xee), (0xff, 0xff, 0xff)
            for y in range(0, H, 4):
                t = min(1.0, y / max(1, H * 0.95))
                col = "#%02x%02x%02x" % tuple(round(a + (b - a) * t) for a, b in zip(top, bot))
                c.create_rectangle(0, y, W, y + 4, fill=col, outline=col, tags="bg")
            c.tag_lower("bg")
            self._bg_size = (W, H)
        c.delete("ui")

        def shade(y, a):
            t = min(1.0, y / max(1, H * 0.95))
            base = [round(u + (v - u) * t) for u, v in zip((0x7f, 0xc4, 0xee), (0xff, 0xff, 0xff))]
            return "#%02x%02x%02x" % tuple(round(ch * (1 - a) + 0x2a * a) for ch in base)
        cx = W // 2
        tile_w, tile_h, gap = 272, 98, 18
        stat_h = 74
        block = 150 + stat_h + 30 + 2 * tile_h + gap
        y0 = max(16, (H - block) // 2 - 10)
        # ---- judul
        nama = self.brand["nama"].strip() or DEFAULT_BRAND["nama"]
        w1, _, w2 = nama.partition(" ")
        n_ = len(nama)
        f_t = ("Segoe UI Semibold", 62 if n_ <= 12 else 50 if n_ <= 18 else 38 if n_ <= 28 else 28)
        si = c.create_text(0, 0, text=w1, font=f_t, fill=blue if w2 else navy, anchor="nw", tags="ui")
        gp = c.create_text(0, 0, text=w2, font=f_t, fill=navy, anchor="nw", tags="ui")
        bs, bg_ = c.bbox(si), c.bbox(gp)
        ws_ = bs[2] - bs[0]
        wg = (bg_[2] - bg_[0]) if w2 else 0
        lw = self._logo_big.width() if self._logo_big else 0
        total = lw + (22 if lw else 0) + ws_ + (16 + wg if w2 else 0)
        x = cx - total // 2
        ty = y0 - 6
        if self._logo_big:
            c.create_image(x, ty + 12, image=self._logo_big, anchor="nw", tags="ui")
            x += lw + 22
        c.coords(si, x, ty)
        c.coords(gp, x + ws_ + 16, ty)
        by = ty + (bs[3] - bs[1]) + 4
        c.create_rectangle(cx - 60, by, cx + 28, by + 4, fill=blue, outline="", tags="ui")
        c.create_rectangle(cx + 34, by, cx + 60, by + 4, fill="#f2b705", outline="", tags="ui")
        c.create_text(cx, by + 18, text=self.brand["panjang"], width=max(300, W - 160), justify="center",
                      font=("Segoe UI", 15), fill=grey, anchor="n", tags="ui")
        # ---- kartu ringkasan (kapsul)
        y = by + 18 + 52
        stats = [(self.dv_label["pegawai"], self.dv["pegawai"].get(), 210), (self.dv_label["data"], self.dv["data"].get(), 270)]
        if self.dv["paruh"].get():
            stats.append((self.dv_label["paruh"], self.dv["paruh"].get(), 300))
        sg = 16
        x = cx - (sum(w for *_, w in stats) + sg * (len(stats) - 1)) // 2
        for lab, val, w in stats:
            for off, al in ((8, 0.05), (5, 0.07), (2, 0.09)):
                self._rr(c, x + 1, y + off, x + w - 1, y + stat_h + off, 18, fill=shade(y + stat_h, al), outline="", tags="ui")
            self._rr(c, x, y, x + w, y + stat_h, 18, fill="white", outline="#d5e5da", tags="ui")
            c.create_text(x + w // 2, y + 20, text=lab, font=("Segoe UI", 10), fill="#5d7366", tags="ui")
            c.create_text(x + w // 2, y + 46, text=val, font=("Segoe UI Semibold", 17), fill=navy, tags="ui")
            x += w + sg
        # ---- menu
        y += stat_h + 34
        ncol = 4
        gx = cx - (ncol * tile_w + (ncol - 1) * gap) // 2
        for i, (t, sub, glyph, cmd) in enumerate(self._tiles):
            x1 = gx + (i % ncol) * (tile_w + gap)
            y1 = y + (i // ncol) * (tile_h + gap)
            x2, y2 = x1 + tile_w, y1 + tile_h
            tg = "t%d" % i
            tags = ("ui", tg)
            for off, al in ((9, 0.05), (6, 0.07), (3, 0.09)):
                self._rr(c, x1 + 2, y1 + off, x2 - 2, y2 + off, 20, fill=shade(y2, al), outline="", tags=tags)
            card = self._rr(c, x1, y1, x2, y2, 20, fill="white", outline="#d5e5da", tags=tags)
            chip = self._rr(c, x1 + 16, y1 + 25, x1 + 64, y1 + 73, 14, fill="#e5f2ea", outline="", tags=tags)
            gl = c.create_text(x1 + 40, y1 + 49, text=glyph, font=("Segoe MDL2 Assets", 18), fill=blue, tags=tags)
            tt = c.create_text(x1 + 78, y1 + 36, text=t, font=("Segoe UI Semibold", 11), fill=navy, anchor="w", tags=tags)
            ss = c.create_text(x1 + 78, y1 + 60, text=sub, font=("Segoe UI", 8), fill="#5d7366", anchor="w",
                               width=tile_w - 92, tags=tags)

            def enter(_e, tg=tg, card=card, chip=chip, gl=gl):
                c.config(cursor="hand2")
                c.itemconfig(card, fill="#f3faf5", outline=blue)
                c.itemconfig(chip, fill=blue)
                c.itemconfig(gl, fill="white")

            def leave(_e, tg=tg, card=card, chip=chip, gl=gl):
                c.config(cursor="")
                c.itemconfig(card, fill="white", outline="#d5e5da")
                c.itemconfig(chip, fill="#e5f2ea")
                c.itemconfig(gl, fill=blue)
            c.tag_bind(tg, "<Enter>", enter)
            c.tag_bind(tg, "<Leave>", leave)
            c.tag_bind(tg, "<Button-1>", lambda _e, cm=cmd: cm())
        # ---- footer
        c.create_text(cx, H - 44, text=self.brand["footer"], font=("Segoe UI Semibold", 12), fill=navy, tags="ui")
        if self.lic_ok:
            c.create_text(cx, H - 20, fill="#5d7366", font=("Segoe UI", 9), tags="ui",
                          text="Dilisensikan kepada: %s   |   ID %s   |   %s" % (self.lic_info.get("instansi", ""), self.lic_info.get("id", ""),
                                                                              "SI Gapok \u00a9 BPKAD Kabupaten Blitar"))
        else:
            c.create_text(cx, H - 20, fill="#c0392b", font=("Segoe UI Semibold", 10), tags="ui",
                          text="BELUM BERLISENSI - perhitungan dan ekspor dinonaktifkan.  Buka Pengaturan > Lisensi.")
        # ---- tombol pengaturan (kanan atas)
        x2_, x1_, y1_, y2_ = W - 20, W - 20 - 188, 16, 52
        self._rr(c, x1_, y1_, x2_, y2_, 16, fill="white", outline="#d5e5da", tags=("ui", "set"))
        c.create_text(x1_ + 22, (y1_ + y2_) // 2, text="\uE713", font=("Segoe MDL2 Assets", 12), fill=blue, tags=("ui", "set"))
        c.create_text(x1_ + 42, (y1_ + y2_) // 2, text="Pengaturan & Lisensi", font=("Segoe UI Semibold", 10), fill=navy,
                      anchor="w", tags=("ui", "set"))
        c.tag_bind("set", "<Enter>", lambda _e: c.config(cursor="hand2"))
        c.tag_bind("set", "<Leave>", lambda _e: c.config(cursor=""))
        c.tag_bind("set", "<Button-1>", lambda _e: self.settings_dialog())

    def _dash_import(self):
        self.show_work()
        self.import_excel()

    def show_dash(self):
        self.ws.pack_forget()
        self.dash.pack(fill="both", expand=True)
        self.refresh_dash()

    def show_work(self, tab=None):
        self.dash.pack_forget()
        self.ws.pack(fill="both", expand=True)
        if tab:
            for t in self.nb.tabs():
                if self.nb.tab(t, "text") == tab:
                    self.nb.select(t)
                    break

    def aktif_sekarang(self):
        """Jumlah pegawai (PNS, CPNS, PPPK) yang masih aktif digaji pada bulan berjalan."""
        D = self.D_eff or self.D
        today = datetime.date.today()
        ym = lambda d: d.year * 12 + d.month
        pens = self.v["pensiun_on"].get() if hasattr(self, "v") else True
        keluar = getattr(D, "keluar", {}) or {}
        n = 0
        for e in D.emps:
            if e.get("jenis") == "Pejabat Negara":      # bupati / wakil bupati tidak dihitung di dashboard
                continue
            st = e.get("start")
            if st and ym(st) > ym(today):
                continue
            kel = None if e.get("_mut") else keluar.get(e["NIP"])
            if kel and ym(kel) <= ym(today):
                continue
            lp = e.get("last_paid")
            if pens and lp and ym(lp) < ym(today):
                continue
            n += e.get("jumlah", 1)
        return n          # anggota DPRD juga tidak dihitung di dashboard (tetap ada di menu perhitungan)

    def refresh_dash(self):
        try:
            if self.D:
                self.dv["pegawai"].set(rp(self.aktif_sekarang()))
                t = datetime.date.today()
                self.dv_label["pegawai"] = "Pegawai aktif (%s %d)" % (E.BULAN[t.month - 1], t.year)
                src = "Slip SIMDA" if self.D.source == "simda" else ("Excel" if self.D.source == "excel" else "Database")
                self.dv["data"].set("%s, %s" % (src, self.D.base.strftime("%m/%Y")))
                npw = getattr(self.D0 or self.D, "n_paruh", 0)
                self.dv["paruh"].set(rp(npw) if npw else "")
            elif not os.path.exists(DB_PATH):
                self.dv["pegawai"].set("-")
                self.dv_label["pegawai"] = "Pegawai aktif"
                self.dv["data"].set("Belum ada database")
        except Exception:  # noqa
            pass
        self.after_idle(self._dash_layout)

    # ---------- data ----------
    def load_data(self):
        if not os.path.exists(DB_PATH) and os.path.exists(FULL_DB):
            try:
                slim.build(FULL_DB, DB_PATH, lambda s_: None)
            except Exception:  # noqa
                pass
        if not os.path.exists(DB_PATH):
            self.status.set("Database belum ada. Klik 'Impor dari file .sql...'.")
            self.lbl_db.config(text="Database: belum ada (%s)" % DB_PATH)
            self.refresh_dash()
            return
        self.status.set("Memuat data...")
        self.btn.state(["disabled"])

        def work():
            try:
                D = E.Data(DB_PATH)
                val = E.validate(D)
                self.after(0, lambda: self._loaded(D, val))
            except Exception as ex:  # noqa
                self.after(0, lambda: (self.status.set("Gagal memuat: %s" % ex), self.btn.state(["!disabled"])))
        threading.Thread(target=work, daemon=True).start()

    def reload(self):
        """Muat ulang: bila sumber Excel, baca ulang file Excel (supaya perubahan di Excel ikut)."""
        if self.D and self.D.source in ("excel", "simda") and self.excel_paths and all(os.path.exists(x) for x in self.excel_paths):
            try:
                self.D, _ = excel_io.read_any(self.excel_paths, self.D0)
                self.val = None
                self.update_label()
                self.hitung()
                self.status.set("Excel dibaca ulang: " + ", ".join(os.path.basename(x) for x in self.excel_paths))
            except Exception as ex:  # noqa
                messagebox.showerror("Muat ulang", str(ex))
            return
        self.load_data()

    def _loaded(self, D, val):
        self.D, self.val = D, val
        self.D0, self.val0 = D, val
        want = getattr(self, "_want_excel", None)
        self._want_excel = None
        if want and all(os.path.exists(x) for x in want):
            try:
                self.D, _ = excel_io.read_any(want, D)
                self.val = None
                self.excel_paths = list(want)
            except Exception:  # noqa
                pass
        self.update_label()
        self.btn.state(["!disabled"])
        self.status.set("Data dimuat. Atur asumsi lalu klik HITUNG.")
        self.hitung()

    def update_label(self):
        D = self.D
        extra = " | Perubahan tercatat: %d" % len(self.changes) if self.changes else ""
        if D.source in ("excel", "simda"):
            self.lbl_db.config(text="SUMBER: %s (%s) | Bulan data dasar %s | %s baris pegawai%s" % (
                "SLIP SIMDA" if D.source == "simda" else "EXCEL",
                ", ".join(os.path.basename(x) for x in self.excel_paths) or "-", D.base.strftime("%m/%Y"),
                rp(len(D.emps) + len(D.dprd)), extra))
        else:
            pw = getattr(D, "n_paruh", 0)
            self.lbl_db.config(text="Database: %s | Data dasar: gaji induk %s (%s pegawai%s)%s" % (
                DB_PATH, D.base.strftime("%B %Y"), rp(len(D.emps)),
                ", %s PPPK paruh waktu tidak dihitung" % rp(pw) if pw else "", extra))

    # ---------- Excel ----------
    def make_template(self):
        if not getattr(self, "D0", None):
            messagebox.showinfo("Template", "Muat database dulu.")
            return
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile="Template_Data_Pegawai.xlsx",
                                            filetypes=[("Excel", "*.xlsx")])
        if not path:
            return
        try:
            excel_io.make_template(path, self.D0.base.strftime("%Y-%m"))
        except PermissionError:
            messagebox.showerror("Template", "File sedang dibuka. Tutup dulu lalu ulangi.")
            return
        self.status.set("Template tersimpan: " + path)
        messagebox.showinfo("Template", "Template disimpan:\n%s\n\nIsi sheet 'Pegawai' (baca sheet 'Petunjuk'), lalu pilih 'Impor Data Pegawai...'." % path)

    def import_excel(self):
        if not getattr(self, "D0", None):
            messagebox.showinfo("Impor Excel", "Muat database dulu (tabel gaji pokok dipakai sebagai acuan).")
            return
        paths = filedialog.askopenfilenames(
            title="Pilih file data pegawai (Excel .xls/.xlsx)",
            filetypes=[("Excel", "*.xls *.xlsx *.xlsm"), ("Semua file", "*.*")])
        if not paths:
            return
        paths = [os.path.normpath(x) for x in paths]
        self.status.set("Membaca file Excel...")
        self.update_idletasks()
        try:
            D2, errs = excel_io.read_any(paths, self.D0)
        except Exception as ex:  # noqa
            messagebox.showerror("Impor Excel", str(ex))
            return
        self.D, self.val = D2, None
        self.excel_paths = paths
        self.update_label()
        self.hitung()
        if errs:
            w = tk.Toplevel(self)
            w.title("Catatan impor Excel (%d)" % len(errs))
            w.geometry("760x360")
            t = tk.Text(w, wrap="word")
            t.pack(fill="both", expand=True)
            t.insert("1.0", "\n".join(errs))
            t.config(state="disabled")
        self.status.set("Excel diimpor: %s pegawai, %d catatan." % (rp(len(D2.emps) + len(D2.dprd)), len(errs)))

    def use_db(self):
        if getattr(self, "D0", None):
            self.D, self.val = self.D0, self.val0
            self.excel_paths = []
            self.D0.assign_opd()
            self.update_label()
            self.hitung()

    # ---------- pemetaan SKPD ----------
    def fill_map(self):
        t = self.t_map
        t.clear()
        D = self.D if self.D else None
        if not D:
            return
        cnt = {}
        for e in D.emps:
            c = (e["KDSKPD"] or "").strip()
            cnt[c] = cnt.get(c, 0) + 1
        for code in sorted(D.skpd):
            if not cnt.get(code) and D.parent.get(code) == code:
                continue
            t.add([code, D.skpd[code], rp(cnt.get(code, 0)), D.skpd.get(D.parent.get(code, code), "-")])

    def edit_parent(self, _ev):
        sel = self.t_map.tree.selection()
        if not sel or self.D.source == "excel":
            return
        code, nama = self.t_map.tree.item(sel[0], "values")[:2]
        D = self.D
        w = tk.Toplevel(self)
        w.title("SKPD induk untuk: " + nama)
        w.geometry("520x420")
        w.transient(self)
        ttk.Label(w, text="Pilih SKPD induk untuk '%s':" % nama, padding=6).pack(anchor="w")
        qv = tk.StringVar()
        ttk.Entry(w, textvariable=qv).pack(fill="x", padx=6)
        lb = tk.Listbox(w, activestyle="dotbox")
        lb.pack(fill="both", expand=True, padx=6, pady=6)
        items = sorted(D.skpd.items(), key=lambda kv: kv[1])
        shown = []

        def refill(*_):
            lb.delete(0, "end")
            shown.clear()
            q = qv.get().lower()
            for c, n in items:
                if q in n.lower():
                    shown.append(c)
                    lb.insert("end", "%s  %s" % (c, n))
        qv.trace_add("write", refill)
        refill()

        def ok():
            if not lb.curselection():
                return
            D.set_parent(code, shown[lb.curselection()[0]])
            w.destroy()
            self.hitung()
            self.fill_map()
        ttk.Button(w, text="Simpan", command=ok).pack(pady=6)

    def goto_skpd(self, _ev):
        sel = self.t_opd.tree.selection()
        if not sel:
            return
        nm = self.t_opd.tree.item(sel[0], "values")[0]
        if nm in self.cb_skpd["values"]:
            self.f_skpd.set(nm)
            self.fill_pegawai()
            self.nb.select(self.pg_frame)

    def import_sql(self):
        src = filedialog.askopenfilename(title="Pilih file dump SQL atau cadangan .psc", filetypes=[("Dump SQL / cadangan TASPEN", "*.sql *.psc"), ("SQL dump", "*.sql"), ("Cadangan Navicat (.psc)", "*.psc"), ("Semua file", "*.*")])
        if not src:
            return
        if os.path.exists(DB_PATH) and not messagebox.askyesno("Impor", "Database lama akan diganti dengan hasil impor. Lanjut?"):
            return
        tmpdir = tempfile.mkdtemp(prefix="gaji_")
        full = os.path.join(tmpdir, "full.db")
        tmp = DB_PATH + ".new"
        self.btn.state(["disabled"])

        def work():
            try:
                (import_dump.run_psc if src.lower().endswith(".psc") else import_dump.run)(
                    src, full, lambda s: self.after(0, lambda s=s: self.status.set(s[:150])))
                self.after(0, lambda: self.status.set("Membuat database ringkas..."))
                slim.build(full, tmp, lambda s_: None)
                os.replace(tmp, DB_PATH)
                self.excel_paths = []          # sumber kembali ke database (bukan slip Excel lama)
                import shutil
                shutil.rmtree(tmpdir, ignore_errors=True)
                self.after(0, self.load_data)
            except Exception as ex:  # noqa
                self.after(0, lambda: (messagebox.showerror("Impor gagal", str(ex)), self.btn.state(["!disabled"])))
        threading.Thread(target=work, daemon=True).start()

    # ---------- hitung ----------
    def params(self):
        v = self.v
        bl = lambda k: E.BULAN.index(v[k].get()) + 1
        f = lambda k: float(v[k].get().replace(",", ".") or 0)
        t0 = int(v["tahun"].get())
        t1 = int(v["tahun_akhir"].get() or t0)
        if t1 < t0:
            t1 = t0
        return E.Params(tahun=t0, tahun_akhir=t1, tahun0=t0, override=dict(self.override), item_naik=dict(self.item_naik),
                        item_override={y: dict(r) for y, r in self.item_override.items()}, naik_pns=f("naik_pns"), naik_pppk=f("naik_pppk"),
                        naik_tunj=f("naik_tunj"), naik_dprd=f("naik_dprd"), bulan_naik=bl("bulan_naik"),
                        thr_on=v["thr_on"].get(), g13_on=v["g13_on"].get(), bulan_thr=bl("bulan_thr"),
                        bulan_g13=bl("bulan_g13"), pppk_kgb=v["pppk_kgb"].get(), pensiun_on=v["pensiun_on"].get(),
                        cpns_bulan=int(v["cpns_bulan"].get() or 12))

    def hitung_klik(self):
        if self.need_lic():
            self.hitung()

    def hitung(self):
        self._check_lic()
        if not self.lic_ok:          # pemanggilan otomatis: diam saja (pesan hanya muncul dari tombol HITUNG)
            return
        if not self.D:
            return
        try:
            self.P = self.params()
        except ValueError:
            messagebox.showerror("Input salah", "Periksa isian angka pada asumsi.")
            return
        if self.P.tahun <= self.D.base.year:
            messagebox.showwarning("Tahun", "Tahun anggaran harus setelah tahun data dasar (%d)." % self.D.base.year)
            return
        self.status.set("Menghitung...")
        self.update_idletasks()
        self.Pbase = self.P
        if self.changes:
            self.D_eff, self.warns = excel_io.apply_changes(self.D, self.changes)
        else:
            self.D_eff, self.warns = self.D, []
        self.results = E.simulate_multi(self.D_eff, self.Pbase)
        years = [str(y) for y in self.results]
        self.cb_year["values"] = years
        if self.sel_year.get() not in years:
            self.sel_year.set(years[0])
        self.fill_changes()
        self.fill_years()
        self.show_year()
        self.save_settings()
        self.status.set("Selesai: tahun %s, %s baris pegawai." % (", ".join(years), rp(len(self.res))))
        self.refresh_dash()

    def show_year(self):
        y = int(self.sel_year.get())
        self.res, self.notes = self.results[y]
        self.P = dataclasses.replace(self.Pbase, tahun=y)
        self.fill_all()

    def fill_years(self):
        """Tab Per Tahun dan SKPD x Tahun (seluruh rentang)."""
        t = self.t_year
        t.clear()
        prev = None
        for y, (res, _n) in self.results.items():
            a = E.totals(res).get("Total", [0] * (len(E.COLS) + 1))
            tot = a[E.CI["TOTAL"]]
            gr = "" if not prev else "%+.2f%%" % ((tot - prev) / prev * 100 if prev else 0)
            t.add([str(y), rp(sum(r["awal"] for r in res)), rp(sum(r["masuk"] for r in res)), rp(sum(r["keluar"] for r in res)),
                   rp(sum(r["akhir"] for r in res))] + self.row_vals(a) + [gr])
            prev = tot
        # SKPD x Tahun
        for w in self.skx.winfo_children():
            w.destroy()
        years = list(self.results)
        cols = ["SKPD"] + [str(y) for y in years] + ["Jumlah"]
        self.t_skx = SortTree(self.skx, cols, {**{c: 150 for c in cols}, "SKPD": 330}, height=18)
        self.t_skx.pack(fill="both", expand=True)
        per = {y: E.totals(res, lambda r: r["opd"]) for y, (res, _n) in self.results.items()}
        names = sorted({k for d in per.values() for k in d})
        rows = []
        for nm in names:
            v = [per[y].get(nm, [0] * (len(E.COLS) + 1))[E.CI["TOTAL"]] for y in years]
            rows.append((nm, v))
        rows.sort(key=lambda r: -sum(r[1]))
        gt = [0] * len(years)
        for nm, v in rows:
            self.t_skx.add([nm] + [rp(x) for x in v] + [rp(sum(v))])
            gt = [a + b for a, b in zip(gt, v)]
        self.t_skx.add(["TOTAL"] + [rp(x) for x in gt] + [rp(sum(gt))], "total")

    def row_vals(self, a):
        return [rp(f(a)) for _, f in SUM_COLS]

    def fill_all(self):
        res = self.res
        # per bulan
        self.t_bulan.clear()
        gt = [0] * (len(E.COLS) + 1)
        for m in range(12):
            tt = E.totals(res, None, m).get("Total", [0] * (len(E.COLS) + 1))
            self.t_bulan.add([E.BULAN[m], rp(tt[-1])] + self.row_vals(tt))
            for j in range(len(E.COLS)):
                gt[j] += tt[j]
        self.t_bulan.add(["TOTAL", rp(sum(r["awal"] for r in res))] + self.row_vals(gt), "total")
        # per jenis / OPD
        self.fill_group(self.t_jenis, lambda r: r["jenis"])
        self.fill_group(self.t_opd, lambda r: r["opd"])
        names = sorted({r["opd"] for r in res})
        self.cb_skpd["values"] = ["Semua SKPD"] + names
        if self.f_skpd.get() not in self.cb_skpd["values"]:
            self.f_skpd.set("Semua SKPD")
        self.fill_pegawai()
        self.cb_rek["values"] = ["Semua SKPD"] + names
        if self.f_rek.get() not in self.cb_rek["values"]:
            self.f_rek.set("Semua SKPD")
        self.fill_rekening()
        self.fill_map()
        self.fill_notes()

    def fill_rekening(self):
        t = self.t_rek
        t.clear()
        if not self.res:
            return
        fs = self.f_rek.get()
        res = self.res if fs == "Semua SKPD" else [r for r in self.res if r["opd"] == fs]
        key = (lambda r: "SEMUA SKPD") if fs == "Semua SKPD" else (lambda r: r["opd"])
        for nm, ang, v, head in laporan.rows_laporan(res, key)[:-1]:
            t.add([nm, rp(ang)] + [rp(x) if x else "" for x in v], "total" if head else "")

    def fill_group(self, tree, key):
        tree.clear()
        tt = E.totals(self.res, key)
        cnt = {}
        for r in self.res:
            c = cnt.setdefault(key(r), [0, 0, 0, 0])
            c[0] += r["awal"]
            c[1] += r["masuk"]
            c[2] += r["keluar"]
            c[3] += r["akhir"]
        gsum = [0] * (len(E.COLS) + 1)
        gc = [0, 0, 0, 0]
        rows = sorted(tt.items(), key=lambda kv: -kv[1][E.CI["TOTAL"]])
        for k, a in rows:
            c = cnt.get(k, [0, 0, 0, 0])
            tree.add([k] + [rp(x) for x in c] + self.row_vals(a))
            for j in range(len(gsum)):
                gsum[j] += a[j]
            gc = [x + y for x, y in zip(gc, c)]
        tree.add(["TOTAL"] + [rp(x) for x in gc] + self.row_vals(gsum), "total")

    def fill_pegawai(self):
        if not self.res:
            return
        t = self.t_peg
        t.clear()
        q = self.q.get().strip().lower()
        fs = self.f_skpd.get()
        n = 0
        for r in self.res:
            if fs != "Semua SKPD" and r["opd"] != fs:
                continue
            if q and q not in r["nip"].lower() and q not in r["nama"].lower() and q not in r["unit"].lower():
                continue
            tot = sum(m[E.CI["TOTAL"]] for m in r["monthly"] if m)
            jan = r["monthly"][0][E.CI["KOTOR"]] if r["monthly"][0] else 0
            t.add([r["nip"], r["nama"], r["jenis"], r["opd"], r["unit"], r["pangkat"],
                   "%d>%d" % (r["masker0"], r["masker1"]) if r["pangkat"] else "", r["mulai"], r["pensiun"], rp(jan), rp(tot)])
            n += 1
            if n >= 12000:
                break

    def detail(self, _ev):
        sel = self.t_peg.tree.selection()
        if not sel:
            return
        nip = self.t_peg.tree.item(sel[0], "values")[0]
        r = next((x for x in self.res if x["nip"] == nip), None)
        if not r:
            return
        w = tk.Toplevel(self)
        w.title("%s - %s" % (r["nip"], r["nama"]))
        w.geometry("1250x380")
        t = SortTree(w, ["Bulan"] + E.COLS, {c: 85 for c in E.COLS} | {"Bulan": 60}, height=14)
        t.pack(fill="both", expand=True, padx=8, pady=8)
        tot = [0] * len(E.COLS)
        for i, m in enumerate(r["monthly"]):
            if m is None:
                t.add([E.BULAN[i]] + ["-"] + [""] * (len(E.COLS) - 1))
                continue
            t.add([E.BULAN[i]] + [rp(x) for x in m])
            for j, x in enumerate(m):
                tot[j] += x
        t.add(["Total"] + [rp(x) for x in tot], "total")

    def fill_notes(self):
        D, P, n, v = self.D, self.P, self.notes, self.val
        if v is None and D.source == "simda":
            try:
                v = E.validate(D)
            except Exception:  # noqa
                v = None
        if v:
            sel = abs(v["kotor_sim"] - v["kotor_act"]) / max(v["kotor_act"], 1) * 100
            head = f"""VALIDASI MODEL
Gaji induk {D.base.strftime('%B %Y')} dihitung ulang dengan rumus model untuk {rp(v['n'])} pegawai:
  Kotor hasil model : Rp {rp(v['kotor_sim'])}
  Kotor SIMDA asli  : Rp {rp(v['kotor_act'])}   (selisih {sel:.4f}%, {v['beda']} pegawai berbeda > Rp1.000)
  Bersih model/asli : Rp {rp(v['bersih_sim'])} / Rp {rp(v['bersih_act'])}
"""
        else:
            head = (f"SUMBER DATA: {'SLIP GAJI SIMDA' if D.source == 'simda' else 'FILE EXCEL'} ({rp(len(D.emps) + len(D.dprd))} baris, bulan data dasar {D.base.strftime('%m/%Y')}).\n"
                    "Komponen yang tidak diisi di Excel dihitung otomatis dengan rumus yang sama seperti data SIMDA.\n")
        txt = head + f"""
HASIL TAHUN {P.tahun}   (rentang hitung: {', '.join(str(y) for y in self.results)})
  Pegawai keluar / pensiun (BUP) di tahun ini : {rp(n['pensiun'])}
  Pegawai masuk (penambahan tercatat)        : {rp(n['tambah'])}
  Pegawai yang naik gaji berkala (KGB)       : {rp(n['kgb'])}
  CPNS menjadi PNS 100% di tahun ini         : {rp(n['cpns'])}

ASUMSI YANG DIPAKAI
  - Data dasar: gaji induk {D.base.strftime('%B %Y')} per pegawai (gapok, keluarga, tunjangan jabatan/fungsional/umum).
  - TPP TIDAK dihitung (sesuai permintaan), termasuk pada THR dan gaji ke-13.
  - Gaji pokok mengikuti tabel gapok_tbl (nilai terbaru per golongan + masa kerja). Kenaikan gaji pokok
    default 0% karena belum ada keputusan pusat; isi persen di atas bila sudah ada.
  - KGB PNS: masa kerja +2 tahun setiap 2 tahun sejak TMT KGB terakhir (maksimum sesuai tabel). Kenaikan pangkat TIDAK
    diproyeksikan (tidak ada data rencananya).
  - PPPK paruh waktu (status pegawai 'PARUH WAKTU') TIDAK dihitung: itu belanja barang/jasa, bukan belanja pegawai.
    Jumlahnya hanya ditampilkan di dashboard.
  - PPPK: gaji tetap, kecuali opsi 'PPPK naik berkala' dicentang.
  - Pensiun: bulan terakhir gaji = bulan pegawai mencapai BUP (dari mstpegawai/bup_ind_tbl); gaji berhenti bulan berikutnya.
  - Tunjangan istri/anak, beras, BPJS Kes 4% (plafon Rp12 juta), JKK, JKM, IWP, tunjangan pajak dihitung dengan rasio yang
    sama seperti data bulan dasar. Jumlah istri/anak dianggap tetap (anak yang melewati batas usia belum dimodelkan).
  - THR & gaji ke-13: gapok + tunjangan keluarga + beras + jabatan/fungsional/umum (+ tunjangan pajak PNS sesuai rasio THR/gaji 13 terakhir).
    Nilainya sudah dileburkan ke rekening belanja yang sama (kolom memo THR/gaji-13 hanya menunjukkan besarnya).
  - Kenaikan per item (tombol 'Kenaikan per item...'): tunjangan keluarga, jabatan, fungsional, fungsional umum, khusus, beras,
    PPh, pembulatan, iuran JKN/JKK/JKM dapat dinaikkan sendiri-sendiri (%), per tahun atau semua tahun, berlaku kumulatif.
  - Tahun anggaran otomatis = tahun sekarang + 1. Data dasar terbaik: slip gaji SIMDA bulan Januari tahun berjalan (PNS & P3K)
    lewat 'Impor Data Pegawai...'. Pejabat negara & DPRD dibawa dari database bila tidak ada di slip.
  - DPRD dan pejabat negara: penghasilan bulan dasar dijaga tetap (DPRD ikut 'Naik DPRD %').
  - Pegawai baru / keluar HANYA dihitung bila dicatat di tab 'Perubahan Pegawai' (atau sheet Perubahan di Excel). Pegawai
    paruh waktu tidak ada di data. Kenaikan gaji pokok per tahun diatur lewat 'Kenaikan per tahun...' (berlaku kumulatif).
  - Potongan lain (koperasi, korpri, hutang, dsb.) dibawa tetap dari bulan dasar; hanya mempengaruhi angka bersih.
"""
        if self.changes:
            txt += f"\nPERUBAHAN PEGAWAI TERCATAT: {len(self.changes)} baris (lihat tab Perubahan Pegawai).\n"
        for w_ in self.warns:
            txt += "  ! " + w_ + "\n"
        if P.tahun - D.base.year > 1:
            txt += f"\nPERHATIAN: tahun anggaran {P.tahun} berjarak lebih dari satu tahun dari data dasar ({D.base.year}). Sebaiknya impor dump SQL yang lebih baru.\n"
        self.txt.config(state="normal")
        self.txt.delete("1.0", "end")
        self.txt.insert("1.0", txt)
        self.txt.config(state="disabled")

    # ---------- ekspor ----------
    def export(self):
        if not self.need_lic():
            return
        if not self.res:
            messagebox.showinfo("Ekspor", "Hitung dulu.")
            return
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill, Alignment
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile="Perkiraan_Gaji_%d.xlsx" % self.P.tahun,
                                            filetypes=[("Excel", "*.xlsx")])
        if not path:
            return
        wb = Workbook()
        hfont = Font(bold=True, color="FFFFFF")
        hfill = PatternFill("solid", fgColor="2D6A4F")

        def sheet(name, header, rows, first=False, widths=None):
            ws = wb.active if first else wb.create_sheet()
            ws.title = name
            ws.append(header)
            for c in ws[1]:
                c.font, c.fill = hfont, hfill
                c.alignment = Alignment(horizontal="center", wrap_text=True)
            for r in rows:
                ws.append(r)
            for row in ws.iter_rows(min_row=2):
                for c in row:
                    if isinstance(c.value, (int, float)):
                        c.number_format = "#,##0"
            ws.freeze_panes = "B2"
            for i, wd in enumerate(widths or [], 1):
                ws.column_dimensions[ws.cell(1, i).column_letter].width = wd
            return ws

        def vals(a):
            return [int(f(a)) for _, f in SUM_COLS]

        cols = [c for c, _ in SUM_COLS]
        rows, gt = [], [0] * (len(E.COLS) + 1)
        for m in range(12):
            tt = E.totals(self.res, None, m).get("Total", [0] * (len(E.COLS) + 1))
            rows.append([E.BULAN[m], tt[-1]] + vals(tt))
            for j in range(len(E.COLS)):
                gt[j] += tt[j]
        rows.append(["TOTAL", rows[0][1]] + vals(gt))
        sheet("Per Bulan", ["Bulan", "Pegawai"] + cols, rows, True, [10, 10] + [18] * len(cols))
        for name, key, wlab in (("Per Jenis", lambda r: r["jenis"], 24), ("Per SKPD", lambda r: r["opd"], 60)):
            tt = E.totals(self.res, key)
            cnt = {}
            for r in self.res:
                c = cnt.setdefault(key(r), [0, 0, 0, 0])
                for i_, f_ in enumerate(("awal", "masuk", "keluar", "akhir")):
                    c[i_] += r[f_]
            rows = [[k] + cnt[k] + vals(a) for k, a in sorted(tt.items(), key=lambda kv: -kv[1][E.CI["TOTAL"]])]
            tot = [0] * (len(E.COLS) + 1)
            for a in tt.values():
                for j in range(len(tot)):
                    tot[j] += a[j]
            rows.append(["TOTAL"] + [sum(c[i_] for c in cnt.values()) for i_ in range(4)] + vals(tot))
            sheet(name, [name.replace("Per ", ""), "Pegawai awal", "Masuk", "Keluar/Pensiun", "Pegawai akhir"] + cols, rows, False,
                  [wlab, 12, 10, 14, 12] + [18] * len(cols))
        rows = []
        for r in self.res:
            mon = [(m[E.CI["TOTAL"]] if m else 0) for m in r["monthly"]]
            rows.append([r["nip"], r["nama"], r["jenis"], r["opd"], r["unit"], r["pangkat"], r["masker0"], r["masker1"], r["pensiun"]] + mon + [sum(mon)])
        sheet("Per Pegawai", ["NIP", "Nama", "Jenis", "SKPD", "Unit Kerja", "Pangkat", "Masker awal", "Masker akhir", "Pensiun"] + E.BULAN + ["Total"],
              rows, False, [20, 32, 14, 45, 38, 8, 10, 10, 10] + [14] * 13)
        # ringkasan seluruh rentang tahun
        yrs = list(self.results)
        rows = []
        prev = None
        for y, (res_, _n) in self.results.items():
            a = E.totals(res_).get("Total", [0] * (len(E.COLS) + 1))
            tot_ = a[E.CI["TOTAL"]]
            rows.append([y, sum(r["awal"] for r in res_), sum(r["masuk"] for r in res_), sum(r["keluar"] for r in res_),
                         sum(r["akhir"] for r in res_)] + vals(a) + [None if not prev else round((tot_ - prev) / prev, 4)])
            prev = tot_
        ws_y = sheet("Per Tahun", ["Tahun", "Pegawai awal", "Masuk", "Keluar/Pensiun", "Pegawai akhir"] + cols + ["Naik thd tahun lalu"],
                     rows, False, [8, 12, 10, 14, 12] + [18] * len(cols) + [14])
        for row in ws_y.iter_rows(min_row=2, min_col=ws_y.max_column, max_col=ws_y.max_column):
            for c in row:
                c.number_format = "0.00%"
        per = {y: E.totals(r_, lambda r: r["opd"]) for y, (r_, _n) in self.results.items()}
        rows = []
        for nm in sorted({k for d in per.values() for k in d}):
            v = [per[y].get(nm, [0] * (len(E.COLS) + 1))[E.CI["TOTAL"]] for y in yrs]
            rows.append([nm] + v + [sum(v)])
        rows.sort(key=lambda r: -r[-1])
        rows.append(["TOTAL"] + [sum(r[i + 1] for r in rows) for i in range(len(yrs) + 1)])
        sheet("SKPD x Tahun", ["SKPD"] + [str(y) for y in yrs] + ["Jumlah"], rows, False, [60] + [20] * (len(yrs) + 1))
        # format Laporan Realisasi: per SKPD x rekening belanja x bulan
        BL = ["JANUARI", "FEBRUARI", "MARET", "APRIL", "MEI", "JUNI", "JULI", "AGUSTUS", "SEPTEMBER", "OKTOBER", "NOVEMBER", "DESEMBER"]
        ws_l = wb.create_sheet("Anggaran per SKPD")
        ws_l.append(["Row Labels", "ANGGARAN"] + BL)
        for c in ws_l[1]:
            c.font, c.fill = hfont, hfill
        for nm, ang, v, head in laporan.rows_laporan(self.res):
            ws_l.append([nm, ang] + [x or None for x in v])
            if head:
                for c in ws_l[ws_l.max_row]:
                    c.font = Font(bold=True)
        for row in ws_l.iter_rows(min_row=2):
            for c in row[1:]:
                c.number_format = "#,##0"
        ws_l.column_dimensions["A"].width = 62
        for i in range(2, 15):
            ws_l.column_dimensions[ws_l.cell(1, i).column_letter].width = 16
        ws_l.freeze_panes = "B2"
        sheet("Rekening x SKPD", ["SKPD", "Rekening belanja", "ANGGARAN"] + BL, laporan.rows_flat(self.res), False,
              [50, 52, 16] + [15] * 12)
        if self.changes:
            sheet("Perubahan", excel_io.CHG_HEADERS, excel_io.changes_to_rows(self.changes), False, [10, 14, 10, 34] + [18] * 18)
        ws = wb.create_sheet("Asumsi")
        P = self.P
        for k, val in [("Tahun ditampilkan", P.tahun), ("Rentang tahun", "%d - %d" % (min(self.results), max(self.results))), ("Data dasar", self.D.base.strftime("%B %Y")), ("Naik gapok PNS %", P.naik_pns),
                       ("Naik gapok PPPK %", P.naik_pppk), ("Naik tunjangan %", P.naik_tunj), ("Naik DPRD %", P.naik_dprd),
                       ("Berlaku mulai bulan", P.bulan_naik), ("THR", "ya, bulan %d" % P.bulan_thr if P.thr_on else "tidak"),
                       ("Gaji ke-13", "ya, bulan %d" % P.bulan_g13 if P.g13_on else "tidak"),
                       ("Pensiun BUP dikeluarkan", "ya" if P.pensiun_on else "tidak"), ("PPPK naik berkala", "ya" if P.pppk_kgb else "tidak"),
                       ("TPP", "tidak dihitung")]:
            ws.append([k, val])
        lab = dict(E.ITEMS)
        for k_, v_ in self.item_naik.items():
            ws.append(["Naik item: " + lab.get(k_, k_) + " % (semua tahun)", v_])
        for y_, d_ in sorted(self.item_override.items()):
            for k_, v_ in d_.items():
                ws.append(["Naik item %d: %s %%" % (y_, lab.get(k_, k_)), v_])
        ws.column_dimensions["A"].width = 28
        ws.column_dimensions["B"].width = 24
        try:
            wb.save(path)
        except PermissionError:
            messagebox.showerror("Ekspor", "File sedang dibuka di aplikasi lain. Tutup dulu lalu ulangi.")
            return
        self.status.set("Tersimpan: " + path)
        messagebox.showinfo("Ekspor", "Berhasil disimpan:\n" + path)


def _fill_changes(self):
    t = self.t_chg
    t.clear()
    for i, ch in enumerate(self.changes):
        d = ch.get("data", {})
        t.tree.insert("", "end", iid=str(i), values=[i + 1, ch["aksi"], ch["tmt"], ch.get("jumlah", 1), d.get("NIP") or "",
                                                     d.get("Nama") or "", d.get("Jenis") or "", d.get("SKPD") or "",
                                                     d.get("Unit Kerja") or "", d.get("Golongan") or "", ch.get("ket", "")])


def _save_changes(self):
    self._save_json(CHANGES_PATH, self.changes)
    self.update_label()
    self.hitung()


def _del_change(self):
    sel = self.t_chg.tree.selection()
    if not sel:
        messagebox.showinfo("Hapus", "Pilih baris perubahan dulu.")
        return
    for i in sorted((int(x) for x in sel), reverse=True):
        del self.changes[i]
    self.save_changes()


def _add_pegawai(self):
    if not self.D:
        return
    w = tk.Toplevel(self)
    w.title("Tambah pegawai / formasi baru")
    w.transient(self)
    w.grab_set()
    skpd_names = sorted({self.D0.skpd[p] for p in self.D0.parent.values() if p in self.D0.skpd} |
                        {e["opd"] for e in self.D.emps})
    fields = [("Jenis", "combo", ["PNS", "CPNS", "PPPK", "Pejabat Negara"], "PPPK"), ("Nama", "e", None, ""), ("NIP (boleh kosong)", "e", None, ""),
              ("SKPD", "combo", skpd_names, ""), ("Unit Kerja", "e", None, ""), ("Golongan", "e", None, ""),
              ("Masa kerja (tahun)", "e", None, "0"), ("Gaji pokok (kosong=dari tabel)", "e", None, ""),
              ("Istri/suami (0/1)", "e", None, "0"), ("Anak (0-2)", "e", None, "0"), ("Tunj jabatan Rp", "e", None, "0"),
              ("Tunj umum Rp", "e", None, "0"), ("Tgl lahir (YYYY-MM-DD)", "e", None, ""), ("BUP (tahun)", "e", None, "58"),
              ("TMT mulai digaji (YYYY-MM)", "e", None, "%d-01" % self.Pbase.tahun), ("Jumlah orang", "e", None, "1"),
              ("Keterangan", "e", None, "")]
    vars_ = {}
    for r, (lab, kind, vals_, dflt) in enumerate(fields):
        ttk.Label(w, text=lab).grid(row=r, column=0, sticky="e", padx=8, pady=2)
        v = tk.StringVar(value=dflt)
        vars_[lab] = v
        if kind == "combo":
            ttk.Combobox(w, textvariable=v, values=vals_, width=48).grid(row=r, column=1, padx=8, pady=2)
        else:
            ttk.Entry(w, textvariable=v, width=50).grid(row=r, column=1, padx=8, pady=2)

    def ok():
        g = lambda k: vars_[k].get().strip()
        data = {"Nama": g("Nama"), "NIP": g("NIP (boleh kosong)"), "Jenis": g("Jenis"), "SKPD": g("SKPD"),
                "Unit Kerja": g("Unit Kerja"), "Golongan": g("Golongan"), "Masa Kerja": g("Masa kerja (tahun)"),
                "Gaji Pokok": g("Gaji pokok (kosong=dari tabel)") or None, "Istri": g("Istri/suami (0/1)"),
                "Anak": g("Anak (0-2)"), "Tunj Jabatan": g("Tunj jabatan Rp"), "Tunj Umum": g("Tunj umum Rp"),
                "Tgl Lahir": g("Tgl lahir (YYYY-MM-DD)") or None, "BUP": g("BUP (tahun)") or None,
                "TMT CPNS": None, "TMT KGB Terakhir": None, "Tunj Beras": None, "Tunj Pajak": None}
        try:
            if not data["SKPD"]:
                raise ValueError("SKPD wajib diisi")
            tmt = excel_io._ym(g("TMT mulai digaji (YYYY-MM)"))
            jml = max(1, int(g("Jumlah orang") or 1))
            excel_io.build_emp({k.lower(): v for k, v in data.items()}, self.D0)  # uji
        except (ValueError, TypeError) as ex:
            messagebox.showerror("Data tidak valid", str(ex), parent=w)
            return
        self.changes.append({"aksi": "TAMBAH", "tmt": tmt.strftime("%Y-%m"), "jumlah": jml, "ket": g("Keterangan"), "data": data})
        w.destroy()
        self.save_changes()
    ttk.Button(w, text="Simpan", command=ok).grid(row=len(fields), column=1, sticky="e", padx=8, pady=8)


def _add_keluar(self):
    if not self.D:
        return
    w = tk.Toplevel(self)
    w.title("Keluarkan pegawai")
    w.geometry("640x470")
    w.transient(self)
    w.grab_set()
    ttk.Label(w, text="Cari pegawai (NIP / nama):", padding=6).pack(anchor="w")
    qv = tk.StringVar()
    ttk.Entry(w, textvariable=qv).pack(fill="x", padx=6)
    lb = tk.Listbox(w, activestyle="dotbox", height=12)
    lb.pack(fill="both", expand=True, padx=6, pady=6)
    shown = []

    def refill(*_):
        lb.delete(0, "end")
        shown.clear()
        q = qv.get().strip().lower()
        if len(q) < 2:
            return
        for e in self.D_eff.emps if self.D_eff else self.D.emps:
            if q in e["NIP"].lower() or q in (e["NAMA"] or "").lower():
                shown.append(e)
                lb.insert("end", "%s | %s | %s" % (e["NIP"], (e["NAMA"] or "").strip(), e["opd"]))
                if len(shown) >= 200:
                    break
    qv.trace_add("write", refill)
    f2 = ttk.Frame(w)
    f2.pack(fill="x", padx=6, pady=4)
    tv = tk.StringVar(value="%d-01" % self.Pbase.tahun)
    kv = tk.StringVar()
    ttk.Label(f2, text="TMT berhenti digaji (YYYY-MM):").grid(row=0, column=0, sticky="e")
    ttk.Entry(f2, textvariable=tv, width=10).grid(row=0, column=1, padx=6)
    ttk.Label(f2, text="Keterangan:").grid(row=0, column=2, sticky="e")
    ttk.Entry(f2, textvariable=kv, width=30).grid(row=0, column=3, padx=6)

    def ok():
        if not lb.curselection():
            messagebox.showinfo("Keluarkan", "Pilih pegawai dari daftar.", parent=w)
            return
        e = shown[lb.curselection()[0]]
        try:
            tmt = excel_io._ym(tv.get())
        except (ValueError, TypeError) as ex:
            messagebox.showerror("TMT", str(ex), parent=w)
            return
        self.changes.append({"aksi": "KELUAR", "tmt": tmt.strftime("%Y-%m"), "jumlah": 1, "ket": kv.get().strip(),
                             "data": {"NIP": e["NIP"], "Nama": (e["NAMA"] or "").strip(), "SKPD": e["opd"], "Unit Kerja": e["unit"]}})
        w.destroy()
        self.save_changes()
    ttk.Button(w, text="Simpan", command=ok).pack(pady=6)


def _add_mutasi(self):
    """Pindahkan pegawai ke SKPD lain mulai bulan tertentu (gaji ikut pindah SKPD)."""
    if not self.D:
        return
    w = tk.Toplevel(self)
    w.title("Mutasi pegawai ke SKPD lain")
    w.geometry("680x560")
    w.transient(self)
    w.grab_set()
    ttk.Label(w, text="Cari pegawai (NIP / nama):", padding=6).pack(anchor="w")
    qv = tk.StringVar()
    ttk.Entry(w, textvariable=qv).pack(fill="x", padx=6)
    lb = tk.Listbox(w, activestyle="dotbox", height=10)
    lb.pack(fill="both", expand=True, padx=6, pady=6)
    shown = []

    def refill(*_):
        lb.delete(0, "end")
        shown.clear()
        q = qv.get().strip().lower()
        if len(q) < 2:
            return
        for e in self.D_eff.emps if self.D_eff else self.D.emps:
            if e.get("_mut"):
                continue
            if q in e["NIP"].lower() or q in (e["NAMA"] or "").lower():
                shown.append(e)
                lb.insert("end", "%s | %s | %s" % (e["NIP"], (e["NAMA"] or "").strip(), e["opd"]))
                if len(shown) >= 200:
                    break
    qv.trace_add("write", refill)
    names = sorted({self.D.skpd[p] for p in self.D.parent.values() if p in self.D.skpd} | {e["opd"] for e in self.D.emps})
    f2 = ttk.Frame(w)
    f2.pack(fill="x", padx=6, pady=4)
    sv, uv, tv, kv = tk.StringVar(), tk.StringVar(), tk.StringVar(value="%d-07" % self.Pbase.tahun), tk.StringVar()
    for r, (lab, var, kind) in enumerate((("SKPD baru:", sv, "combo"), ("Unit kerja baru (opsional):", uv, "e"),
                                          ("TMT pindah (YYYY-MM):", tv, "e"), ("Keterangan:", kv, "e"))):
        ttk.Label(f2, text=lab).grid(row=r, column=0, sticky="e", pady=2)
        if kind == "combo":
            ttk.Combobox(f2, textvariable=var, values=names, width=60).grid(row=r, column=1, padx=6, sticky="w")
        else:
            ttk.Entry(f2, textvariable=var, width=40 if r != 2 else 10).grid(row=r, column=1, padx=6, sticky="w")

    def ok():
        if not lb.curselection():
            messagebox.showinfo("Mutasi", "Pilih pegawai dari daftar.", parent=w)
            return
        e = shown[lb.curselection()[0]]
        if not sv.get().strip():
            messagebox.showerror("Mutasi", "SKPD baru wajib diisi.", parent=w)
            return
        try:
            tmt = excel_io._ym(tv.get())
        except (ValueError, TypeError) as ex:
            messagebox.showerror("TMT", str(ex), parent=w)
            return
        self.changes.append({"aksi": "MUTASI", "tmt": tmt.strftime("%Y-%m"), "jumlah": 1, "ket": kv.get().strip(),
                             "data": {"NIP": e["NIP"], "Nama": (e["NAMA"] or "").strip(), "SKPD": sv.get().strip(),
                                      "Unit Kerja": uv.get().strip() or None}})
        w.destroy()
        self.save_changes()
    ttk.Button(w, text="Simpan", command=ok).pack(pady=6)


def _import_changes(self):
    path = filedialog.askopenfilename(title="Pilih file Excel (sheet Perubahan)", filetypes=[("Excel", "*.xlsx *.xlsm")])
    if not path:
        return
    try:
        new, errs = excel_io.read_changes(path)
    except Exception as ex:  # noqa
        messagebox.showerror("Impor perubahan", str(ex))
        return
    if self.changes:
        r = messagebox.askyesnocancel("Impor perubahan", "Sudah ada %d perubahan tercatat.\n\nYa = GANTI semuanya dengan isi file (%d baris)\n"
                                      "Tidak = TAMBAHKAN ke daftar yang ada\nBatal = tidak jadi" % (len(self.changes), len(new)))
        if r is None:
            return
        self.changes = new if r else self.changes + new
    else:
        self.changes = new
    if errs:
        messagebox.showwarning("Catatan impor", "\n".join(errs[:30]))
    self.save_changes()
    self.status.set("Perubahan diimpor: %d baris." % len(new))


def _export_data(self):
    if not self.need_lic():
        return
    if not self.D:
        return
    path = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile="Data_Pegawai_Perbarui.xlsx", filetypes=[("Excel", "*.xlsx")])
    if not path:
        return
    try:
        excel_io.export_data(path, self.D, self.changes)
    except PermissionError:
        messagebox.showerror("Ekspor", "File sedang dibuka. Tutup dulu lalu ulangi.")
        return
    self.status.set("Tersimpan: " + path)
    messagebox.showinfo("Ekspor data pegawai", "Disimpan:\n%s\n\nSheet 'Pegawai' = data dasar, sheet 'Perubahan' = daftar tambah/keluar.\n"
                        "Edit di Excel lalu 'Impor Data Pegawai...' (data dasar) dan/atau 'Impor perubahan Excel...'." % path)


def _download_dialog(self):
    """Pilihan unduh: data pegawai saat ini (untuk diperbarui) atau template kosong."""
    w = tk.Toplevel(self)
    w.title("Download Data Pegawai & Template")
    w.transient(self)
    w.grab_set()
    ttk.Label(w, text="Pilih yang ingin diunduh:", padding=10).pack(anchor="w")

    def go(fn):
        w.destroy()
        fn()
    ttk.Button(w, text="Data pegawai saat ini (Excel, untuk diperbarui)", width=50,
               command=lambda: go(self.export_data)).pack(padx=14, pady=4)
    ttk.Button(w, text="Template data pegawai (kosong, untuk diisi)", width=50,
               command=lambda: go(self.make_template)).pack(padx=14, pady=4)
    ttk.Button(w, text="Batal", command=w.destroy).pack(pady=(6, 12))
    w.update_idletasks()
    w.geometry("+%d+%d" % (self.winfo_rootx() + (self.winfo_width() - w.winfo_width()) // 2,
                           self.winfo_rooty() + (self.winfo_height() - w.winfo_height()) // 3))


def _edit_rates(self):
    try:
        base = self.params()
    except ValueError:
        messagebox.showerror("Input salah", "Periksa isian tahun dan persen.")
        return
    w = tk.Toplevel(self)
    w.title("Kenaikan per tahun (%)")
    w.transient(self)
    w.grab_set()
    ttk.Label(w, text="Isi kenaikan (%) per tahun. Berlaku kumulatif (tahun berikutnya memakai gaji hasil kenaikan sebelumnya).",
              padding=6, wraplength=520).grid(row=0, column=0, columnspan=5)
    for i, h in enumerate(["Tahun", "Gapok PNS", "Gapok PPPK", "Tunjangan", "DPRD"]):
        ttk.Label(w, text=h, font=("Segoe UI", 9, "bold")).grid(row=1, column=i, padx=6)
    ents = {}
    for r, y in enumerate(base.years(), start=2):
        cur = self.override.get(y) or base.rate(y)
        ttk.Label(w, text=str(y)).grid(row=r, column=0)
        vs = []
        for c, val in enumerate(cur, start=1):
            v = tk.StringVar(value=("%g" % val))
            ttk.Entry(w, textvariable=v, width=9).grid(row=r, column=c, padx=4, pady=2)
            vs.append(v)
        ents[y] = vs

    def ok():
        try:
            self.override = {y: tuple(float(v.get().replace(",", ".") or 0) for v in vs) for y, vs in ents.items()}
        except ValueError:
            messagebox.showerror("Input salah", "Isian harus angka.", parent=w)
            return
        w.destroy()
        self.hitung()

    def reset():
        self.override = {}
        w.destroy()
        self.hitung()
    bf = ttk.Frame(w)
    bf.grid(row=len(ents) + 2, column=0, columnspan=5, pady=8)
    ttk.Button(bf, text="Simpan & hitung", command=ok).pack(side="left", padx=6)
    ttk.Button(bf, text="Kembali ke isian umum", command=reset).pack(side="left", padx=6)


App.fill_changes = _fill_changes
App.save_changes = _save_changes
App.del_change = _del_change
App.add_pegawai = _add_pegawai
App.add_keluar = _add_keluar
App.add_mutasi = _add_mutasi
App.import_changes = _import_changes
App.export_data = _export_data
App.edit_rates = _edit_rates
App.download_dialog = _download_dialog


def _edit_items(self):
    """Kenaikan (%) per item belanja: kolom 'Semua tahun' + kolom per tahun (kosong = ikut 'Semua tahun')."""
    try:
        base = self.params()
    except ValueError:
        messagebox.showerror("Input salah", "Periksa isian tahun dan persen.")
        return
    years = base.years()
    w = tk.Toplevel(self)
    w.title("Kenaikan per item belanja (%)")
    w.transient(self)
    w.grab_set()
    ttk.Label(w, text="Isi kenaikan (%) untuk tiap item, di luar kenaikan gapok dan tunjangan umum di jendela utama. "
                      "'Semua tahun' berlaku untuk seluruh tahun hitung; kolom tahun (opsional) menimpa untuk tahun itu. "
                      "Kenaikan berlaku kumulatif mulai bulan 'Berlaku mulai'. Kosong/0 = tidak naik. "
                      "Isi minus untuk penurunan tarif.", padding=6, wraplength=640).grid(row=0, column=0, columnspan=len(years) + 2)
    ttk.Label(w, text="Item", font=("Segoe UI", 9, "bold")).grid(row=1, column=0, sticky="w", padx=8)
    ttk.Label(w, text="Semua tahun", font=("Segoe UI", 9, "bold")).grid(row=1, column=1, padx=6)
    for j, y in enumerate(years, start=2):
        ttk.Label(w, text=str(y), font=("Segoe UI", 9, "bold")).grid(row=1, column=j, padx=6)
    ents = {}
    for r, (k, lab) in enumerate(E.ITEMS, start=2):
        ttk.Label(w, text=lab).grid(row=r, column=0, sticky="w", padx=8)
        g = tk.StringVar(value=("%g" % self.item_naik[k]) if self.item_naik.get(k) else "")
        ttk.Entry(w, textvariable=g, width=9).grid(row=r, column=1, padx=4, pady=2)
        per = {}
        for j, y in enumerate(years, start=2):
            ov = self.item_override.get(y, {})
            v = tk.StringVar(value=("%g" % ov[k]) if k in ov else "")
            ttk.Entry(w, textvariable=v, width=9).grid(row=r, column=j, padx=4, pady=2)
            per[y] = v
        ents[k] = (g, per)

    def num_(sv):
        t = sv.get().strip().replace(",", ".")
        return float(t) if t else None

    def ok():
        try:
            gen, ovr = {}, {}
            for k, (g, per) in ents.items():
                x = num_(g)
                if x:
                    gen[k] = x
                for y, sv in per.items():
                    z = num_(sv)
                    if z is not None:
                        ovr.setdefault(y, {})[k] = z
        except ValueError:
            messagebox.showerror("Input salah", "Isian harus angka.", parent=w)
            return
        self.item_naik, self.item_override = gen, ovr
        w.destroy()
        self.hitung()

    def clear():
        self.item_naik, self.item_override = {}, {}
        w.destroy()
        self.hitung()
    bf = ttk.Frame(w)
    bf.grid(row=len(E.ITEMS) + 2, column=0, columnspan=len(years) + 2, pady=8)
    ttk.Button(bf, text="Simpan & hitung", command=ok).pack(side="left", padx=6)
    ttk.Button(bf, text="Kosongkan semua", command=clear).pack(side="left", padx=6)


App.edit_items = _edit_items


def _export_per_skpd(self):
    if not self.need_lic():
        return
    if not self.res:
        messagebox.showinfo("Ekspor", "Hitung dulu.")
        return
    import re as _re
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    path = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile="Pegawai_per_SKPD_%d.xlsx" % self.P.tahun,
                                        filetypes=[("Excel", "*.xlsx")])
    if not path:
        return
    self.status.set("Menyusun file per SKPD...")
    self.update_idletasks()
    hfont, hfill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="2D6A4F")
    bold = Font(bold=True)
    groups = {}
    for r in self.res:
        groups.setdefault(r["opd"], []).append(r)
    wb = Workbook()
    ws0 = wb.active
    ws0.title = "Ringkasan SKPD"
    cols = [c for c, _ in SUM_COLS]
    ws0.append(["No", "SKPD", "Pegawai awal", "Keluar/Pensiun", "Pegawai akhir"] + cols)
    for c in ws0[1]:
        c.font, c.fill = hfont, hfill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    used = {"Ringkasan SKPD"}
    ordered = sorted(groups.items(), key=lambda kv: kv[0])
    tot_all = [0] * (len(E.COLS) + 1)
    for no, (nm, lst) in enumerate(ordered, 1):
        t = E.totals(lst).get("Total", [0] * (len(E.COLS) + 1))
        ws0.append([no, nm, sum(r["awal"] for r in lst), sum(r["keluar"] for r in lst), sum(r["akhir"] for r in lst)] +
                   [int(f(t)) for _, f in SUM_COLS])
        for j in range(len(tot_all)):
            tot_all[j] += t[j]
    ws0.append(["", "TOTAL", sum(r["awal"] for r in self.res), sum(r["keluar"] for r in self.res),
                sum(r["akhir"] for r in self.res)] + [int(f(tot_all)) for _, f in SUM_COLS])
    for c in ws0[ws0.max_row]:
        c.font = bold
    for row in ws0.iter_rows(min_row=2):
        for c in row:
            if isinstance(c.value, (int, float)) and c.column > 2:
                c.number_format = "#,##0"
    ws0.column_dimensions["B"].width = 60
    for i in range(3, 6 + len(cols)):
        ws0.column_dimensions[ws0.cell(1, i).column_letter].width = 17
    ws0.freeze_panes = "C2"
    head = ["No", "NIP", "Nama", "Jenis", "Unit Kerja", "Pangkat", "Masker awal", "Masker akhir", "Keluar/Pensiun"] + cols + \
           ["Total " + b for b in E.BULAN]
    for nm, lst in ordered:
        base = _re.sub(r"[\\/*?:\[\]]", " ", nm)[:28].strip() or "SKPD"
        sn, k = base, 2
        while sn in used:
            sn = "%s_%d" % (base[:26], k)
            k += 1
        used.add(sn)
        ws = wb.create_sheet(sn)
        ws.append([nm])
        ws["A1"].font = Font(bold=True, size=13)
        ws.append(["Tahun %d | pegawai awal %d | masuk %d | keluar/pensiun %d | akhir %d" % (
            self.P.tahun, sum(r["awal"] for r in lst), sum(r["masuk"] for r in lst), sum(r["keluar"] for r in lst),
            sum(r["akhir"] for r in lst))])
        ws.append([])
        ws.append(head)
        for c in ws[4]:
            c.font, c.fill = hfont, hfill
            c.alignment = Alignment(horizontal="center", wrap_text=True)
        tot = [0] * (len(cols) + 12)
        for no, r in enumerate(sorted(lst, key=lambda x: (x["unit"], x["nama"])), 1):
            a = E.totals([r]).get("Total", [0] * (len(E.COLS) + 1))
            vals_ = [int(f(a)) for _, f in SUM_COLS]
            mon = [(m[E.CI["TOTAL"]] if m else 0) for m in r["monthly"]]
            ws.append([no, r["nip"], r["nama"], r["jenis"], r["unit"], r["pangkat"], r["masker0"], r["masker1"], r["pensiun"]] + vals_ + mon)
            for j, x in enumerate(vals_ + mon):
                tot[j] += x
        ws.append(["", "", "TOTAL", "", "", "", "", "", ""] + tot)
        for c in ws[ws.max_row]:
            c.font = bold
        for row in ws.iter_rows(min_row=5):
            for c in row:
                if isinstance(c.value, (int, float)) and c.column >= 10:
                    c.number_format = "#,##0"
        for i, wd in enumerate([5, 20, 32, 12, 38, 8, 8, 8, 9] + [16] * (len(cols) + 12), 1):
            ws.column_dimensions[ws.cell(4, i).column_letter].width = wd
        ws.freeze_panes = "D5"
    try:
        wb.save(path)
    except PermissionError:
        messagebox.showerror("Ekspor", "File sedang dibuka di aplikasi lain. Tutup dulu lalu ulangi.")
        return
    self.status.set("Tersimpan: " + path)
    messagebox.showinfo("Ekspor", "Berhasil disimpan (%d sheet SKPD):\n%s" % (len(ordered), path))


App.export_per_skpd = _export_per_skpd


def _export_rekening(self, mode):
    """Ekspor Excel format Laporan Realisasi: 'pilih' = SKPD terpilih, 'semua' = seluruh SKPD (+ sheet per SKPD)."""
    if not self.need_lic():
        return
    if not self.res:
        messagebox.showinfo("Ekspor", "Hitung dulu.")
        return
    import re as _re
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    fs = self.f_rek.get()
    if mode == "pilih" and fs == "Semua SKPD":
        mode = "semua"
    th = self.P.tahun
    if mode == "pilih":
        nm_f = _re.sub(r'[\\/*?:\[\]"<>|]', " ", fs)[:60].strip()
        init = "Anggaran_Rekening_%s_%d.xlsx" % (nm_f, th)
    else:
        init = "Anggaran_Rekening_Seluruh_SKPD_%d.xlsx" % th
    path = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile=init, filetypes=[("Excel", "*.xlsx")])
    if not path:
        return
    BL = ["JANUARI", "FEBRUARI", "MARET", "APRIL", "MEI", "JUNI", "JULI", "AGUSTUS", "SEPTEMBER", "OKTOBER", "NOVEMBER", "DESEMBER"]
    hfont, hfill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="2D6A4F")

    def fill_ws(ws, rows, judul):
        ws.append([judul])
        ws["A1"].font = Font(bold=True, size=13)
        ws.append(["Tahun anggaran %d" % th])
        ws.append([])
        ws.append(["Row Labels", "ANGGARAN"] + BL)
        for c in ws[4]:
            c.font, c.fill = hfont, hfill
            c.alignment = Alignment(horizontal="center")
        for nm, ang, v, head in rows:
            ws.append([nm, ang] + [x or None for x in v])
            if head:
                for c in ws[ws.max_row]:
                    c.font = Font(bold=True)
        for row in ws.iter_rows(min_row=5):
            for c in row[1:]:
                c.number_format = "#,##0"
        ws.column_dimensions["A"].width = 62
        for i in range(2, 15):
            ws.column_dimensions[ws.cell(4, i).column_letter].width = 16
        ws.freeze_panes = "B5"

    wb = Workbook()
    ws0 = wb.active
    if mode == "pilih":
        ws0.title = "Rekening SKPD"
        rows = laporan.rows_laporan([r for r in self.res if r["opd"] == fs])[:-1]
        fill_ws(ws0, rows, fs)
        n_sheet = 1
    else:
        ws0.title = "Seluruh SKPD"
        fill_ws(ws0, laporan.rows_laporan(self.res), "Seluruh SKPD")
        fill_ws(wb.create_sheet("Total Semua SKPD"),
                laporan.rows_laporan(self.res, lambda r: "SEMUA SKPD")[:-1], "Total rekening seluruh SKPD")
        used = {"Seluruh SKPD", "Total Semua SKPD"}
        names = sorted({r["opd"] for r in self.res})
        for nm in names:
            base = _re.sub(r"[\\/*?:\[\]]", " ", nm)[:28].strip() or "SKPD"
            sn, k = base, 2
            while sn in used:
                sn = "%s_%d" % (base[:26], k)
                k += 1
            used.add(sn)
            fill_ws(wb.create_sheet(sn), laporan.rows_laporan([r for r in self.res if r["opd"] == nm])[:-1], nm)
        n_sheet = len(names)
    try:
        wb.save(path)
    except PermissionError:
        messagebox.showerror("Ekspor", "File sedang dibuka di aplikasi lain. Tutup dulu lalu ulangi.")
        return
    self.status.set("Tersimpan: " + path)
    messagebox.showinfo("Ekspor", "Berhasil disimpan%s:\n%s" % ("" if mode == "pilih" else " (seluruh SKPD + %d sheet per SKPD)" % n_sheet, path))


App.export_rekening = _export_rekening


# ---------------- tampilan (merek) & lisensi ----------------
def _check_lic(self):
    self.lic_ok, self.lic_info, self.lic_msg = lisensi.periksa(LIC_PATH)


def _load_brand(self):
    b = dict(DEFAULT_BRAND)
    if self.lic_ok:
        d = self._load_json(BRAND_PATH, {})
        for k in b:
            if str(d.get(k, "")).strip():
                b[k] = str(d[k]).strip()
    return b


def _set_title(self):
    self.title("%s - %s" % (self.brand["nama"], self.brand["panjang"].strip("() ")))


def _logo_img(self, h):
    """Logo diskalakan ke tinggi h px (logo kustom bila berlisensi, kalau tidak logo bawaan)."""
    cands = []
    if self.lic_ok and os.path.exists(BRAND_LOGO):
        cands.append(BRAND_LOGO)
    cands.append(res_path("logo_96.png" if h > 40 else "logo_34.png"))
    for pth in cands:
        try:
            im = tk.PhotoImage(file=pth)
        except tk.TclError:
            continue
        iw, ih = im.width(), im.height()
        if not iw or not ih:
            continue
        target = min(h / ih, 2.4 * h / iw)
        best = min(((n, m) for n in (1, 2, 3, 4) for m in range(1, 41)), key=lambda nm: abs(nm[0] / nm[1] - target))
        n, m = best
        if m > 1:
            im = im.subsample(m)
        if n > 1:
            im = im.zoom(n)
        return im
    return None


def _set_icon(self):
    try:
        self._icon = self._logo_img(96)
        if self._icon:
            self.iconphoto(True, self._icon)
    except tk.TclError:
        pass


def _apply_brand(self):
    self._check_lic()
    self.brand = self._load_brand()
    self._set_title()
    self._logo_top = self._logo_img(34)
    self._top_logo.config(image=self._logo_top or "")
    self._top_name.config(text=self.brand["nama"])
    self._logo_big = self._logo_img(96)
    self._set_icon()
    self._dash_layout()


def _need_lic(self):
    self._check_lic()
    if self.lic_ok:
        return True
    messagebox.showwarning("Belum berlisensi",
                           self.lic_msg + "\n\nPerhitungan dan ekspor memerlukan lisensi dari penggagas aplikasi.\n"
                           "Buka Pengaturan > Lisensi untuk memasang berkas lisensi atau meminta izin.")
    self.settings_dialog(tab=1)
    return False


def _settings_dialog(self, tab=0):
    import shutil
    w = tk.Toplevel(self)
    w.title("Pengaturan & Lisensi")
    w.geometry("640x560")
    w.transient(self)
    w.grab_set()
    nb = ttk.Notebook(w)
    nb.pack(fill="both", expand=True, padx=12, pady=12)

    # ---------- tab Tampilan
    t1 = ttk.Frame(nb, padding=16)
    nb.add(t1, text="Tampilan")
    ok = self.lic_ok
    cur = self._load_json(BRAND_PATH, {}) if ok else {}
    vals = {k: tk.StringVar(value=cur.get(k) or self.brand[k]) for k in DEFAULT_BRAND}
    if not ok:
        ttk.Label(t1, foreground="#c0392b", wraplength=560,
                  text="Mengubah logo, nama, dan footer hanya tersedia untuk instalasi berlisensi. "
                       "Pasang lisensi di tab Lisensi.").grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 10))
    rows = (("nama", "Nama aplikasi"), ("panjang", "Nama kepanjangan / subjudul"), ("footer", "Footer (teks di bawah dashboard)"))
    ents = []
    for i, (k, lab) in enumerate(rows, start=1):
        ttk.Label(t1, text=lab).grid(row=i * 2 - 1 + 1, column=0, columnspan=2, sticky="w", pady=(8, 0))
        e = ttk.Entry(t1, textvariable=vals[k], width=70, state="normal" if ok else "disabled")
        e.grid(row=i * 2 + 1, column=0, columnspan=2, sticky="we")
        ents.append(e)
    r = 9
    ttk.Label(t1, text="Logo (PNG atau GIF, sebaiknya persegi dengan latar transparan)").grid(row=r, column=0, columnspan=2, sticky="w", pady=(14, 4))
    prev = ttk.Label(t1)
    prev.grid(row=r + 1, column=0, rowspan=2, sticky="w")
    state = {"logo": None}

    def show_prev(path=None):
        try:
            im = tk.PhotoImage(file=path or (BRAND_LOGO if os.path.exists(BRAND_LOGO) and ok else res_path("logo_96.png")))
            ih, iw = im.height(), im.width()
            t = min(64 / ih, 150 / iw)
            n, m = min(((n, m) for n in (1, 2, 3, 4) for m in range(1, 41)), key=lambda nm: abs(nm[0] / nm[1] - t))
            if m > 1:
                im = im.subsample(m)
            if n > 1:
                im = im.zoom(n)
            prev.image = im
            prev.config(image=im)
        except tk.TclError:
            prev.config(text="(logo tidak dapat ditampilkan)", image="")
    show_prev()

    def pick():
        f = filedialog.askopenfilename(parent=w, title="Pilih logo", filetypes=[("Gambar PNG / GIF", "*.png *.gif")])
        if not f:
            return
        try:
            tk.PhotoImage(file=f)
        except tk.TclError:
            messagebox.showerror("Logo", "Berkas tidak dapat dibaca. Gunakan gambar PNG atau GIF (bukan JPG/WebP).", parent=w)
            return
        state["logo"] = f
        show_prev(f)

    def reset_logo():
        state["logo"] = "RESET"
        show_prev(res_path("logo_96.png"))
    b1 = ttk.Button(t1, text="Pilih logo...", command=pick, state="normal" if ok else "disabled")
    b1.grid(row=r + 1, column=1, sticky="w", padx=10)
    b2 = ttk.Button(t1, text="Kembalikan logo bawaan", command=reset_logo, state="normal" if ok else "disabled")
    b2.grid(row=r + 2, column=1, sticky="w", padx=10, pady=(4, 0))

    def simpan():
        d = {k: vals[k].get().strip() or DEFAULT_BRAND[k] for k in DEFAULT_BRAND}
        try:
            if state["logo"] == "RESET":
                if os.path.exists(BRAND_LOGO):
                    os.remove(BRAND_LOGO)
            elif state["logo"]:
                shutil.copyfile(state["logo"], BRAND_LOGO)
            self._save_json(BRAND_PATH, d)
        except OSError as ex:
            messagebox.showerror("Simpan", str(ex), parent=w)
            return
        self._apply_brand()
        messagebox.showinfo("Pengaturan", "Tampilan disimpan.", parent=w)

    def bawaan():
        for k in DEFAULT_BRAND:
            vals[k].set(DEFAULT_BRAND[k])
        reset_logo()
    bf = ttk.Frame(t1)
    bf.grid(row=r + 4, column=0, columnspan=2, sticky="w", pady=(22, 0))
    ttk.Button(bf, text="Simpan", style="Accent.TButton", command=simpan, state="normal" if ok else "disabled").pack(side="left")
    ttk.Button(bf, text="Kembalikan semua ke bawaan", command=bawaan, state="normal" if ok else "disabled").pack(side="left", padx=8)

    # ---------- tab Lisensi
    t2 = ttk.Frame(nb, padding=16)
    nb.add(t2, text="Lisensi")
    st = ttk.Label(t2, font=("Segoe UI Semibold", 12))
    st.grid(row=0, column=0, columnspan=2, sticky="w")
    info = ttk.Frame(t2)
    info.grid(row=1, column=0, columnspan=2, sticky="we", pady=(10, 4))
    t2.columnconfigure(1, weight=1)

    def isi():
        self._check_lic()
        for ch in info.winfo_children():
            ch.destroy()
        i = self.lic_info
        st.config(text=("LISENSI SAH" if self.lic_ok else "BELUM BERLISENSI"), foreground="#1e8449" if self.lic_ok else "#c0392b")
        lines = [("Status", self.lic_msg)]
        if i:
            lines += [("Dilisensikan kepada", i.get("instansi", "-")), ("ID lisensi", i.get("id", "-")),
                      ("Diterbitkan", i.get("terbit", "-")), ("Berlaku sampai", i.get("sampai") or "Tanpa batas waktu"),
                      ("Terkunci ke komputer", "Ya (%s)" % i["mesin"] if i.get("mesin") else "Tidak")]
        for n_, (a, b) in enumerate(lines):
            ttk.Label(info, text=a + ":", foreground="#5d7366").grid(row=n_, column=0, sticky="nw", padx=(0, 12), pady=1)
            ttk.Label(info, text=b, wraplength=380).grid(row=n_, column=1, sticky="w", pady=1)
    isi()
    ttk.Label(t2, text="Kode komputer ini:").grid(row=2, column=0, sticky="w", pady=(10, 0))
    kv = tk.StringVar(value=lisensi.kode_mesin())
    ttk.Entry(t2, textvariable=kv, state="readonly", width=24, font=("Consolas", 11)).grid(row=3, column=0, sticky="w")

    def salin():
        self.clipboard_clear()
        self.clipboard_append(kv.get())
        messagebox.showinfo("Kode komputer", "Kode disalin. Kirim kode ini saat meminta lisensi.", parent=w)
    ttk.Button(t2, text="Salin kode", command=salin).grid(row=3, column=1, sticky="w", padx=8)

    def pasang():
        f = filedialog.askopenfilename(parent=w, title="Pilih berkas lisensi", filetypes=[("Lisensi SI Gapok", "*.key"), ("Semua file", "*.*")])
        if not f:
            return
        sah, inf, msg = lisensi.periksa(f)
        if not sah:
            messagebox.showerror("Lisensi", msg, parent=w)
            return
        try:
            shutil.copyfile(f, LIC_PATH)
        except OSError as ex:
            messagebox.showerror("Lisensi", str(ex), parent=w)
            return
        self._apply_brand()
        isi()
        messagebox.showinfo("Lisensi", "Lisensi dipasang untuk: %s.\nTutup dan buka lagi jendela ini untuk mengubah tampilan." % inf.get("instansi", ""), parent=w)
    ttk.Button(t2, text="Pasang berkas lisensi...", style="Accent.TButton", command=pasang).grid(row=4, column=0, sticky="w", pady=(16, 0))
    ttk.Label(t2, foreground="#5d7366", wraplength=580, justify="left",
              text="Meminta izin / lisensi: hubungi penggagas aplikasi (%s) dengan menyebutkan nama instansi dan kode komputer di atas. "
                   "Penggagas akan menerbitkan berkas lisensi.key yang dipasang lewat tombol di atas." % lisensi.PENGGAGAS
              ).grid(row=5, column=0, columnspan=2, sticky="w", pady=(18, 0))

    # ---------- tab Hak cipta
    t3 = ttk.Frame(nb, padding=10)
    nb.add(t3, text="Hak Cipta & Ketentuan")
    tx = tk.Text(t3, wrap="word", font=("Segoe UI", 10), bg="white", relief="flat", padx=10, pady=8)
    sb = ttk.Scrollbar(t3, command=tx.yview)
    tx.configure(yscrollcommand=sb.set)
    sb.pack(side="right", fill="y")
    tx.pack(fill="both", expand=True)
    tx.insert("1.0", lisensi.KETENTUAN)
    tx.configure(state="disabled")
    nb.select(tab)
    ttk.Button(w, text="Tutup", command=w.destroy).pack(pady=(0, 12))


App._check_lic = _check_lic
App._load_brand = _load_brand
App._set_title = _set_title
App._logo_img = _logo_img
App._set_icon = _set_icon
App._apply_brand = _apply_brand
App.need_lic = _need_lic
App.settings_dialog = _settings_dialog


if __name__ == "__main__":
    App().mainloop()
