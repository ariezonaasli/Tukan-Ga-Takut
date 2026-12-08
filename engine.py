"""Mesin proyeksi gaji (tanpa TPP) berdasarkan data SIMDA/Taspen di data.db."""
from array import array
import copy
import datetime as dt
import json
import os
import re
import sqlite3
from dataclasses import dataclass, field, replace

BPJS_CAP = 12_000_000
FIXED_JAB = ["TJESELON", "TJFUNGSI", "TJSTRUK", "TJGURU", "TJLANGKA", "TJTKD", "TJTERPENCIL", "TJKHUSUS"]
# kolom hasil per pegawai per bulan
# kolom "garis belanja" (THR & gaji-13 sudah dilebur ke garis yang sama) + kolom memo
LINE_COLS = ["GAPOK", "TJISTRI", "TJANAK", "TJBERAS", "TJJABATAN", "TJFUNGSI", "TJUMUM", "TJPAJAK",
             "TJKHUSUS", "TBULAT", "TJASKES", "TJKK", "TJKM"]
COLS = LINE_COLS + ["LAIN", "TOTAL", "THR", "GAJI13", "KOTOR", "PIWP", "BERSIH"]
CI = {c: i for i, c in enumerate(COLS)}
# aturan pemetaan partisi gaji -> SKPD induk (berdasarkan nama)
PARENT_RULES = [
    (re.compile(r"^(PUSKESMAS|REKAP DINKES|RSUD)"), "DINAS KESEHATAN"),
    (re.compile(r"^PEJABAT NEGARA"), "SEKRETARIAT DAERAH"),
    (re.compile(r"^ANGGOTA DPRD"), "SEKRETARIAT DPRD"),
    (re.compile(r"^(DINAS PENDIDIKAN KECAMATAN|UPT SMP|UPT SD|SMPN|SMP NEGERI|SMU|SMK|SMA |REKAP SMP|REKAP SMU|REKAP UPTD)"),
     "DINAS PENDIDIKAN DAERAH"),
]
BULAN = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"]


@dataclass
class Params:
    tahun: int = dt.date.today().year + 1
    naik_pns: float = 0.0        # % kenaikan gaji pokok PNS
    naik_pppk: float = 0.0       # % kenaikan gaji pokok PPPK
    naik_tunj: float = 0.0       # % kenaikan tunjangan jabatan/fungsional/umum
    naik_dprd: float = 0.0       # % kenaikan penghasilan DPRD
    bulan_naik: int = 1          # bulan berlaku kenaikan
    thr_on: bool = True
    g13_on: bool = True
    bulan_thr: int = 3
    bulan_g13: int = 6
    pppk_kgb: bool = False       # PPPK naik berkala ikut tabel masa kerja
    pensiun_on: bool = True      # keluarkan pegawai yang mencapai BUP
    cpns_bulan: int = 12         # CPNS menjadi PNS (100%) setelah n bulan sejak TMT CPNS
    tahun_akhir: int = 0         # 0 = hanya satu tahun
    tahun0: int = 0              # tahun pertama rentang (diisi otomatis)
    override: dict = field(default_factory=dict)   # {tahun: (pns, pppk, tunj, dprd)} dalam %
    item_naik: dict = field(default_factory=dict)      # {kode item: %} berlaku untuk semua tahun dalam rentang
    item_override: dict = field(default_factory=dict)  # {tahun: {kode item: %}} menimpa item_naik

    def years(self):
        t0 = self.tahun0 or self.tahun
        return list(range(t0, max(self.tahun_akhir, t0) + 1))

    def item_rate(self, year):
        """Kenaikan % per item (dict kode->%) pada tahun tertentu."""
        t0 = self.tahun0 or self.tahun
        out = {}
        if t0 <= year <= max(self.tahun_akhir, t0):
            out.update(self.item_naik)
        out.update(self.item_override.get(year, {}))
        return {k: v for k, v in out.items() if v}

    def rate(self, year):
        """Kenaikan (pns, pppk, tunj, dprd) % pada tahun tertentu."""
        if year in self.override:
            return tuple(self.override[year])
        t0 = self.tahun0 or self.tahun
        if t0 <= year <= max(self.tahun_akhir, t0):
            return (self.naik_pns, self.naik_pppk, self.naik_tunj, self.naik_dprd)
        return (0.0, 0.0, 0.0, 0.0)


# item belanja yang bisa dinaikkan sendiri-sendiri (kode, judul)
ITEMS = [
    ("KEL", "Tunj. Keluarga (istri + anak)"),
    ("TJJABATAN", "Tunj. Jabatan"),
    ("TJFUNGSI", "Tunj. Fungsional"),
    ("TJUMUM", "Tunj. Fungsional Umum"),
    ("TJKHUSUS", "Tunj. Khusus / Langka / Terpencil"),
    ("TJBERAS", "Tunj. Beras"),
    ("TJPAJAK", "Tunj. PPh"),
    ("TBULAT", "Pembulatan"),
    ("TJASKES", "Iuran Jaminan Kesehatan"),
    ("TJKK", "Iuran JKK"),
    ("TJKM", "Iuran JKM"),
]


def ival(x, d=0):
    try:
        return int(float(x))
    except (TypeError, ValueError):
        return d


def fval(x, d=0.0):
    try:
        return float(x)
    except (TypeError, ValueError):
        return d


def pdate(s):
    try:
        y, m, d = int(s[:4]), int(s[5:7]), int(s[8:10])
        return dt.date(y, m, d) if y > 1900 else None
    except (TypeError, ValueError):
        return None


def add_months(d, n):
    i = d.year * 12 + d.month - 1 + n
    return dt.date(i // 12, i % 12 + 1, 1)


def ym(d):
    return d.year * 12 + d.month


def _norm(s):
    return re.sub(r"\s+", " ", (s or "").upper()).strip()


def jenis_of(kd):
    return {"2": "PNS", "4": "PPPK", "1": "Pejabat Negara"}.get(str(kd), "Lainnya")


KEEP_RAW = {
    "NIP", "NAMA", "kd_jns_peg", "KDSTAPEG", "KDPANGKAT", "MASKER", "GAPOK", "PRSNGAPOK", "TJISTRI", "TJANAK", "TJBERAS",
    "TJUMUM", "TJPAJAK", "TJASKES", "TJKK", "TJKM", "TBULAT", "TJESELON", "TJFUNGSI", "TJSTRUK", "TJGURU", "TJLANGKA", "TJTKD",
    "TJTERPENCIL", "TJKHUSUS", "piwp8", "piwp2", "PIWP", "PPAJAK", "PASKES", "PJKK", "PJKM", "POTONGAN", "KOTOR", "BERSIH",
    "TGLLHR", "mTGLLHR", "mBUP", "mTMTKGB", "mTMTKGBYAD", "mTMTCAPEG", "KDSKPD", "KDSATKER", "JISTRI", "JANAK", "ttaperap",
    "KDJNSTRANS", "TGLGAJI",
}


class Monthly:
    """Rincian 12 bulan per pegawai, disimpan padat (array int64) agar hemat memori."""
    __slots__ = ("a", "m")

    def __init__(self, rows):
        n = len(COLS)
        self.a = array("q")
        self.m = 0
        for i, r in enumerate(rows):
            if r is None:
                self.a.extend([0] * n)
            else:
                self.a.extend(int(x) for x in r)
                self.m |= 1 << i

    def __len__(self):
        return 12

    def __getitem__(self, i):
        if i < 0:
            i += 12
        if not 0 <= i < 12:
            raise IndexError(i)
        if not (self.m >> i) & 1:
            return None
        n = len(COLS)
        return tuple(self.a[i * n:(i + 1) * n])

    def __iter__(self):
        return (self[i] for i in range(12))


class Data:
    """Data dasar yang dimuat sekali dari SQLite."""

    def __init__(self, path):
        self.path = path
        self.source = "db"
        self.keluar = {}
        self.json_path = os.path.join(os.path.dirname(os.path.abspath(path)), "pemetaan_skpd.json")
        con = sqlite3.connect(path)
        con.row_factory = sqlite3.Row
        q = lambda s, a=(): [dict(r) for r in con.execute(s, a).fetchall()]
        qslim = lambda s, a=(): [{k: r[k] for k in r.keys() if k in KEEP_RAW} for r in con.execute(s, a)]
        rows = q("select TGLGAJI t, count(*) c from fgaji where KDJNSTRANS='1' group by 1")
        if not rows:
            raise ValueError("Tabel fgaji kosong / tidak ada gaji induk.")
        mx = max(r["c"] for r in rows)
        self.base_str = max(r["t"] for r in rows if r["c"] >= 0.5 * mx)
        self.base = pdate(self.base_str)
        self.emps = qslim(
            "select f.*, m.TMTKGB mTMTKGB, m.TMTKGBYAD mTMTKGBYAD, m.TMTCAPEG mTMTCAPEG, m.BUP mBUP, "
            "m.TGLLHR mTGLLHR from fgaji f left join mstpegawai m on m.NIP=f.NIP "
            "where f.TGLGAJI=? and f.KDJNSTRANS='1'", (self.base_str,))
        # PPPK paruh waktu = belanja barang/jasa -> dipisahkan dari perhitungan gaji
        pw = {"14"}
        try:
            for r in q("select KDSTAPEG, NMSTAPEG from stapeg_tbl"):
                if "PARUH" in (r["NMSTAPEG"] or "").upper():
                    pw.add(str(r["KDSTAPEG"]).strip())
        except sqlite3.Error:
            pass
        self.paruh_codes = pw
        self.paruh = [e for e in self.emps if str(e["KDSTAPEG"]).strip() in pw]
        if self.paruh:
            self.emps = [e for e in self.emps if str(e["KDSTAPEG"]).strip() not in pw]
        self.n_paruh = len(self.paruh)
        # tabel gaji pokok (nilai terbaru per kelompok/pangkat/masker)
        self.gapok = {}
        self.maxm = {}
        for r in q("select * from gapok_tbl order by TMT_GAPOK"):
            k = (str(r["KDKELOMPOK"]), r["KDPANGKAT"].strip(), ival(r["MASKER"]))
            self.gapok[k] = ival(r["NILAI_BAWAH"])
        for (kel, pk, mk) in self.gapok:
            self.maxm[(kel, pk)] = max(self.maxm.get((kel, pk), 0), mk)
        try:
            self.bup_override = {r["Nip"].strip(): ival(r["bup"]) for r in q("select * from bup_ind_tbl")}
        except sqlite3.Error:          # tabel BUP individu tidak ada di sebagian ekspor (mis. cadangan TASPEN .psc)
            self.bup_override = {}
        self.skpd = {}
        for r in q("select * from skpd_tbl"):
            self.skpd.setdefault(r["KDSKPD"].strip(), re.sub(r"\s+", " ", (r["NMSKPD"] or "")).strip())
        self.satker = {}
        try:
            for r in q("select KDSATKER, NMSATKER from satker_tbl"):
                self.satker.setdefault(r["KDSATKER"].strip(), re.sub(r"\s+", " ", (r["NMSATKER"] or "")).strip())
        except sqlite3.Error:
            pass
        self.build_parent()
        # rasio pajak THR / gaji-13 terakhir per pegawai
        self.tax_ratio = {"11": {}, "3": {}}
        for r in q("select KDJNSTRANS, NIP, GAPOK, TJISTRI, TJANAK, TJBERAS, TJUMUM, TJPAJAK, " + ", ".join(FIXED_JAB) +
                 " from fgaji where KDJNSTRANS in ('3','11') order by TGLGAJI"):
            comp = sum(ival(r[k]) for k in ["GAPOK", "TJISTRI", "TJANAK", "TJBERAS", "TJUMUM"] + FIXED_JAB)
            if comp > 0:
                self.tax_ratio[r["KDJNSTRANS"]][r["NIP"].strip()] = ival(r["TJPAJAK"]) / comp
        self.dprd = q("select * from fgaji_dprd where KdJnsTrans='1' and TglGaji=("
                      "select max(TglGaji) from fgaji_dprd where KdJnsTrans='1')")
        self.dprd_base = self.dprd[0]["TglGaji"] if self.dprd else None
        # THR / gaji-13 DPRD terakhir (per NIP)
        self.dprd_extra = {"11": {}, "3": {}}
        for r in q("select * from fgaji_dprd where KdJnsTrans in ('3','11') order by TglGaji"):
            self.dprd_extra[r["KdJnsTrans"]][r["Nip"].strip()] = ival(r["Kotor"])
        con.close()
        self._prep()
        import gc
        gc.collect()

    # ---- pemetaan partisi gaji -> SKPD induk ----
    def build_parent(self):
        byname = {_norm(n): c for c, n in self.skpd.items()}
        parent = {}
        for c, n in self.skpd.items():
            p = c
            for rx, target in PARENT_RULES:
                if rx.match(_norm(n)) and target in byname:
                    p = byname[target]
                    break
            parent[c] = p
        self.default_parent = dict(parent)
        try:
            with open(self.json_path, encoding="utf-8") as f:
                ov = json.load(f)
            parent.update({k: v for k, v in ov.items() if k in self.skpd and v in self.skpd})
        except (OSError, ValueError):
            pass
        self.parent = parent

    def set_parent(self, code, pcode):
        self.parent[code] = pcode
        ov = {c: p for c, p in self.parent.items() if p != self.default_parent.get(c)}
        with open(self.json_path, "w", encoding="utf-8") as f:
            json.dump(ov, f, ensure_ascii=False, indent=1)
        self.assign_opd()

    def assign_opd(self, emps=None):
        for e in (self.emps if emps is None else emps):
            if e.get("_excel"):
                e["opd"], e["unit"], e["kd_opd"] = e["_opd"], e["_unit"], ""
                continue
            code = (e["KDSKPD"] or "").strip()
            pc = self.parent.get(code, code)
            e["kd_opd"] = pc
            e["opd"] = self.skpd.get(pc) or e.get("_nmskpd") or code or "-"
            e["partisi"] = self.skpd.get(code) or e.get("_nmskpd") or code
            sat = self.satker.get((e["KDSATKER"] or "").strip()) or e.get("_nmsatker") or ""
            e["unit"] = e["partisi"] if (not sat or "P3K" in sat.upper() or "PPPK" in sat.upper()) else sat

    def _prep(self, emps=None):
        mean = {}
        for kt in ("11", "3"):
            vals = [v for v in self.tax_ratio[kt].values() if v > 0]
            mean[kt] = sum(vals) / len(vals) if vals else 0.0
        for e in (self.emps if emps is None else emps):
            e["NIP"] = e["NIP"].strip()
            e["jenis"] = jenis_of(e["kd_jns_peg"])
            e["pk"] = (e["KDPANGKAT"] or "").strip()
            e["kel"] = {"2": "2", "4": "4"}.get(str(e["kd_jns_peg"]))
            e["masker0"] = ival(e["MASKER"])
            e["gapok0"] = ival(e["GAPOK"])
            e["prsn0"] = fval(e["PRSNGAPOK"], 100.0) or 100.0
            g = e["gapok0"]
            e["r_istri"] = round(ival(e["TJISTRI"]) / g, 5) if g else 0
            e["r_anak"] = round(ival(e["TJANAK"]) / g, 5) if g else 0
            e["r_kk"] = round(ival(e["TJKK"]) / g, 5) if g else 0
            e["r_km"] = round(ival(e["TJKM"]) / g, 5) if g else 0
            e["jab0"] = sum(ival(e[k]) for k in FIXED_JAB)
            e["jab_a"] = ival(e["TJESELON"]) + ival(e["TJSTRUK"])
            e["jab_f"] = ival(e["TJFUNGSI"]) + ival(e["TJGURU"])
            e["jab_k"] = sum(ival(e[k]) for k in ("TJLANGKA", "TJTKD", "TJTERPENCIL", "TJKHUSUS"))
            e["tbulat0"] = ival(e.get("TBULAT"))
            e["umum0"] = ival(e["TJUMUM"])
            e["beras0"] = ival(e["TJBERAS"])
            fam = g + ival(e["TJISTRI"]) + ival(e["TJANAK"])
            bb = fam + e["jab0"] + e["umum0"]
            e["r_askes"] = round(ival(e["TJASKES"]) / min(bb, BPJS_CAP), 5) if bb else 0
            e["r_iwp1"] = round(ival(e["piwp8"]) / fam, 5) if fam else 0
            e["r_iwp2"] = round(ival(e["piwp2"]) / bb, 5) if bb else 0
            # basis pajak = seluruh komponen kecuali TJPAJAK
            e["taxable0"] = bb + e["beras0"] + ival(e["TJASKES"]) + ival(e["TJKK"]) + ival(e["TJKM"])
            e["tjpajak0"] = ival(e["TJPAJAK"])
            e["ppajak0"] = ival(e["PPAJAK"])
            sp = ival(e["PIWP"]) + ival(e["PPAJAK"]) + ival(e["PASKES"]) + ival(e["PJKK"]) + ival(e["PJKM"])
            e["lain0"] = max(0, ival(e["POTONGAN"]) - sp)
            nip = e["NIP"]
            e["r_tax_thr"] = self.tax_ratio["11"].get(nip, mean["11"] if e["jenis"] == "PNS" else 0.0)
            e["r_tax_g13"] = self.tax_ratio["3"].get(nip, mean["3"] if e["jenis"] == "PNS" else 0.0)
            # jadwal KGB berikutnya (PNS)
            last = pdate(e["mTMTKGB"]) or pdate(e["mTMTCAPEG"]) or pdate(e["mTMTKGBYAD"])
            nxt = None
            if last:
                nxt = dt.date(last.year, last.month, 1)
                while ym(nxt) <= ym(self.base):
                    nxt = add_months(nxt, 24)
            e["next_kgb"] = nxt
            # bulan terakhir menerima gaji (pensiun)
            birth = pdate(e["TGLLHR"]) or pdate(e["mTGLLHR"])
            bup = self.bup_override.get(nip) or ival(e["mBUP"])
            if bup < 50:
                bup = 58
            last_paid = None
            if birth and str(e["KDSTAPEG"]) != "1":
                last_paid = dt.date(birth.year + bup, birth.month, 1)
            e["last_paid"] = last_paid
            e["bup"] = bup
        if emps is None:
            # rata-rata tunjangan pajak PNS (dipakai untuk impor Excel)
            t = sum(e["tjpajak0"] for e in self.emps if e["jenis"] == "PNS")
            b = sum(e["taxable0"] for e in self.emps if e["jenis"] == "PNS")
            if b:
                self.pajak_rate = t / b
            elif not hasattr(self, "pajak_rate"):
                self.pajak_rate = 0.0
        self.assign_opd(emps)


def _gapok_for(D, e, masker):
    if not e["kel"]:
        return None
    return D.gapok.get((e["kel"], e["pk"], masker))


def _comp(e, gapok, tmult, adj=None):
    """Hitung komponen satu bulan. adj = pengali per item (kenaikan % per item). Mengembalikan dict."""
    a = adj.get if adj else (lambda k, d=1.0: 1.0)
    istri = round(gapok * e["r_istri"] * a("KEL", 1.0))
    anak = round(gapok * e["r_anak"] * a("KEL", 1.0))
    ja = round(e["jab_a"] * tmult * a("TJJABATAN", 1.0))
    jf = round(e["jab_f"] * tmult * a("TJFUNGSI", 1.0))
    jk = round(e["jab_k"] * tmult * a("TJKHUSUS", 1.0))
    jab = ja + jf + jk
    umum = round(e["umum0"] * tmult * a("TJUMUM", 1.0))
    beras = round(e["beras0"] * a("TJBERAS", 1.0))
    tbulat = round(e["tbulat0"] * a("TBULAT", 1.0))
    fam = gapok + istri + anak
    bb = fam + jab + umum
    askes = round(e["r_askes"] * min(bb, BPJS_CAP) * a("TJASKES", 1.0))
    kk = round(gapok * e["r_kk"] * a("TJKK", 1.0))
    km = round(gapok * e["r_km"] * a("TJKM", 1.0))
    iwp = round(e["r_iwp1"] * fam) + round(e["r_iwp2"] * bb)
    basis = bb + beras + askes + kk + km
    ratio = basis / e["taxable0"] if e["taxable0"] else 1.0
    tjp = round(e["tjpajak0"] * ratio * a("TJPAJAK", 1.0))
    ppj = round(e["ppajak0"] * ratio * a("TJPAJAK", 1.0))
    kotor = basis + tjp + tbulat
    bersih = kotor - (iwp + ppj + askes + kk + km + e["lain0"])
    return dict(GAPOK=gapok, TJISTRI=istri, TJANAK=anak, TJBERAS=beras, TJJABATAN=ja, TJFUNGSI=jf, TJUMUM=umum,
                TJPAJAK=tjp, TJKHUSUS=jk, TBULAT=tbulat, TJASKES=askes, TJKK=kk, TJKM=km, KOTOR=kotor,
                PIWP=iwp, BERSIH=bersih,
                _extra=gapok + istri + anak + beras + jab + umum)


def simulate(D, P):
    """Hitung proyeksi. Mengembalikan (hasil_pegawai, catatan)."""
    out = []
    notes = {"pensiun": 0, "kgb": 0, "cpns": 0, "tambah": 0}
    # kenaikan kumulatif tahun-tahun sebelumnya + kenaikan tahun berjalan
    pre = [1.0, 1.0, 1.0, 1.0]
    for y in range(D.base.year + 1, P.tahun):
        for i, r in enumerate(P.rate(y)):
            pre[i] *= 1 + r / 100.0
    cur_r = P.rate(P.tahun)
    pre_i = {k: 1.0 for k, _ in ITEMS}
    for y in range(D.base.year + 1, P.tahun):
        for k, r in P.item_rate(y).items():
            pre_i[k] = pre_i.get(k, 1.0) * (1 + r / 100.0)
    cur_i = P.item_rate(P.tahun)
    adj_off = dict(pre_i)
    adj_on = {k: pre_i.get(k, 1.0) * (1 + cur_i.get(k, 0.0) / 100.0) for k in pre_i}
    if all(abs(v - 1.0) < 1e-12 for v in adj_on.values()) and all(abs(v - 1.0) < 1e-12 for v in adj_off.values()):
        adj_on = adj_off = None
    keluar = getattr(D, "keluar", {})
    for e in D.emps:
        masker = e["masker0"]
        prsn = e["prsn0"]
        base_lookup = _gapok_for(D, e, masker)
        consistent = bool(base_lookup) and abs(base_lookup * prsn / 100.0 - e["gapok0"]) <= 100
        is_pns = e["jenis"] == "PNS"
        kgb_ok = is_pns or (e["jenis"] == "PPPK" and P.pppk_kgb)
        nxt = e["next_kgb"]
        gi = {"PNS": 0, "PPPK": 1}.get(e["jenis"])
        pre_g = pre[gi] if gi is not None else 1.0
        naik = cur_r[gi] if gi is not None else 0.0
        pre_t = pre[2] if gi is not None else 1.0
        start = e.get("start")
        jml = e.get("jumlah", 1)
        kel = None if e.get("_mut") else keluar.get(e["NIP"])
        cpns_to = None
        if str(e["KDSTAPEG"]) == "3" and prsn < 100:
            c = pdate(e["mTMTCAPEG"])
            cpns_to = add_months(dt.date(c.year, c.month, 1), P.cpns_bulan) if c else None
        # maju dari bulan dasar sampai Desember tahun sebelum target
        cur = add_months(D.base, 1)
        months = []
        end = dt.date(P.tahun, 12, 1)
        while ym(cur) <= ym(end):
            if kgb_ok and nxt and ym(cur) >= ym(nxt):
                new_m = min(masker + 2, D.maxm.get((e["kel"], e["pk"]), masker))
                if new_m != masker:
                    masker = new_m
                    if cur.year == P.tahun:
                        notes["kgb"] += 1
                nxt = add_months(nxt, 24)
            if cpns_to and ym(cur) >= ym(cpns_to) and prsn < 100:
                prsn = 100.0
                if cur.year == P.tahun:
                    notes["cpns"] += 1
            if cur.year == P.tahun:
                months.append((cur, masker, prsn))
            cur = add_months(cur, 1)
        monthly = []
        masker_start = masker_end = e["masker0"]
        # bulan pertama TIDAK lagi digaji (keluar / pensiun BUP)
        gone = None
        if kel:
            gone = dt.date(kel.year, kel.month, 1)
        if P.pensiun_on and e["last_paid"]:
            g2 = add_months(e["last_paid"], 1)
            if gone is None or ym(g2) < ym(gone):
                gone = g2

        def active(d):
            return not (start and ym(d) < ym(start)) and not (gone and ym(d) >= ym(gone))
        for i, (d, mk, pr) in enumerate(months):
            if not active(d):
                monthly.append(None)
                continue
            look = _gapok_for(D, e, mk)
            if consistent and look:
                g = round(look * pr / 100.0)
            elif look and base_lookup:
                g = round(e["gapok0"] * look / base_lookup)
            else:
                g = e["gapok0"]
            masker_end = mk
            raise_on = d.month >= P.bulan_naik
            g_adj = round(g * pre_g * (1 + naik / 100.0)) if raise_on else round(g * pre_g)
            tm = pre_t * (1 + (cur_r[2] / 100.0 if raise_on and gi is not None else 0))
            c = _comp(e, g_adj, tm, adj_on if raise_on else adj_off)
            v = {k: c[k] for k in LINE_COLS}
            thr = g13 = 0
            for on, bln, rt in ((P.thr_on, P.bulan_thr, "r_tax_thr"), (P.g13_on, P.bulan_g13, "r_tax_g13")):
                if on and d.month == bln:
                    tax = round(c["_extra"] * e[rt])
                    for k in ("GAPOK", "TJISTRI", "TJANAK", "TJBERAS", "TJJABATAN", "TJFUNGSI", "TJUMUM", "TJKHUSUS"):
                        v[k] += c[k]
                    v["TJPAJAK"] += tax
                    if rt == "r_tax_thr":
                        thr = c["_extra"] + tax
                    else:
                        g13 = c["_extra"] + tax
            total = sum(v.values())
            v.update(LAIN=0, TOTAL=total, THR=thr, GAJI13=g13, KOTOR=c["KOTOR"], PIWP=c["PIWP"], BERSIH=c["BERSIH"])
            row = [v[k] for k in COLS]
            monthly.append(tuple(x * jml for x in row) if jml != 1 else tuple(row))
        awal = jml if active(dt.date(P.tahun - 1, 12, 1)) else 0
        akhir = jml if active(dt.date(P.tahun, 12, 1)) else 0
        masuk = jml if (start and start.year == P.tahun and not e.get("_mut")) else 0
        keluar_n = jml if (gone and gone.year == P.tahun and (not start or ym(start) < ym(gone))) else 0
        if kel and gone is not None and ym(gone) == ym(kel) and e["NIP"] in getattr(D, "mutasi_nip", ()):
            keluar_n = 0   # pindah SKPD (mutasi), bukan keluar
        notes["pensiun"] += keluar_n
        notes["tambah"] += masuk
        out.append(dict(
            nip=e["NIP"], nama=(e["NAMA"] or "").strip(), jenis=e["jenis"], opd=e["opd"],
            pangkat=e["pk"], masker0=e["masker0"], masker1=masker_end, bup=e["bup"],
            unit=e["unit"], kd_opd=e["kd_opd"], jumlah=jml,
            mulai=(start.strftime("%m/%Y") if start else ""),
            awal=awal, akhir=akhir, masuk=masuk, keluar=keluar_n,
            pensiun=(gone.strftime("%m/%Y") if gone else ""), monthly=Monthly(monthly)))
    # DPRD -> dilaporkan di SKPD induk menurut pemetaan (bawaan: SEKRETARIAT DPRD)
    dprd_kd = next((c for c, n in D.skpd.items() if _norm(n) == "ANGGOTA DPRD"), "DPRD")
    dprd_kd = D.parent.get(dprd_kd, dprd_kd)
    dprd_opd = D.skpd.get(dprd_kd) or "ANGGOTA DPRD"
    for r in D.dprd:
        k = ival(r["Kotor"])
        b = ival(r["Bersih"])
        f = pre[3] * (1 + cur_r[3] / 100.0)
        monthly = []
        for m in range(1, 13):
            on = m >= P.bulan_naik
            kk = round(k * (f if on else pre[3]))
            bb = round(b * (f if on else pre[3]))
            row = [0] * len(COLS)
            row[CI["KOTOR"]] = kk
            row[CI["BERSIH"]] = bb
            nip = r["Nip"].strip()
            if P.thr_on and m == P.bulan_thr:
                row[CI["THR"]] = round(D.dprd_extra["11"].get(nip, 0) * (f if on else pre[3]))
            if P.g13_on and m == P.bulan_g13:
                row[CI["GAJI13"]] = round(D.dprd_extra["3"].get(nip, 0) * (f if on else pre[3]))
            row[CI["LAIN"]] = kk + row[CI["THR"]] + row[CI["GAJI13"]]
            row[CI["TOTAL"]] = row[CI["LAIN"]]
            monthly.append(tuple(row))
        out.append(dict(nip=r["Nip"].strip(), nama=(r["Nama"] or "").strip(), jenis="DPRD",
                        opd=dprd_opd, unit="ANGGOTA DPRD", kd_opd=dprd_kd, pangkat="", masker0=0, masker1=0, bup=0, pensiun="",
                        jumlah=1, mulai="", awal=1, akhir=1, masuk=0, keluar=0, monthly=Monthly(monthly)))
    return out, notes


def simulate_multi(D, P):
    """Hitung semua tahun dalam rentang. Mengembalikan {tahun: (hasil, catatan)}."""
    P = replace(P, tahun0=P.tahun0 or P.tahun)
    return {y: simulate(D, replace(P, tahun=y)) for y in P.years()}


def totals(res, key=None, month=None):
    """Jumlahkan hasil. key: fungsi(emp)->label. Mengembalikan {label: [jumlah per kolom]}."""
    acc = {}
    n = len(COLS)
    for r in res:
        lab = key(r) if key else "Total"
        a = acc.setdefault(lab, [0] * n + [0])
        has = False
        for i, m in enumerate(r["monthly"]):
            if m is None or (month is not None and i != month):
                continue
            has = True
            for j in range(n):
                a[j] += m[j]
        if has:
            a[n] += r.get("jumlah", 1)
    return acc


def validate(D):
    """Hitung ulang bulan dasar dengan rumus mesin dan bandingkan dengan data SIMDA asli."""
    tot_sim = tot_act = 0
    tot_b_sim = tot_b_act = 0
    bad = 0
    for e in D.emps:
        c = _comp(e, e["gapok0"], 1.0)
        act = ival(e["KOTOR"])
        tot_sim += c["KOTOR"]
        tot_act += act
        tot_b_sim += c["BERSIH"]
        tot_b_act += ival(e["BERSIH"])
        if abs(c["KOTOR"] - act) > 1000:
            bad += 1
    return dict(n=len(D.emps), kotor_sim=tot_sim, kotor_act=tot_act, bersih_sim=tot_b_sim,
                bersih_act=tot_b_act, beda=bad)
