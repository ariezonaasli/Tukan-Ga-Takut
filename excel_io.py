"""Template, impor/ekspor data pegawai dan perubahan (tambah / keluar) via Excel."""
import copy
import datetime as dt

import engine as E

HEADERS = ["NIP", "Nama", "Jenis", "SKPD", "Unit Kerja", "Golongan", "Masa Kerja", "Gaji Pokok",
           "Istri", "Anak", "Tunj Jabatan", "Tunj Fungsional", "Tunj Umum", "Tunj Khusus", "Tunj Beras", "Tunj Pajak",
           "Tgl Lahir", "BUP", "TMT KGB Terakhir", "TMT CPNS"]
CHG_HEADERS = ["Aksi", "TMT (YYYY-MM)", "Jumlah", "Keterangan"] + HEADERS
HINT = {
    "NIP": "wajib, teks", "Nama": "wajib", "Jenis": "PNS / CPNS / PPPK / Pejabat Negara / DPRD",
    "SKPD": "wajib, nama SKPD (puskesmas/sekolah/kelurahan tulis SKPD induknya)",
    "Unit Kerja": "opsional: puskesmas, sekolah, kelurahan, dll.",
    "Golongan": "PNS: 1A-4E, PPPK: 1-17", "Masa Kerja": "tahun masa kerja golongan (angka)",
    "Gaji Pokok": "Rp/bulan; kosong = ambil dari tabel gaji",
    "Istri": "jumlah istri/suami (0 atau 1)", "Anak": "jumlah anak tertanggung (0-2 dihitung)",
    "Tunj Jabatan": "Rp/bulan: eselon/struktural", "Tunj Fungsional": "Rp/bulan: fungsional/guru",
    "Tunj Umum": "Rp/bulan (fungsional umum)", "Tunj Khusus": "Rp/bulan: langka/terpencil/khusus",
    "Tunj Beras": "Rp/bulan; kosong = otomatis per jiwa", "Tunj Pajak": "Rp/bulan; kosong = otomatis (PNS)",
    "Tgl Lahir": "tanggal (untuk pensiun)", "BUP": "tahun; kosong = 58",
    "TMT KGB Terakhir": "tanggal (untuk KGB berikutnya)", "TMT CPNS": "tanggal; untuk CPNS & cadangan KGB",
}


def _row(**kw):
    m = {h.lower().replace(" ", "_"): v for h, v in kw.items()}
    return [m.get(h.lower().replace(" ", "_")) for h in HEADERS]


SAMPLE = [
    _row(nip="196501011990031001", nama="CONTOH PNS", jenis="PNS", skpd="DINAS KESEHATAN", unit_kerja="PUSKESMAS CONTOH",
         golongan="3C", masa_kerja=20, istri=1, anak=2, tunj_jabatan=0, tgl_lahir="1965-01-01", bup=58,
         tmt_kgb_terakhir="2024-03-01", tmt_cpns="1990-03-01"),
    _row(nip="199001012020012001", nama="CONTOH PPPK", jenis="PPPK", skpd="DINAS PENDIDIKAN DAERAH",
         unit_kerja="UPT SMP NEGERI CONTOH", golongan="9", masa_kerja=3, istri=0, anak=0, tunj_umum=180000,
         tgl_lahir="1990-01-01", bup=58, tmt_cpns="2023-09-01"),
    _row(nip="D1202400000000001", nama="CONTOH DPRD", jenis="DPRD", skpd="ANGGOTA DPRD", gaji_pokok=4700000),
]
CHG_SAMPLE = [
    ["TAMBAH", "2027-01", 25, "Formasi PPPK 2027 (25 orang)"] +
    _row(nip="", nama="PPPK baru (contoh)", jenis="PPPK", skpd="DINAS PENDIDIKAN DAERAH", unit_kerja="UPT SMP NEGERI CONTOH",
         golongan="9", masa_kerja=0, istri=0, anak=0, tunj_umum=180000, bup=58, tmt_cpns="2027-01-01"),
    ["KELUAR", "2026-07", 1, "Meninggal / pindah (contoh)"] + _row(nip="196501011990031001"),
]
KEL = {"PNS": "2", "CPNS": "2", "PPPK": "4"}
JENIS_OK = {"PNS", "CPNS", "PPPK", "PEJABAT NEGARA", "DPRD"}


# ---------------------------------------------------------------- util
def _date(v):
    if v is None or v == "":
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    s = str(v).strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d", "%d.%m.%Y"):
        try:
            return dt.datetime.strptime(s[:10], fmt).date()
        except ValueError:
            pass
    raise ValueError("tanggal tidak dikenali: %r" % (v,))


def _ym(v):
    """'2027-01' / tanggal / '01/2027' -> date hari pertama bulan."""
    if v is None or str(v).strip() == "":
        raise ValueError("TMT kosong (isi YYYY-MM)")
    if isinstance(v, (dt.date, dt.datetime)):
        return dt.date(v.year, v.month, 1)
    s = str(v).strip()
    try:
        if len(s) >= 7 and s[4] == "-":
            return dt.date(int(s[:4]), int(s[5:7]), 1)
        if len(s) == 7 and s[2] == "/":
            return dt.date(int(s[3:7]), int(s[:2]), 1)
    except ValueError:
        pass
    d = _date(s)
    return dt.date(d.year, d.month, 1)


def _int(v, default=None):
    if v is None or str(v).strip() == "":
        return default
    if isinstance(v, (int, float)):
        return int(round(v))
    s = str(v).strip().replace("Rp", "").replace(" ", "")
    if s.count(",") == 1 and s.count(".") == 0:
        s = s.replace(",", ".")
    else:
        s = s.replace(".", "").replace(",", ".")
    return int(round(float(s)))


def _sdate(d):
    return d.strftime("%Y-%m-%d") if d else None


def _style_header(ws, row=1):
    from openpyxl.styles import Font, PatternFill, Alignment
    for c in ws[row]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2D6A4F")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _hint_row(ws, hints, row=2):
    from openpyxl.styles import Font, Alignment
    ws.append(hints)
    for c in ws[row]:
        c.font = Font(italic=True, color="7F7F7F", size=8)
        c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[row].height = 48


# ---------------------------------------------------------------- template / ekspor
def emp_to_row(e):
    """Baris Excel dari pegawai database (untuk ekspor data yang bisa diperbarui)."""
    kd = str(e["kd_jns_peg"])
    jenis = "PPPK" if kd == "4" else ("Pejabat Negara" if kd == "1" else ("CPNS" if str(e["KDSTAPEG"]) == "3" else "PNS"))
    return [e["NIP"], (e["NAMA"] or "").strip(), jenis, e["opd"], e["unit"], e["pk"], e["masker0"], e["gapok0"],
            1 if E.ival(e["JISTRI"]) > 0 else 0, min(E.ival(e["JANAK"]), 2), e["jab_a"], e["jab_f"], e["umum0"], e["jab_k"],
            e["beras0"], e["tjpajak0"], e["TGLLHR"] or e["mTGLLHR"], e["bup"], e["mTMTKGB"], e["mTMTCAPEG"]]


def write_workbook(path, base_ym, beras=72420, emps=None, dprd=None, changes=None):
    """Tulis workbook: Pegawai, Perubahan, Pengaturan, Petunjuk. emps=None -> contoh."""
    from openpyxl import Workbook
    from openpyxl.worksheet.datavalidation import DataValidation
    wb = Workbook()
    ws = wb.active
    ws.title = "Pegawai"
    ws.append(HEADERS)
    _style_header(ws)
    _hint_row(ws, [HINT[h] for h in HEADERS])
    if emps is None:
        for r in SAMPLE:
            ws.append(r)
    else:
        for e in emps:
            ws.append(emp_to_row(e))
        for r in dprd or []:
            ws.append([r["Nip"].strip(), (r["Nama"] or "").strip(), "DPRD", "ANGGOTA DPRD", "", None, None,
                       E.ival(r["Kotor"])] + [None] * 10)
    for i, w in enumerate([22, 30, 16, 36, 30, 10, 11, 14, 7, 7, 14, 14, 12, 12, 12, 12, 12, 7, 16, 12], 1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = w
    ws.freeze_panes = "C3"
    last = max(ws.max_row + 2000, 5000)
    for h in ("Gaji Pokok", "Tunj Jabatan", "Tunj Fungsional", "Tunj Umum", "Tunj Khusus", "Tunj Beras", "Tunj Pajak"):
        col = ws.cell(1, HEADERS.index(h) + 1).column_letter
        for row in range(3, ws.max_row + 1):
            ws[f"{col}{row}"].number_format = "#,##0"
    for row in range(3, ws.max_row + 1):
        ws[f"A{row}"].number_format = "@"
    dv = DataValidation(type="list", formula1='"PNS,CPNS,PPPK,Pejabat Negara,DPRD"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"C3:C{last}")

    pc = wb.create_sheet("Perubahan")
    pc.append(CHG_HEADERS)
    _style_header(pc)
    _hint_row(pc, ["TAMBAH / KELUAR / MUTASI", "bulan mulai berlaku", "jumlah orang (TAMBAH tanpa NIP)", "catatan bebas"] +
              [HINT[h] for h in HEADERS])
    rows = changes_to_rows(changes) if changes else ([] if emps is not None else CHG_SAMPLE)
    for r in rows:
        pc.append(r)
    for i, w in enumerate([10, 14, 12, 34] + [22, 30, 16, 36, 30, 10, 11, 14, 7, 7, 14, 14, 12, 12, 12, 12, 12, 7, 16, 12], 1):
        pc.column_dimensions[pc.cell(1, i).column_letter].width = w
    pc.freeze_panes = "E3"
    dv2 = DataValidation(type="list", formula1='"TAMBAH,KELUAR,MUTASI"', allow_blank=True)
    pc.add_data_validation(dv2)
    dv2.add("A3:A5000")
    dv3 = DataValidation(type="list", formula1='"PNS,CPNS,PPPK,Pejabat Negara"', allow_blank=True)
    pc.add_data_validation(dv3)
    dv3.add("G3:G5000")

    st = wb.create_sheet("Pengaturan")
    st.append(["Pengaturan", "Nilai", "Keterangan"])
    st.append(["Bulan data dasar (YYYY-MM)", base_ym, "Bulan data gaji yang dipakai sebagai posisi awal (KGB & pensiun dihitung sesudah bulan ini)"])
    st.append(["Tunjangan beras per jiwa (Rp)", beras, "Dipakai jika kolom Tunj Beras kosong. Jiwa = pegawai + istri + anak (maks 2)"])
    st.append(["Estimasi tunjangan pajak PNS", "Ya", "Ya = kolom Tunj Pajak yang kosong diisi estimasi dari rata-rata data SIMDA; Tidak = 0"])
    _style_header(st)
    st.column_dimensions["A"].width = 34
    st.column_dimensions["B"].width = 14
    st.column_dimensions["C"].width = 100

    pt = wb.create_sheet("Petunjuk")
    for line in [
        "PETUNJUK PENGISIAN",
        "SHEET 'Pegawai' = data pegawai dasar (posisi pada bulan data dasar). Isi mulai baris 3 (hapus contoh). Baris 2 hanya keterangan.",
        "  - Kolom wajib: NIP, Nama, Jenis, SKPD. PNS/CPNS/PPPK: isi Golongan + Masa Kerja (atau isi Gaji Pokok langsung).",
        "  - Jenis: PNS, CPNS (gaji pokok 80%), PPPK, Pejabat Negara, DPRD. DPRD: isi 'Gaji Pokok' = penghasilan kotor per bulan.",
        "  - Gaji Pokok boleh kosong; diambil dari tabel gaji (golongan + masa kerja). Tunjangan keluarga, BPJS, JKK, JKM, IWP otomatis.",
        "  - TPP tidak dihitung. Tgl Lahir & BUP -> pensiun otomatis. TMT KGB Terakhir -> KGB PNS berikutnya (tiap 2 tahun).",
        "  - SKPD = SKPD induk (pegawai puskesmas -> DINAS KESEHATAN; nama puskesmas ditulis di Unit Kerja).",
        "SHEET 'Perubahan' = penambahan dan pengurangan pegawai di masa depan (mutasi). Isi mulai baris 3.",
        "  - Aksi TAMBAH: pegawai/formasi baru. TMT = bulan mulai digaji. Jumlah = banyaknya orang yang sama (tanpa NIP boleh).",
        "    Isi kolom data pegawai seperti di sheet Pegawai (minimal Jenis, SKPD, Golongan, Masa Kerja atau Gaji Pokok).",
        "  - Aksi KELUAR: pegawai dihentikan gajinya mulai TMT (pensiun dini, meninggal, pindah, berhenti). Isi NIP saja.",
        "  - Aksi MUTASI: pegawai pindah SKPD mulai TMT. Isi NIP dan SKPD baru (Unit Kerja baru opsional). Gaji dihitung di SKPD lama sampai bulan sebelum TMT.",
        "  - Pensiun karena BUP dihitung otomatis dari Tgl Lahir; tidak perlu dicatat lagi di sini.",
        "Tanggal ditulis sebagai tanggal Excel atau teks YYYY-MM-DD / DD/MM/YYYY. Simpan lalu 'Impor Excel...' / 'Impor Perubahan...' di aplikasi.",
    ]:
        pt.append([line])
    from openpyxl.styles import Font
    pt["A1"].font = Font(bold=True, size=13)
    pt.column_dimensions["A"].width = 150
    wb.save(path)


def make_template(path, base_ym, beras=72420):
    write_workbook(path, base_ym, beras)


def export_data(path, D, changes=None):
    """Ekspor data pegawai saat ini (database/Excel) ke format template supaya bisa diperbarui di Excel."""
    write_workbook(path, D.base.strftime("%Y-%m"), 72420, emps=D.emps, dprd=D.dprd, changes=changes)


def changes_to_rows(changes):
    rows = []
    for ch in changes:
        d = ch.get("data", {})
        rows.append([ch["aksi"], ch["tmt"], ch.get("jumlah", 1), ch.get("ket", "")] + [d.get(h) for h in HEADERS])
    return rows


# ---------------------------------------------------------------- bangun pegawai dari baris
def build_emp(rowd, D, beras_jiwa=72420, pajak_auto=True):
    """rowd: dict {nama kolom (huruf kecil): nilai}. Mengembalikan dict pegawai (setara baris fgaji)."""
    g = lambda k: rowd.get(k.lower())
    nip = str(g("NIP") or "").strip()
    nama = str(g("Nama") or "").strip()
    jenis = str(g("Jenis") or "").strip().upper()
    if jenis not in JENIS_OK:
        raise ValueError("Jenis '%s' tidak dikenal" % jenis)
    opd = str(g("SKPD") or "").strip() or "-"
    unit = str(g("Unit Kerja") or "").strip() or opd
    if jenis == "DPRD":
        raise ValueError("DPRD hanya didukung di sheet Pegawai")
    gapok_in = _int(g("Gaji Pokok"))
    pk = str(g("Golongan") or "").strip().upper()
    if pk.endswith(".0"):
        pk = pk[:-2]
    masker = _int(g("Masa Kerja"), 0)
    kel = KEL.get(jenis)
    prsn = 80.0 if jenis == "CPNS" else 100.0
    look = D.gapok.get((kel, pk, masker)) if kel else None
    if gapok_in:
        gapok = gapok_in
    elif look:
        gapok = round(look * prsn / 100.0)
    else:
        raise ValueError("gaji pokok tidak ditemukan untuk golongan '%s' masa kerja %s; isi kolom Gaji Pokok" % (pk, masker))
    istri = 1 if (_int(g("Istri"), 0) or 0) > 0 else 0
    anak = min(max(_int(g("Anak"), 0) or 0, 0), 2)
    tji = round(gapok * 0.10) if istri else 0
    tja = round(gapok * 0.02 * anak)
    ja = _int(g("Tunj Jabatan"), 0) or 0
    jf = _int(g("Tunj Fungsional"), 0) or 0
    jk = _int(g("Tunj Khusus"), 0) or 0
    jab = ja + jf + jk
    umum = _int(g("Tunj Umum"), 0) or 0
    beras = _int(g("Tunj Beras"))
    if beras is None:
        beras = beras_jiwa * (1 + istri + anak)
    fam = gapok + tji + tja
    bb = fam + jab + umum
    askes = round(0.04 * min(bb, E.BPJS_CAP))
    kk, km = round(gapok * 0.0024), round(gapok * 0.0072)
    iwp1 = round((0.0325 if jenis == "PPPK" else 0.08) * fam)
    iwp2 = round(0.01 * bb)
    basis = bb + beras + askes + kk + km
    tjp = _int(g("Tunj Pajak"))
    if tjp is None:
        tjp = round(basis * D.pajak_rate) if (pajak_auto and jenis in ("PNS", "CPNS")) else 0
    ppj = tjp if jenis in ("PNS", "CPNS", "PEJABAT NEGARA") else 0
    tgl = _date(g("Tgl Lahir"))
    kgb = _date(g("TMT KGB Terakhir"))
    cap = _date(g("TMT CPNS"))
    bup = _int(g("BUP"))
    z = {k: 0 for k in ["TJSTRUK", "TJGURU", "TJLANGKA", "TJTKD", "TJTERPENCIL", "ttaperap", "TBULAT"]}
    z.update(
        NIP=nip, NAMA=nama, kd_jns_peg={"PNS": "2", "CPNS": "2", "PPPK": "4"}.get(jenis, "1"),
        KDSTAPEG={"PNS": "4", "CPNS": "3", "PPPK": "12"}.get(jenis, "1"), KDPANGKAT=pk, MASKER=masker,
        GAPOK=gapok, PRSNGAPOK=prsn, TJISTRI=tji, TJANAK=tja, TJESELON=ja, TJFUNGSI=jf, TJKHUSUS=jk, TJUMUM=umum, TJBERAS=beras,
        TJPAJAK=tjp, PPAJAK=ppj, TJASKES=askes, PASKES=askes, TJKK=kk, PJKK=kk, TJKM=km, PJKM=km,
        piwp8=iwp1, piwp2=iwp2, PIWP=iwp1 + iwp2, KOTOR=basis + tjp, BERSIH=0,
        POTONGAN=iwp1 + iwp2 + ppj + askes + kk + km, TGLLHR=_sdate(tgl), mTGLLHR=None, mBUP=bup,
        mTMTKGB=_sdate(kgb), mTMTKGBYAD=None, mTMTCAPEG=_sdate(cap), KDSKPD="", KDSATKER="",
        JISTRI=istri, JANAK=anak, _excel=True, _opd=opd, _unit=unit)
    z["_nodate"] = tgl is None
    z["_nocap"] = (jenis == "CPNS" and cap is None)
    return z


def _read_settings(wb, D):
    base, beras, pajak = D.base, 72420, True
    if "Pengaturan" in wb.sheetnames:
        for row in wb["Pengaturan"].iter_rows(min_row=2, values_only=True):
            if not row or not row[0]:
                continue
            k, v = str(row[0]).lower(), row[1]
            try:
                if "bulan data dasar" in k and v:
                    base = _ym(v)
                elif "beras" in k and v is not None:
                    beras = _int(v, 72420)
                elif "pajak" in k and v is not None:
                    pajak = str(v).strip().lower() in ("ya", "y", "yes", "1", "true")
            except (ValueError, TypeError):
                pass
    return base, beras, pajak


def _sheet_rows(wb, name, need):
    ws = wb[name]
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        raise ValueError("Sheet '%s' kosong." % name)
    head = {str(h).strip().lower(): i for i, h in enumerate(rows[0]) if h is not None}
    miss = [h for h in need if h.lower() not in head]
    if miss:
        raise ValueError("Sheet '%s': kolom wajib tidak ada: %s" % (name, ", ".join(miss)))
    for n, r in enumerate(rows[1:], start=2):
        yield n, {h: (r[i] if i < len(r) else None) for h, i in head.items()}


def read_excel(path, D):
    """Baca sheet 'Pegawai' -> (Data baru, daftar catatan)."""
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True)
    if "Pegawai" not in wb.sheetnames:
        raise ValueError("Sheet 'Pegawai' tidak ditemukan. Gunakan template dari aplikasi.")
    base, beras_jiwa, pajak_auto = _read_settings(wb, D)
    emps, dprd, errs, seen = [], [], [], set()
    for n, rd in _sheet_rows(wb, "Pegawai", ("NIP", "Nama", "Jenis", "SKPD")):
        nip = str(rd.get("nip") or "").strip()
        nama = str(rd.get("nama") or "").strip()
        jenis = str(rd.get("jenis") or "").strip().upper()
        if not nip and not nama:
            continue
        if jenis.startswith("PNS / CPNS") or jenis.startswith("PNS/CPNS") or nama.upper().startswith("CONTOH"):
            continue
        if not nip or not nama:
            errs.append("Baris %d: NIP/Nama kosong, dilewati." % n)
            continue
        if jenis not in JENIS_OK:
            errs.append("Baris %d (%s): Jenis '%s' tidak dikenal, dilewati." % (n, nip, jenis))
            continue
        if nip in seen:
            errs.append("Baris %d (%s): NIP ganda, dilewati." % (n, nip))
            continue
        seen.add(nip)
        try:
            if jenis == "DPRD":
                k = _int(rd.get("gaji pokok"))
                if not k:
                    raise ValueError("isi Gaji Pokok = penghasilan kotor bulanan DPRD")
                dprd.append({"Nip": nip, "Nama": nama, "Kotor": k, "Bersih": k})
                continue
            z = build_emp(rd, D, beras_jiwa, pajak_auto)
        except (ValueError, TypeError) as ex:
            errs.append("Baris %d (%s): %s" % (n, nip, ex))
            continue
        if z["_nodate"] and jenis != "PEJABAT NEGARA":
            errs.append("Baris %d (%s): Tgl Lahir kosong -> pensiun tidak dihitung." % (n, nip))
        if z["_nocap"]:
            errs.append("Baris %d (%s): CPNS tanpa TMT CPNS -> tetap 80%% sepanjang tahun." % (n, nip))
        emps.append(z)
    if not emps and not dprd:
        raise ValueError("Tidak ada baris pegawai yang valid di sheet 'Pegawai'.")
    D2 = copy.copy(D)
    D2.emps, D2.base, D2.base_str = emps, base, base.strftime("%Y-%m-%d")
    D2.dprd, D2.dprd_extra, D2.source, D2.keluar = dprd, {"11": {}, "3": {}}, "excel", {}
    D2.beras_jiwa, D2.pajak_auto = beras_jiwa, pajak_auto
    D2._prep()
    return D2, errs


# ---------------------------------------------------------------- slip gaji SIMDA (.xls / .xlsx)
SIMDA_MUST = ("nip", "gapok", "kdpangkat", "tglgaji")


def _read_table_rows(path):
    """Baca semua baris dari .xls/.xlsx. Mengembalikan list sheet: [(nama, header, baris)]."""
    out = []
    if path.lower().endswith(".xls"):
        import xlrd
        wb = xlrd.open_workbook(path)
        for sh in wb.sheets():
            if sh.nrows < 2:
                continue
            h = [str(x).strip().lower() for x in sh.row_values(0)]
            rows = []
            for r in range(1, sh.nrows):
                vals = []
                for c, cell in enumerate(sh.row(r)):
                    if cell.ctype == xlrd.XL_CELL_DATE:
                        try:
                            vals.append(xlrd.xldate_as_datetime(cell.value, wb.datemode).date())
                        except Exception:  # noqa
                            vals.append(None)
                    elif cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                        vals.append(None)
                    else:
                        vals.append(cell.value)
                rows.append(vals)
            out.append((sh.name, h, rows))
    else:
        from openpyxl import load_workbook
        wb = load_workbook(path, data_only=True, read_only=True)
        for ws in wb.worksheets:
            it = ws.iter_rows(values_only=True)
            head = next(it, None)
            if not head:
                continue
            out.append((ws.title, [str(x).strip().lower() if x is not None else "" for x in head], [list(r) for r in it]))
    return out


def is_simda(path):
    try:
        for _n, h, _r in _read_table_rows(path)[:1]:
            return all(k in h for k in SIMDA_MUST)
    except Exception:  # noqa
        return False
    return False


def _sd(v):
    """Nilai tanggal -> 'YYYY-MM-DD' atau None. Serial Excel (angka) ditangani."""
    if v in (None, "", 0, 0.0):
        return None
    if isinstance(v, dt.datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, dt.date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, (int, float)):
        if v < 20000:
            return None
        return (dt.date(1899, 12, 30) + dt.timedelta(days=int(v))).strftime("%Y-%m-%d")
    try:
        return _sdate(_date(v))
    except ValueError:
        return None


def _sv(v):
    return "" if v is None else str(v).strip()


def read_simda(paths, D0):
    """Baca slip gaji SIMDA (PNS dan/atau P3K) -> (Data baru, catatan)."""
    notes, emps, seen = [], [], set()
    months = []
    for path in paths:
        sheets = _read_table_rows(path)
        good = [(n, h, r) for n, h, r in sheets if all(k in h for k in SIMDA_MUST)]
        if not good:
            raise ValueError("%s: bukan format slip gaji SIMDA (kolom nip, gapok, kdpangkat, tglgaji)." % path.split("\\")[-1])
        # pilih sheet yang NIP-nya tidak rusak (angka berformat ilmiah)
        pick = None
        for n, h, r in good:
            ni = h.index("nip")
            if not any(isinstance(x[ni], float) for x in r if len(x) > ni):
                pick = (n, h, r)
                break
        if pick is None:
            pick = good[0]
            notes.append("%s: NIP tersimpan sebagai angka (mungkin terpotong). Simpan kolom NIP sebagai teks." % path.split("\\")[-1])
        elif pick is not good[0]:
            notes.append("%s: memakai sheet '%s' (sheet lain memiliki NIP rusak)." % (path.split("\\")[-1], pick[0]))
        _n, h, rows = pick
        ix = {k: i for i, k in enumerate(h)}
        get = lambda r, k: (r[ix[k]] if k in ix and ix[k] < len(r) else None)
        nfile = 0
        for r in rows:
            nip_raw = get(r, "nip")
            if nip_raw in (None, ""):
                continue
            nip = ("%.0f" % nip_raw) if isinstance(nip_raw, float) else str(nip_raw).strip()
            jt = get(r, "kdjnstrans")
            if jt not in (None, "", 1, 1.0, "1"):
                continue
            if nip in seen:
                notes.append("NIP ganda dilewati: %s" % nip)
                continue
            seen.add(nip)
            stapeg = str(E.ival(get(r, "kdstapeg")))
            kd = {"12": "4", "1": "1", "11": "3"}.get(stapeg, "2")
            if kd == "3":
                continue
            n_ = lambda k: E.ival(get(r, k))
            tgl = _sd(get(r, "tglgaji"))
            if tgl:
                months.append(tgl)
            iwp8, iwp2 = n_("iwp_taspen"), n_("iwp_beban_pegawai")
            if "iwp_taspen" not in ix:  # format lama
                iwp8, iwp2 = n_("piwp8"), n_("piwp2")
            z = {"NIP": nip, "NAMA": _sv(get(r, "nama")), "kd_jns_peg": kd, "KDSTAPEG": stapeg,
                 "KDPANGKAT": _sv(get(r, "kdpangkat")), "MASKER": n_("masker"),
                 "GAPOK": n_("gapok"), "PRSNGAPOK": E.fval(get(r, "prsngapok"), 100.0) or 100.0}
            for k in ("TJISTRI", "TJANAK", "TJESELON", "TJFUNGSI", "TJSTRUK", "TJGURU", "TJLANGKA", "TJTKD", "TJTERPENCIL",
                      "TJKHUSUS", "TJBERAS", "TJPAJAK", "TJASKES", "TJUMUM", "TJKK", "TJKM", "TBULAT", "KOTOR", "BERSIH",
                      "PPAJAK", "PJKK", "PJKM", "POTONGAN"):
                z[k] = n_(k.lower())
            z["ttaperap"] = 0
            z["piwp8"], z["piwp2"] = iwp8, iwp2
            z["PIWP"] = iwp8 + iwp2
            z["PASKES"] = n_("iwp_beban_pembkerja") or z["TJASKES"]
            z["JISTRI"], z["JANAK"] = n_("jistri"), n_("janak")
            z["TGLLHR"] = _sd(get(r, "tgllhr"))
            z["mTGLLHR"] = None
            z["mBUP"] = n_("bup") or None
            z["mTMTKGB"] = _sd(get(r, "tmtkgb"))
            z["mTMTKGBYAD"] = _sd(get(r, "tmtkgbyad"))
            z["mTMTCAPEG"] = _sd(get(r, "tmtcapeg"))
            z["KDSKPD"] = _sv(get(r, "kdskpd"))
            z["KDSATKER"] = _sv(get(r, "kdsatker"))
            z["_nmskpd"] = " ".join(_sv(get(r, "nmskpd")).split())
            z["_nmsatker"] = " ".join(_sv(get(r, "nmsatker")).split())
            emps.append(z)
            nfile += 1
        notes.append("%s: %d pegawai dibaca." % (path.split("\\")[-1], nfile))
    if not emps:
        raise ValueError("Tidak ada baris pegawai (kdjnstrans=1) di file.")
    # pejabat negara & DPRD tidak ada di slip PNS/P3K -> bawa dari database (tetap)
    carry = [e for e in D0.emps if str(e["kd_jns_peg"]) == "1" and e["NIP"] not in seen]
    base = max(pdate_(m) for m in months) if months else D0.base
    D2 = copy.copy(D0)
    D2.emps = emps + [dict(e) for e in carry]
    D2.base, D2.base_str = base, base.strftime("%Y-%m-%d")
    D2.source = "simda"
    D2.keluar = {}
    D2.pajak_auto = True
    D2.beras_jiwa = 72420
    D2._prep()
    if carry:
        notes.append("Dari database dibawa tetap: %d pejabat negara dan %d anggota DPRD (tidak ada di slip PNS/P3K)." % (len(carry), len(D0.dprd)))
    notes.append("Bulan data dasar: %s." % base.strftime("%m/%Y"))
    return D2, notes


def pdate_(s):
    d = E.pdate(s)
    return dt.date(d.year, d.month, 1)


def read_any(paths, D0):
    """Satu atau beberapa file Excel: slip gaji SIMDA (.xls/.xlsx) atau template aplikasi."""
    if all(is_simda(p) for p in paths):
        return read_simda(paths, D0)
    if len(paths) > 1:
        raise ValueError("Pilih satu file template, atau beberapa file slip gaji SIMDA (PNS & P3K).")
    D2, errs = read_excel(paths[0], D0)
    return D2, errs


# ---------------------------------------------------------------- perubahan (tambah / keluar)
def read_changes(path):
    """Baca sheet 'Perubahan' -> (daftar perubahan, catatan)."""
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True)
    if "Perubahan" not in wb.sheetnames:
        raise ValueError("Sheet 'Perubahan' tidak ditemukan.")
    out, errs = [], []
    for n, rd in _sheet_rows(wb, "Perubahan", ("Aksi", "TMT (YYYY-MM)")):
        aksi = str(rd.get("aksi") or "").strip().upper()
        if not aksi or aksi.startswith("TAMBAH ATAU") or str(rd.get("keterangan") or "").upper().startswith("CATATAN BEBAS"):
            continue
        if "(contoh)" in (str(rd.get("keterangan") or "") + str(rd.get("nama") or "")).lower():
            continue
        try:
            if aksi not in ("TAMBAH", "KELUAR", "MUTASI"):
                raise ValueError("Aksi harus TAMBAH, KELUAR atau MUTASI")
            tmt = _ym(rd.get("tmt (yyyy-mm)"))
            jml = max(1, _int(rd.get("jumlah"), 1) or 1)
            data = {}
            for h in HEADERS:
                v = rd.get(h.lower())
                if isinstance(v, (dt.date, dt.datetime)):
                    v = v.strftime("%Y-%m-%d")
                data[h] = v
            if aksi == "MUTASI":
                if not str(data["NIP"] or "").strip() or not str(data.get("SKPD") or "").strip():
                    raise ValueError("MUTASI memerlukan NIP dan SKPD baru")
                data = {"NIP": str(data["NIP"]).strip(), "Nama": data.get("Nama"), "SKPD": str(data["SKPD"]).strip(),
                        "Unit Kerja": data.get("Unit Kerja")}
                jml = 1
            elif aksi == "KELUAR":
                if not str(data["NIP"] or "").strip():
                    raise ValueError("KELUAR memerlukan NIP")
                data = {"NIP": str(data["NIP"]).strip(), "Nama": data.get("Nama")}
                jml = 1
            else:
                if not str(data.get("Jenis") or "").strip():
                    raise ValueError("TAMBAH memerlukan Jenis")
            out.append({"aksi": aksi, "tmt": tmt.strftime("%Y-%m"), "jumlah": jml,
                        "ket": str(rd.get("keterangan") or ""), "data": data})
        except (ValueError, TypeError) as ex:
            errs.append("Baris %d: %s" % (n, ex))
    return out, errs


def apply_changes(D, changes, beras_jiwa=None, pajak_auto=None):
    """Terapkan daftar perubahan ke data dasar. Mengembalikan (Data baru, catatan)."""
    beras_jiwa = beras_jiwa if beras_jiwa is not None else getattr(D, "beras_jiwa", 72420)
    pajak_auto = pajak_auto if pajak_auto is not None else getattr(D, "pajak_auto", True)
    warns = []
    D2 = copy.copy(D)
    keluar = dict(D.keluar)
    adds = []
    nips = {e["NIP"] for e in D.emps}
    base_nips = set(nips)
    mut_done = set()
    clones = []
    for i, ch in enumerate(changes, 1):
        tmt = _ym(ch["tmt"])
        if ch["aksi"] == "TAMBAH":
            rd = {k.lower(): v for k, v in ch["data"].items()}
            try:
                e = build_emp(rd, D, beras_jiwa, pajak_auto)
            except (ValueError, TypeError) as ex:
                warns.append("Perubahan #%d (TAMBAH %s): %s" % (i, ch["data"].get("Nama") or "", ex))
                continue
            if e["NIP"] and e["NIP"] in base_nips:
                warns.append("Perubahan #%d (TAMBAH %s): NIP %s sudah ada di data dasar (mungkin terhitung dua kali; "
                             "hapus baris ini bila pegawai sudah masuk data dasar, atau pakai MUTASI bila pindah SKPD)." %
                             (i, e["NAMA"], e["NIP"]))
            if not e["NIP"]:
                e["NIP"] = "BARU-%03d" % (len(adds) + 1)
            if not e["NAMA"]:
                e["NAMA"] = "Pegawai baru %s" % ch["tmt"]
            if ch.get("jumlah", 1) > 1:
                e["NAMA"] = "%s (%d orang)" % (e["NAMA"], ch["jumlah"])
            if not e["mTMTCAPEG"]:
                e["mTMTCAPEG"] = _sdate(tmt)
            e["start"], e["jumlah"] = tmt, max(1, int(ch.get("jumlah", 1)))
            adds.append(e)
            nips.add(e["NIP"])
        elif ch["aksi"] == "MUTASI":
            nip = str(ch["data"].get("NIP") or "").strip()
            src = next((x for x in list(D.emps) + adds if x["NIP"] == nip), None)
            if src is None:
                warns.append("Perubahan #%d (MUTASI %s): NIP tidak ditemukan." % (i, nip))
                continue
            if nip in mut_done:
                warns.append("Perubahan #%d (MUTASI %s): hanya satu mutasi per NIP yang didukung; baris ini dilewati." % (i, nip))
                continue
            mut_done.add(nip)
            c = dict(src)
            skpd = str(ch["data"].get("SKPD") or "").strip()
            c.update(_excel=True, _opd=skpd, _unit=str(ch["data"].get("Unit Kerja") or "").strip() or skpd,
                     _mut=True, start=tmt, jumlah=src.get("jumlah", 1))
            clones.append(c)
            old = keluar.get(nip)
            keluar[nip] = tmt if (old is None or tmt < old) else old
        else:
            nip = str(ch["data"].get("NIP") or "").strip()
            if nip not in nips:
                warns.append("Perubahan #%d (KELUAR %s): NIP tidak ditemukan." % (i, nip))
                continue
            old = keluar.get(nip)
            keluar[nip] = tmt if (old is None or tmt < old) else old
    adds = adds + clones
    D2.emps = list(D.emps) + adds
    D2.keluar = keluar
    D2.mutasi_nip = set(mut_done)
    D2._prep(adds)
    return D2, warns
