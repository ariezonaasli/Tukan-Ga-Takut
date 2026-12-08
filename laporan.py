"""Laporan anggaran per SKPD x rekening belanja x bulan (format Laporan Realisasi)."""
import engine as E

# (nama rekening, kolom engine)
REKENING = [
    ("Belanja Gaji Pokok", ("GAPOK",)),
    ("Belanja Tunjangan Keluarga", ("TJISTRI", "TJANAK")),
    ("Belanja Tunjangan Jabatan", ("TJJABATAN",)),
    ("Belanja Tunjangan Fungsional", ("TJFUNGSI",)),
    ("Belanja Tunjangan Fungsional Umum", ("TJUMUM",)),
    ("Belanja Tunjangan Beras", ("TJBERAS",)),
    ("Belanja Tunjangan PPh/Tunjangan Khusus", ("TJPAJAK", "TJKHUSUS")),
    ("Belanja Pembulatan Gaji", ("TBULAT",)),
    ("Belanja Iuran Jaminan Kesehatan", ("TJASKES",)),
    ("Belanja Iuran Jaminan Kecelakaan Kerja", ("TJKK",)),
    ("Belanja Iuran Jaminan Kematian", ("TJKM",)),
]
DPRD_REK = "Belanja Gaji dan Tunjangan DPRD"
SUFIX = {"PNS": "PNS", "PPPK": "PPPK", "Pejabat Negara": "KDH/WKDH", "DPRD": "DPRD"}


def build(res, key=lambda r: r["opd"]):
    """-> {skpd: {nama_rekening: [12 bulan]}}"""
    out = {}
    for r in res:
        suf = SUFIX.get(r["jenis"], "PNS")
        d = out.setdefault(key(r), {})
        for m, row in enumerate(r["monthly"]):
            if not row:
                continue
            if r["jenis"] == "DPRD":
                nm = DPRD_REK
                d.setdefault(nm, [0] * 12)[m] += row[E.CI["LAIN"]]
                continue
            for rek, cols in REKENING:
                v = sum(row[E.CI[c]] for c in cols)
                if v:
                    d.setdefault("%s %s" % (rek, suf), [0] * 12)[m] += v
    return out


def rows_laporan(res, key=lambda r: r["opd"]):
    """Baris layout laporan: tiap SKPD = baris induk (jumlah), lalu rekening (urut abjad)."""
    data = build(res, key)
    rows = []
    for skpd in sorted(data):
        recs = data[skpd]
        tot = [sum(v[m] for v in recs.values()) for m in range(12)]
        rows.append((skpd, sum(tot), tot, True))
        for nm in sorted(recs):
            rows.append((nm, sum(recs[nm]), recs[nm], False))
    gt = [sum(sum(v[m] for v in recs.values()) for recs in data.values()) for m in range(12)]
    rows.append(("TOTAL SELURUH SKPD", sum(gt), gt, True))
    return rows


def rows_flat(res, key=lambda r: r["opd"]):
    data = build(res, key)
    rows = []
    for skpd in sorted(data):
        for nm in sorted(data[skpd]):
            v = data[skpd][nm]
            rows.append([skpd, nm, sum(v)] + v)
    return rows
