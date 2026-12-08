"""Membuat database ringkas (gaji.db) dari database hasil impor dump SQL.

Hanya data yang dipakai aplikasi: gaji induk bulan dasar, gaji THR/ke-13 terakhir per pegawai,
tabel gaji pokok, SKPD/satker, BUP, dan DPRD. Ukuran jauh lebih kecil sehingga aplikasi cepat dibuka.
"""
import os
import sqlite3

import engine as E

SMALL = ["gapok_tbl", "bup_ind_tbl", "skpd_tbl", "satker_tbl", "fgaji_dprd", "stapeg_tbl"]
MST_COLS = ["NIP", "TMTKGB", "TMTKGBYAD", "TMTCAPEG", "BUP", "TGLLHR"]
TAX_COLS = ["KDJNSTRANS", "TGLGAJI", "NIP", "GAPOK", "TJISTRI", "TJANAK", "TJBERAS", "TJUMUM", "TJPAJAK"] + E.FIXED_JAB


def build(src, dst, log=print):
    if os.path.exists(dst):
        os.remove(dst)
    con = sqlite3.connect(dst)
    con.execute("attach database ? as s", (src,))
    cols = [r[1] for r in con.execute("pragma s.table_info(fgaji)")]
    keep = [c for c in cols if c in E.KEEP_RAW or c in TAX_COLS]
    cl = ", ".join('"%s"' % c for c in keep)
    # bulan dasar: sama dengan aturan Data (bulan induk dengan >= 50% baris maksimum)
    rows = con.execute("select TGLGAJI, count(*) from s.fgaji where KDJNSTRANS='1' group by 1").fetchall()
    mx = max(r[1] for r in rows)
    base = max(r[0] for r in rows if r[1] >= 0.5 * mx)
    log("Bulan dasar: %s" % base)
    con.execute("create table fgaji as select %s from s.fgaji where TGLGAJI=? and KDJNSTRANS='1'" % cl, (base,))
    tc = ", ".join('"%s"' % c for c in TAX_COLS)
    tf = ", ".join('f."%s"' % c for c in TAX_COLS)
    con.execute("insert into fgaji (%s) select %s from s.fgaji f join (select NIP n, KDJNSTRANS k, max(TGLGAJI) m from s.fgaji "
                "where KDJNSTRANS in ('3','11') group by 1, 2) x on f.NIP=x.n and f.KDJNSTRANS=x.k and f.TGLGAJI=x.m "
                "where f.KDJNSTRANS in ('3','11')" % (tc, tf))
    mc = ", ".join('m."%s"' % c for c in MST_COLS)
    con.execute("create table mstpegawai as select %s from s.mstpegawai m where m.NIP in (select NIP from fgaji where KDJNSTRANS='1')" % mc)
    for t in SMALL:
        try:
            con.execute('create table "%s" as select * from s."%s"' % (t, t))
        except sqlite3.Error:
            pass
    con.execute('create table if not exists "bup_ind_tbl" ("Nip", "bup", "tmt", "sk")')
    con.execute("create index ix_f on fgaji(KDJNSTRANS, TGLGAJI)")
    con.execute("create index ix_m on mstpegawai(NIP)")
    con.commit()
    con.execute("detach database s")
    con.execute("vacuum")
    con.close()
    log("Database ringkas: %.1f MB" % (os.path.getsize(dst) / 1e6))


if __name__ == "__main__":
    import sys
    build(sys.argv[1], sys.argv[2])
