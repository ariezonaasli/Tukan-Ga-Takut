"""Impor tabel inti dari dump MySQL (.sql) ke SQLite lokal (data.db).

Pemakaian:
    python import_dump.py <path-dump.sql> [data.db]

fgaji hanya diambil untuk baris dengan TGLGAJI tahun >= FGAJI_MIN_YEAR.
"""
import re
import sqlite3
import sys
import os

TABLES = [
    "mstpegawai", "fgaji", "gapok_tbl", "pangkat_tbl", "skpd_tbl", "eselon_tbl",
    "fungsional_tbl", "stapeg_tbl", "jenis_peg", "bup_ind_tbl", "tmt_tabel",
    "fgaji_dprd", "skpd_konv_tbl", "skpd_simda", "satker_tbl",
]
FGAJI_MIN_YEAR = 2025
YEAR_FILTERED = {"fgaji", "fgaji_dprd"}

INS = re.compile(r"^INSERT INTO `(\w+)` VALUES ", re.I)
CREATE = re.compile(r"^CREATE TABLE `(\w+)`")
COL = re.compile(r"^\s+`(\w+)`\s+(\w+)")


def parse_values(s):
    """Parse '(a,b,...),(...);' menjadi list of tuple. Mendukung string ber-escape."""
    rows, row, i, n = [], None, 0, len(s)
    while i < n:
        c = s[i]
        if row is None:
            if c == "(":
                row = []
            i += 1
            continue
        if c in " ,":
            i += 1
        elif c == "'":
            j, buf = i + 1, []
            while True:
                ch = s[j]
                if ch == "\\":
                    nx = s[j + 1]
                    buf.append({"n": "\n", "r": "\r", "t": "\t", "0": "\0"}.get(nx, nx))
                    j += 2
                elif ch == "'":
                    if j + 1 < n and s[j + 1] == "'":
                        buf.append("'")
                        j += 2
                    else:
                        break
                else:
                    buf.append(ch)
                    j += 1
            row.append("".join(buf))
            i = j + 1
        elif c == ")":
            rows.append(tuple(row))
            row = None
            i += 1
        else:
            j = i
            while s[j] not in ",)":
                j += 1
            tok = s[i:j].strip()
            row.append(None if tok.upper() == "NULL" else tok)
            i = j
    return rows


def run(src, dst, log=print):
    """Impor dump `src` ke SQLite `dst`. `log(teks)` dipanggil untuk laporan progres."""
    if os.path.exists(dst):
        os.remove(dst)
    db = sqlite3.connect(dst)
    cols = {}
    cur_create = None
    counts = {t: 0 for t in TABLES}
    total = os.path.getsize(src)
    done = 0
    nxt = 0
    with open(src, "r", encoding="latin-1", errors="replace") as f:
        for line in f:
            done += len(line) + 1
            if done >= nxt:
                log("Membaca dump... %d%%" % (done * 100 // max(total, 1)))
                nxt = done + total // 50
            if line.startswith("CREATE TABLE"):
                m = CREATE.match(line)
                cur_create = m.group(1) if m and m.group(1) in TABLES else None
                if cur_create:
                    cols[cur_create] = []
                continue
            if cur_create:
                if line.startswith(")"):
                    names = cols[cur_create]
                    db.execute("DROP TABLE IF EXISTS %s" % cur_create)
                    db.execute("CREATE TABLE %s (%s)" % (cur_create, ",".join('"%s"' % c for c in names)))
                    cur_create = None
                else:
                    m = COL.match(line)
                    if m:
                        cols[cur_create].append(m.group(1))
                continue
            m = INS.match(line)
            if not m:
                continue
            t = m.group(1)
            if t not in TABLES or t not in cols:
                continue
            if t in YEAR_FILTERED:
                ys = line[m.end() + 2:m.end() + 6]
                if not ys.isdigit() or int(ys) < FGAJI_MIN_YEAR:
                    continue
            rows = parse_values(line[m.end():])
            ncol = len(cols[t])
            rows = [r for r in rows if len(r) == ncol]
            if rows:
                db.executemany("INSERT INTO %s VALUES (%s)" % (t, ",".join("?" * ncol)), rows)
                counts[t] += len(rows)
    db.execute("CREATE INDEX IF NOT EXISTS ix_fg ON fgaji(TGLGAJI, NIP)")
    db.execute("CREATE INDEX IF NOT EXISTS ix_mp ON mstpegawai(NIP)")
    db.commit()
    db.close()
    log("Selesai. " + ", ".join("%s=%d" % (t, c) for t, c in counts.items()))
    return counts


def run_psc(src, dst, log=print):
    """Impor tabel inti langsung dari cadangan Navicat .psc (ekspor TASPEN/SIMDA) ke SQLite `dst`."""
    import psc2sql
    if os.path.exists(dst):
        os.remove(dst)
    db = sqlite3.connect(dst)
    counts = {t: 0 for t in TABLES}
    total = os.path.getsize(src)
    last = [-1]

    def prog(t, st):
        pct = st.compressed_pos * 100 // max(total, 1)
        if pct != last[0]:
            last[0] = pct
            log("Membaca cadangan... %d%% (%s)" % (pct, t.name))
    for t, rows in psc2sql.iter_tables(src, set(TABLES), prog):
        if not t.is_table:
            continue
        names = [c for c, _ in t.cols]
        if len(names) != t.ncol:
            continue
        db.execute("DROP TABLE IF EXISTS %s" % t.name)
        db.execute("CREATE TABLE %s (%s)" % (t.name, ",".join('"%s"' % c for c in names)))
        ti = names.index("TGLGAJI") if (t.name in YEAR_FILTERED and "TGLGAJI" in names) else None
        ins = "INSERT INTO %s VALUES (%s)" % (t.name, ",".join("?" * t.ncol))
        batch = []
        for r in rows:
            if ti is not None:
                ys = (r[ti] or "")[:4]
                if not ys.isdigit() or int(ys) < FGAJI_MIN_YEAR:
                    continue
            batch.append(r)
            if len(batch) >= 5000:
                db.executemany(ins, batch)
                counts[t.name] += len(batch)
                batch = []
        if batch:
            db.executemany(ins, batch)
            counts[t.name] += len(batch)
    missing = [t for t in ("mstpegawai", "fgaji") if not counts.get(t)]
    if missing:
        db.close()
        raise ValueError("Cadangan tidak berisi tabel/data yang diperlukan: " + ", ".join(missing))
    db.execute("CREATE INDEX IF NOT EXISTS ix_fg ON fgaji(TGLGAJI, NIP)")
    db.execute("CREATE INDEX IF NOT EXISTS ix_mp ON mstpegawai(NIP)")
    db.commit()
    db.close()
    log("Selesai. " + ", ".join("%s=%d" % (t, c) for t, c in counts.items()))
    return counts


def main():
    src = sys.argv[1]
    dst = sys.argv[2] if len(sys.argv) > 2 else os.path.join(os.path.dirname(os.path.abspath(__file__)), "data.db")
    run(src, dst, lambda s: None if s.startswith("Membaca") else print(s))


if __name__ == "__main__":
    main()
