"""Pembaca cadangan Navicat MySQL (.psc) -- format ekspor database TASPEN/SIMDA -- tanpa memerlukan Navicat/MySQL.

Format (hasil analisis): seluruh berkas dikompres zlib. Isi terdekompresi:
  * blok kepala (nama database, charset),
  * daftar tabel mulai offset 2064: [panjang u32][isi]; isi = nama tabel (192 byte) + jumlah baris (u32)
    + offset data (u32) + jumlah kolom (u32) ... + teks CREATE TABLE,
  * data tiap tabel (berurutan): baris demi baris, tiap kolom = [panjang u32][byte]; panjang 0xFFFFFFFF = NULL.

Pemakaian:
    python psc2sql.py berkas.psc [keluaran.sql]
"""
import os
import re
import struct
import sys
import zlib

U32 = struct.Struct("<I")
NUM_TYPES = {"tinyint", "smallint", "mediumint", "int", "integer", "bigint", "decimal", "numeric", "float", "double", "real"}
NUM_RE = re.compile(r"^-?\d+(\.\d+)?([eE][-+]?\d+)?$")
COL_RE = re.compile(r"^\s+`([^`]+)`\s+(\w+)", re.M)


class Stream:
    """Pembaca berkas .psc terkompresi secara streaming (tanpa memuat 1,6 GB sekaligus)."""

    def __init__(self, path, chunk=1 << 20):
        self.f = open(path, "rb")
        self.size = os.path.getsize(path)
        self.d = zlib.decompressobj()
        self.buf = b""
        self.i = 0
        self.base = 0          # offset terdekompresi dari buf[0]
        self.eof = False
        self.chunk = chunk

    def close(self):
        self.f.close()

    @property
    def pos(self):
        return self.base + self.i

    @property
    def compressed_pos(self):
        return self.f.tell()

    def _more(self, n):
        if self.i:
            self.buf = self.buf[self.i:]
            self.base += self.i
            self.i = 0
        parts = [self.buf]
        have = len(self.buf)
        while have < n and not self.eof:
            c = self.f.read(self.chunk)
            if not c:
                x = self.d.flush()
                self.eof = True
            else:
                x = self.d.decompress(c)
            parts.append(x)
            have += len(x)
        self.buf = b"".join(parts)
        if have < n:
            raise EOFError("Berkas .psc terpotong atau rusak.")

    def read(self, n):
        if len(self.buf) - self.i < n:
            self._more(n)
        x = self.buf[self.i:self.i + n]
        self.i += n
        return x

    def skip_to(self, off):
        while self.pos < off:
            self.read(min(off - self.pos, 1 << 22))

    def field(self):
        if len(self.buf) - self.i < 4:
            self._more(4)
        n = U32.unpack_from(self.buf, self.i)[0]
        self.i += 4
        if n == 0xFFFFFFFF:
            return None
        if len(self.buf) - self.i < n:
            self._more(n)
        v = self.buf[self.i:self.i + n]
        self.i += n
        return v


def _text(b):
    if b is None:
        return None
    try:
        return b.decode("utf-8")
    except UnicodeDecodeError:
        return b.decode("latin-1")


class Table:
    def __init__(self, name, rows, off, ncol, create):
        self.name, self.rows, self.off, self.ncol, self.create = name, rows, off, ncol, create
        self.cols = COL_RE.findall(create) if create else []     # [(nama, tipe)]

    @property
    def is_table(self):
        return bool(self.create) and self.create.lstrip().upper().startswith("CREATE TABLE")


def read_catalog(st):
    """Baca daftar tabel (struktur). Stream berada tepat di awal data tabel pertama setelah ini."""
    head = st.read(2064)
    first = U32.unpack_from(head, 0)[0]
    if first != 1111 and head[4:6] != b"\x09\x01":
        raise ValueError("Bukan berkas cadangan Navicat (.psc) yang dikenali.")
    tables, data_start = [], None
    while data_start is None or st.pos < data_start:
        L = U32.unpack_from(st.read(4), 0)[0]
        p = st.read(L)
        name = _text(p[:192].split(b"\x00")[0])
        rows, _, off, _, ncol = struct.unpack_from("<IIIII", p, 192)
        m = re.search(rb"CREATE [^\x00]+", p)
        create = _text(m.group()) if m else ""
        tables.append(Table(name, rows, off, ncol, create))
        if data_start is None:
            data_start = off
    return tables


def read_rows(st, t):
    """Generator baris (list nilai str/None) satu tabel; stream harus berada di awal data tabel itu."""
    f, n = st.field, t.ncol
    for _ in range(t.rows):
        yield [_text(f()) for _ in range(n)]


def iter_tables(path, want=None, progress=None):
    """Hasilkan (Table, generator_baris). Tabel yang tidak diminta (want) dilewati cepat."""
    st = Stream(path)
    try:
        tables = read_catalog(st)
        tables.sort(key=lambda t: t.off)
        for k, t in enumerate(tables):
            end = tables[k + 1].off if k + 1 < len(tables) else None
            st.skip_to(t.off)
            if want is not None and t.name not in want:
                if end is not None:
                    st.skip_to(end)
                if progress:
                    progress(t, st)
                continue
            yield t, read_rows(st, t)
            if end is not None:
                st.skip_to(end)          # jaga posisi bila generator tidak dihabiskan
            if progress:
                progress(t, st)
    finally:
        st.close()


# ---------------- keluaran SQL ----------------
_ESC = {"\\": "\\\\", "'": "\\'", "\n": "\\n", "\r": "\\r", "\0": "\\0", "\x1a": "\\Z"}
_ESC_RE = re.compile(r"[\\'\n\r\0\x1a]")


def _lit(v, numeric):
    if v is None:
        return "NULL"
    if numeric and NUM_RE.match(v):
        return v
    return "'" + _ESC_RE.sub(lambda m: _ESC[m.group()], v) + "'"


def convert(src, dst, log=print, batch_bytes=1_000_000):
    """Konversi .psc -> skrip .sql (gaya mysqldump). Mengembalikan {tabel: jumlah_baris}."""
    total = os.path.getsize(src)
    counts = {}
    last = [-1]

    def prog(t, st):
        pct = st.compressed_pos * 100 // max(total, 1)
        if pct != last[0]:
            last[0] = pct
            log("Mengonversi... %d%% (%s)" % (pct, t.name))
    with open(dst, "w", encoding="utf-8", newline="\n") as out:
        out.write("-- Dikonversi dari cadangan Navicat (.psc) oleh SI Gapok\n-- Sumber: %s\n" % os.path.basename(src))
        out.write("/*!40101 SET NAMES utf8mb4 */;\nSET FOREIGN_KEY_CHECKS=0;\nSET UNIQUE_CHECKS=0;\n\n")
        for t, rows in iter_tables(src, None, prog):
            if not t.is_table:
                out.write("-- (dilewati, bukan tabel): %s\n\n" % t.name)
                list(rows)
                continue
            out.write("DROP TABLE IF EXISTS `%s`;\n%s;\n\n" % (t.name, t.create.rstrip().rstrip(";")))
            num = [ty.lower() in NUM_TYPES for _, ty in t.cols]
            if len(num) != t.ncol:
                num = [False] * t.ncol
            n = 0
            cur, size = [], 0
            for r in rows:
                s = "(" + ",".join(_lit(v, num[i]) for i, v in enumerate(r)) + ")"
                cur.append(s)
                size += len(s)
                n += 1
                if size >= batch_bytes:
                    out.write("INSERT INTO `%s` VALUES %s;\n" % (t.name, ",".join(cur)))
                    cur, size = [], 0
            if cur:
                out.write("INSERT INTO `%s` VALUES %s;\n" % (t.name, ",".join(cur)))
            out.write("\n")
            counts[t.name] = n
        out.write("SET FOREIGN_KEY_CHECKS=1;\n")
    log("Selesai. %d tabel, %d baris." % (len(counts), sum(counts.values())))
    return counts


def main():
    if len(sys.argv) < 2:                      # diklik dua kali: tampilkan jendela pilih berkas
        import tkinter as tk
        from tkinter import filedialog, messagebox
        r = tk.Tk()
        r.withdraw()
        src = filedialog.askopenfilename(title="Pilih cadangan TASPEN (.psc)", filetypes=[("Cadangan Navicat", "*.psc")])
        if not src:
            return
        dst = os.path.splitext(src)[0] + ".sql"
        try:
            convert(src, dst, lambda s: None)
            messagebox.showinfo("Selesai", "Berhasil dikonversi:\n" + dst)
        except Exception as ex:  # noqa
            messagebox.showerror("Gagal", str(ex))
        return
    src = sys.argv[1]
    dst = sys.argv[2] if len(sys.argv) > 2 else os.path.splitext(src)[0] + ".sql"
    convert(src, dst, lambda s: print("\r" + s, end="", flush=True))
    print("\nTersimpan:", dst)


if __name__ == "__main__":
    main()
