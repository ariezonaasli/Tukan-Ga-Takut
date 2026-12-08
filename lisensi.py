"""Verifikasi lisensi SI Gapok (tanda tangan RSA-2048 / SHA-256).

Lisensi (lisensi.key) hanya dapat diterbitkan oleh penggagas aplikasi yang memegang kunci privat.
Aplikasi ini hanya berisi kunci PUBLIK, sehingga bisa memeriksa keaslian lisensi tetapi tidak bisa membuatnya.
"""
import base64
import datetime
import hashlib
import json
import os

PUBLIC_N = int("c4295dd8d85118841212d238d9e2f11d33c811f1226c0095c05490c2273de14d5305b2178b793879d4116bc259a114d7e2d4dba1bd0456ff66b4742bd942bee9a194b202e157418ea2bc6d1b9cb6475817b5bce06f029c0a05271051be3442000703ba2825cfe17bb9d3d11203e1fe5fb41fc9a58d76c3f72aa200dfcc0c11b03f4017579b27256434d64c57fef28db1eccd78808958b7909d60a6815363835f4a00540cd6c108595ef92729c730cb590f7a0a2a40bdeee5a0a956f2349d215d0087efd1d36cd5073e02db9a13df247fa87c38a12bcddd673a1f22fca12e3eb67288f3e029399b5ef94f2d17de6d2f973a46ffc81493d33181b811e6b42c7785", 16)
PUBLIC_E = 65537
_PREFIX = bytes.fromhex("3031300d060960864801650304020105000420")

PENGGAGAS = "Badan Pengelolaan Keuangan dan Aset Daerah Kabupaten Blitar"
HAK_CIPTA = "Hak cipta (c) 2026 " + PENGGAGAS + ". Seluruh hak dilindungi."


def kode_mesin():
    """Kode komputer ini (untuk lisensi yang dikunci ke satu komputer), mis. 'A1B2-C3D4-E5F6'."""
    guid = ""
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Cryptography", 0,
                            winreg.KEY_READ | getattr(winreg, "KEY_WOW64_64KEY", 0)) as k:
            guid = winreg.QueryValueEx(k, "MachineGuid")[0]
    except Exception:  # noqa
        import uuid
        guid = str(uuid.getnode())
    h = hashlib.sha256(("sigapok|" + guid).encode()).hexdigest().upper()[:12]
    return "-".join(h[i:i + 4] for i in (0, 4, 8))


def _em(data, nbytes):
    h = _PREFIX + hashlib.sha256(data).digest()
    return b"\x00\x01" + b"\xff" * (nbytes - len(h) - 3) + b"\x00" + h


def periksa(path):
    """Kembalikan (sah: bool, info: dict, pesan: str)."""
    if not os.path.exists(path):
        return False, {}, "Belum ada berkas lisensi (lisensi.key)."
    try:
        with open(path, encoding="utf-8") as f:
            o = json.load(f)
        raw, sig = base64.b64decode(o["data"]), base64.b64decode(o["ttd"])
        nbytes = (PUBLIC_N.bit_length() + 7) // 8
        if pow(int.from_bytes(sig, "big"), PUBLIC_E, PUBLIC_N).to_bytes(nbytes, "big") != _em(raw, nbytes):
            return False, {}, "Lisensi tidak sah (tanda tangan tidak cocok)."
        info = json.loads(raw.decode("utf-8"))
    except Exception:  # noqa
        return False, {}, "Berkas lisensi rusak atau bukan berkas lisensi SI Gapok."
    if info.get("mesin") and info["mesin"] != kode_mesin():
        return False, info, "Lisensi ini untuk komputer lain (kode %s). Kode komputer ini: %s." % (info["mesin"], kode_mesin())
    if info.get("sampai"):
        try:
            if datetime.date.today() > datetime.date.fromisoformat(info["sampai"]):
                return False, info, "Lisensi berakhir pada %s." % info["sampai"]
        except ValueError:
            return False, info, "Tanggal lisensi tidak valid."
    return True, info, "Lisensi sah."


KETENTUAN = """LISENSI PENGGUNAAN PERANGKAT LUNAK "SI GAPOK"
(Aplikasi Perkiraan Perhitungan Gaji Tahun Yang Akan Datang)

""" + HAK_CIPTA + """

1. KEPEMILIKAN
   Perangkat lunak ini beserta kode sumber, rumus perhitungan, struktur data, dan tampilannya adalah
   ciptaan dan milik penggagas: """ + PENGGAGAS + """. Perangkat lunak ini DILISENSIKAN, bukan dijual.

2. IZIN PENGGUNAAN
   Perangkat lunak hanya boleh digunakan oleh instansi yang tercantum pada berkas lisensi (lisensi.key),
   sesuai batas waktu dan komputer yang tertera pada lisensi tersebut.

3. YANG DILARANG tanpa izin tertulis dari penggagas
   a. menyalin, menyebarkan, menjual, menyewakan, atau memberikan perangkat lunak kepada instansi/pihak lain;
   b. menggunakan perangkat lunak di instansi lain yang belum memiliki lisensi sendiri;
   c. membongkar, merekayasa balik, memodifikasi, atau membuat karya turunan dari perangkat lunak;
   d. menghapus, mengubah, atau menghindari mekanisme lisensi, pernyataan hak cipta, maupun identitas penggagas;
   e. membuat atau menyebarkan berkas lisensi palsu.

4. CARA MEMINTA IZIN
   Instansi lain yang ingin memakai aplikasi ini wajib mengajukan permohonan kepada penggagas dengan
   menyebutkan nama instansi dan kode komputer (lihat tab Lisensi). Penggagas dapat menetapkan syarat,
   jangka waktu, dan biaya (bila ada), kemudian menerbitkan berkas lisensi.key.

5. PENYESUAIAN TAMPILAN
   Pada instalasi yang berlisensi, pengguna boleh mengganti logo, nama aplikasi, nama kepanjangan, dan footer
   melalui menu Pengaturan. Pernyataan "SI Gapok (c) BPKAD Kabupaten Blitar" dan keterangan lisensi
   pada dashboard tetap ditampilkan.

6. HASIL PERKIRAAN DAN TANPA JAMINAN
   Hasil perhitungan berupa PERKIRAAN berdasarkan data dan asumsi yang dimasukkan pengguna. Pengguna wajib
   memeriksa kembali hasilnya sebelum dipakai untuk penganggaran. Perangkat lunak disediakan "apa adanya"
   tanpa jaminan apa pun; penggagas tidak bertanggung jawab atas kerugian akibat penggunaannya.

7. PENCABUTAN
   Pelanggaran terhadap ketentuan ini dapat mengakibatkan pencabutan lisensi dan tindakan sesuai peraturan
   perundang-undangan yang berlaku, termasuk UU Hak Cipta.
"""
