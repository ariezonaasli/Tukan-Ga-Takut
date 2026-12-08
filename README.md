# Tukan Ga Takut
Tools Perhitungan Gaji Tahun Berikut
# <img src="https://img.shields.io/badge/SI%20Ga%20Takut-Sistem%20Gaji%20Tahun%20Berikut-2ea44f?style=for-the-badge" />

<div align="center">

**Tools proyeksi dan perhitungan anggaran belanja pegawai tahun mendatang berbasis desktop**  
Dikembangkan oleh **BPKAD Kabupaten Blitar**

---

![Platform](https://img.shields.io/badge/Platform-Windows-0078D6?style=flat-square&logo=windows)
![Language](https://img.shields.io/badge/Language-Python-3776AB?style=flat-square&logo=python)
![Database](https://img.shields.io/badge/Database-SQLite-003B57?style=flat-square&logo=sqlite)
![License](https://img.shields.io/badge/Lisensi-Pemerintah%20Kab.%20Blitar-green?style=flat-square)

</div>

---

## 📋 Deskripsi

**Tukan Ga Takut** (Tools perhitungan Gaji Tahun Berikut) adalah tools desktop untuk memproyeksikan dan menghitung **anggaran belanja pegawai** (gaji, tunjangan, iuran) untuk tahun anggaran mendatang. tools ini digunakan oleh Badan Pengelolaan Keuangan dan Aset Daerah (BPKAD) Kabupaten Blitar dalam menyusun APBD.

---

## ✨ Fitur Utama

| Fitur | Deskripsi |
|-------|-----------|
| 📊 **Perhitungan Gaji** | Proyeksi gaji per tahun, bulan, jenis pegawai, dan SKPD |
| 📈 **Anggaran per Rekening** | Format laporan realisasi per SKPD |
| 👤 **Perubahan Pegawai** | Kelola data tambah, keluar, dan mutasi pegawai |
| 📥 **Impor Data Pegawai** | Import dari file Excel (.xls / .xlsx) |
| 🗄️ **Impor Data SQL / PSC** | Perbarui database dari file .sql atau .psc TASPEN |
| 📤 **Download Data & Template** | Unduh data pegawai saat ini atau template kosong |
| 🗂️ **Pemetaan SKPD** | Partisi gaji ke SKPD induk |
| ✅ **Catatan & Validasi** | Asumsi dan pengecekan model perhitungan |

---

## 🖥️ Tampilan Aplikasi

### Dashboard Utama
<img src="https://github.com/ariezonaasli/Tukan-Ga-Takut/blob/main/DASHBOARD.jpg" width="800"/>

> Menampilkan ringkasan data: **10.414 pegawai aktif**, data dasar **Database Oktober 2026**, dan **1.687 PPPK paruh waktu**.

### Modul Perhitungan Gaji
<img src="https://github.com/ariezonaasli/Tukan-Ga-Takut/blob/main/MENU.jpg" width="800"/>

> Konfigurasi asumsi perhitungan meliputi kenaikan gapok PNS/PPPK, kenaikan tunjangan, THR, gaji ke-13, dan proyeksi pensiun.

### Hasil Ekspor Excel — Anggaran per Rekening per SKPD
<img src="https://github.com/ariezonaasli/Tukan-Ga-Takut/blob/main/exel.png" width="800"/>

> Laporan anggaran rekening belanja pegawai seluruh SKPD se-Kabupaten Blitar, disajikan per bulan dalam format Excel.

---

## ⚙️ Asumsi Perhitungan

Aplikasi mendukung konfigurasi asumsi berikut:

- **Tahun proyeksi** — tahun anggaran yang dihitung
- **Kenaikan Gapok PNS / PPPK** — persentase kenaikan gaji pokok
- **Kenaikan Tunjangan** — persentase kenaikan tunjangan
- **Kenaikan DPRD** — persentase kenaikan tunjangan DPRD
- **Hitung THR** — bulan pencairan THR
- **Hitung Gaji ke-13** — bulan pencairan gaji ke-13
- **Keluarkan pegawai pensiun (BUP)** — otomatis keluarkan pegawai yang memasuki batas usia pensiun
- **PPPK naik berkala** — kenaikan berkala berdasarkan tabel masa kerja
- **CPNS jadi PNS** — estimasi bulan pengangkatan CPNS menjadi PNS

---

## 📊 Output Laporan

Aplikasi menghasilkan laporan dalam format **Microsoft Excel (.xlsx)** meliputi:

- 📋 Rekapitulasi **Per Tahun**
- 📅 Rincian **Per Bulan**
- 👥 Breakdown **Per Jenis Pegawai** (PNS, PPPK, CPNS, DPRD)
- 🏢 Rincian **Per SKPD**
- 🔑 Detail **Per Rekening Belanja**
- 📆 Matriks **SKPD × Tahun**
- 👤 Data **Per Pegawai**

---

## 🚀 Cara Penggunaan

### 1. Persiapan Database
```
- Siapkan file database gaji (.db) dari SI Gapok BPKAD
- Atau impor dari file .sql / .psc TASPEN
```

### 2. Jalankan Aplikasi
```
- Buka SI_Gapok.exe
- Pilih file database pada menu Pengaturan
```

### 3. Konfigurasi Asumsi
```
- Buka menu Perhitungan Gaji
- Atur parameter: tahun, kenaikan gapok, THR, gaji ke-13, dll
- Klik tombol HITUNG
```

### 4. Ekspor Hasil
```
- Ekspor Excel → laporan seluruh SKPD
- Ekspor per SKPD → laporan per satuan kerja
- Kenaikan per item → rincian kenaikan masing-masing komponen
```

---

## 📁 Struktur File

```
TukanGaTakut/
├── SI_Gapok.exe              # Executable utama
├── app.py                    # Entry point aplikasi
├── engine.py                 # Mesin kalkulasi gaji
├── laporan.py                # Modul cetak/ekspor laporan
├── excel_io.py               # Baca/tulis file Excel
├── import_dump.py            # Impor database SQL/PSC
├── lisensi.py                # Manajemen lisensi
├── psc2sql.py                # Konversi PSC ke SQL
├── slim.py                   # Utilitas pendukung
├── pengaturan.json           # Konfigurasi aplikasi
├── tampilan.json             # Konfigurasi UI
├── Template_Data_Pegawai.xlsx # Template impor data pegawai
├── logo_34.png               # Logo aplikasi (34px)
├── logo_44.png               # Logo aplikasi (44px)
└── logo_96.png               # Logo aplikasi (96px)
```

---

## 🔐 Lisensi & Hak Akses

```
Dilisensikan kepada : Pemerintah Kabupaten Blitar
ID Lisensi          : D9BD0DE4
Pengelola           : SI Gapok © BPKAD Kabupaten Blitar
```

> ⚠️ Aplikasi ini merupakan **perangkat lunak milik Pemerintah Kabupaten Blitar**.  
> Penggunaan, penggandaan, atau distribusi tanpa izin dari BPKAD Kabupaten Blitar dilarang.

---

## 👨‍💻 Pengembang

**Badan Pengelolaan Keuangan dan Aset Daerah (BPKAD)**  
Kabupaten Blitar, Jawa Timur

---

<div align="center">

*SI Ga Takut — Proyeksi Gaji Lebih Akurat, Anggaran Lebih Terencana*

</div>
