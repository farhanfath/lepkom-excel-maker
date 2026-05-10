# Spreadsheet Maker — Kursus Pengulangan

Automation tool untuk generate spreadsheet penilaian kursus pengulangan (remedial) secara otomatis dari satu file master. Output berupa 4 file `.xlsx` terpisah per turunan materi, sudah terstruktur dan siap diisi oleh asisten.

---

## Demo

![Demo App](demo/demo-app.png)

> Pilih file master → klik Generate → spreadsheet langsung terbuat di folder output bertimestamp.

---

## Fitur

- Membaca data PJ, asisten, dan praktikan dari satu master spreadsheet
- Mendistribusikan praktikan secara merata ke tiap asisten
- Generate 4 spreadsheet output (DBMS, DESKTOP, WEB, NETWORK) masing-masing berisi:
  - Sheet **Penilaian** — tabel per asisten dengan kolom Pert1-8, Act, Ujian 1-3
  - Sheet **Absen Asisten** — grid kehadiran per tanggal
- Highlight kuning otomatis untuk kolom Pert1-8 pada praktikan **ULANG UJIAN**
- Output folder dinamis dengan nama tanggal & jam generate (`DD-MM-YYYY_HH-MM-SS`)
- UI desktop untuk kemudahan penggunaan

---

## Struktur File

```
spreadsheet-maker/
├── app.py        # UI desktop (recommended)
├── main.py       # Core logic, bisa dijalankan via CLI
├── output/       # Hasil generate (dibuat otomatis)
│   └── 09-05-2025_19-30-00/
│       ├── Pengulangan Turunan DBMS.xlsx
│       ├── Pengulangan Turunan WEB.xlsx
│       └── Pengulangan Turunan NETWORK.xlsx
```

---

## Requirements

- Python 3.8+
- `pandas`
- `openpyxl`

Install dependencies:
```bash
pip install pandas openpyxl
```

---

## Format Master Spreadsheet

File input harus berupa `.xlsx` dengan **2 sheet**:

### Sheet 1 — `Jadwal Asisten`
Berisi tabel organisasi dengan kolom per turunan materi:

| | Turunan DBMS | Turunan DESKTOP | Turunan WEB | Turunan Network |
|---|---|---|---|---|
| PJ Penilai | Nama PJ | ... | ... | ... |
| Asisten | Nama Asisten | ... | ... | ... |
| Asisten | Nama Asisten | ... | ... | ... |

Sheet ini juga harus mengandung **rentang tanggal** kloter, contoh: `(23 - 28 JUNI 2025)`

### Sheet 2 — `Data Pengulangan`
Berisi list praktikan dengan kolom:

| NO | NPM | NAMA | KELAS | MATERI KURSUS | TURUNAN MATERI | SEMESTER | KATEGORI PENGULANGAN |
|---|---|---|---|---|---|---|---|

- **TURUNAN MATERI**: `TURUNAN DBMS` / `TURUNAN DESKTOP` / `TURUNAN WEB` / `TURUNAN NETWORK`
- **KATEGORI PENGULANGAN**: `ULANG UJIAN` / `ULANG KURSUS`

> 1 praktikan bisa memiliki lebih dari 1 baris jika mengulang lebih dari 1 materi kursus.

---

## Cara Penggunaan

### Opsi 1 — UI Desktop (Recommended)

```bash
python app.py
```

1. Klik **Browse** → pilih file master `.xlsx`
2. Klik **Generate Spreadsheet**
3. Pantau progress di log area
4. File hasil tersimpan otomatis di `output/DD-MM-YYYY_HH-MM-SS/`

### Opsi 2 — Command Line

```bash
python main.py <path_master.xlsx> [output_dir]
```

Contoh:
```bash
python main.py "JADWAL PENGULANGAN KLOTER 3.xlsx"
python main.py "JADWAL PENGULANGAN KLOTER 3.xlsx" hasil_kloter3
```

---

## Logika Distribusi Praktikan

Praktikan dibagi merata ke tiap asisten. Sisa pembagian ditambahkan ke asisten terakhir.

| Total Praktikan | Jumlah Asisten | Distribusi |
|---|---|---|
| 12 | 3 | 4 \| 4 \| 4 |
| 16 | 3 | 5 \| 5 \| 6 |
| 10 | 3 | 3 \| 3 \| 4 |

---

## Keterangan Output

| Warna | Arti |
|---|---|
| Kuning (Pert1-8) | Praktikan **ULANG UJIAN** — kolom pertemuan tidak perlu diisi |
| Normal | Praktikan **ULANG KURSUS** — semua kolom aktif |

Nilai yang diinput asisten:
- `-` → tidak mengerjakan Pre/Post test
- `0` → tidak mengerjakan activity
- Nilai activity: kelipatan 10, maksimal 100
- Nilai Post test & Ujian diambil dari Moodle
