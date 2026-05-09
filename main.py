import os
import re
import sys
from datetime import datetime, timedelta

import pandas as pd
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

YELLOW        = PatternFill("solid", fgColor="FFFF00")
ASISTEN_FILL  = PatternFill("solid", fgColor="2E75B6")
COL_HDR_FILL  = PatternFill("solid", fgColor="BDD7EE")
ABSEN_HDR_FILL= PatternFill("solid", fgColor="D6E4F0")

BOLD          = Font(bold=True)
BOLD_WHITE    = Font(bold=True, color="FFFFFF")
CENTER        = Alignment(horizontal="center", vertical="center")
WRAP_CENTER   = Alignment(horizontal="center", vertical="center", wrap_text=True)

_THIN = Side(border_style="thin", color="000000")
TABLE_BORDER  = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)


def apply_border(ws, row, col_start, col_end):
    for col in range(col_start, col_end + 1):
        ws.cell(row, col).border = TABLE_BORDER

MONTH_ID = {
    "JANUARI": 1, "FEBRUARI": 2, "MARET": 3, "APRIL": 4,
    "MEI": 5, "JUNI": 6, "JULI": 7, "AGUSTUS": 8,
    "SEPTEMBER": 9, "OKTOBER": 10, "NOVEMBER": 11, "DESEMBER": 12,
}
MONTH_NAME = {v: k.capitalize() for k, v in MONTH_ID.items()}
MATERI_ORDER = ["DBMS", "DESKTOP", "WEB", "NETWORK"]


def extract_dates(text):
    match = re.search(r"(\d+)\s*[-–]\s*(\d+)\s+(\w+)\s+(\d{4})", text.upper())
    if not match:
        return None
    d1, d2, mon_str, yr = (
        int(match.group(1)), int(match.group(2)),
        match.group(3), int(match.group(4)),
    )
    month = MONTH_ID.get(mon_str)
    if not month:
        return None
    start = datetime(yr, month, d1)
    return [start + timedelta(days=i) for i in range(d2 - d1 + 1)]


def parse_master(filepath):
    xl = pd.ExcelFile(filepath)
    df_j = pd.read_excel(xl, sheet_name="Jadwal Asisten", header=None)
    df_d = pd.read_excel(xl, sheet_name="Data Pengulangan", header=0)

    col_map = {1: "DBMS", 2: "DESKTOP", 3: "WEB", 4: "NETWORK"}
    org = {m: {"pj": None, "asisten": []} for m in MATERI_ORDER}
    dates = None

    for _, row in df_j.iterrows():
        label = str(row.iloc[0]).strip().upper() if pd.notna(row.iloc[0]) else ""
        if "PJ" in label:
            for col, materi in col_map.items():
                v = row.iloc[col] if col < len(row) else None
                if pd.notna(v) and str(v).strip():
                    org[materi]["pj"] = str(v).strip()
        elif "ASISTEN" in label:
            for col, materi in col_map.items():
                v = row.iloc[col] if col < len(row) else None
                if pd.notna(v) and str(v).strip():
                    org[materi]["asisten"].append(str(v).strip())

        if dates is None:
            for cell in row:
                if pd.notna(cell):
                    dates = extract_dates(str(cell))
                    if dates:
                        break

    if dates is None:
        dates = extract_dates(os.path.basename(filepath))

    df_d.columns = [str(c).strip().upper() for c in df_d.columns]
    return org, df_d, dates


def distribute(students, n):
    base, rem = len(students) // n, len(students) % n
    groups, idx = [], 0
    for i in range(n):
        count = base + (rem if i == n - 1 else 0)
        groups.append(students[idx: idx + count])
        idx += count
    return groups


def build_penilaian(ws, materi, pj, asisten_groups):
    # ── Header section ──────────────────────────────────────────
    ws["A1"] = "Link Gmeet"
    ws["A1"].font = BOLD
    ws["F1"] = f"Pengulangan Turunan {materi}"
    ws["F1"].font = Font(bold=True, size=13)
    ws["A2"] = "Tidak ada"
    ws["A3"] = f"PJ : {pj or '-'}"
    ws["A3"].font = BOLD

    row = 5

    for asisten_name, students in asisten_groups:
        # ── Asisten sub-header ───────────────────────────────────
        for col in range(1, 19):
            c = ws.cell(row, col)
            c.fill = ASISTEN_FILL
            c.font = BOLD_WHITE
            c.border = TABLE_BORDER

        ws.cell(row, 1).value = f"Asisten : {asisten_name}"

        for i, label in enumerate(
            ["Pert1", "Pert2", "Pert3", "Pert4", "Pert5", "Pert6", "Pert7", "Pert8"], 6
        ):
            c = ws.cell(row, i)
            c.value = label
            c.alignment = CENTER

        ws.cell(row, 15).value = "Ujian"
        ws.cell(row, 15).alignment = CENTER
        row += 1

        # ── Column headers ───────────────────────────────────────
        col_headers = [
            "Nama", "NPM", "Kelas", "Materi", "Pengulangan",
            "Post test", "Post test", "Post test", "Post test",
            "Post test", "Post test", "Post test", "Post test",
            "Act", "Ujian 1", "Ujian 2", "Ujian 3", "Act",
        ]
        for col, h in enumerate(col_headers, 1):
            c = ws.cell(row, col)
            c.value = h
            c.font = BOLD
            c.fill = COL_HDR_FILL
            c.alignment = WRAP_CENTER
            c.border = TABLE_BORDER
        row += 1

        # ── Student rows ─────────────────────────────────────────
        for s in students:
            kategori = str(s.get("KATEGORI PENGULANGAN", "")).strip().upper()
            ujian_only = "UJIAN" in kategori and "KURSUS" not in kategori

            ws.cell(row, 1).value = s.get("NAMA", "")
            ws.cell(row, 2).value = str(s.get("NPM", ""))
            ws.cell(row, 3).value = s.get("KELAS", "")
            ws.cell(row, 4).value = s.get("MATERI KURSUS", "")
            ws.cell(row, 5).value = s.get("KATEGORI PENGULANGAN", "")

            for col in range(1, 19):
                c = ws.cell(row, col)
                c.border = TABLE_BORDER
                if col in range(6, 14) and ujian_only:
                    c.fill = YELLOW
                    if col == 6:
                        c.comment = Comment("Hanya Ujian", "System")

            row += 1

        row += 1  # blank separator between asisten sections

    # ── Keterangan ───────────────────────────────────────────────
    ws.cell(row, 7).value = "Keterangan"
    ws.cell(row, 7).font = BOLD
    row += 1
    ws.cell(row, 7).value = "-"
    ws.cell(row, 8).value = "Tidak mengerjakan Pre/Post test"
    ws.cell(row, 12).value = "Nilai act yang diinput"
    row += 1
    ws.cell(row, 7).value = "0"
    ws.cell(row, 8).value = "Tidak mengerjakan act"
    ws.cell(row, 12).value = "kelipatan 10 (MAX 100)"
    row += 1
    ws.cell(row, 7).value = (
        "Nilai Pre Test, Post Test, dan Ujian 1, 2, 3 dilihat dari moodle"
    )

    # ── Column widths ────────────────────────────────────────────
    widths = {
        "A": 30, "B": 13, "C": 8, "D": 28, "E": 16,
        "F": 10, "G": 10, "H": 10, "I": 10,
        "J": 10, "K": 10, "L": 10, "M": 10,
        "N": 8, "O": 10, "P": 10, "Q": 10, "R": 8,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width


def build_absen(ws, pj, asisten_names, dates):
    date_str = ""
    n_dates = len(dates) if dates else 0
    last_col = 2 + n_dates  # B + dates columns

    if dates:
        d1, d2 = dates[0], dates[-1]
        date_str = f"{d1.day} - {d2.day} {MONTH_NAME[d2.month]} {d2.year}"

    # ── Title ────────────────────────────────────────────────────
    ws["A1"] = f"Absen asisten pengulangan tanggal {date_str}"
    ws["A1"].font = Font(bold=True, size=12)

    # ── Date header row ──────────────────────────────────────────
    ws.cell(2, 1).value = "Role"
    ws.cell(2, 1).font = BOLD
    ws.cell(2, 1).fill = ABSEN_HDR_FILL
    ws.cell(2, 1).alignment = CENTER
    ws.cell(2, 1).border = TABLE_BORDER

    ws.cell(2, 2).value = "Nama"
    ws.cell(2, 2).font = BOLD
    ws.cell(2, 2).fill = ABSEN_HDR_FILL
    ws.cell(2, 2).alignment = CENTER
    ws.cell(2, 2).border = TABLE_BORDER

    for i, d in enumerate(dates or []):
        c = ws.cell(2, 3 + i)
        c.value = d
        c.number_format = "DD MMM YYYY"
        c.font = BOLD
        c.fill = ABSEN_HDR_FILL
        c.alignment = WRAP_CENTER
        c.border = TABLE_BORDER

    # ── PJ row ───────────────────────────────────────────────────
    def fill_row(r, role, name):
        ws.cell(r, 1).value = role
        ws.cell(r, 1).font = BOLD
        ws.cell(r, 1).alignment = CENTER
        ws.cell(r, 1).border = TABLE_BORDER

        ws.cell(r, 2).value = name
        ws.cell(r, 2).border = TABLE_BORDER

        for j in range(n_dates):
            c = ws.cell(r, 3 + j)
            c.value = "✅" if name else None
            c.alignment = CENTER
            c.border = TABLE_BORDER

    fill_row(3, "PJ Penilai", pj or "-")

    # ── Asisten rows (always 4 slots) ────────────────────────────
    for i in range(4):
        name = asisten_names[i] if i < len(asisten_names) else None
        fill_row(4 + i, "Asisten", name)

    # ── Column widths ────────────────────────────────────────────
    ws.column_dimensions["A"].width = 15
    ws.column_dimensions["B"].width = 32
    from openpyxl.utils import get_column_letter
    for i in range(n_dates):
        ws.column_dimensions[get_column_letter(3 + i)].width = 15


def generate(master_path, output_dir="output"):
    os.makedirs(output_dir, exist_ok=True)
    org, df, dates = parse_master(master_path)

    print(f"Dates detected: {dates[0].strftime('%d %b %Y') if dates else 'none'} "
          f"– {dates[-1].strftime('%d %b %Y') if dates else 'none'}")

    for materi in MATERI_ORDER:
        pj = org[materi]["pj"]
        asisten_list = org[materi]["asisten"]

        if not pj and not asisten_list:
            print(f"[SKIP] {materi} — no PJ or asisten assigned")
            continue

        mask = df["TURUNAN MATERI"].str.upper().str.contains(materi, na=False)
        students = df[mask].to_dict("records")

        if not students:
            print(f"[WARN] {materi} — no students found, generating empty template")

        n = len(asisten_list) or 1
        groups = distribute(students, n)
        asisten_groups = list(zip(asisten_list or ["(Asisten)"], groups))

        wb = Workbook()
        ws_p = wb.active
        ws_p.title = "Penilaian"
        ws_a = wb.create_sheet("Absen Asisten")

        build_penilaian(ws_p, materi, pj, asisten_groups)
        build_absen(ws_a, pj, asisten_list, dates)

        fname = f"Pengulangan Turunan {materi}.xlsx"
        fpath = os.path.join(output_dir, fname)
        wb.save(fpath)
        print(f"[OK]   Generated: {fpath}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python main.py <master.xlsx> [output_dir]")
        sys.exit(1)

    master = sys.argv[1]
    out_dir = sys.argv[2] if len(sys.argv) > 2 else "output"
    generate(master, out_dir)
