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


TITLE_FILL  = PatternFill("solid", fgColor="1A56A0")
LABEL_FILL  = PatternFill("solid", fgColor="D6E4F0")
KET_FILL    = PatternFill("solid", fgColor="EBF3FB")
RED_FILL    = PatternFill("solid", fgColor="FF0335")


def _merge(ws, r1, c1, r2, c2, value="", font=None, fill=None, alignment=None, border=None):
    ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
    cell = ws.cell(r1, c1)
    cell.value = value
    if font:      cell.font      = font
    if fill:      cell.fill      = fill
    if alignment: cell.alignment = alignment
    if border:    cell.border    = border
    # Apply border to all cells in merge so outer edges render correctly
    if border:
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                ws.cell(r, c).border = border
    return cell


def build_penilaian(ws, materi, pj, asisten_groups):
    # ── Header rows 1-3 ─────────────────────────────────────────
    # Row 1: "Link Gmeet" label (A:E) | Title (F:R) — title spans rows 1-3
    _merge(ws, 1, 1, 1, 5, "Link Gmeet",
           font=Font(bold=True, color="FFFFFF"), fill=ASISTEN_FILL,
           alignment=CENTER, border=TABLE_BORDER)
    _merge(ws, 1, 6, 3, 18, f"Pengulangan Turunan {materi}",
           font=Font(bold=True, size=15, color="FFFFFF"), fill=TITLE_FILL,
           alignment=CENTER, border=TABLE_BORDER)
    ws.row_dimensions[1].height = 15
    ws.row_dimensions[2].height = 15
    ws.row_dimensions[3].height = 15

    # Row 2: Gmeet value (A:E) | title continues (F:R, already merged)
    _merge(ws, 2, 1, 2, 5, "Tidak ada",
           font=Font(italic=True, color="555555"), fill=LABEL_FILL,
           alignment=CENTER, border=TABLE_BORDER)

    # Row 3: PJ (A:E) | title continues (F:R, already merged)
    _merge(ws, 3, 1, 3, 5, f"PJ : {pj or '-'}",
           font=BOLD, fill=LABEL_FILL,
           alignment=Alignment(horizontal="left", vertical="center", indent=1),
           border=TABLE_BORDER)

    row = 5

    for asisten_name, students in asisten_groups:
        # ── Asisten sub-header ───────────────────────────────────
        # Fill + border semua kolom dulu
        for col in range(1, 19):
            c = ws.cell(row, col)
            c.fill = ASISTEN_FILL
            c.font = BOLD_WHITE
            c.border = TABLE_BORDER

        # Nama asisten → merge A:E
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
        ws.cell(row, 1).value = f"Asisten : {asisten_name}"
        ws.cell(row, 1).alignment = Alignment(
            horizontal="center", vertical="center", indent=1)

        # Pert1–Pert7 (col 6–12), masing-masing
        for i, label in enumerate(
            ["Pert1", "Pert2", "Pert3", "Pert4", "Pert5", "Pert6", "Pert7"], 6
        ):
            ws.cell(row, i).value = label
            ws.cell(row, i).alignment = CENTER

        # Pert8 → merge M:N (col 13–14)
        ws.merge_cells(start_row=row, start_column=13, end_row=row, end_column=14)
        ws.cell(row, 13).value = "Pert8"
        ws.cell(row, 13).alignment = CENTER

        # Ujian → merge O:R (col 15–18)
        ws.merge_cells(start_row=row, start_column=15, end_row=row, end_column=18)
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
                if col in range(6, 15) and ujian_only:
                    c.fill = YELLOW
                    if col == 6:
                        c.comment = Comment("Hanya Ujian", "System")

            row += 1

        row += 1  # blank separator between asisten sections

    # ── Keterangan ───────────────────────────────────────────────
    # Header bar
    _merge(ws, row, 6, row, 18, "Keterangan",
           font=BOLD_WHITE, fill=ASISTEN_FILL,
           alignment=CENTER, border=TABLE_BORDER)
    row += 1

    LEFT = Alignment(horizontal="left", vertical="center", indent=1)
    r1, r2 = row, row + 1

    # Symbol cells — red background, white bold
    for r, sym in [(r1, "-"), (r2, "0")]:
        c = ws.cell(r, 6)
        c.value = sym
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = RED_FILL
        c.alignment = CENTER
        c.border = TABLE_BORDER

    # Description cells
    _merge(ws, r1, 7, r1, 13, "Tidak mengerjakan Pre/Post test",
           font=BOLD, alignment=LEFT, fill=KET_FILL, border=TABLE_BORDER)
    _merge(ws, r2, 7, r2, 13, "Tidak mengerjakan act",
           font=BOLD, alignment=LEFT, fill=KET_FILL, border=TABLE_BORDER)

    # Note — merged across both rows on the right
    _merge(ws, r1, 14, r2, 18, "Nilai act yang diinput kelipatan 10 (MAX 100)",
           alignment=Alignment(horizontal="center", vertical="center", wrap_text=True),
           fill=KET_FILL, border=TABLE_BORDER)

    row += 2

    # Footer note, full width
    _merge(ws, row, 6, row, 18,
           "Nilai Pre Test, Post Test, dan Ujian 1, 2, 3 dilihat dari moodle",
           font=Font(italic=True, color="555555"), fill=KET_FILL,
           alignment=Alignment(horizontal="center", vertical="center"),
           border=TABLE_BORDER)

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

        date_suffix = ""
        if dates:
            d1, d2 = dates[0], dates[-1]
            date_suffix = f" {d1.day} - {d2.day} {MONTH_NAME[d2.month]}"
        fname = f"Pengulangan Turunan {materi}{date_suffix}.xlsx"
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
