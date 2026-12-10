import os
import re
from datetime import datetime
import xlrd
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import pandas as pd


def parse_xlrd_cell(cell, datemode):
    if cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
        return ""
    if cell.ctype == xlrd.XL_CELL_DATE:
        dt = xlrd.xldate_as_datetime(cell.value, datemode)
        return dt.strftime("%d/%m/%y")
    if cell.ctype == xlrd.XL_CELL_NUMBER:
        return cell.value
    return str(cell.value).replace("\xa0", " ").strip()


def load_excel_grid(file_path):
    try:
        wb = xlrd.open_workbook(file_path, formatting_info=True)
        sheet = wb.sheet_by_index(0)
        is_merged = len(sheet.merged_cells) > 0
        merged_map = {}
        for rlo, rhi, clo, chi in sheet.merged_cells:
            top_val = parse_xlrd_cell(sheet.cell(rlo, clo), wb.datemode)
            for r in range(rlo, rhi):
                for c in range(clo, chi):
                    merged_map[(r, c)] = top_val

        rows_data = []
        for r in range(sheet.nrows):
            row_vals = []
            for c in range(sheet.ncols):
                if (r, c) in merged_map:
                    row_vals.append(merged_map[(r, c)])
                else:
                    row_vals.append(parse_xlrd_cell(sheet.cell(r, c), wb.datemode))
            rows_data.append(row_vals)
        return is_merged, rows_data
    except Exception:
        pass

    try:
        wb = openpyxl.load_workbook(file_path, data_only=True)
        ws = wb.active
        is_merged = len(ws.merged_cells.ranges) > 0
        merged_map = {}
        for rng in ws.merged_cells.ranges:
            top_val = ws.cell(rng.min_row, rng.min_col).value
            if isinstance(top_val, datetime):
                top_val = top_val.strftime("%d/%m/%y")
            elif top_val is None:
                top_val = ""
            else:
                top_val = str(top_val).replace("\xa0", " ").strip()
            for r in range(rng.min_row, rng.max_row + 1):
                for c in range(rng.min_col, rng.max_col + 1):
                    merged_map[(r, c)] = top_val

        rows_data = []
        for r in range(1, ws.max_row + 1):
            row_vals = []
            for c in range(1, ws.max_column + 1):
                if (r, c) in merged_map:
                    val = merged_map[(r, c)]
                else:
                    val = ws.cell(r, c).value
                    if isinstance(val, datetime):
                        val = val.strftime("%d/%m/%y")
                    elif val is None:
                        val = ""
                    elif isinstance(val, str):
                        val = val.replace("\xa0", " ").strip()
                row_vals.append(val)
            rows_data.append(row_vals)
        return is_merged, rows_data
    except Exception:
        pass

    with open(file_path, "r", encoding="utf-8", errors="ignore") as f:
        html_text = f.read()
    is_merged = bool(re.search(r"(colspan|rowspan)\s*=", html_text, re.IGNORECASE))
    tables = pd.read_html(file_path)
    df = tables[0].fillna("")
    rows_data = df.values.tolist()
    return is_merged, rows_data


def is_valid_date(val):
    if isinstance(val, datetime):
        return True, val.strftime("%d/%m/%y")
    s = str(val).replace("\xa0", " ").strip()
    if re.match(r"^\d{2}/\d{2}/\d{2,4}$", s):
        return True, s
    return False, ""


def format_no_faktur(val):
    if val is None or str(val).strip() == "":
        return ""
    if isinstance(val, (int, float)):
        return int(round(val))
    s = str(val).replace("\xa0", " ").strip()
    if s.endswith(",00") or s.endswith(".00"):
        s = s[:-3]
    digits_only = s.replace(".", "").replace(",", "")
    if digits_only.isdigit():
        return int(digits_only)
    return s


def parse_amount(val):
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).replace("\xa0", "").replace(" ", "").strip()
    if s == "":
        return 0.0
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


def get_cell_str(row, idx):
    if idx < len(row) and row[idx] is not None:
        return str(row[idx]).replace("\xa0", " ").strip()
    return ""


def get_cell_raw(row, idx):
    if idx < len(row) and row[idx] is not None:
        return row[idx]
    return ""


def detect_column_layout(rows_data, is_merged):
    for row in rows_data[:50]:
        if len(row) > 15 and get_cell_str(row, 14).lower() == "debit":
            return {
                "section": 4,
                "tanggal": 2,
                "nama_data": 3,
                "no_faktur": 5,
                "keterangan": 8,
                "debit": 14,
                "kredit": 15,
                "balance": 16,
            }
        valid_c, _ = is_valid_date(get_cell_raw(row, 2))
        if valid_c and len(row) > 15:
            return {
                "section": 4,
                "tanggal": 2,
                "nama_data": 3,
                "no_faktur": 5,
                "keterangan": 8,
                "debit": 14,
                "kredit": 15,
                "balance": 16,
            }
        valid_a, _ = is_valid_date(get_cell_raw(row, 0))
        if valid_a:
            return {
                "section": 0,
                "tanggal": 0,
                "nama_data": 1,
                "no_faktur": 2,
                "keterangan": 3,
                "debit": 4,
                "kredit": 5,
                "balance": 6,
            }

    if is_merged:
        return {
            "section": 4,
            "tanggal": 2,
            "nama_data": 3,
            "no_faktur": 5,
            "keterangan": 8,
            "debit": 14,
            "kredit": 15,
            "balance": 16,
        }
    return {
        "section": 0,
        "tanggal": 0,
        "nama_data": 1,
        "no_faktur": 2,
        "keterangan": 3,
        "debit": 4,
        "kredit": 5,
        "balance": 6,
    }


def clean_bukbes(input_file="Bukbes.xls", output_file="Bukbes_Cleaned.xlsx"):
    if not os.path.exists(input_file):
        print(f"--> File tidak ditemukan: {input_file}")
        return

    is_merged, rows_data = load_excel_grid(input_file)
    if is_merged:
        print("--> Jenis file terdeteksi: File dengan Merger")
    else:
        print("--> Jenis file terdeteksi: File tanpa Merger")

    col_map = detect_column_layout(rows_data, is_merged)

    target_names = [
        "Penjualan",
        "Retur Penjualan",
        "Potongan Penjualan",
        "Sales Term Discount IDR",
    ]
    target_lookup = {name.lower(): name for name in target_names}
    data_by_sheet = {name: [] for name in target_names}
    current_section = None

    for row in rows_data:
        tanggal_raw = get_cell_raw(row, col_map["tanggal"])
        valid_dt, tanggal_str = is_valid_date(tanggal_raw)

        if not valid_dt:
            sec_text = get_cell_str(row, col_map["section"])
            sec_lower = sec_text.lower()
            nama_str = get_cell_str(row, col_map["nama_data"])
            faktur_str = get_cell_str(row, col_map["no_faktur"])
            ket_str = get_cell_str(row, col_map["keterangan"])
            debit_str = get_cell_str(row, col_map["debit"])
            kredit_str = get_cell_str(row, col_map["kredit"])

            if sec_lower in target_lookup:
                current_section = target_lookup[sec_lower]
                continue

            if debit_str.lower() == "debit" and kredit_str.lower() == "kredit":
                if sec_lower not in target_lookup:
                    current_section = None
                continue

            if nama_str == "" and faktur_str == "" and ket_str == "" and (debit_str != "" or kredit_str != ""):
                current_section = None
                continue

            if sec_text != "" and nama_str == "" and faktur_str == "" and ket_str == "":
                current_section = None
                continue

            continue

        if current_section is None:
            continue

        nama_data = get_cell_str(row, col_map["nama_data"])
        no_faktur = format_no_faktur(get_cell_raw(row, col_map["no_faktur"]))
        keterangan = get_cell_str(row, col_map["keterangan"])
        debit = parse_amount(get_cell_raw(row, col_map["debit"]))
        kredit = parse_amount(get_cell_raw(row, col_map["kredit"]))
        balance = get_cell_str(row, col_map["balance"])

        data_by_sheet[current_section].append(
            [tanggal_str, nama_data, no_faktur, keterangan, debit, kredit, balance]
        )

    wb_out = openpyxl.Workbook()
    wb_out.remove(wb_out.active)

    headers = [
        "Tanggal",
        "Nama Data",
        "No. Faktur",
        "Keterangan",
        "Debit",
        "Kredit",
        "Balance",
    ]
    num_fmt = f"{chr(35)},{chr(35)}{chr(35)}0.00"
    header_font = Font(name="Arial", size=9, bold=True, color="0000FF")
    header_align = Alignment(horizontal="center", vertical="center")
    header_border = Border(bottom=Side(style="thin", color="808080"))
    data_font = Font(name="Arial", size=9)

    for sheet_name in target_names:
        ws = wb_out.create_sheet(title=sheet_name)
        rows = data_by_sheet[sheet_name]

        for col_idx, header_text in enumerate(headers, start=1):
            cell = ws.cell(row=1, column=col_idx, value=header_text)
            cell.font = header_font
            cell.alignment = header_align
            cell.border = header_border

        for row_idx, row_vals in enumerate(rows, start=2):
            for col_idx, val in enumerate(row_vals, start=1):
                cell = ws.cell(row=row_idx, column=col_idx, value=val)
                cell.font = data_font
                if col_idx == 3:
                    if isinstance(val, int):
                        cell.number_format = "0"
                    cell.alignment = Alignment(horizontal="left", vertical="center")
                elif col_idx in (5, 6):
                    cell.number_format = num_fmt
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif col_idx == 7:
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center")

        for col_idx in range(1, 8):
            col_letter = get_column_letter(col_idx)
            if col_idx == 4:
                ws.column_dimensions[col_letter].width = 40
            else:
                max_len = len(headers[col_idx - 1])
                for r_vals in rows:
                    val = r_vals[col_idx - 1]
                    if col_idx in (5, 6) and isinstance(val, (int, float)):
                        disp = f"{val:,.2f}"
                    else:
                        disp = str(val)
                    if len(disp) > max_len:
                        max_len = len(disp)
                ws.column_dimensions[col_letter].width = max(max_len + 4, 12)

        print(f"--> Sheet '{sheet_name}': {len(rows)} baris data berhasil diproses.")

    wb_out.save(output_file)
    print(f"--> Proses selesai. File hasil disimpan ke: {output_file}")


if __name__ == "__main__":
    clean_bukbes("Bukbes.xls", "Bukbes_temp.xlsx")