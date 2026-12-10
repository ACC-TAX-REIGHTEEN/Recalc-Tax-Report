import configparser
import os
import re
import warnings
from datetime import datetime, date
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
import pandas as pd


def parse_bool_config(val, default=True):
    if val is None:
        return default
    s = str(val).strip().lower()
    if s in ("ya", "yes", "true", "1", "on"):
        return True
    if s in ("no", "tidak", "false", "0", "off"):
        return False
    return default


def load_analisis_config(config_filename="config.conf"):
    script_dir = os.path.dirname(os.path.abspath(__file__))
    candidates = [
        config_filename,
        os.path.join(script_dir, config_filename),
        os.path.join(os.path.dirname(script_dir), config_filename),
    ]
    config_path = None
    for path in candidates:
        if os.path.exists(path):
            config_path = path
            break

    allow_cash = True
    allow_nocash = True

    if config_path is None:
        print(f"--> Peringatan: File {config_filename} tidak ditemukan, menggunakan default (anac_cash=Ya, anac_nocash=Ya)")
        return allow_cash, allow_nocash

    cfg = configparser.ConfigParser()
    cfg.read(config_path, encoding="utf-8")

    section_name = None
    for sec in cfg.sections():
        if sec.strip().upper() == "ANALISISACC":
            section_name = sec
            break

    if section_name is not None:
        raw_cash = cfg.get(section_name, "anac_cash", fallback="Ya")
        raw_nocash = cfg.get(section_name, "anac_nocash", fallback="Ya")
        allow_cash = parse_bool_config(raw_cash, default=True)
        allow_nocash = parse_bool_config(raw_nocash, default=True)
        print(f"--> Konfigurasi [{section_name}] dimuat dari {config_path}: anac_cash={'Ya' if allow_cash else 'No'}, anac_nocash={'Ya' if allow_nocash else 'No'}")
    else:
        print(f"--> Peringatan: Seksi [ANALISISACC] tidak ditemukan di {config_path}, menggunakan default (Ya/Ya)")

    return allow_cash, allow_nocash


def is_cash_keterangan(ket_bersih):
    if not ket_bersih:
        return False
    s = str(ket_bersih).upper().strip()
    return bool(re.search(r"(?<![A-Z])CASH(?![A-Z])", s))


def filter_records_by_config(records, allow_cash, allow_nocash):
    filtered = []
    for item in records:
        cash_flag = is_cash_keterangan(item["Keterangan_Bersih"])
        if cash_flag and allow_cash:
            filtered.append(item)
        elif not cash_flag and allow_nocash:
            filtered.append(item)
    return filtered


def parse_tanggal_ddmmyy(val):
    if val is None:
        return None, ""
    if isinstance(val, datetime):
        dt = datetime(val.year, val.month, val.day)
        return dt, dt.strftime("%d/%m/%y")
    if isinstance(val, date):
        dt = datetime(val.year, val.month, val.day)
        return dt, dt.strftime("%d/%m/%y")
    s = str(val).replace("\xa0", " ").strip()
    if not s:
        return None, ""
    m = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{2}|\d{4})$", s)
    if m:
        day = int(m.group(1))
        month = int(m.group(2))
        year = int(m.group(3))
        if year < 100:
            year += 2000
        try:
            dt = datetime(year, month, day)
            return dt, dt.strftime("%d/%m/%y")
        except ValueError:
            return None, ""
    m_iso = re.match(r"^(\d{4})-(\d{2})-(\d{2})", s)
    if m_iso:
        try:
            dt = datetime(int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3)))
            return dt, dt.strftime("%d/%m/%y")
        except ValueError:
            return None, ""
    return None, ""


def parse_amount(val):
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        if pd.isna(val):
            return 0.0
        return float(val)
    s = str(val).replace("\xa0", "").replace(" ", "").strip()
    if s == "" or s == "-":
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


def format_faktur_value(val):
    if val is None:
        return ""
    if isinstance(val, (int, float)):
        if pd.isna(val):
            return ""
        return int(round(val))
    s = str(val).replace("\xa0", " ").strip()
    if s.endswith(",00") or s.endswith(".00"):
        s = s[:-3]
    if s.isdigit():
        return int(s)
    return s


def extract_keterangan_bersih(text):
    if text is None:
        return ""
    s = str(text).replace("\xa0", " ").strip()
    start = s.find("(")
    if start == -1:
        return s
    depth = 0
    for idx in range(start, len(s)):
        ch = s[idx]
        if ch == "(":
            depth += 1
        elif ch == ")":
            depth -= 1
            if depth == 0:
                inner = s[start + 1 : idx].strip()
                return inner if inner else s
    inner = s[start + 1 :].strip()
    return inner if inner else s


def read_sheet_adaptive(file_path, sheet_name):
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        try:
            df = pd.read_excel(file_path, sheet_name=sheet_name, dtype=object, engine="calamine")
        except Exception:
            df = pd.read_excel(file_path, sheet_name=sheet_name, dtype=object, engine="openpyxl")
    df.columns = [str(c).strip() for c in df.columns]
    return df


def normalize_sheet_rows(df, keep_raw_faktur=False):
    records = []
    for _, row in df.iterrows():
        dt_obj, dt_str = parse_tanggal_ddmmyy(row.get("Tanggal"))
        if dt_obj is None:
            continue
        nama_data = "" if pd.isna(row.get("Nama Data")) else str(row.get("Nama Data")).strip()
        raw_faktur = row.get("No. Faktur")
        if keep_raw_faktur:
            no_faktur = "" if pd.isna(raw_faktur) else str(raw_faktur).strip()
        else:
            no_faktur = format_faktur_value(raw_faktur)
        keterangan = "" if pd.isna(row.get("Keterangan")) else str(row.get("Keterangan")).strip()
        debit = parse_amount(row.get("Debit"))
        kredit = parse_amount(row.get("Kredit"))
        balance = "" if pd.isna(row.get("Balance")) else str(row.get("Balance")).strip()
        records.append({
            "dt_obj": dt_obj,
            "Tanggal": dt_str,
            "Nama Data": nama_data,
            "No. Faktur": no_faktur,
            "Keterangan": keterangan,
            "Keterangan_Bersih": extract_keterangan_bersih(keterangan),
            "Debit": debit,
            "Kredit": kredit,
            "Balance": balance,
        })
    return records


def auto_fit_columns(ws, custom_widths=None):
    custom_widths = custom_widths or {}
    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        header_val = str(ws.cell(row=1, column=col_idx).value or "").strip()
        if header_val == "No. Faktur":
            ws.column_dimensions[col_letter].width = 30
            continue
        if col_idx in custom_widths:
            ws.column_dimensions[col_letter].width = custom_widths[col_idx]
            continue
        max_len = 0
        for row_idx in range(1, ws.max_row + 1):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val is None:
                continue
            s_val = str(val)
            if s_val.startswith("="):
                s_val = "000.000.000,00"
            elif isinstance(val, (int, float)) and not isinstance(val, bool):
                if isinstance(val, float):
                    s_val = f"{val:,.2f}"
                else:
                    s_val = str(val)
            if len(s_val) > max_len:
                max_len = len(s_val)
        ws.column_dimensions[col_letter].width = max(max_len + 4, 12)


def write_source_sheet(ws, rows, raw_faktur_text=False):
    headers = ["Tanggal", "Nama Data", "No. Faktur", "Keterangan", "Debit", "Kredit", "Balance"]
    num_fmt = f"{chr(35)},{chr(35)}{chr(35)}0.00"
    header_font = Font(name="Arial", size=9, bold=True, color="0000FF")
    header_align = Alignment(horizontal="center", vertical="center")
    header_border = Border(bottom=Side(style="thin", color="808080"))
    data_font = Font(name="Arial", size=9)

    for col_idx, h_text in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=h_text)
        cell.font = header_font
        cell.alignment = header_align
        cell.border = header_border

    for r_idx, item in enumerate(rows, start=2):
        vals = [
            item["Tanggal"],
            item["Nama Data"],
            item["No. Faktur"],
            item["Keterangan"],
            round(item["Debit"], 2),
            round(item["Kredit"], 2),
            item["Balance"],
        ]
        for c_idx, val in enumerate(vals, start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.font = data_font
            if c_idx == 1:
                cell.data_type = "s"
                cell.number_format = "@"
                cell.alignment = Alignment(horizontal="left", vertical="center")
            elif c_idx == 3:
                if raw_faktur_text or isinstance(val, str):
                    cell.data_type = "s"
                    cell.number_format = "@"
                elif isinstance(val, int):
                    cell.number_format = "0"
                cell.alignment = Alignment(horizontal="left", vertical="center")
            elif c_idx in (5, 6):
                cell.number_format = num_fmt
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx == 7:
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    auto_fit_columns(ws, custom_widths={3: 30, 4: 42})


def process_analisis_acc(
    input_file="Bukbes_temp.xlsx",
    output_file="data_analisis_acc.xlsx",
    config_file="config.conf",
):
    if not os.path.exists(input_file):
        print(f"--> File tidak ditemukan: {input_file}")
        return

    allow_cash, allow_nocash = load_analisis_config(config_file)

    calc_sheets = ["Penjualan", "Potongan Penjualan", "Sales Term Discount IDR"]
    retur_sheet = "Retur Penjualan"

    xl = pd.ExcelFile(input_file, engine="openpyxl")
    available_sheets = xl.sheet_names

    sheet_records = {}
    for s_name in calc_sheets:
        if s_name in available_sheets:
            df = read_sheet_adaptive(input_file, s_name)
            raw_rows = normalize_sheet_rows(df, keep_raw_faktur=False)
            filtered_rows = filter_records_by_config(raw_rows, allow_cash, allow_nocash)
            sheet_records[s_name] = filtered_rows
            print(f"--> Membaca sheet '{s_name}': {len(filtered_rows)}/{len(raw_rows)} baris lolos filter")
        else:
            sheet_records[s_name] = []
            print(f"--> Peringatan: Sheet '{s_name}' tidak ditemukan")

    retur_records = []
    if retur_sheet in available_sheets:
        df_retur = read_sheet_adaptive(input_file, retur_sheet)
        raw_retur = normalize_sheet_rows(df_retur, keep_raw_faktur=True)
        retur_records = filter_records_by_config(raw_retur, allow_cash, allow_nocash)
        print(f"--> Membaca sheet '{retur_sheet}' (data asli): {len(retur_records)}/{len(raw_retur)} baris lolos filter")

    grouped = {}
    for s_name in calc_sheets:
        for item in sheet_records[s_name]:
            key = (item["dt_obj"], item["Tanggal"], item["Keterangan_Bersih"])
            if key not in grouped:
                grouped[key] = {
                    "dt_obj": item["dt_obj"],
                    "Tanggal": item["Tanggal"],
                    "Keterangan": item["Keterangan_Bersih"],
                    "faktur_list": [],
                    "debit_penjualan": 0.0,
                    "kredit_penjualan": 0.0,
                    "debit_potongan": 0.0,
                    "kredit_potongan": 0.0,
                    "debit_term": 0.0,
                    "kredit_term": 0.0,
                    "total_debit": 0.0,
                    "total_kredit": 0.0,
                    "jumlah_transaksi": 0,
                }
            entry = grouped[key]
            faktur_val = item["No. Faktur"]
            if faktur_val != "" and faktur_val not in entry["faktur_list"]:
                entry["faktur_list"].append(faktur_val)

            if s_name == "Penjualan":
                entry["debit_penjualan"] += item["Debit"]
                entry["kredit_penjualan"] += item["Kredit"]
            elif s_name == "Potongan Penjualan":
                entry["debit_potongan"] += item["Debit"]
                entry["kredit_potongan"] += item["Kredit"]
            elif s_name == "Sales Term Discount IDR":
                entry["debit_term"] += item["Debit"]
                entry["kredit_term"] += item["Kredit"]

            entry["total_debit"] += item["Debit"]
            entry["total_kredit"] += item["Kredit"]
            entry["jumlah_transaksi"] += 1

    sorted_keys = sorted(grouped.keys(), key=lambda k: (k[0], k[2].lower()))

    wb_out = openpyxl.Workbook()
    ws_summary = wb_out.active
    ws_summary.title = "Hasil Analisis"
    ws_history = wb_out.create_sheet(title="Riwayat Komposisi")

    num_fmt = f"{chr(35)},{chr(35)}{chr(35)}0.00"
    header_font = Font(name="Arial", size=9, bold=True, color="0000FF")
    header_fill = PatternFill(start_color="EEF4FF", end_color="EEF4FF", fill_type="solid")
    total_font = Font(name="Arial", size=9, bold=True)
    total_fill = PatternFill(start_color="F5F5F5", end_color="F5F5F5", fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center")
    header_border = Border(bottom=Side(style="thin", color="808080"))
    total_border = Border(
        top=Side(style="thin", color="808080"),
        bottom=Side(style="double", color="808080"),
    )
    data_font = Font(name="Arial", size=9)

    summary_headers = [
        "Tanggal",
        "No. Faktur",
        "Keterangan",
        "Debit",
        "Kredit",
        "Kredit - Debit",
    ]
    for c_idx, h_text in enumerate(summary_headers, start=1):
        cell = ws_summary.cell(row=1, column=c_idx, value=h_text)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = header_border

    for r_idx, key in enumerate(sorted_keys, start=2):
        entry = grouped[key]
        faktur_list = entry["faktur_list"]
        if len(faktur_list) == 1 and isinstance(faktur_list[0], int):
            faktur_out = faktur_list[0]
        else:
            faktur_out = ", ".join(str(x) for x in faktur_list)

        c_tgl = ws_summary.cell(row=r_idx, column=1, value=entry["Tanggal"])
        c_tgl.font = data_font
        c_tgl.data_type = "s"
        c_tgl.number_format = "@"
        c_tgl.alignment = Alignment(horizontal="left", vertical="center")

        c_fak = ws_summary.cell(row=r_idx, column=2, value=faktur_out)
        c_fak.font = data_font
        if isinstance(faktur_out, int):
            c_fak.number_format = "0"
        else:
            c_fak.data_type = "s"
            c_fak.number_format = "@"
        c_fak.alignment = Alignment(horizontal="left", vertical="center")

        c_ket = ws_summary.cell(row=r_idx, column=3, value=entry["Keterangan"])
        c_ket.font = data_font
        c_ket.alignment = Alignment(horizontal="left", vertical="center")

        c_deb = ws_summary.cell(row=r_idx, column=4, value=round(entry["total_debit"], 2))
        c_deb.font = data_font
        c_deb.number_format = num_fmt
        c_deb.alignment = Alignment(horizontal="right", vertical="center")

        c_kre = ws_summary.cell(row=r_idx, column=5, value=round(entry["total_kredit"], 2))
        c_kre.font = data_font
        c_kre.number_format = num_fmt
        c_kre.alignment = Alignment(horizontal="right", vertical="center")

        c_net = ws_summary.cell(row=r_idx, column=6, value=f"=E{r_idx}-D{r_idx}")
        c_net.font = data_font
        c_net.number_format = num_fmt
        c_net.alignment = Alignment(horizontal="right", vertical="center")

    if sorted_keys:
        last_row = len(sorted_keys) + 1
        tot_row = last_row + 1
        ws_summary.cell(row=tot_row, column=1, value="TOTAL").font = total_font
        for c_idx in range(1, 7):
            cell = ws_summary.cell(row=tot_row, column=c_idx)
            cell.font = total_font
            cell.fill = total_fill
            cell.border = total_border
        ws_summary.cell(row=tot_row, column=4, value=f"=SUM(D2:D{last_row})").number_format = num_fmt
        ws_summary.cell(row=tot_row, column=5, value=f"=SUM(E2:E{last_row})").number_format = num_fmt
        ws_summary.cell(row=tot_row, column=6, value=f"=SUM(F2:F{last_row})").number_format = num_fmt

    auto_fit_columns(ws_summary, custom_widths={2: 30, 3: 36})

    history_headers = [
        "Tanggal",
        "No. Faktur",
        "Keterangan",
        "Jml Baris",
        "Debit Penjualan",
        "Kredit Penjualan",
        "Debit Potongan",
        "Kredit Potongan",
        "Debit Term Disc",
        "Kredit Term Disc",
        "Total Debit",
        "Total Kredit",
        "Kredit - Debit",
    ]
    for c_idx, h_text in enumerate(history_headers, start=1):
        cell = ws_history.cell(row=1, column=c_idx, value=h_text)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = header_border

    for r_idx, key in enumerate(sorted_keys, start=2):
        entry = grouped[key]
        faktur_list = entry["faktur_list"]
        if len(faktur_list) == 1 and isinstance(faktur_list[0], int):
            faktur_out = faktur_list[0]
        else:
            faktur_out = ", ".join(str(x) for x in faktur_list)

        row_items = [
            entry["Tanggal"],
            faktur_out,
            entry["Keterangan"],
            entry["jumlah_transaksi"],
            round(entry["debit_penjualan"], 2),
            round(entry["kredit_penjualan"], 2),
            round(entry["debit_potongan"], 2),
            round(entry["kredit_potongan"], 2),
            round(entry["debit_term"], 2),
            round(entry["kredit_term"], 2),
            f"=E{r_idx}+G{r_idx}+I{r_idx}",
            f"=F{r_idx}+H{r_idx}+J{r_idx}",
            f"=L{r_idx}-K{r_idx}",
        ]
        for c_idx, val in enumerate(row_items, start=1):
            cell = ws_history.cell(row=r_idx, column=c_idx, value=val)
            cell.font = data_font
            if c_idx == 1:
                cell.data_type = "s"
                cell.number_format = "@"
                cell.alignment = Alignment(horizontal="left", vertical="center")
            elif c_idx == 2:
                if isinstance(val, int):
                    cell.number_format = "0"
                else:
                    cell.data_type = "s"
                    cell.number_format = "@"
                cell.alignment = Alignment(horizontal="left", vertical="center")
            elif c_idx == 3:
                cell.alignment = Alignment(horizontal="left", vertical="center")
            elif c_idx == 4:
                cell.number_format = "0"
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.number_format = num_fmt
                cell.alignment = Alignment(horizontal="right", vertical="center")

    if sorted_keys:
        last_row = len(sorted_keys) + 1
        tot_row = last_row + 1
        ws_history.cell(row=tot_row, column=1, value="TOTAL").font = total_font
        for c_idx in range(1, 14):
            cell = ws_history.cell(row=tot_row, column=c_idx)
            cell.font = total_font
            cell.fill = total_fill
            cell.border = total_border
        ws_history.cell(row=tot_row, column=4, value=f"=SUM(D2:D{last_row})").number_format = "0"
        for c_idx in range(5, 14):
            col_let = get_column_letter(c_idx)
            ws_history.cell(row=tot_row, column=c_idx, value=f"=SUM({col_let}2:{col_let}{last_row})").number_format = num_fmt

    auto_fit_columns(ws_history, custom_widths={2: 30, 3: 36})

    for s_name in calc_sheets:
        ws_src = wb_out.create_sheet(title=s_name)
        write_source_sheet(ws_src, sheet_records[s_name], raw_faktur_text=False)

    ws_retur = wb_out.create_sheet(title=retur_sheet)
    write_source_sheet(ws_retur, retur_records, raw_faktur_text=True)

    wb_out.save(output_file)
    print(f"--> Berhasil menyimpan {len(sorted_keys)} kelompok data ke {output_file}")


if __name__ == "__main__":
    process_analisis_acc("Bukbes_temp.xlsx", "data_analisis_acc.xlsx", "config.conf")