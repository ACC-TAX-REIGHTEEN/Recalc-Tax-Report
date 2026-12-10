import glob
import os
import warnings
import openpyxl
from openpyxl.utils import get_column_letter
import pandas as pd


def read_excel_adaptive(file_path):
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        try:
            df = pd.read_excel(file_path, sheet_name=0, dtype=str, engine="calamine")
        except Exception:
            df = pd.read_excel(file_path, sheet_name=0, dtype=str, engine="openpyxl")
    df.columns = [str(c).strip() for c in df.columns]
    return df


def merge_data_export(output_file="data_export_temp.xlsx"):
    all_files = sorted(glob.glob("data_export_*.xlsx"))
    source_files = [
        f for f in all_files
        if os.path.basename(f).lower() != output_file.lower()
        and not os.path.basename(f).startswith("~$")
    ]

    if not source_files:
        print("--> Tidak ditemukan file dengan awalan data_export_*.xlsx")
        return

    date_col = "Faktur Pajak/Dokumen Tertentu/Nota Retur/Nota Pembatalan - Tanggal"
    numeric_cols = [
        "Harga Jual/Penggantian/DPP (Rupiah)",
        "DPP Nilai Lain/ DPP (Rupiah)",
        "PPN (Rupiah)",
        "PPnBM (Rupiah)",
    ]

    frames = []
    for file_path in source_files:
        df = read_excel_adaptive(file_path)
        df = df.dropna(how="all")
        if not df.empty:
            frames.append(df)
            print(f"--> Membaca {os.path.basename(file_path)}: {len(df)} baris")

    if not frames:
        print("--> Tidak ada data yang dapat digabungkan")
        return

    merged_df = pd.concat(frames, ignore_index=True)

    if date_col in merged_df.columns:
        merged_df["_sort_dt"] = pd.to_datetime(merged_df[date_col], utc=True, errors="coerce")
        merged_df = merged_df.sort_values(by="_sort_dt", ascending=True, kind="mergesort")
        merged_df = merged_df.drop(columns=["_sort_dt"]).reset_index(drop=True)
    else:
        print(f"--> Peringatan: Kolom '{date_col}' tidak ditemukan, data digabung tanpa pengurutan tanggal")

    merged_df = merged_df.astype(object)
    for col in numeric_cols:
        if col in merged_df.columns:
            num_series = pd.to_numeric(merged_df[col], errors="coerce")
            merged_df[col] = [
                "" if pd.isna(v) else (int(v) if v % 1 == 0 else float(v))
                for v in num_series
            ]

    merged_df = merged_df.fillna("")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "data"

    headers = list(merged_df.columns)
    ws.append(headers)

    for row_vals in merged_df.itertuples(index=False, name=None):
        ws.append(list(row_vals))

    for col_idx, col_name in enumerate(headers, start=1):
        col_letter = get_column_letter(col_idx)
        max_len = len(str(col_name))
        is_numeric_col = col_name in numeric_cols

        for row_idx in range(2, ws.max_row + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            val = cell.value
            if val is None:
                disp = ""
            else:
                disp = str(val)
                if not is_numeric_col:
                    cell.data_type = "s"
                    cell.number_format = "@"
            if len(disp) > max_len:
                max_len = len(disp)

        ws.column_dimensions[col_letter].width = max_len + 4

    wb.save(output_file)
    print(f"--> Berhasil menggabungkan {len(source_files)} file ({len(merged_df)} baris) ke {output_file}")


if __name__ == "__main__":
    merge_data_export("data_export_temp.xlsx")