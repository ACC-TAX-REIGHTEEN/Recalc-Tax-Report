import configparser
import os
import re
import warnings
from datetime import datetime, date
from difflib import SequenceMatcher
from itertools import combinations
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


def parse_float_config(val, default=10.0):
    if val is None:
        return default
    s = str(val).strip().replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return default


def parse_int_config(val, default=1):
    if val is None:
        return default
    s = str(val).strip()
    try:
        return max(0, int(float(s)))
    except ValueError:
        return default


def resolve_config_path(config_filename="config.conf"):
    script_dir = os.path.dirname(os.path.abspath(__file__))
    candidates = [
        config_filename,
        os.path.join(script_dir, config_filename),
        os.path.join(os.path.dirname(script_dir), config_filename),
    ]
    for path in candidates:
        if os.path.exists(path):
            return path
    return None


def load_compare_config(config_filename="config.conf"):
    config_path = resolve_config_path(config_filename)
    allow_diff_name = True
    diff_gap = 10.0
    date_tolerance = 1
    alias_filename = "alias_pelanggan.xlsx"

    if config_path is None:
        print(f"--> Peringatan: File {config_filename} tidak ditemukan, menggunakan default (com_diff_name=Ya, com_diff_gap=10, com_date_tolerance=1)")
        return allow_diff_name, diff_gap, date_tolerance, alias_filename

    cfg = configparser.ConfigParser()
    cfg.read(config_path, encoding="utf-8")

    section_name = None
    for sec in cfg.sections():
        if sec.strip().upper() == "COMPARE":
            section_name = sec
            break

    if section_name is not None:
        raw_diff_name = cfg.get(section_name, "com_diff_name", fallback="Ya")
        raw_diff_gap = cfg.get(section_name, "com_diff_gap", fallback="10")
        raw_date_tol = cfg.get(section_name, "com_date_tolerance", fallback="1")
        alias_filename = cfg.get(section_name, "com_alias_file", fallback="alias_pelanggan.xlsx").strip()
        allow_diff_name = parse_bool_config(raw_diff_name, default=True)
        diff_gap = parse_float_config(raw_diff_gap, default=10.0)
        date_tolerance = parse_int_config(raw_date_tol, default=1)
        gap_disp = int(diff_gap) if diff_gap % 1 == 0 else diff_gap
        print(
            f"--> Konfigurasi [{section_name}] dimuat dari {config_path}: "
            f"com_diff_name={'Ya' if allow_diff_name else 'No'}, "
            f"com_diff_gap={gap_disp}, com_date_tolerance={date_tolerance}"
        )
    else:
        print(f"--> Peringatan: Seksi [COMPARE] tidak ditemukan di {config_path}, menggunakan default (Ya/10/1)")

    return allow_diff_name, diff_gap, date_tolerance, alias_filename


def parse_date_flexible(val):
    if val is None:
        return None
    if isinstance(val, datetime):
        return date(val.year, val.month, val.day)
    if isinstance(val, date):
        return val
    s = str(val).replace("\xa0", " ").strip()
    if not s:
        return None
    m_iso = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})", s)
    if m_iso:
        try:
            return date(int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3)))
        except ValueError:
            return None
    m_dmy = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{2}|\d{4})$", s)
    if m_dmy:
        day = int(m_dmy.group(1))
        month = int(m_dmy.group(2))
        year = int(m_dmy.group(3))
        if year < 100:
            year += 2000
        try:
            return date(year, month, day)
        except ValueError:
            return None
    return None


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


def format_faktur_cell(val):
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


def normalize_basic(name):
    if not name:
        return ""
    s = str(name).upper().replace("\xa0", " ")
    s = re.sub(r"[.,;:]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def normalize_entity(name):
    s = normalize_basic(name)
    if not s:
        return ""
    s = re.sub(r"\([^)]*\)", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    prefixes = {
        "PT", "CV", "UD", "PD", "FA", "TOKO", "TK",
        "BENGKEL", "KOPERASI", "YAYASAN", "TBK", "LTD"
    }
    tokens = [t for t in s.split(" ") if t not in prefixes]
    cleaned = " ".join(tokens).strip()
    return cleaned if cleaned else s


def name_similarity(a, b):
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    return SequenceMatcher(None, a, b).ratio()


def read_excel_sheet(file_path, sheet_name=0):
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        try:
            df = pd.read_excel(file_path, sheet_name=sheet_name, dtype=object, engine="calamine")
        except Exception:
            df = pd.read_excel(file_path, sheet_name=sheet_name, dtype=object, engine="openpyxl")
    df.columns = [str(c).strip() for c in df.columns]
    return df


def find_column(columns, target_name):
    target_low = target_name.lower().strip()
    for col in columns:
        if str(col).lower().strip() == target_low:
            return col
    for col in columns:
        if target_low in str(col).lower().strip():
            return col
    return None


def load_alias_map(alias_filename="alias_pelanggan.xlsx"):
    alias_path = resolve_config_path(alias_filename)
    alias_pairs = set()
    if alias_path is None:
        return alias_pairs

    try:
        df_alias = read_excel_sheet(alias_path, sheet_name=0)
        col_acc = find_column(df_alias.columns, "Accurate") or find_column(df_alias.columns, "Keterangan")
        col_ctx = find_column(df_alias.columns, "Coretax") or find_column(df_alias.columns, "Pembeli")
        if col_acc and col_ctx:
            for _, row in df_alias.iterrows():
                a_raw = "" if pd.isna(row.get(col_acc)) else str(row.get(col_acc)).strip()
                c_raw = "" if pd.isna(row.get(col_ctx)) else str(row.get(col_ctx)).strip()
                if a_raw and c_raw:
                    alias_pairs.add((normalize_basic(a_raw), normalize_basic(c_raw)))
                    alias_pairs.add((normalize_entity(a_raw), normalize_entity(c_raw)))
            print(f"--> Master Alias dimuat dari {alias_path}: {len(alias_pairs) // 2} entri")
    except Exception:
        pass
    return alias_pairs


def fmt_id_num(val):
    s = f"{val:,.2f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def evaluate_diff_status(diff_val, diff_gap):
    abs_diff = abs(round(diff_val, 2))
    gap_label = int(diff_gap) if diff_gap % 1 == 0 else diff_gap
    if abs_diff == 0:
        return "Sesuai", "Sesuai"
    if abs_diff <= diff_gap:
        return "Selisih Pembulatan", f"Selisih Pembulatan (<= Rp {gap_label})"
    return "Selisih Nominal", f"Selisih Nominal (> Rp {gap_label})"


def combine_faktur_values(val1, val2):
    items = []
    for v in (val1, val2):
        if v is None or str(v).strip() == "":
            continue
        if isinstance(v, int):
            if v not in items:
                items.append(v)
        else:
            for part in str(v).split(","):
                p = part.strip()
                if p:
                    parsed = int(p) if p.isdigit() else p
                    if parsed not in items:
                        items.append(parsed)
    if not items:
        return ""
    if len(items) == 1 and isinstance(items[0], int):
        return items[0]
    return ", ".join(str(x) for x in items)


def combine_text_values(val1, val2, sep=" + "):
    parts = []
    for v in (val1, val2):
        s = "" if v is None else str(v).strip()
        if s and s not in parts:
            parts.append(s)
    return sep.join(parts)


def build_matched_row(a, c, method, score, diff_gap, tgl_override=None):
    diff = round(a["net"] - c["dpp"], 2)
    abs_diff = abs(diff)
    status, kat_selisih = evaluate_diff_status(diff, diff_gap)
    tgl_str = tgl_override if tgl_override else a["tgl_str"]
    return {
        "date": a["date"],
        "tgl_str": tgl_str,
        "tgl_iso": c["tgl_iso"],
        "no_faktur_acc": a["no_faktur"],
        "ket_acc": a["keterangan"],
        "canonical_key": a["norm_entity"] or c["norm_entity"],
        "no_faktur_ctx": ", ".join(c["faktur_list"]),
        "buyer_ctx": c["buyer"],
        "npwp_ctx": ", ".join(c["npwp_list"]),
        "ctx_count": c["count"],
        "ctx_dpp_parts": " + ".join(c["dpp_parts"]),
        "method": method,
        "score": score,
        "debit_acc": a["debit"],
        "kredit_acc": a["kredit"],
        "net_acc": a["net"],
        "dpp_ctx": c["dpp"],
        "ppn_ctx": c["ppn"],
        "diff": diff,
        "abs_diff": abs_diff,
        "status": status,
        "kat_selisih": kat_selisih,
        "acc_ref": a,
        "ctx_ref": c,
    }


def build_unmatched_acc_row(a):
    diff = round(a["net"], 2)
    return {
        "date": a["date"],
        "tgl_str": a["tgl_str"],
        "tgl_iso": a["tgl_iso"],
        "no_faktur_acc": a["no_faktur"],
        "ket_acc": a["keterangan"],
        "canonical_key": a["norm_entity"],
        "no_faktur_ctx": "",
        "buyer_ctx": "",
        "npwp_ctx": "",
        "ctx_count": 0,
        "ctx_dpp_parts": "0,00",
        "method": "Tidak Cocok",
        "score": 0.0,
        "debit_acc": a["debit"],
        "kredit_acc": a["kredit"],
        "net_acc": a["net"],
        "dpp_ctx": 0.0,
        "ppn_ctx": 0.0,
        "diff": diff,
        "abs_diff": abs(diff),
        "status": "Hanya di Accurate",
        "kat_selisih": "Hanya di Accurate",
        "acc_ref": a,
        "ctx_ref": None,
    }


def build_unmatched_ctx_row(c):
    diff = round(-c["dpp"], 2)
    return {
        "date": c["date"],
        "tgl_str": c["tgl_str"],
        "tgl_iso": c["tgl_iso"],
        "no_faktur_acc": "",
        "ket_acc": "",
        "canonical_key": c["norm_entity"],
        "no_faktur_ctx": ", ".join(c["faktur_list"]),
        "buyer_ctx": c["buyer"],
        "npwp_ctx": ", ".join(c["npwp_list"]),
        "ctx_count": c["count"],
        "ctx_dpp_parts": " + ".join(c["dpp_parts"]),
        "method": "Tidak Cocok",
        "score": 0.0,
        "debit_acc": 0.0,
        "kredit_acc": 0.0,
        "net_acc": 0.0,
        "dpp_ctx": c["dpp"],
        "ppn_ctx": c["ppn"],
        "diff": diff,
        "abs_diff": abs(diff),
        "status": "Hanya di Coretax",
        "kat_selisih": "Hanya di Coretax",
        "acc_ref": None,
        "ctx_ref": c,
    }


def match_same_date_multi_tier(a_list, c_list, allow_diff_name, diff_gap, alias_pairs):
    used_a = set()
    used_c = set()
    pairs = []

    if alias_pairs:
        for i, a in enumerate(a_list):
            if i in used_a:
                continue
            for j, c in enumerate(c_list):
                if j in used_c:
                    continue
                is_alias = (
                    (a["norm_basic"], c["norm_basic"]) in alias_pairs
                    or (a["norm_entity"], c["norm_entity"]) in alias_pairs
                )
                if is_alias and abs(round(a["net"] - c["dpp"], 2)) <= diff_gap:
                    used_a.add(i)
                    used_c.add(j)
                    pairs.append((a, c, "Master Alias", 100.0))
                    break

    for i, a in enumerate(a_list):
        if i in used_a:
            continue
        for j, c in enumerate(c_list):
            if j in used_c:
                continue
            if a["norm_basic"] == c["norm_basic"] and abs(round(a["net"] - c["dpp"], 2)) <= diff_gap:
                used_a.add(i)
                used_c.add(j)
                pairs.append((a, c, "Exact", 100.0))
                break

    for i, a in enumerate(a_list):
        if i in used_a:
            continue
        for j, c in enumerate(c_list):
            if j in used_c:
                continue
            if a["norm_entity"] == c["norm_entity"] and abs(round(a["net"] - c["dpp"], 2)) <= diff_gap:
                used_a.add(i)
                used_c.add(j)
                pairs.append((a, c, "Normalisasi Badan Usaha", 98.0))
                break

    high_conf_sim = []
    for i, a in enumerate(a_list):
        if i in used_a:
            continue
        for j, c in enumerate(c_list):
            if j in used_c:
                continue
            sim = name_similarity(a["norm_entity"], c["norm_entity"])
            amt_diff = abs(round(a["net"] - c["dpp"], 2))
            if sim >= 0.80 and amt_diff <= diff_gap:
                high_conf_sim.append((-sim, amt_diff, i, j, sim))

    high_conf_sim.sort()
    for _, _, i, j, sim in high_conf_sim:
        if i not in used_a and j not in used_c:
            used_a.add(i)
            used_c.add(j)
            pairs.append((a_list[i], c_list[j], "Kemiripan Nama", round(sim * 100, 1)))

    if allow_diff_name:
        nominal_pairs = []
        for i, a in enumerate(a_list):
            if i in used_a or abs(a["net"]) == 0:
                continue
            for j, c in enumerate(c_list):
                if j in used_c or abs(c["dpp"]) == 0:
                    continue
                amt_diff = abs(round(a["net"] - c["dpp"], 2))
                if amt_diff <= diff_gap:
                    sim = name_similarity(a["norm_entity"], c["norm_entity"])
                    nominal_pairs.append((amt_diff, -sim, i, j, sim))

        nominal_pairs.sort()
        for _, _, i, j, sim in nominal_pairs:
            if i not in used_a and j not in used_c:
                used_a.add(i)
                used_c.add(j)
                pairs.append((a_list[i], c_list[j], "Tanggal & Nominal", round(sim * 100, 1)))

    if alias_pairs:
        for i, a in enumerate(a_list):
            if i in used_a:
                continue
            for j, c in enumerate(c_list):
                if j in used_c:
                    continue
                is_alias = (
                    (a["norm_basic"], c["norm_basic"]) in alias_pairs
                    or (a["norm_entity"], c["norm_entity"]) in alias_pairs
                )
                if is_alias:
                    used_a.add(i)
                    used_c.add(j)
                    pairs.append((a, c, "Master Alias", 100.0))
                    break

    for i, a in enumerate(a_list):
        if i in used_a:
            continue
        for j, c in enumerate(c_list):
            if j in used_c:
                continue
            if a["norm_basic"] == c["norm_basic"]:
                used_a.add(i)
                used_c.add(j)
                pairs.append((a, c, "Exact", 100.0))
                break

    for i, a in enumerate(a_list):
        if i in used_a:
            continue
        for j, c in enumerate(c_list):
            if j in used_c:
                continue
            if a["norm_entity"] == c["norm_entity"]:
                used_a.add(i)
                used_c.add(j)
                pairs.append((a, c, "Normalisasi Badan Usaha", 98.0))
                break

    rem_sim = []
    for i, a in enumerate(a_list):
        if i in used_a:
            continue
        for j, c in enumerate(c_list):
            if j in used_c:
                continue
            sim = name_similarity(a["norm_entity"], c["norm_entity"])
            if sim >= 0.80:
                amt_diff = abs(round(a["net"] - c["dpp"], 2))
                rem_sim.append((-sim, amt_diff, i, j, sim))

    rem_sim.sort()
    for _, _, i, j, sim in rem_sim:
        if i not in used_a and j not in used_c:
            used_a.add(i)
            used_c.add(j)
            pairs.append((a_list[i], c_list[j], "Kemiripan Nama", round(sim * 100, 1)))

    date_rows = [build_matched_row(a, c, m, s, diff_gap) for a, c, m, s in pairs]
    for i, a in enumerate(a_list):
        if i not in used_a:
            date_rows.append(build_unmatched_acc_row(a))
    for j, c in enumerate(c_list):
        if j not in used_c:
            date_rows.append(build_unmatched_ctx_row(c))

    return date_rows


def merge_multi_acc_to_one_ctx(acc_items, ctx_item, diff_gap):
    total_debit = round(sum(x["debit"] for x in acc_items), 2)
    total_kredit = round(sum(x["kredit"] for x in acc_items), 2)
    total_net = round(sum(x["net"] for x in acc_items), 2)
    diff = round(total_net - ctx_item["dpp"], 2)
    status, kat_selisih = evaluate_diff_status(diff, diff_gap)

    faktur_acc_combined = ""
    for x in acc_items:
        faktur_acc_combined = combine_faktur_values(faktur_acc_combined, x["no_faktur"])

    ket_acc_combined = ""
    for x in acc_items:
        ket_acc_combined = combine_text_values(ket_acc_combined, x["keterangan"], sep=" + ")

    return {
        "date": ctx_item["date"],
        "tgl_str": ctx_item["tgl_str"],
        "tgl_iso": ctx_item["tgl_iso"],
        "no_faktur_acc": faktur_acc_combined,
        "ket_acc": ket_acc_combined,
        "canonical_key": ctx_item["norm_entity"],
        "no_faktur_ctx": ", ".join(ctx_item["faktur_list"]),
        "buyer_ctx": ctx_item["buyer"],
        "npwp_ctx": ", ".join(ctx_item["npwp_list"]),
        "ctx_count": ctx_item["count"],
        "ctx_dpp_parts": " + ".join(ctx_item["dpp_parts"]),
        "method": "Kombinasi Faktur (Beda Nama)",
        "score": 0.0,
        "debit_acc": total_debit,
        "kredit_acc": total_kredit,
        "net_acc": total_net,
        "dpp_ctx": ctx_item["dpp"],
        "ppn_ctx": ctx_item["ppn"],
        "diff": diff,
        "abs_diff": abs(diff),
        "status": status,
        "kat_selisih": kat_selisih,
        "acc_ref": None,
        "ctx_ref": ctx_item,
    }


def merge_one_acc_to_multi_ctx(acc_item, ctx_items, diff_gap):
    total_dpp = round(sum(x["dpp"] for x in ctx_items), 2)
    total_ppn = round(sum(x["ppn"] for x in ctx_items), 2)
    total_count = sum(x["count"] for x in ctx_items)
    diff = round(acc_item["net"] - total_dpp, 2)
    status, kat_selisih = evaluate_diff_status(diff, diff_gap)

    faktur_ctx_list = []
    buyer_ctx_combined = ""
    npwp_ctx_combined = ""
    dpp_parts_all = []
    for x in ctx_items:
        for f_no in x["faktur_list"]:
            if f_no and f_no not in faktur_ctx_list:
                faktur_ctx_list.append(f_no)
        buyer_ctx_combined = combine_text_values(buyer_ctx_combined, x["buyer"], sep=" + ")
        for npw in x["npwp_list"]:
            npwp_ctx_combined = combine_text_values(npwp_ctx_combined, npw, sep=", ")
        dpp_parts_all.extend(x["dpp_parts"])

    return {
        "date": acc_item["date"],
        "tgl_str": acc_item["tgl_str"],
        "tgl_iso": acc_item["tgl_iso"],
        "no_faktur_acc": acc_item["no_faktur"],
        "ket_acc": acc_item["keterangan"],
        "canonical_key": acc_item["norm_entity"],
        "no_faktur_ctx": ", ".join(faktur_ctx_list),
        "buyer_ctx": buyer_ctx_combined,
        "npwp_ctx": npwp_ctx_combined,
        "ctx_count": total_count,
        "ctx_dpp_parts": " + ".join(dpp_parts_all) if dpp_parts_all else "0,00",
        "method": "Kombinasi Faktur (Beda Nama)",
        "score": 0.0,
        "debit_acc": acc_item["debit"],
        "kredit_acc": acc_item["kredit"],
        "net_acc": acc_item["net"],
        "dpp_ctx": total_dpp,
        "ppn_ctx": total_ppn,
        "diff": diff,
        "abs_diff": abs(diff),
        "status": status,
        "kat_selisih": kat_selisih,
        "acc_ref": acc_item,
        "ctx_ref": None,
    }


def apply_subset_sum_fallback(date_rows, diff_gap):
    acc_only_idxs = [
        i for i, r in enumerate(date_rows)
        if r["status"] == "Hanya di Accurate" and r["acc_ref"] is not None and abs(r["net_acc"]) > 0
    ]
    ctx_only_idxs = [
        i for i, r in enumerate(date_rows)
        if r["status"] == "Hanya di Coretax" and r["ctx_ref"] is not None and abs(r["dpp_ctx"]) > 0
    ]

    if not acc_only_idxs or not ctx_only_idxs:
        return date_rows, 0

    used_row_idxs = set()
    new_rows = []
    combo_count = 0

    if len(ctx_only_idxs) >= 2 and len(ctx_only_idxs) <= 25:
        max_k = min(5, len(ctx_only_idxs))
        for a_idx in acc_only_idxs:
            if a_idx in used_row_idxs:
                continue
            target_val = date_rows[a_idx]["net_acc"]
            best_combo = None
            best_gap = diff_gap + 1.0
            for k in range(2, max_k + 1):
                for combo in combinations(ctx_only_idxs, k):
                    if any(ci in used_row_idxs for ci in combo):
                        continue
                    s_val = round(sum(date_rows[ci]["dpp_ctx"] for ci in combo), 2)
                    gap = abs(round(target_val - s_val, 2))
                    if gap <= diff_gap and gap < best_gap:
                        best_gap = gap
                        best_combo = combo
                if best_combo is not None and best_gap == 0:
                    break
            if best_combo is not None:
                used_row_idxs.add(a_idx)
                for ci in best_combo:
                    used_row_idxs.add(ci)
                ctx_items = [date_rows[ci]["ctx_ref"] for ci in best_combo]
                new_rows.append(merge_one_acc_to_multi_ctx(date_rows[a_idx]["acc_ref"], ctx_items, diff_gap))
                combo_count += 1

    rem_acc = [i for i in acc_only_idxs if i not in used_row_idxs]
    rem_ctx = [i for i in ctx_only_idxs if i not in used_row_idxs]
    if len(rem_acc) >= 2 and len(rem_acc) <= 25 and rem_ctx:
        max_k = min(5, len(rem_acc))
        for c_idx in rem_ctx:
            if c_idx in used_row_idxs:
                continue
            target_val = date_rows[c_idx]["dpp_ctx"]
            best_combo = None
            best_gap = diff_gap + 1.0
            for k in range(2, max_k + 1):
                for combo in combinations(rem_acc, k):
                    if any(ai in used_row_idxs for ai in combo):
                        continue
                    s_val = round(sum(date_rows[ai]["net_acc"] for ai in combo), 2)
                    gap = abs(round(s_val - target_val, 2))
                    if gap <= diff_gap and gap < best_gap:
                        best_gap = gap
                        best_combo = combo
                if best_combo is not None and best_gap == 0:
                    break
            if best_combo is not None:
                used_row_idxs.add(c_idx)
                for ai in best_combo:
                    used_row_idxs.add(ai)
                acc_items = [date_rows[ai]["acc_ref"] for ai in best_combo]
                new_rows.append(merge_multi_acc_to_one_ctx(acc_items, date_rows[c_idx]["ctx_ref"], diff_gap))
                combo_count += 1

    if combo_count == 0:
        return date_rows, 0

    kept_rows = [r for idx, r in enumerate(date_rows) if idx not in used_row_idxs] + new_rows
    return kept_rows, combo_count


def apply_gross_leg_reallocation(date_rows, diff_gap):
    selisih_idxs = [
        i for i, r in enumerate(date_rows)
        if r["status"] == "Selisih Nominal" and r["acc_ref"] is not None and r["ctx_ref"] is not None
    ]
    ctx_only_idxs = [
        i for i, r in enumerate(date_rows)
        if r["status"] == "Hanya di Coretax" and r["ctx_ref"] is not None and abs(r["dpp_ctx"]) > 0
    ]
    acc_only_idxs = [
        i for i, r in enumerate(date_rows)
        if r["status"] == "Hanya di Accurate" and r["acc_ref"] is not None and abs(r["net_acc"]) > 0
    ]

    if not selisih_idxs or (not ctx_only_idxs and not acc_only_idxs):
        return date_rows, 0

    candidates = []
    for s_idx in selisih_idxs:
        s_row = date_rows[s_idx]
        for c_idx in ctx_only_idxs:
            c_row = date_rows[c_idx]
            gap = abs(round(s_row["net_acc"] - c_row["dpp_ctx"], 2))
            if gap <= diff_gap:
                candidates.append((gap, "ACC_TO_CTX", s_idx, c_idx))
        for a_idx in acc_only_idxs:
            a_row = date_rows[a_idx]
            gap = abs(round(a_row["net_acc"] - s_row["dpp_ctx"], 2))
            if gap <= diff_gap:
                candidates.append((gap, "CTX_TO_ACC", s_idx, a_idx))

    if not candidates:
        return date_rows, 0

    candidates.sort()
    used_idxs = set()
    replaced_rows = []
    realloc_count = 0

    for _, mode, s_idx, u_idx in candidates:
        if s_idx in used_idxs or u_idx in used_idxs:
            continue
        used_idxs.add(s_idx)
        used_idxs.add(u_idx)
        s_row = date_rows[s_idx]
        u_row = date_rows[u_idx]
        if mode == "ACC_TO_CTX":
            replaced_rows.append(
                build_matched_row(s_row["acc_ref"], u_row["ctx_ref"], "Re-alokasi Nominal (Beda Nama)", 0.0, diff_gap)
            )
            replaced_rows.append(build_unmatched_ctx_row(s_row["ctx_ref"]))
        else:
            replaced_rows.append(
                build_matched_row(u_row["acc_ref"], s_row["ctx_ref"], "Re-alokasi Nominal (Beda Nama)", 0.0, diff_gap)
            )
            replaced_rows.append(build_unmatched_acc_row(s_row["acc_ref"]))
        realloc_count += 1

    final_rows = [r for idx, r in enumerate(date_rows) if idx not in used_idxs] + replaced_rows
    return final_rows, realloc_count


def merge_residual_rows(primary_row, secondary_row, diff_gap):
    merged_debit = round(primary_row["debit_acc"] + secondary_row["debit_acc"], 2)
    merged_kredit = round(primary_row["kredit_acc"] + secondary_row["kredit_acc"], 2)
    merged_net = round(primary_row["net_acc"] + secondary_row["net_acc"], 2)
    merged_dpp = round(primary_row["dpp_ctx"] + secondary_row["dpp_ctx"], 2)
    merged_ppn = round(primary_row["ppn_ctx"] + secondary_row["ppn_ctx"], 2)
    merged_diff = round(merged_net - merged_dpp, 2)
    status, kat_selisih = evaluate_diff_status(merged_diff, diff_gap)

    base_methods = []
    for m in (primary_row["method"], secondary_row["method"]):
        if m and m != "Tidak Cocok" and m not in base_methods:
            base_methods.append(m)
    if base_methods:
        merged_method = f"{' & '.join(base_methods)} + Selisih & Beda Nama"
    else:
        merged_method = "Selisih & Beda Nama"

    dpp_parts_list = []
    for p in (primary_row["ctx_dpp_parts"], secondary_row["ctx_dpp_parts"]):
        s = str(p).strip()
        if s and s != "0,00":
            dpp_parts_list.append(s)
    merged_dpp_parts = " + ".join(dpp_parts_list) if dpp_parts_list else "0,00"

    merged_ket_acc = combine_text_values(primary_row["ket_acc"], secondary_row["ket_acc"], sep=" + ")
    merged_buyer_ctx = combine_text_values(primary_row["buyer_ctx"], secondary_row["buyer_ctx"], sep=" + ")
    merged_canonical = primary_row["canonical_key"] or secondary_row["canonical_key"]

    return {
        "date": primary_row["date"],
        "tgl_str": primary_row["tgl_str"],
        "tgl_iso": primary_row["tgl_iso"],
        "no_faktur_acc": combine_faktur_values(primary_row["no_faktur_acc"], secondary_row["no_faktur_acc"]),
        "ket_acc": merged_ket_acc,
        "canonical_key": merged_canonical,
        "no_faktur_ctx": combine_text_values(primary_row["no_faktur_ctx"], secondary_row["no_faktur_ctx"], sep=", "),
        "buyer_ctx": merged_buyer_ctx,
        "npwp_ctx": combine_text_values(primary_row["npwp_ctx"], secondary_row["npwp_ctx"], sep=", "),
        "ctx_count": primary_row["ctx_count"] + secondary_row["ctx_count"],
        "ctx_dpp_parts": merged_dpp_parts,
        "method": merged_method,
        "score": 0.0,
        "debit_acc": merged_debit,
        "kredit_acc": merged_kredit,
        "net_acc": merged_net,
        "dpp_ctx": merged_dpp,
        "ppn_ctx": merged_ppn,
        "diff": merged_diff,
        "abs_diff": abs(merged_diff),
        "status": status,
        "kat_selisih": kat_selisih,
        "acc_ref": None,
        "ctx_ref": None,
    }


def apply_cross_name_residual_fallback(date_rows, diff_gap):
    unmatched_statuses = {"Hanya di Coretax", "Hanya di Accurate"}
    target_statuses = {"Hanya di Coretax", "Hanya di Accurate", "Selisih Nominal"}

    candidate_idxs = [
        idx for idx, r in enumerate(date_rows)
        if r["status"] in target_statuses and abs(r["diff"]) > 0
    ]

    if len(candidate_idxs) < 2:
        return date_rows, 0

    pairs = []
    for pos1 in range(len(candidate_idxs)):
        i = candidate_idxs[pos1]
        r1 = date_rows[i]
        for pos2 in range(pos1 + 1, len(candidate_idxs)):
            j = candidate_idxs[pos2]
            r2 = date_rows[j]
            if (r1["diff"] > 0 and r2["diff"] > 0) or (r1["diff"] < 0 and r2["diff"] < 0):
                continue
            combined_gap = abs(round(r1["diff"] + r2["diff"], 2))
            if combined_gap <= diff_gap:
                is_cross_type = (
                    (r1["status"] == "Selisih Nominal" and r2["status"] in unmatched_statuses)
                    or (r2["status"] == "Selisih Nominal" and r1["status"] in unmatched_statuses)
                )
                priority = 0 if is_cross_type else 1
                pairs.append((priority, combined_gap, i, j))

    pairs.sort()
    used_indices = set()
    merged_results = []
    merged_count = 0

    for _, _, i, j in pairs:
        if i in used_indices or j in used_indices:
            continue
        used_indices.add(i)
        used_indices.add(j)
        r1 = date_rows[i]
        r2 = date_rows[j]
        if r1["status"] == "Selisih Nominal" and r2["status"] != "Selisih Nominal":
            primary, secondary = r1, r2
        elif r2["status"] == "Selisih Nominal" and r1["status"] != "Selisih Nominal":
            primary, secondary = r2, r1
        elif r1["ket_acc"] != "":
            primary, secondary = r1, r2
        else:
            primary, secondary = r2, r1
        merged_results.append(merge_residual_rows(primary, secondary, diff_gap))
        merged_count += 1

    if merged_count == 0:
        return date_rows, 0

    final_date_rows = [
        r for idx, r in enumerate(date_rows) if idx not in used_indices
    ] + merged_results
    return final_date_rows, merged_count


def apply_cross_date_tolerance(all_rows, date_tolerance, diff_gap, alias_pairs):
    if date_tolerance <= 0:
        return all_rows, 0

    acc_only_idxs = [
        i for i, r in enumerate(all_rows)
        if r["status"] == "Hanya di Accurate" and r["acc_ref"] is not None
    ]
    ctx_only_idxs = [
        i for i, r in enumerate(all_rows)
        if r["status"] == "Hanya di Coretax" and r["ctx_ref"] is not None
    ]

    if not acc_only_idxs or not ctx_only_idxs:
        return all_rows, 0

    candidates = []
    for a_idx in acc_only_idxs:
        a = all_rows[a_idx]["acc_ref"]
        for c_idx in ctx_only_idxs:
            c = all_rows[c_idx]["ctx_ref"]
            day_delta = (c["date"] - a["date"]).days
            abs_days = abs(day_delta)
            if abs_days == 0 or abs_days > date_tolerance:
                continue
            amt_diff = abs(round(a["net"] - c["dpp"], 2))
            if amt_diff > diff_gap:
                continue

            is_alias = (
                (a["norm_basic"], c["norm_basic"]) in alias_pairs
                or (a["norm_entity"], c["norm_entity"]) in alias_pairs
            )
            if is_alias or a["norm_basic"] == c["norm_basic"] or a["norm_entity"] == c["norm_entity"]:
                sim = 1.0
            else:
                sim = name_similarity(a["norm_entity"], c["norm_entity"])

            if sim >= 0.85:
                candidates.append((abs_days, -sim, amt_diff, a_idx, c_idx, sim, day_delta))

    if not candidates:
        return all_rows, 0

    candidates.sort()
    used_idxs = set()
    matched_cross_rows = []
    cross_count = 0

    for _, _, _, a_idx, c_idx, sim, day_delta in candidates:
        if a_idx in used_idxs or c_idx in used_idxs:
            continue
        used_idxs.add(a_idx)
        used_idxs.add(c_idx)
        a = all_rows[a_idx]["acc_ref"]
        c = all_rows[c_idx]["ctx_ref"]
        method_label = f"Beda Tanggal ({day_delta:+d} Hari)"
        matched_cross_rows.append(
            build_matched_row(a, c, method_label, round(sim * 100, 1), diff_gap)
        )
        cross_count += 1

    final_rows = [r for idx, r in enumerate(all_rows) if idx not in used_idxs] + matched_cross_rows
    return final_rows, cross_count


def auto_fit_columns(ws, fixed_widths=None):
    fixed_widths = fixed_widths or {}
    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        header_text = str(ws.cell(row=1, column=col_idx).value or "").strip()
        if col_idx in fixed_widths:
            ws.column_dimensions[col_letter].width = fixed_widths[col_idx]
            continue
        if "No. Faktur" in header_text:
            ws.column_dimensions[col_letter].width = 30
            continue
        max_len = 0
        for row_idx in range(1, ws.max_row + 1):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val is None:
                continue
            s_val = str(val)
            if s_val.startswith("="):
                s_val = "000.000.000,00"
            elif isinstance(val, float):
                s_val = f"{val:,.2f}"
            if len(s_val) > max_len:
                max_len = len(s_val)
        ws.column_dimensions[col_letter].width = max(max_len + 4, 12)


def reconcile_acc_coretax(
    acc_file="data_analisis_acc.xlsx",
    ctx_file="data_export_temp.xlsx",
    output_file="Hasil_Komparasi_Acc_vs_Coretax.xlsx",
    config_file="config.conf",
):
    if not os.path.exists(acc_file):
        print(f"--> File tidak ditemukan: {acc_file}")
        return
    if not os.path.exists(ctx_file):
        print(f"--> File tidak ditemukan: {ctx_file}")
        return

    allow_diff_name, diff_gap, date_tolerance, alias_filename = load_compare_config(config_file)
    alias_pairs = load_alias_map(alias_filename)

    df_acc = read_excel_sheet(acc_file, sheet_name="Hasil Analisis")
    df_retur = read_excel_sheet(acc_file, sheet_name="Retur Penjualan")
    df_ctx = read_excel_sheet(ctx_file, sheet_name=0)

    acc_records = []
    for idx, row in df_acc.iterrows():
        dt = parse_date_flexible(row.get("Tanggal"))
        if dt is None:
            continue
        ket = "" if pd.isna(row.get("Keterangan")) else str(row.get("Keterangan")).strip()
        if not ket:
            continue
        faktur_raw = format_faktur_cell(row.get("No. Faktur"))
        debit = parse_amount(row.get("Debit"))
        kredit = parse_amount(row.get("Kredit"))
        net_val = round(kredit - debit, 2)
        acc_records.append({
            "id": idx,
            "date": dt,
            "tgl_str": dt.strftime("%d/%m/%y"),
            "tgl_iso": dt.strftime("%Y-%m-%d"),
            "no_faktur": faktur_raw,
            "keterangan": ket,
            "norm_basic": normalize_basic(ket),
            "norm_entity": normalize_entity(ket),
            "debit": round(debit, 2),
            "kredit": round(kredit, 2),
            "net": net_val,
        })

    print(f"--> Data Hasil Analisis terbaca: {len(acc_records)} baris")

    col_buyer = find_column(df_ctx.columns, "Nama Pembeli BKP/Penerima Manfaat BKP Tidak Berwujud/Penerima JKP")
    col_npwp = find_column(df_ctx.columns, "NPWP/NIK/Nomor Paspor")
    col_faktur = find_column(df_ctx.columns, "Faktur Pajak/Dokumen Tertentu/Nota Retur/Nota Pembatalan - Nomor")
    col_tgl = find_column(df_ctx.columns, "Faktur Pajak/Dokumen Tertentu/Nota Retur/Nota Pembatalan - Tanggal")
    col_dpp = find_column(df_ctx.columns, "Harga Jual/Penggantian/DPP (Rupiah)")
    col_dpp_lain = find_column(df_ctx.columns, "DPP Nilai Lain/ DPP (Rupiah)")
    col_ppn = find_column(df_ctx.columns, "PPN (Rupiah)")
    col_ppnbm = find_column(df_ctx.columns, "PPnBM (Rupiah)")

    ctx_grouped = {}
    raw_ctx_count = 0
    for _, row in df_ctx.iterrows():
        dt = parse_date_flexible(row.get(col_tgl))
        if dt is None:
            continue
        buyer = "" if pd.isna(row.get(col_buyer)) else str(row.get(col_buyer)).strip()
        if not buyer:
            continue
        raw_ctx_count += 1
        npwp = "" if col_npwp is None or pd.isna(row.get(col_npwp)) else str(row.get(col_npwp)).strip()
        faktur_no = "" if col_faktur is None or pd.isna(row.get(col_faktur)) else str(row.get(col_faktur)).strip()
        dpp_val = parse_amount(row.get(col_dpp))
        dpp_lain_val = parse_amount(row.get(col_dpp_lain)) if col_dpp_lain else 0.0
        ppn_val = parse_amount(row.get(col_ppn)) if col_ppn else 0.0
        ppnbm_val = parse_amount(row.get(col_ppnbm)) if col_ppnbm else 0.0

        b_basic = normalize_basic(buyer)
        g_key = (dt, b_basic)
        if g_key not in ctx_grouped:
            ctx_grouped[g_key] = {
                "date": dt,
                "tgl_str": dt.strftime("%d/%m/%y"),
                "tgl_iso": dt.strftime("%Y-%m-%d"),
                "buyer": buyer,
                "norm_basic": b_basic,
                "norm_entity": normalize_entity(buyer),
                "npwp_list": [],
                "faktur_list": [],
                "dpp_parts": [],
                "dpp": 0.0,
                "dpp_lain": 0.0,
                "ppn": 0.0,
                "ppnbm": 0.0,
                "count": 0,
            }
        entry = ctx_grouped[g_key]
        if npwp and npwp not in entry["npwp_list"]:
            entry["npwp_list"].append(npwp)
        if faktur_no and faktur_no not in entry["faktur_list"]:
            entry["faktur_list"].append(faktur_no)
        entry["dpp_parts"].append(fmt_id_num(dpp_val))
        entry["dpp"] = round(entry["dpp"] + dpp_val, 2)
        entry["dpp_lain"] = round(entry["dpp_lain"] + dpp_lain_val, 2)
        entry["ppn"] = round(entry["ppn"] + ppn_val, 2)
        entry["ppnbm"] = round(entry["ppnbm"] + ppnbm_val, 2)
        entry["count"] += 1

    print(f"--> Data Coretax terbaca: {raw_ctx_count} faktur ({len(ctx_grouped)} kelompok pembeli-tanggal)")

    acc_by_date = {}
    for rec in acc_records:
        acc_by_date.setdefault(rec["date"], []).append(rec)

    ctx_by_date = {}
    for idx_c, rec in enumerate(ctx_grouped.values()):
        rec["id"] = idx_c
        ctx_by_date.setdefault(rec["date"], []).append(rec)

    all_dates = sorted(set(acc_by_date.keys()) | set(ctx_by_date.keys()))
    comparison_rows = []
    total_combo = 0
    total_realloc = 0
    total_cross_merged = 0

    for dt in all_dates:
        a_list = acc_by_date.get(dt, [])
        c_list = ctx_by_date.get(dt, [])
        date_rows = match_same_date_multi_tier(a_list, c_list, allow_diff_name, diff_gap, alias_pairs)

        if allow_diff_name:
            date_rows, combo_cnt = apply_subset_sum_fallback(date_rows, diff_gap)
            total_combo += combo_cnt

            date_rows, realloc_cnt = apply_gross_leg_reallocation(date_rows, diff_gap)
            total_realloc += realloc_cnt

            date_rows, merged_cnt = apply_cross_name_residual_fallback(date_rows, diff_gap)
            total_cross_merged += merged_cnt

        comparison_rows.extend(date_rows)

    comparison_rows, total_cross_date = apply_cross_date_tolerance(
        comparison_rows, date_tolerance, diff_gap, alias_pairs
    )

    if allow_diff_name:
        print(
            f"--> Fallback lintas nama: {total_combo} kombinasi faktur, "
            f"{total_realloc} re-alokasi nominal, {total_cross_merged} gabungan selisih"
        )
    if total_cross_date > 0:
        print(f"--> Fallback toleransi tanggal (+-{date_tolerance} hari): {total_cross_date} pasangan cocok")

    comparison_rows.sort(key=lambda r: (r["date"], r["canonical_key"], r["ket_acc"], r["buyer_ctx"]))
    diff_rows = [r for r in comparison_rows if r["abs_diff"] > 0]
    diff_rows.sort(key=lambda r: (r["date"], -r["abs_diff"], r["canonical_key"]))

    retur_records = []
    for _, row in df_retur.iterrows():
        dt = parse_date_flexible(row.get("Tanggal"))
        if dt is None:
            continue
        nama_data = "" if pd.isna(row.get("Nama Data")) else str(row.get("Nama Data")).strip()
        no_faktur = "" if pd.isna(row.get("No. Faktur")) else str(row.get("No. Faktur")).strip()
        ket = "" if pd.isna(row.get("Keterangan")) else str(row.get("Keterangan")).strip()
        debit = round(parse_amount(row.get("Debit")), 2)
        kredit = round(parse_amount(row.get("Kredit")), 2)
        balance = "" if pd.isna(row.get("Balance")) else str(row.get("Balance")).strip()
        cabang = "LAINNYA"
        parts = no_faktur.split("/")
        if len(parts) >= 2 and parts[1].strip():
            cabang = parts[1].strip().upper()
        retur_records.append({
            "date": dt,
            "tgl_str": dt.strftime("%d/%m/%y"),
            "nama_data": nama_data if nama_data else "Retur Penjualan",
            "no_faktur": no_faktur,
            "cabang": cabang,
            "keterangan": ket,
            "debit": debit,
            "kredit": kredit,
            "balance": balance,
        })

    wb = openpyxl.Workbook()
    ws_ringkasan = wb.active
    ws_ringkasan.title = "Ringkasan Akhir"
    ws_komparasi = wb.create_sheet(title="Hasil Komparasi")
    ws_selisih = wb.create_sheet(title="Daftar Selisih")
    ws_jejak = wb.create_sheet(title="Jejak Perhitungan")
    ws_retur = wb.create_sheet(title="Retur Penjualan")

    num_fmt = f"{chr(35)},{chr(35)}{chr(35)}0.00"
    font_title = Font(name="Arial", size=11, bold=True, color="000080")
    font_sec = Font(name="Arial", size=10, bold=True, color="0000FF")
    font_hdr = Font(name="Arial", size=9, bold=True, color="0000FF")
    font_data = Font(name="Arial", size=9)
    font_bold = Font(name="Arial", size=9, bold=True)

    fill_hdr = PatternFill(start_color="EEF4FF", end_color="EEF4FF", fill_type="solid")
    fill_tot = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    fill_ok = PatternFill(start_color="EBF8EE", end_color="EBF8EE", fill_type="solid")
    fill_round = PatternFill(start_color="FFF9E6", end_color="FFF9E6", fill_type="solid")
    fill_warn = PatternFill(start_color="FDECEC", end_color="FDECEC", fill_type="solid")

    border_hdr = Border(bottom=Side(style="thin", color="808080"))
    border_tot = Border(top=Side(style="thin", color="808080"), bottom=Side(style="double", color="808080"))
    border_thin = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    comp_headers = [
        "Tanggal",
        "Tanggal ISO",
        "No. Faktur Acc",
        "Keterangan (Accurate)",
        "No. Faktur Coretax",
        "Nama Pembeli (Coretax)",
        "Metode Cocok",
        "Debit Acc",
        "Kredit Acc",
        "Kredit - Debit (Acc)",
        "DPP (Coretax)",
        "Selisih (Acc - Coretax)",
        "Status",
    ]
    for c_idx, h_text in enumerate(comp_headers, start=1):
        cell = ws_komparasi.cell(row=1, column=c_idx, value=h_text)
        cell.font = font_hdr
        cell.fill = fill_hdr
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border_hdr

    for r_idx, item in enumerate(comparison_rows, start=2):
        vals = [
            item["tgl_str"],
            item["tgl_iso"],
            item["no_faktur_acc"],
            item["ket_acc"],
            item["no_faktur_ctx"],
            item["buyer_ctx"],
            item["method"],
            item["debit_acc"],
            item["kredit_acc"],
            item["net_acc"],
            item["dpp_ctx"],
            f"=J{r_idx}-K{r_idx}",
            item["status"],
        ]
        if item["status"] == "Sesuai":
            row_fill = fill_ok
        elif item["status"] == "Selisih Pembulatan":
            row_fill = fill_round
        else:
            row_fill = fill_warn

        for c_idx, val in enumerate(vals, start=1):
            cell = ws_komparasi.cell(row=r_idx, column=c_idx, value=val)
            cell.font = font_data
            if c_idx in (1, 2):
                cell.data_type = "s"
                cell.number_format = "@"
                cell.alignment = Alignment(horizontal="left", vertical="center")
            elif c_idx in (3, 5):
                if isinstance(val, int):
                    cell.number_format = "0"
                else:
                    cell.data_type = "s"
                    cell.number_format = "@"
                cell.alignment = Alignment(horizontal="left", vertical="center")
            elif c_idx in (8, 9, 10, 11, 12):
                cell.number_format = num_fmt
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx == 13:
                cell.fill = row_fill
                cell.alignment = Alignment(horizontal="left", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    comp_last = len(comparison_rows) + 1
    if comparison_rows:
        tot_r = comp_last + 1
        ws_komparasi.cell(row=tot_r, column=1, value="TOTAL").font = font_bold
        for c_idx in range(1, 14):
            cell = ws_komparasi.cell(row=tot_r, column=c_idx)
            cell.font = font_bold
            cell.fill = fill_tot
            cell.border = border_tot
        for c_idx in (8, 9, 10, 11, 12):
            col_let = get_column_letter(c_idx)
            c_tot = ws_komparasi.cell(row=tot_r, column=c_idx, value=f"=SUM({col_let}2:{col_let}{comp_last})")
            c_tot.number_format = num_fmt
            c_tot.alignment = Alignment(horizontal="right", vertical="center")

    auto_fit_columns(ws_komparasi, fixed_widths={3: 30, 4: 34, 5: 30, 6: 34})

    diff_headers = [
        "Tanggal",
        "No. Faktur Acc",
        "Keterangan (Accurate)",
        "No. Faktur Coretax",
        "Nama Pembeli (Coretax)",
        "Kredit - Debit (Acc)",
        "DPP (Coretax)",
        "Selisih (Acc - Coretax)",
        "Kategori Selisih",
    ]
    for c_idx, h_text in enumerate(diff_headers, start=1):
        cell = ws_selisih.cell(row=1, column=c_idx, value=h_text)
        cell.font = font_hdr
        cell.fill = fill_hdr
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border_hdr

    for r_idx, item in enumerate(diff_rows, start=2):
        vals = [
            item["tgl_str"],
            item["no_faktur_acc"],
            item["ket_acc"],
            item["no_faktur_ctx"],
            item["buyer_ctx"],
            item["net_acc"],
            item["dpp_ctx"],
            f"=F{r_idx}-G{r_idx}",
            item["kat_selisih"],
        ]
        row_fill = fill_round if item["status"] == "Selisih Pembulatan" else fill_warn
        for c_idx, val in enumerate(vals, start=1):
            cell = ws_selisih.cell(row=r_idx, column=c_idx, value=val)
            cell.font = font_data
            if c_idx == 1:
                cell.data_type = "s"
                cell.number_format = "@"
                cell.alignment = Alignment(horizontal="left", vertical="center")
            elif c_idx in (2, 4):
                if isinstance(val, int):
                    cell.number_format = "0"
                else:
                    cell.data_type = "s"
                    cell.number_format = "@"
                cell.alignment = Alignment(horizontal="left", vertical="center")
            elif c_idx in (6, 7, 8):
                cell.number_format = num_fmt
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx == 9:
                cell.fill = row_fill
                cell.alignment = Alignment(horizontal="left", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    diff_last = len(diff_rows) + 1
    if diff_rows:
        tot_r = diff_last + 1
        ws_selisih.cell(row=tot_r, column=1, value="TOTAL SELISIH").font = font_bold
        for c_idx in range(1, 10):
            cell = ws_selisih.cell(row=tot_r, column=c_idx)
            cell.font = font_bold
            cell.fill = fill_tot
            cell.border = border_tot
        for c_idx in (6, 7, 8):
            col_let = get_column_letter(c_idx)
            c_tot = ws_selisih.cell(row=tot_r, column=c_idx, value=f"=SUM({col_let}2:{col_let}{diff_last})")
            c_tot.number_format = num_fmt
            c_tot.alignment = Alignment(horizontal="right", vertical="center")

    auto_fit_columns(ws_selisih, fixed_widths={2: 30, 3: 34, 4: 30, 5: 34})

    jejak_headers = [
        "Tanggal Acc",
        "Tanggal Coretax",
        "Kunci Pencocokan",
        "Keterangan Accurate",
        "No. Faktur Acc",
        "Debit Acc",
        "Kredit Acc",
        "Netto Acc (Kredit - Debit)",
        "Nama Pembeli Coretax",
        "NPWP/NIK",
        "Jml Faktur Coretax",
        "No. Faktur Coretax",
        "Rincian Penjumlahan DPP Coretax",
        "Total DPP Coretax",
        "Total PPN Coretax",
        "Selisih (Acc - Coretax)",
        "Metode & Skor (%)",
    ]
    for c_idx, h_text in enumerate(jejak_headers, start=1):
        cell = ws_jejak.cell(row=1, column=c_idx, value=h_text)
        cell.font = font_hdr
        cell.fill = fill_hdr
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border_hdr

    for r_idx, item in enumerate(comparison_rows, start=2):
        metode_skor = f"{item['method']} ({item['score']}%)" if item["score"] > 0 else item["method"]
        vals = [
            item["tgl_str"],
            item["tgl_iso"],
            item["canonical_key"],
            item["ket_acc"],
            item["no_faktur_acc"],
            item["debit_acc"],
            item["kredit_acc"],
            f"=G{r_idx}-F{r_idx}",
            item["buyer_ctx"],
            item["npwp_ctx"],
            item["ctx_count"],
            item["no_faktur_ctx"],
            item["ctx_dpp_parts"],
            item["dpp_ctx"],
            item["ppn_ctx"],
            f"=H{r_idx}-N{r_idx}",
            metode_skor,
        ]
        for c_idx, val in enumerate(vals, start=1):
            cell = ws_jejak.cell(row=r_idx, column=c_idx, value=val)
            cell.font = font_data
            if c_idx in (1, 2, 10):
                cell.data_type = "s"
                cell.number_format = "@"
                cell.alignment = Alignment(horizontal="left", vertical="center")
            elif c_idx in (5, 12):
                if isinstance(val, int):
                    cell.number_format = "0"
                else:
                    cell.data_type = "s"
                    cell.number_format = "@"
                cell.alignment = Alignment(horizontal="left", vertical="center")
            elif c_idx == 11:
                cell.number_format = "0"
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx in (6, 7, 8, 14, 15, 16):
                cell.number_format = num_fmt
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    jejak_last = len(comparison_rows) + 1
    if comparison_rows:
        tot_r = jejak_last + 1
        ws_jejak.cell(row=tot_r, column=1, value="TOTAL").font = font_bold
        for c_idx in range(1, 18):
            cell = ws_jejak.cell(row=tot_r, column=c_idx)
            cell.font = font_bold
            cell.fill = fill_tot
            cell.border = border_tot
        ws_jejak.cell(row=tot_r, column=11, value=f"=SUM(K2:K{jejak_last})").number_format = "0"
        for c_idx in (6, 7, 8, 14, 15, 16):
            col_let = get_column_letter(c_idx)
            c_tot = ws_jejak.cell(row=tot_r, column=c_idx, value=f"=SUM({col_let}2:{col_let}{jejak_last})")
            c_tot.number_format = num_fmt
            c_tot.alignment = Alignment(horizontal="right", vertical="center")

    auto_fit_columns(ws_jejak, fixed_widths={4: 32, 5: 30, 9: 32, 12: 30, 13: 36})

    retur_headers = [
        "Tanggal",
        "Nama Data",
        "No. Faktur",
        "Cabang",
        "Keterangan",
        "Debit",
        "Kredit",
        "Kredit - Debit",
        "Balance",
    ]
    for c_idx, h_text in enumerate(retur_headers, start=1):
        cell = ws_retur.cell(row=1, column=c_idx, value=h_text)
        cell.font = font_hdr
        cell.fill = fill_hdr
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border_hdr

    for r_idx, item in enumerate(retur_records, start=2):
        vals = [
            item["tgl_str"],
            item["nama_data"],
            item["no_faktur"],
            item["cabang"],
            item["keterangan"],
            item["debit"],
            item["kredit"],
            f"=G{r_idx}-F{r_idx}",
            item["balance"],
        ]
        for c_idx, val in enumerate(vals, start=1):
            cell = ws_retur.cell(row=r_idx, column=c_idx, value=val)
            cell.font = font_data
            if c_idx in (1, 3):
                cell.data_type = "s"
                cell.number_format = "@"
                cell.alignment = Alignment(horizontal="left", vertical="center")
            elif c_idx in (6, 7, 8):
                cell.number_format = num_fmt
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx == 9:
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    retur_last = len(retur_records) + 1
    retur_tot_row = retur_last + 1 if retur_records else 2
    ws_retur.cell(row=retur_tot_row, column=1, value="TOTAL RETUR PENJUALAN").font = font_bold
    for c_idx in range(1, 10):
        cell = ws_retur.cell(row=retur_tot_row, column=c_idx)
        cell.font = font_bold
        cell.fill = fill_tot
        cell.border = border_tot
    if retur_records:
        for c_idx in (6, 7, 8):
            col_let = get_column_letter(c_idx)
            c_tot = ws_retur.cell(row=retur_tot_row, column=c_idx, value=f"=SUM({col_let}2:{col_let}{retur_last})")
            c_tot.number_format = num_fmt
            c_tot.alignment = Alignment(horizontal="right", vertical="center")
    else:
        for c_idx in (6, 7, 8):
            c_tot = ws_retur.cell(row=retur_tot_row, column=c_idx, value=0.0)
            c_tot.number_format = num_fmt

    cabang_list = sorted({r["cabang"] for r in retur_records})
    if cabang_list:
        det_start = retur_tot_row + 3
        ws_retur.cell(row=det_start, column=1, value="RINCIAN RETUR PER CABANG").font = font_sec
        det_hdr_row = det_start + 1
        det_headers = ["Cabang", "Jumlah Transaksi", "Total Debit", "Total Kredit", "Kredit - Debit"]
        for c_idx, h_text in enumerate(det_headers, start=1):
            c = ws_retur.cell(row=det_hdr_row, column=c_idx, value=h_text)
            c.font = font_hdr
            c.fill = fill_hdr
            c.border = border_hdr
            c.alignment = Alignment(horizontal="center", vertical="center")
        for idx_cb, cb in enumerate(cabang_list, start=det_hdr_row + 1):
            c1 = ws_retur.cell(row=idx_cb, column=1, value=cb)
            c1.font = font_data
            c2 = ws_retur.cell(row=idx_cb, column=2, value=f'=COUNTIF($D$2:$D${retur_last}, A{idx_cb})')
            c2.font = font_data
            c2.number_format = "0"
            c2.alignment = Alignment(horizontal="center", vertical="center")
            c3 = ws_retur.cell(row=idx_cb, column=3, value=f'=SUMIF($D$2:$D${retur_last}, A{idx_cb}, $F$2:$F${retur_last})')
            c3.font = font_data
            c3.number_format = num_fmt
            c4 = ws_retur.cell(row=idx_cb, column=4, value=f'=SUMIF($D$2:$D${retur_last}, A{idx_cb}, $G$2:$G${retur_last})')
            c4.font = font_data
            c4.number_format = num_fmt
            c5 = ws_retur.cell(row=idx_cb, column=5, value=f"=D{idx_cb}-C{idx_cb}")
            c5.font = font_data
            c5.number_format = num_fmt

    auto_fit_columns(ws_retur, fixed_widths={3: 30, 5: 42})

    ws_ringkasan.cell(row=1, column=1, value="RINGKASAN KOMPARASI PENJUALAN (ACCURATE VS CORETAX) & RETUR PENJUALAN").font = font_title

    ws_ringkasan.cell(row=3, column=1, value="1. REKAPITULASI PER STATUS KOMPARASI (HASIL ANALISIS VS CORETAX)").font = font_sec
    r_headers_1 = [
        "Status Komparasi",
        "Jumlah Baris",
        "Total Debit Acc",
        "Total Kredit Acc",
        "Netto Acc (Kredit - Debit)",
        "Total DPP Coretax",
        "Total Selisih (Acc - Coretax)",
    ]
    for c_idx, h_text in enumerate(r_headers_1, start=1):
        c = ws_ringkasan.cell(row=4, column=c_idx, value=h_text)
        c.font = font_hdr
        c.fill = fill_hdr
        c.border = border_hdr
        c.alignment = Alignment(horizontal="center", vertical="center")

    status_list = [
        "Sesuai",
        "Selisih Pembulatan",
        "Selisih Nominal",
        "Hanya di Accurate",
        "Hanya di Coretax",
    ]
    for idx_s, st_name in enumerate(status_list, start=5):
        c_st = ws_ringkasan.cell(row=idx_s, column=1, value=st_name)
        c_st.font = font_data
        c_st.border = border_thin
        if st_name == "Sesuai":
            c_st.fill = fill_ok
        elif st_name == "Selisih Pembulatan":
            c_st.fill = fill_round
        else:
            c_st.fill = fill_warn

        if comparison_rows:
            c_cnt = ws_ringkasan.cell(row=idx_s, column=2, value=f"=COUNTIF('Hasil Komparasi'!$M$2:$M${comp_last}, A{idx_s})")
            c_deb = ws_ringkasan.cell(row=idx_s, column=3, value=f"=SUMIF('Hasil Komparasi'!$M$2:$M${comp_last}, A{idx_s}, 'Hasil Komparasi'!$H$2:$H${comp_last})")
            c_kre = ws_ringkasan.cell(row=idx_s, column=4, value=f"=SUMIF('Hasil Komparasi'!$M$2:$M${comp_last}, A{idx_s}, 'Hasil Komparasi'!$I$2:$I${comp_last})")
            c_net = ws_ringkasan.cell(row=idx_s, column=5, value=f"=SUMIF('Hasil Komparasi'!$M$2:$M${comp_last}, A{idx_s}, 'Hasil Komparasi'!$J$2:$J${comp_last})")
            c_ctx = ws_ringkasan.cell(row=idx_s, column=6, value=f"=SUMIF('Hasil Komparasi'!$M$2:$M${comp_last}, A{idx_s}, 'Hasil Komparasi'!$K$2:$K${comp_last})")
            c_dif = ws_ringkasan.cell(row=idx_s, column=7, value=f"=SUMIF('Hasil Komparasi'!$M$2:$M${comp_last}, A{idx_s}, 'Hasil Komparasi'!$L$2:$L${comp_last})")
        else:
            c_cnt = ws_ringkasan.cell(row=idx_s, column=2, value=0)
            c_deb = ws_ringkasan.cell(row=idx_s, column=3, value=0.0)
            c_kre = ws_ringkasan.cell(row=idx_s, column=4, value=0.0)
            c_net = ws_ringkasan.cell(row=idx_s, column=5, value=0.0)
            c_ctx = ws_ringkasan.cell(row=idx_s, column=6, value=0.0)
            c_dif = ws_ringkasan.cell(row=idx_s, column=7, value=0.0)

        c_cnt.font = font_data
        c_cnt.number_format = "0"
        c_cnt.alignment = Alignment(horizontal="center", vertical="center")
        c_cnt.border = border_thin
        for col_money in (c_deb, c_kre, c_net, c_ctx, c_dif):
            col_money.font = font_data
            col_money.number_format = num_fmt
            col_money.alignment = Alignment(horizontal="right", vertical="center")
            col_money.border = border_thin

    tot_s1 = 10
    ws_ringkasan.cell(row=tot_s1, column=1, value="TOTAL KESELURUHAN").font = font_bold
    for c_idx in range(1, 8):
        c = ws_ringkasan.cell(row=tot_s1, column=c_idx)
        c.font = font_bold
        c.fill = fill_tot
        c.border = border_tot
    ws_ringkasan.cell(row=tot_s1, column=2, value="=SUM(B5:B9)").number_format = "0"
    ws_ringkasan.cell(row=tot_s1, column=2).alignment = Alignment(horizontal="center", vertical="center")
    for c_idx in range(3, 8):
        col_let = get_column_letter(c_idx)
        c = ws_ringkasan.cell(row=tot_s1, column=c_idx, value=f"=SUM({col_let}5:{col_let}9)")
        c.number_format = num_fmt
        c.alignment = Alignment(horizontal="right", vertical="center")

    ws_ringkasan.cell(row=12, column=1, value="2. REKAPITULASI RETUR PENJUALAN & POSISI PENJUALAN BERSIH").font = font_sec
    r_headers_2 = [
        "Keterangan",
        "Jumlah Baris",
        "Total Debit",
        "Total Kredit",
        "Netto (Kredit - Debit)",
    ]
    for c_idx, h_text in enumerate(r_headers_2, start=1):
        c = ws_ringkasan.cell(row=13, column=c_idx, value=h_text)
        c.font = font_hdr
        c.fill = fill_hdr
        c.border = border_hdr
        c.alignment = Alignment(horizontal="center", vertical="center")

    retur_rows_summary = [
        ("Penjualan Bersih Sebelum Retur (Hasil Analisis)", "=B10", "=C10", "=D10", "=E10"),
        ("Retur Penjualan", len(retur_records), f"='Retur Penjualan'!F{retur_tot_row}", f"='Retur Penjualan'!G{retur_tot_row}", f"='Retur Penjualan'!H{retur_tot_row}"),
        ("Penjualan Neto Setelah Retur (Accurate)", "=B14+B15", "=C14+C15", "=D14+D15", "=E14+E15"),
    ]
    for idx_r2, (lbl, f_cnt, f_deb, f_kre, f_net) in enumerate(retur_rows_summary, start=14):
        is_last = idx_r2 == 16
        f_use = font_bold if is_last else font_data
        b_use = border_tot if is_last else border_thin
        fl_use = fill_tot if is_last else PatternFill(fill_type=None)

        c1 = ws_ringkasan.cell(row=idx_r2, column=1, value=lbl)
        c1.font = f_use
        c1.border = b_use
        if is_last:
            c1.fill = fl_use

        c2 = ws_ringkasan.cell(row=idx_r2, column=2, value=f_cnt)
        c2.font = f_use
        c2.number_format = "0"
        c2.alignment = Alignment(horizontal="center", vertical="center")
        c2.border = b_use
        if is_last:
            c2.fill = fl_use

        for col_i, f_val in enumerate([f_deb, f_kre, f_net], start=3):
            cm = ws_ringkasan.cell(row=idx_r2, column=col_i, value=f_val)
            cm.font = f_use
            cm.number_format = num_fmt
            cm.alignment = Alignment(horizontal="right", vertical="center")
            cm.border = b_use
            if is_last:
                cm.fill = fl_use

    auto_fit_columns(ws_ringkasan, fixed_widths={1: 42})

    wb.save(output_file)
    print(f"--> Komparasi selesai: {len(comparison_rows)} baris komparasi, {len(diff_rows)} baris selisih, {len(retur_records)} baris retur")
    print(f"--> File hasil disimpan ke: {output_file}")


if __name__ == "__main__":
    reconcile_acc_coretax(
        acc_file="data_analisis_acc.xlsx",
        ctx_file="data_export_temp.xlsx",
        output_file="Hasil_Komparasi_Acc_vs_Coretax.xlsx",
        config_file="config.conf",
    )