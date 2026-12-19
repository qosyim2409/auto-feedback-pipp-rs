import calendar
from copy import deepcopy
from datetime import datetime
from decimal import Decimal, ROUND_HALF_UP
import hmac
from io import BytesIO
import os
import re

import numpy as np
import openpyxl
import pandas as pd
import streamlit as st
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt

st.set_page_config(page_title="AUTO FEEDBACK PIPP RS", page_icon="📄", layout="wide")

TEMPLATE_DOCX_PATH = "Surat_Umpan_Balik_Capaian_PIPP_RS_Oktober_2026 revisi.docx"

# Daftar FKRTL referensi Oktober 2026 (32 FKRTL pada Word acuan)
WORD_OCT_2026_CODES = {
    "1107R001", "0169R010", "0169R016", "1109R004", "0168R008", "1108R001",
    "0169R011", "0169R020", "1109R002", "1108R003", "1109R001", "0169R008",
    "0168R009", "1108R008", "0175R008", "1107R002", "0169R007", "0169R003",
    "0169R009", "0168R005", "1108R007", "0168R010", "0169R017", "0169R018",
    "0169R019", "0168S001", "1108R004", "0168R002", "0169R012", "0168S003",
    "1107R004", "0168S002",
}

# FKRTL Non-Operatif berdasarkan dokumen Word Oktober 2026
NON_OPERATIF_CODES = {"0168S001", "0168S003", "1107R004", "0168S002"}

# FKRTL Non-Persalinan acuan Tabel 7 (Gambar No 3)
NON_PERSALINAN_CODES = {"0168S003", "1107R004"}

# Urutan resmi 33 FKRTL sesuai Tabel Word / Capaian (No 1-33)
FKRTL_MASTER_ORDER = [
    ("1107R001", "RSUD Kardinah, Tegal"),
    ("0169R010", "RSU Allam Medica"),
    ("0169R016", "RS Harapan Sehat Jatibarang"),
    ("1109R004", "RS Dedy Jaya"),
    ("0168R008", "RS Harapan Sehat Slawi"),
    ("1108R001", "RSUD DR. Soeselo Kab. Tegal"),
    ("0169R011", "RSU Islami Mutiara Bunda"),
    ("0169R020", "RSU Bhakti Asih Brebes"),
    ("1109R002", "RSU Siti Asiyah"),
    ("1108R003", "Rumkit Tk IV 04.07.01 Tegal"),
    ("1109R001", "RSUD Brebes Kab. Brebes"),
    ("0169R008", "RSU Muhammadiyah Siti Aminah"),
    ("0168R009", "RS Hawari Essa"),
    ("1108R008", "RSIA Pala Raya"),
    ("0175R008", "RSIA Kasih Ibu Kota Tegal"),
    ("1107R002", "RSI Harapan Anda, Tegal"),
    ("0169R007", "RSUD Bumiayu"),
    ("0169R003", "RSU Dera As-Syifa"),
    ("0169R009", "RS Amanah Mahmudah"),
    ("0168R005", "RSU Adella Slawi"),
    ("1108R007", "RSI PKU Muhammadiyah Tegal"),
    ("0168R010", "RSU Mitra Siaga Tarub"),
    ("0169R017", "RSUD IR Soekarno"),
    ("0169R018", "RS Harapan Sehat Bumiayu"),
    ("0169R019", "RSIA Nuzula"),
    ("0168S001", "Klinik Utama An Nisaa"),
    ("1108R004", "RS Mitra Siaga, Tegal"),
    ("0168R002", "RSUD Suradadi"),
    ("0169R012", "RSIA Permata Insani"),
    ("0168S003", "Klinik Muhammadiyah Jatinegara"),
    ("1107R004", "Klinik Paru Masyarakat Kota Tegal"),
    ("0168S002", "Klinik Gumayun"),
    ("0169R021", "RS Prima Insan Mulia"),
]
FKRTL_NAME_BY_CODE = dict(FKRTL_MASTER_ORDER)

# Daftar 7 FKRTL perbedaan realisasi SIPP antara Excel Capaian (update 30/10/2026) dan Word Oktober 2026
AUDIT_SIPP_WORD_DIFFS = [
    {"Kode PPK": "0169R011", "Nama FKRTL": "RSU Islami Mutiara Bunda", "Realisasi Word": 46, "Capaian Word": "92%"},
    {"Kode PPK": "0169R020", "Nama FKRTL": "RSU Bhakti Asih Brebes", "Realisasi Word": 23, "Capaian Word": "46%"},
    {"Kode PPK": "1109R002", "Nama FKRTL": "RSU Siti Asiyah", "Realisasi Word": 15, "Capaian Word": "30%"},
    {"Kode PPK": "1109R001", "Nama FKRTL": "RSUD Brebes Kab. Brebes", "Realisasi Word": 54, "Capaian Word": "108%"},
    {"Kode PPK": "1107R002", "Nama FKRTL": "RSI Harapan Anda, Tegal", "Realisasi Word": 340, "Capaian Word": "680%"},
    {"Kode PPK": "0169R017", "Nama FKRTL": "RSUD IR Soekarno", "Realisasi Word": 47, "Capaian Word": "94%"},
    {"Kode PPK": "1108R004", "Nama FKRTL": "RS Mitra Siaga, Tegal", "Realisasi Word": 168, "Capaian Word": "336%"},
]

BBL_SCORE_WEIGHTS = {
    "Tepat hari lahir": 10,
    "Terlambat ≤3 hari": 7,
    "Terlambat >3–7 hari": 4,
    "Terlambat >7–28 hari": 1,
    "Terlambat >28 hari": 0,
    "Error sebelum lahir": 0,
}

BBL_CATEGORIES = [
    "Tepat hari lahir",
    "Terlambat ≤3 hari",
    "Terlambat >3–7 hari",
    "Terlambat >7–28 hari",
    "Terlambat >28 hari",
    "Error sebelum lahir",
    "Tidak diketahui",
]


# ------------------ Helpers ------------------
def round_half_up(v, digits=0):
    if v is None or pd.isna(v):
        return np.nan
    try:
        fv = float(v)
        if not np.isfinite(fv):
            return np.nan
        q = Decimal("1") if digits == 0 else Decimal("10") ** (-digits)
        return float(Decimal(str(fv)).quantize(q, rounding=ROUND_HALF_UP))
    except Exception:
        return np.nan


def parse_num(v):
    """Parse angka tanpa memaksa nilai kosong/teks menjadi 0."""
    if v is None or pd.isna(v):
        return np.nan
    if isinstance(v, (int, float, np.integer, np.floating)):
        fv = float(v)
        return fv if np.isfinite(fv) else np.nan
    s = str(v).strip()
    if s == "":
        return np.nan
    s_norm = s.replace(",", ".")
    try:
        return float(s_norm)
    except Exception:
        return np.nan


def parse_raw_cell(v):
    """Pertahankan teks status atau angka bersih tanpa mengubah kosong menjadi 0."""
    if v is None or pd.isna(v):
        return ""
    if isinstance(v, (int, np.integer)):
        return str(int(v))
    if isinstance(v, (float, np.floating)):
        if not np.isfinite(v):
            return ""
        if float(v).is_integer():
            return str(int(round(v)))
        return str(v)
    return str(v).strip()


def fmt_int_id(v, empty_label="N/A"):
    if v is None or pd.isna(v):
        return empty_label
    try:
        fv = round_half_up(float(v), 0)
        if pd.isna(fv):
            return empty_label
        return f"{int(fv):,}".replace(",", ".")
    except Exception:
        return str(v)


def fmt_dec_id(v, digits=2, empty_label="N/A"):
    if v is None or pd.isna(v):
        return empty_label
    try:
        rv = round_half_up(float(v), digits)
        if pd.isna(rv):
            return empty_label
        return f"{rv:.{digits}f}".replace(".", ",")
    except Exception:
        return str(v)


def fmt_pct_id(v, digits=0, empty_label="N/A"):
    if v is None or pd.isna(v):
        return empty_label
    try:
        rv = round_half_up(float(v), digits)
        if pd.isna(rv):
            return empty_label
        return f"{rv:.{digits}f}%".replace(".", ",")
    except Exception:
        return empty_label


def pct(actual, target):
    a = parse_num(actual)
    t = parse_num(target)
    if pd.isna(a) or pd.isna(t) or t == 0:
        return np.nan
    return (a / t) * 100.0


def month_label(month):
    names = [
        "Januari", "Februari", "Maret", "April", "Mei", "Juni",
        "Juli", "Agustus", "September", "Oktober", "November", "Desember",
    ]
    return names[int(month) - 1]


def days_in_month(year, month):
    return calendar.monthrange(int(year), int(month))[1]


def is_status_text(val, keyword):
    return str(val).strip().lower() == keyword.lower()


# ------------------ Readers ------------------
def read_main(upload):
    if hasattr(upload, "seek"):
        upload.seek(0)
    xl = pd.ExcelFile(upload)
    sheet_name = "Sheet1" if "Sheet1" in xl.sheet_names else xl.sheet_names[0]
    raw = pd.read_excel(xl, sheet_name=sheet_name, header=None)
    if raw.shape[0] < 5 or raw.shape[1] < 21:
        raise ValueError("Format Excel capaian tidak sesuai (minimal 5 baris dan 21 kolom A–U).")

    rows = []
    for i in range(4, len(raw)):
        r = raw.iloc[i]
        nama = r.iloc[1]
        if pd.isna(nama) or str(nama).strip() == "":
            continue
        nama_str = str(nama).strip()
        kode_str = str(r.iloc[2]).strip().upper() if pd.notna(r.iloc[2]) else ""
        rows.append({
            "No": len(rows) + 1,
            "Nama FKRTL": nama_str,
            "Kode PPK": kode_str,
            "Is FKRTL Tambahan": kode_str not in WORD_OCT_2026_CODES,
            "SIPP": parse_num(r.iloc[3]),
            "KESSAN": parse_num(r.iloc[6]),
            "Target KESSAN": parse_num(r.iloc[7]),
            "SEP RJTL": parse_num(r.iloc[8]),
            "Rating KESSAN": parse_num(r.iloc[10]),
            "Google Review": parse_num(r.iloc[11]),
            "Update TT": parse_raw_cell(r.iloc[12]),
            "Jadwal Operasi": parse_raw_cell(r.iloc[13]),
            "Media Informasi": parse_num(r.iloc[14]),
            "BBL Status Excel": parse_raw_cell(r.iloc[15]),
            "Denda Ranap": parse_raw_cell(r.iloc[16]),
            "PIN": parse_num(r.iloc[17]),
            "Mesin Antrean/APM": parse_num(r.iloc[18]),
            "Respon PIPP": parse_num(r.iloc[19]),
            "Pemahaman": parse_num(r.iloc[20]),
        })
    return pd.DataFrame(rows), sheet_name


def _infer_str_dayfirst(series, default_dayfirst=True):
    """Deteksi apakah string tanggal (dd/mm vs mm/dd) dalam satu kolom lebih cenderung MM/DD atau DD/MM."""
    first_gt12 = 0
    second_gt12 = 0
    for v in series:
        if not isinstance(v, str):
            continue
        m = re.match(r"^\s*(\d{1,4})[/-](\d{1,2})[/-](\d{1,4})", v)
        if not m:
            continue
        p1, p2 = m.group(1), m.group(2)
        if len(p1) == 4:
            continue  # ISO YYYY-MM-DD
        a, b = int(p1), int(p2)
        if a > 12 and b <= 12:
            first_gt12 += 1
        elif b > 12 and a <= 12:
            second_gt12 += 1
    if second_gt12 > 0 and first_gt12 == 0:
        return False
    if first_gt12 > 0 and second_gt12 == 0:
        return True
    return default_dayfirst


def _parse_date_series(series, prefer_dayfirst=True):
    """Parse kolom tanggal menjadi (Series[Timestamp], Series[bool excel_native_dt])."""
    is_dt_mask = series.map(lambda v: isinstance(v, (datetime, pd.Timestamp)))
    result = pd.Series(pd.NaT, index=series.index, dtype="datetime64[ns]")
    if bool(is_dt_mask.any()):
        result.loc[is_dt_mask] = pd.to_datetime(series.loc[is_dt_mask], errors="coerce")

    str_mask = (~is_dt_mask) & series.notna()
    if bool(str_mask.any()):
        dayfirst = _infer_str_dayfirst(series.loc[str_mask], default_dayfirst=prefer_dayfirst)
        raw_str = series.loc[str_mask].astype(str).str.strip()
        non_empty_mask = raw_str != ""
        if bool(non_empty_mask.any()):
            sub = raw_str.loc[non_empty_mask]
            try:
                parsed = pd.to_datetime(sub, dayfirst=dayfirst, format="mixed", errors="coerce")
            except TypeError:
                parsed = pd.to_datetime(sub, dayfirst=dayfirst, errors="coerce")
            still_nat = parsed.isna()
            if bool(still_nat.any()):
                try:
                    fallback = pd.to_datetime(
                        sub.loc[still_nat],
                        dayfirst=(not dayfirst),
                        format="mixed",
                        errors="coerce",
                    )
                except TypeError:
                    fallback = pd.to_datetime(
                        sub.loc[still_nat],
                        dayfirst=(not dayfirst),
                        errors="coerce",
                    )
                parsed.loc[still_nat] = fallback
            result.loc[sub.index] = parsed
    return result, is_dt_mask


def _swap_month_day_mask(ts_series, candidate_mask):
    """Tukar bulan dan hari untuk baris candidate_mask yang memiliki month<=12 dan day<=12."""
    out = ts_series.copy()
    valid_mask = (
        candidate_mask
        & ts_series.notna()
        & (ts_series.dt.month <= 12)
        & (ts_series.dt.day <= 12)
    )
    if bool(valid_mask.any()):
        out.loc[valid_mask] = ts_series.loc[valid_mask].map(
            lambda ts: pd.Timestamp(
                year=int(ts.year),
                month=int(ts.day),
                day=int(ts.month),
                hour=int(ts.hour),
                minute=int(ts.minute),
                second=int(ts.second),
            )
        )
    return out


def _recover_shifted_bbl_rows(headers, data_rows):
    """Pulihkan baris BBL lanjutan yang bergeser ke kiri akibat karakter newline CSV pada teks status."""
    if "Zero" not in headers or "Modifiedby" not in headers:
        return data_rows, 0, 0

    user_idx = headers.index("User Entry")
    ent_idx = headers.index("Tanggal Entry")
    lhr_idx = headers.index("Tanggal Lahir Bayi")
    zero_idx = headers.index("Zero")
    mod_idx = headers.index("Modifiedby")
    rs_idx = headers.index("Nama Rs Entry")

    code_re = re.compile(r"^(?:\d{4}[A-Z]\d{3}|\d{8})$")
    recovered = []
    recovered_count = 0
    dropped_shells = 0
    ncols = len(headers)

    for raw_r in data_rows:
        r = list(raw_r) + [None] * max(0, ncols - len(raw_r))
        if r[user_idx] is not None or r[ent_idx] is not None:
            recovered.append(r[:ncols])
            continue

        matched_shift = None
        for shift in range(1, mod_idx + 1):
            ui = user_idx - shift
            zi = zero_idx - shift
            ei = ent_idx - shift
            li = lhr_idx - shift
            if ui >= 0 and zi < len(r) and r[ui] is not None and r[zi] == 0:
                uval = str(r[ui]).strip().upper()
                if code_re.match(uval) and (r[ei] is not None or r[li] is not None):
                    matched_shift = shift
                    break

        if matched_shift is not None:
            fixed = [None] * ncols
            for tgt_c in range(mod_idx, ncols):
                src_c = tgt_c - matched_shift
                if 0 <= src_c < len(r):
                    fixed[tgt_c] = r[src_c]
            # Pasangkan kolom kiri dari baris terpotong tepat sebelumnya bila belum terpakai
            if recovered and recovered[-1][user_idx] is None and recovered[-1][ent_idx] is None:
                shell = recovered.pop()
                dropped_shells += 1
                for lc in range(0, mod_idx):
                    fixed[lc] = shell[lc]
            elif fixed[rs_idx] is None and fixed[user_idx] is not None:
                u_key = str(fixed[user_idx]).strip().upper()
                if u_key in FKRTL_NAME_BY_CODE:
                    fixed[rs_idx] = FKRTL_NAME_BY_CODE[u_key]
            recovered.append(fixed)
            recovered_count += 1
            continue

        if all(v is None for v in r):
            dropped_shells += 1
            continue

        recovered.append(r[:ncols])

    return recovered, recovered_count, dropped_shells


def read_bbl(upload, year, month, normalize_swapped_dates=True):
    """Baca Excel BBL menggunakan openpyxl agar nilai mentah, tipe sel Excel, dan tanggal tertukar terdeteksi akurat."""
    if hasattr(upload, "seek"):
        upload.seek(0)
    wb = openpyxl.load_workbook(upload, read_only=True, data_only=True)
    sheet_name = "bbl edit" if "bbl edit" in wb.sheetnames else wb.sheetnames[0]
    ws = wb[sheet_name]
    rows_iter = ws.iter_rows(values_only=True)
    try:
        headers = [str(c).strip() if c is not None else "" for c in next(rows_iter)]
    except StopIteration:
        raise ValueError("Sheet BBL kosong.")

    required = ["User Entry", "Nama Rs Entry", "Tanggal Entry", "Tanggal Lahir Bayi"]
    missing = [c for c in required if c not in headers]
    if missing:
        raise ValueError("Kolom BBL tidak ditemukan: " + ", ".join(missing))

    raw_data_rows = list(rows_iter)
    wb.close()
    data_rows, recovered_csv_rows, dropped_shell_rows = _recover_shifted_bbl_rows(headers, raw_data_rows)
    df = pd.DataFrame(data_rows, columns=headers)

    df["User Entry Norm"] = (
        df["User Entry"].fillna("").astype(str).str.strip().str.upper()
    )
    df["Nama Rs Normal"] = (
        df["Nama Rs Entry"].fillna("").astype(str).str.strip().str.upper()
    )
    # Jika User Entry kosong pada file sumber, petakan memakai Nama Rs Entry yang unik (tanpa prefix 18 karakter)
    non_empty_ue = df[(df["User Entry Norm"] != "") & (df["Nama Rs Normal"] != "")].copy()
    non_empty_ue["_rs_key"] = non_empty_ue["Nama Rs Normal"].str.replace(r"\s+", " ", regex=True)
    rs_to_code = {
        k: v[0]
        for k, v in non_empty_ue.groupby("_rs_key")["User Entry Norm"].unique().items()
        if len(v) == 1
    }
    for code_m, official_m in FKRTL_NAME_BY_CODE.items():
        norm_m = re.sub(r"[^A-Z0-9]+", " ", official_m.upper()).strip()
        rs_to_code.setdefault(norm_m, code_m)
    empty_ue_mask = (df["User Entry Norm"] == "") & (df["Nama Rs Normal"] != "")
    if empty_ue_mask.any():
        raw_keys = df.loc[empty_ue_mask, "Nama Rs Normal"].str.replace(r"\s+", " ", regex=True)
        punct_keys = df.loc[empty_ue_mask, "Nama Rs Normal"].str.replace(r"[^A-Z0-9]+", " ", regex=True).str.strip()
        mapped_ue = raw_keys.map(rs_to_code).fillna(punct_keys.map(rs_to_code)).fillna("")
        df.loc[empty_ue_mask, "User Entry Norm"] = mapped_ue

    raw_entry_parsed, entry_dt_mask = _parse_date_series(df["Tanggal Entry"], prefer_dayfirst=True)
    raw_lahir_parsed, lahir_dt_mask = _parse_date_series(df["Tanggal Lahir Bayi"], prefer_dayfirst=False)
    has_approval_col = "Tanggal Approval" in df.columns
    if has_approval_col:
        raw_app_parsed, app_dt_mask = _parse_date_series(df["Tanggal Approval"], prefer_dayfirst=True)
    else:
        raw_app_parsed, app_dt_mask = pd.Series(pd.NaT, index=df.index), pd.Series(False, index=df.index)

    missing_entry_count = int(raw_entry_parsed.isna().sum())
    non_null_mask = raw_entry_parsed.notna()
    non_null_count = int(non_null_mask.sum())

    # Validasi bukti pola MM/DD <-> DD/MM tertukar saat CSV US dibuka di Excel regional ID:
    # Pada file ekspor penuh 1 bulan (mis. November 2026), tanggal 1..12 tersimpan sebagai Excel datetime
    # dengan day == report_month dan month <= 12, sedangkan tanggal 13..31 tetap berupa string MM/DD/YYYY.
    # Karena itu rasio bukti diukur pada himpunan sel Excel datetime yang non-invariant (month != day).
    dt_swappable_mask = (
        entry_dt_mask
        & raw_entry_parsed.notna()
        & (raw_entry_parsed.dt.year == int(year))
        & (raw_entry_parsed.dt.month <= 12)
        & (raw_entry_parsed.dt.day <= 12)
        & (raw_entry_parsed.dt.month != raw_entry_parsed.dt.day)
    )
    swap_candidate_mask = dt_swappable_mask & (raw_entry_parsed.dt.day == int(month))
    swap_candidate_count = int(swap_candidate_mask.sum())
    dt_swappable_count = int(dt_swappable_mask.sum())
    distinct_swapped_days = (
        int(raw_entry_parsed.loc[swap_candidate_mask].dt.month.nunique())
        if swap_candidate_count > 0
        else 0
    )

    swapped_entry = _swap_month_day_mask(raw_entry_parsed, entry_dt_mask)
    swapped_lahir_candidate = _swap_month_day_mask(raw_lahir_parsed, lahir_dt_mask)
    swapped_app_candidate = _swap_month_day_mask(raw_app_parsed, app_dt_mask)

    neg_before = int(
        ((raw_entry_parsed.dt.normalize() - raw_lahir_parsed.dt.normalize()).dt.days < 0).sum()
    )
    neg_entry_only = int(
        ((swapped_entry.dt.normalize() - raw_lahir_parsed.dt.normalize()).dt.days < 0).sum()
    )
    neg_both = int(
        ((swapped_entry.dt.normalize() - swapped_lahir_candidate.dt.normalize()).dt.days < 0).sum()
    )

    lahir_dt_count = int(lahir_dt_mask.sum())
    apply_lahir_swap_when_valid = bool(
        lahir_dt_count > 0
        and (
            neg_both < neg_entry_only
            or (
                neg_both == neg_entry_only
                and int((swapped_lahir_candidate > pd.Timestamp(year=int(year), month=int(month), day=days_in_month(int(year), int(month)))).sum())
                < int((raw_lahir_parsed > pd.Timestamp(year=int(year), month=int(month), day=days_in_month(int(year), int(month)))).sum())
            )
        )
    )
    effective_swapped_lahir = swapped_lahir_candidate if apply_lahir_swap_when_valid else raw_lahir_parsed
    neg_after = neg_both if apply_lahir_swap_when_valid else neg_entry_only

    # Corroboration opsional dari kolom "Weekday of Tanggal Entry" atau "Day of Tanggal Entry"
    weekday_total = 0
    weekday_before = 0
    weekday_after = 0
    valid_weekdays = {"Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"}
    if "Weekday of Tanggal Entry" in df.columns:
        wk_series = df["Weekday of Tanggal Entry"].fillna("").astype(str).str.strip()
        wk_valid_mask = non_null_mask & wk_series.isin(valid_weekdays)
        weekday_total = int(wk_valid_mask.sum())
        if weekday_total > 0:
            weekday_before = int((raw_entry_parsed.loc[wk_valid_mask].dt.day_name() == wk_series.loc[wk_valid_mask]).sum())
            weekday_after = int((swapped_entry.loc[wk_valid_mask].dt.day_name() == wk_series.loc[wk_valid_mask]).sum())
    elif "Day of Tanggal Entry" in df.columns:
        day_col = pd.to_numeric(df["Day of Tanggal Entry"], errors="coerce")
        day_valid_mask = non_null_mask & day_col.notna()
        weekday_total = int(day_valid_mask.sum())
        if weekday_total > 0:
            weekday_before = int((raw_entry_parsed.loc[day_valid_mask].dt.day == day_col.loc[day_valid_mask]).sum())
            weekday_after = int((swapped_entry.loc[day_valid_mask].dt.day == day_col.loc[day_valid_mask]).sum())

    # Deteksi baris CSV terpecah akibat newline pada teks status/keterangan
    broken_csv_continuation_count = 0
    broken_csv_truncated_count = 0
    if "Weekday of Tanggal Entry" in df.columns:
        wk_s = df["Weekday of Tanggal Entry"].fillna("").astype(str).str.strip()
        broken_csv_continuation_count = int((raw_entry_parsed.isna() & (~wk_s.isin(valid_weekdays))).sum())
        broken_csv_truncated_count = int((raw_entry_parsed.isna() & wk_s.isin(valid_weekdays)).sum())

    swap_ratio = (swap_candidate_count / non_null_count) if non_null_count else 0.0
    swap_dt_ratio = (swap_candidate_count / dt_swappable_count) if dt_swappable_count else 0.0
    evidence_improves = (neg_after < neg_before) or (weekday_total > 0 and weekday_after > weekday_before)
    pattern_validated = (
        swap_candidate_count >= 10
        and swap_dt_ratio >= 0.80
        and distinct_swapped_days >= 2
        and evidence_improves
    )

    applied_swap = bool(normalize_swapped_dates and pattern_validated)
    applied_lahir_swap = bool(applied_swap and apply_lahir_swap_when_valid)
    applied_app_swap = bool(applied_swap and has_approval_col and int(app_dt_mask.sum()) > 0)

    df["Tanggal Entry Raw"] = raw_entry_parsed
    df["Tanggal Lahir Raw"] = raw_lahir_parsed
    df["Tanggal Entry"] = swapped_entry if applied_swap else raw_entry_parsed
    df["Tanggal Lahir"] = swapped_lahir_candidate if applied_lahir_swap else raw_lahir_parsed
    if applied_lahir_swap:
        df["Tanggal Lahir Bayi"] = df["Tanggal Lahir"]
    if has_approval_col:
        df["Tanggal Approval Raw"] = raw_app_parsed
        df["Tanggal Approval"] = swapped_app_candidate if applied_app_swap else raw_app_parsed

    df["Selisih Hari"] = (
        df["Tanggal Entry"].dt.normalize() - df["Tanggal Lahir"].dt.normalize()
    ).dt.days

    def classify(row):
        if has_approval_col and pd.isna(row["Tanggal Approval"]):
            return "Tidak diketahui"
        d = row["Selisih Hari"]
        if pd.isna(d):
            return "Tidak diketahui"
        if d < 0:
            return "Error sebelum lahir"
        if d == 0:
            return "Tepat hari lahir"
        if d <= 3:
            return "Terlambat ≤3 hari"
        if d <= 7:
            return "Terlambat >3–7 hari"
        if d <= 28:
            return "Terlambat >7–28 hari"
        return "Terlambat >28 hari"

    df["Kategori"] = df.apply(classify, axis=1)

    meta = {
        "sheet_name": sheet_name,
        "total_rows": len(df),
        "non_null_entry_count": non_null_count,
        "missing_entry_count": missing_entry_count,
        "missing_lahir_count": int(raw_lahir_parsed.isna().sum()),
        "swap_candidate_count": swap_candidate_count,
        "dt_swappable_count": dt_swappable_count,
        "swap_ratio": swap_ratio,
        "swap_dt_ratio": swap_dt_ratio,
        "distinct_swapped_days": distinct_swapped_days,
        "neg_before": neg_before,
        "neg_after": neg_after,
        "weekday_total": weekday_total,
        "weekday_before": weekday_before,
        "weekday_after": weekday_after,
        "applied_lahir_swap": applied_lahir_swap,
        "applied_app_swap": applied_app_swap,
        "lahir_dt_count": int((lahir_dt_mask & (raw_lahir_parsed.dt.month <= 12) & (raw_lahir_parsed.dt.day <= 12) & (raw_lahir_parsed.dt.month != raw_lahir_parsed.dt.day)).sum()),
        "app_dt_count": int((app_dt_mask & (raw_app_parsed.dt.month <= 12) & (raw_app_parsed.dt.day <= 12) & (raw_app_parsed.dt.month != raw_app_parsed.dt.day)).sum()),
        "broken_csv_continuation_count": broken_csv_continuation_count,
        "broken_csv_truncated_count": broken_csv_truncated_count,
        "recovered_csv_rows": recovered_csv_rows,
        "dropped_shell_rows": dropped_shell_rows,
        "pattern_validated": pattern_validated,
        "applied_swap": applied_swap,
    }
    return df, meta


def _fmt_missing_preview(df_sub, cols):
    """Format sel tabel inspeksi menjadi teks aman tanpa Pandas4Warning atau error tipe Arrow."""
    sub = df_sub[cols].copy()
    for col in cols:
        sub[col] = sub[col].map(
            lambda v: "Kosong"
            if pd.isna(v)
            else (v.strftime("%Y-%m-%d %H:%M:%S") if hasattr(v, "strftime") else str(v))
        )
    return sub


def build_clean_bbl_excel(bbl_df, sheet_name="BBL_Bersih"):
    """Ekspor DataFrame BBL yang tanggalnya sudah dinormalisasi menjadi file Excel (.xlsx) rapi."""
    drop_internal = {"User Entry Norm", "Nama Rs Normal", "Tanggal Entry Raw", "Tanggal Lahir Raw", "Tanggal Approval Raw", "Tanggal Lahir"}
    export_cols = [c for c in bbl_df.columns if c not in drop_internal]
    export_df = bbl_df[export_cols].copy()

    if "Tanggal Lahir" in bbl_df.columns and "Tanggal Lahir Bayi" in export_df.columns:
        export_df["Tanggal Lahir Bayi"] = bbl_df["Tanggal Lahir"]

    wb = openpyxl.Workbook(write_only=False)
    ws = wb.active
    ws.title = str(sheet_name)[:31] if sheet_name else "BBL_Bersih"
    ws.append(export_cols)

    dt_cols = {idx for idx, col in enumerate(export_cols, start=1) if col in ("Tanggal Approval", "Tanggal Entry", "Tanggal Lahir Bayi")}
    for r_idx, row in enumerate(export_df.itertuples(index=False, name=None), start=2):
        clean_row = []
        for c_idx, val in enumerate(row, start=1):
            if pd.isna(val):
                clean_row.append(None)
            elif isinstance(val, pd.Timestamp):
                clean_row.append(val.to_pydatetime().replace(tzinfo=None))
            else:
                clean_row.append(val)
        ws.append(clean_row)
        for c_idx in dt_cols:
            cell = ws.cell(row=r_idx, column=c_idx)
            if isinstance(cell.value, datetime):
                cell.number_format = "yyyy-mm-dd hh:mm:ss" if c_idx != export_cols.index("Tanggal Lahir Bayi") + 1 else "yyyy-mm-dd"

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def summarize_bbl_rows(matched_df):
    """Hitung rekap kategori waktu, Error/Tgl Kosong, % Tepat, % Risiko, Total Skor, dan Rata-rata Skor."""
    counts = matched_df["Kategori"].value_counts() if matched_df is not None and not matched_df.empty else pd.Series(dtype=int)
    total = int(len(matched_df)) if matched_df is not None else 0
    tepat = int(counts.get("Tepat hari lahir", 0))
    terl3 = int(counts.get("Terlambat ≤3 hari", 0))
    terl7 = int(counts.get("Terlambat >3–7 hari", 0))
    terl28 = int(counts.get("Terlambat >7–28 hari", 0))
    terllebih = int(counts.get("Terlambat >28 hari", 0))
    err = int(counts.get("Error sebelum lahir", 0))
    unk = int(counts.get("Tidak diketahui", 0))
    err_total = err + unk
    valid_cnt = total - unk
    total_skor = (
        tepat * BBL_SCORE_WEIGHTS["Tepat hari lahir"]
        + terl3 * BBL_SCORE_WEIGHTS["Terlambat ≤3 hari"]
        + terl7 * BBL_SCORE_WEIGHTS["Terlambat >3–7 hari"]
        + terl28 * BBL_SCORE_WEIGHTS["Terlambat >7–28 hari"]
        + terllebih * BBL_SCORE_WEIGHTS["Terlambat >28 hari"]
        + err * BBL_SCORE_WEIGHTS["Error sebelum lahir"]
    )
    pct_tepat = (tepat / total * 100.0) if total > 0 else 0.0
    pct_risiko = ((terl28 + terllebih + err_total) / total * 100.0) if total > 0 else 0.0
    avg_skor = (total_skor / total) if total > 0 else 0.0
    return {
        "total": total,
        "tepat": tepat,
        "terl3": terl3,
        "terl7": terl7,
        "terl28": terl28,
        "terllebih": terllebih,
        "err": err,
        "unk": unk,
        "err_total": err_total,
        "valid_cnt": valid_cnt,
        "pct_tepat": pct_tepat,
        "pct_risiko": pct_risiko,
        "total_skor": total_skor,
        "avg_skor": avg_skor,
    }


def _format_bbl_summary_row(idx, code, rs_name, s):
    return {
        "No": idx,
        "Kode User Entry": code if code else "-",
        "Nama RS / Faskes Entry": rs_name,
        "Total Data": s["total"],
        "Tepat Hari Lahir": s["tepat"],
        "Terlambat ≤3 Hari": s["terl3"],
        "Terlambat >3–7 Hari": s["terl7"],
        "Terlambat >7–28 Hari": s["terl28"],
        "Terlambat >28 Hari": s["terllebih"],
        "Error/Tgl Kosong": s["err_total"],
        "Cek Jumlah Rincian": s["tepat"] + s["terl3"] + s["terl7"] + s["terl28"] + s["terllebih"] + s["err_total"],
        "% Tepat": fmt_pct_id(s["pct_tepat"], 2),
        "% Risiko (>7 hari + error)": fmt_pct_id(s["pct_risiko"], 2),
        "Total Skor": str(int(s["total_skor"])),
        "Rata-rata Skor": fmt_dec_id(s["avg_skor"], 2),
    }


def build_bbl_only_summary(bbl_df, sort_mode="fkrtl_33"):
    """Bangun tabel rekapitulasi lengkap saat hanya file BBL yang diproses."""
    if bbl_df is None or len(bbl_df) == 0:
        return pd.DataFrame()

    groups = {code: grp for code, grp in bbl_df.groupby("User Entry Norm", sort=False)}
    master_codes = {c for c, _ in FKRTL_MASTER_ORDER}

    if sort_mode in ("fkrtl_33", "fkrtl_33_plus_other"):
        rows = []
        for idx, (code, official_name) in enumerate(FKRTL_MASTER_ORDER, start=1):
            grp = groups.get(code)
            s = summarize_bbl_rows(grp)
            disp_name = (
                f"{official_name} (Non Persalinan)"
                if code in NON_PERSALINAN_CODES and s["total"] == 0
                else official_name
            )
            rows.append(_format_bbl_summary_row(idx, code, disp_name, s))

        if sort_mode == "fkrtl_33_plus_other":
            other_rows = []
            for code, grp in groups.items():
                if code in master_codes:
                    continue
                names = [n for n in grp["Nama Rs Entry"].dropna().astype(str).str.strip().unique() if n]
                rs_name = names[0] if names else "-"
                s = summarize_bbl_rows(grp)
                other_rows.append(_format_bbl_summary_row(0, code, rs_name, s))
            other_rows.sort(key=lambda r: r["Total Data"], reverse=True)
            for offset, r in enumerate(other_rows, start=len(rows) + 1):
                r["No"] = offset
                rows.append(r)
        return pd.DataFrame(rows)

    # Urutkan Total Data terbanyak dengan penomoran No rapi 1..N
    rows = []
    for code, grp in groups.items():
        if code in FKRTL_NAME_BY_CODE:
            rs_name = FKRTL_NAME_BY_CODE[code]
        else:
            names = [n for n in grp["Nama Rs Entry"].dropna().astype(str).str.strip().unique() if n]
            rs_name = names[0] if names else "-"
        s = summarize_bbl_rows(grp)
        rows.append(_format_bbl_summary_row(0, code, rs_name, s))
    out_df = pd.DataFrame(rows).sort_values("Total Data", ascending=False).reset_index(drop=True)
    out_df["No"] = np.arange(1, len(out_df) + 1)
    return out_df


# ------------------ Indicator Computations ------------------
def compute_indicators(base_df, bbl_df, year, month, include_extra=True, bbl_overrides=None):
    d = base_df.copy()
    if not include_extra and "Is FKRTL Tambahan" in d.columns:
        d = d[~d["Is FKRTL Tambahan"]].copy()
    d = d.reset_index(drop=True)
    d["No"] = np.arange(1, len(d) + 1)

    # Normalisasi ulang tipe numerik setelah edit manual
    for num_col in [
        "SIPP", "KESSAN", "Target KESSAN", "SEP RJTL",
        "Rating KESSAN", "Google Review", "Media Informasi",
        "PIN", "Mesin Antrean/APM", "Respon PIPP", "Pemahaman",
    ]:
        d[num_col] = d[num_col].map(parse_num)

    # Tabel 1: Target SIPP
    def calc_target_sipp(row):
        code = str(row["Kode PPK"]).strip().upper()
        if code == "0168S001":  # Klinik Utama An Nisaa
            return 10
        if code == "0168S002":  # Klinik Gumayun
            return 8
        sep = parse_num(row["SEP RJTL"])
        if pd.notna(sep) and sep <= 30:
            return 30
        return 50

    d["Target SIPP"] = d.apply(calc_target_sipp, axis=1)
    d["Capaian SIPP"] = d.apply(lambda r: pct(r["SIPP"], r["Target SIPP"]), axis=1)

    # Tabel 2: KESSAN
    d["Capaian KESSAN"] = d.apply(lambda r: pct(r["KESSAN"], r["Target KESSAN"]), axis=1)

    # Tabel 4: Update TT (jumlah hari dinamis sesuai bulan/tahun)
    dim = days_in_month(year, month)

    def eval_tt(val):
        s = parse_raw_cell(val)
        sl = s.lower()
        if sl == "non ranap":
            return "Non Ranap", "Non Ranap", np.nan, "Non Ranap"
        num = parse_num(s)
        if pd.notna(num):
            cap = pct(num, dim)
            return "90%", fmt_int_id(num), cap, fmt_pct_id(cap, 0)
        if sl in ("n/a", "tidak update", ""):
            return "90%", ("N/A" if sl in ("n/a", "") else s), np.nan, "N/A"
        return "90%", s, np.nan, "N/A"

    tt_res = d["Update TT"].map(eval_tt)
    d["TT Target Disp"] = [x[0] for x in tt_res]
    d["TT Realisasi Disp"] = [x[1] for x in tt_res]
    d["Capaian TT"] = [x[2] for x in tt_res]
    d["TT Capaian Disp"] = [x[3] for x in tt_res]

    # Tabel 5: Jadwal Operasi
    def eval_op(row):
        code = str(row["Kode PPK"]).strip().upper()
        s = parse_raw_cell(row["Jadwal Operasi"])
        sl = s.lower()
        if sl == "non operatif":
            return "Non Operatif", "Non Operatif", "Non Operatif", np.nan
        num = parse_num(s)
        if pd.notna(num):
            if num == 0 and code in NON_OPERATIF_CODES:
                return "Non Operatif", "Non Operatif", "Non Operatif", np.nan
            if num > 0:
                return "100%", fmt_int_id(num), "100%", 100.0
            return "100%", "0", "0%", 0.0
        if sl in ("tidak update", "n/a", ""):
            return "100%", "N/A", "N/A", np.nan
        return "100%", s, "N/A", np.nan

    op_res = d.apply(eval_op, axis=1)
    d["Op Target Disp"] = [x[0] for x in op_res]
    d["Op Realisasi Disp"] = [x[1] for x in op_res]
    d["Op Capaian Disp"] = [x[2] for x in op_res]
    d["Capaian Op"] = [x[3] for x in op_res]

    # Tabel 6: Media Informasi
    d["Capaian Media"] = d["Media Informasi"].map(lambda x: pct(x, 5))

    # Tabel 7: BBL (pencocokan ketat User Entry == Kode PPK, tanpa fallback nama 18 karakter)
    bbl_cols = [
        "BBL Non Persalinan", "BBL Total", "BBL Tepat", "BBL ≤3 Hari",
        "BBL >3–7 Hari", "BBL >7–28 Hari", "BBL >28 Hari", "BBL Error",
        "BBL Error Sebelum", "BBL Tidak Diketahui", "BBL Valid Tanggal", "BBL % Tepat",
        "BBL % Risiko", "BBL Total Skor", "BBL Rata-rata Skor",
    ]
    bbl_overrides = bbl_overrides or {}
    records = []
    for _, row in d.iterrows():
        status_excel = parse_raw_cell(row["BBL Status Excel"])
        is_non_persalinan = status_excel.lower() == "non persalinan"
        if is_non_persalinan:
            records.append([True, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, np.nan, np.nan, 0, np.nan])
            continue

        code = str(row["Kode PPK"]).strip().upper()
        if code in bbl_overrides:
            ov = bbl_overrides[code]
            tepat = int(ov["tepat"])
            terl3 = int(ov["terl3"])
            terl7 = int(ov["terl7"])
            terl28 = int(ov["terl28"])
            terllebih = int(ov["terllebih"])
            err = int(ov["err"])
            unk = int(ov.get("unk", 0))
            err_total = err + unk
            valid_cnt = tepat + terl3 + terl7 + terl28 + terllebih + err
            total = valid_cnt + unk
            total_skor = (
                tepat * BBL_SCORE_WEIGHTS["Tepat hari lahir"]
                + terl3 * BBL_SCORE_WEIGHTS["Terlambat ≤3 hari"]
                + terl7 * BBL_SCORE_WEIGHTS["Terlambat >3–7 hari"]
                + terl28 * BBL_SCORE_WEIGHTS["Terlambat >7–28 hari"]
                + terllebih * BBL_SCORE_WEIGHTS["Terlambat >28 hari"]
                + err * BBL_SCORE_WEIGHTS["Error sebelum lahir"]
            )
            pct_tepat = (tepat / total * 100.0) if total > 0 else 0.0
            pct_risiko = ((terl28 + terllebih + err_total) / total * 100.0) if total > 0 else 0.0
            avg_skor = (total_skor / total) if total > 0 else 0.0
            records.append([
                False, total, tepat, terl3, terl7, terl28, terllebih, err_total,
                err, unk, valid_cnt, pct_tepat, pct_risiko, total_skor, avg_skor,
            ])
            continue

        if bbl_df is not None and len(bbl_df) and code != "":
            matched = bbl_df[bbl_df["User Entry Norm"] == code]
        else:
            matched = pd.DataFrame()

        s = summarize_bbl_rows(matched)
        records.append([
            False, s["total"], s["tepat"], s["terl3"], s["terl7"], s["terl28"],
            s["terllebih"], s["err_total"], s["err"], s["unk"], s["valid_cnt"], s["pct_tepat"],
            s["pct_risiko"], s["total_skor"], s["avg_skor"],
        ])

    for j, col in enumerate(bbl_cols):
        d[col] = [r[j] for r in records]

    # Tabel 8: Denda Ranap (hormati 'Non Ranap')
    def eval_denda(val):
        s = parse_raw_cell(val)
        sl = s.lower()
        if sl == "non ranap":
            return "Non Ranap", "Non Ranap", "Non Ranap", np.nan
        num = parse_num(s)
        if pd.notna(num):
            cap = pct(num, 1)
            return "1", fmt_int_id(num), fmt_pct_id(cap, 0), cap
        return "1", "N/A", "N/A", np.nan

    denda_res = d["Denda Ranap"].map(eval_denda)
    d["Denda Target Disp"] = [x[0] for x in denda_res]
    d["Denda Realisasi Disp"] = [x[1] for x in denda_res]
    d["Denda Capaian Disp"] = [x[2] for x in denda_res]
    d["Capaian Denda"] = [x[3] for x in denda_res]

    # Tabel 9, 10, 11, 12
    d["Capaian PIN"] = d["PIN"].map(lambda x: pct(x, 2))
    d["Capaian APM"] = d["Mesin Antrean/APM"].map(lambda x: pct(x, 2))
    d["Capaian Respon"] = d["Respon PIPP"].map(lambda x: pct(x, 2))
    d["Capaian Pemahaman"] = d["Pemahaman"].map(lambda x: pct(x, 75))

    return d


# ------------------ Narratives ------------------
def make_narratives(d, month_name, year, bbl_meta=None, include_bbl_unknown_col_word=False):
    n = {}
    total_fkrtl = len(d)
    dim = days_in_month(year, month_from_name(month_name))

    def _join_id(items):
        items = [str(x).strip() for x in items if str(x).strip()]
        if not items:
            return ""
        if len(items) == 1:
            return items[0]
        if len(items) == 2:
            return f"{items[0]} dan {items[1]}"
        return ", ".join(items[:-1]) + f", dan {items[-1]}"

    # 1. SIPP (2 paragraf)
    sipp_valid = d[d["Capaian SIPP"].notna()]
    sipp_under = sipp_valid[sipp_valid["Capaian SIPP"] < 100]
    sipp_na = d[d["Capaian SIPP"].isna()]
    sipp_ok = len(sipp_valid) - len(sipp_under)
    sipp_under_txt = (
        ", ".join(
            f'{r["Nama FKRTL"]} dengan realisasi {fmt_int_id(r["SIPP"])} entry dari target {fmt_int_id(r["Target SIPP"])} entry ({fmt_pct_id(r["Capaian SIPP"], 0)})'
            for _, r in sipp_under.iterrows()
        )
        if len(sipp_under)
        else "tidak ada"
    )
    na_sipp_note = (
        f" Selain itu, terdapat {len(sipp_na)} FKRTL tanpa data realisasi ({', '.join(sipp_na['Nama FKRTL'])})."
        if len(sipp_na)
        else ""
    )
    special_sipp_parts = []
    for sp_code in ("0168S001", "0168S002"):
        sp_row = d[d["Kode PPK"] == sp_code]
        if len(sp_row):
            sr = sp_row.iloc[0]
            if pd.notna(sr["Capaian SIPP"]) and sr["Capaian SIPP"] >= 100:
                stat_sp = "telah melampaui target" if sr["SIPP"] > sr["Target SIPP"] else "telah mencapai target"
            else:
                stat_sp = "belum mencapai target"
            special_sipp_parts.append(
                f"{sr['Nama FKRTL']} {stat_sp} dengan realisasi {fmt_int_id(sr['SIPP'])} entry dari target {fmt_int_id(sr['Target SIPP'])} entry ({fmt_pct_id(sr['Capaian SIPP'], 0)})"
            )
    special_sipp_txt = ("Adapun " + " dan ".join(special_sipp_parts) + ". ") if special_sipp_parts else ""
    n[1] = (
        f"Berdasarkan tabel di atas, dari {total_fkrtl} FKRTL terdapat {sipp_ok} FKRTL yang telah memenuhi atau melampaui target entry SIPP, "
        f"sedangkan {len(sipp_under)} FKRTL masih belum mencapai target. FKRTL yang belum memenuhi target yaitu {sipp_under_txt}.{na_sipp_note}\n\n"
        f"{special_sipp_txt}Diharapkan FKRTL yang belum memenuhi target dapat meningkatkan konsistensi pelaksanaan entry SIPP serta melakukan pemantauan secara berkala agar capaian pada periode berikutnya dapat lebih optimal."
    )

    # 2. KESSAN (2 paragraf)
    kes_valid = d[d["Capaian KESSAN"].notna()]
    kes_under = kes_valid[kes_valid["Capaian KESSAN"] < 100]
    kes_na = d[d["Capaian KESSAN"].isna()]
    kes_ok = len(kes_valid) - len(kes_under)
    kes_under_txt = (
        ", ".join(
            f'{r["Nama FKRTL"]} dengan realisasi {fmt_int_id(r["KESSAN"])} dari target {fmt_int_id(r["Target KESSAN"])} ({fmt_pct_id(r["Capaian KESSAN"], 1)})'
            for _, r in kes_under.iterrows()
        )
        if len(kes_under)
        else "tidak ada"
    )
    kes_na_txt = (
        f" Sementara itu, {len(kes_na)} FKRTL memiliki data target/realisasi belum tersedia atau N/A ({', '.join(kes_na['Nama FKRTL'])})."
        if len(kes_na)
        else ""
    )
    n[2] = (
        f"Berdasarkan Tabel 2 mengenai Pemanfaatan Survei Kepuasan Peserta (KESSAN) pada Aplikasi Mobile JKN melalui QR Code/SUSANA, "
        f"diketahui bahwa dari {total_fkrtl} FKRTL terdapat {kes_ok} FKRTL yang telah memenuhi atau melampaui target minimal pemanfaatan survei KESSAN, "
        f"sedangkan {len(kes_under)} FKRTL belum memenuhi target, yaitu {kes_under_txt}.{kes_na_txt}\n\n"
        f"Sehubungan dengan hal tersebut, diharapkan FKRTL yang belum memenuhi target dapat meningkatkan pemanfaatan survei KESSAN melalui pengingat (reminder) kepada peserta yang telah mendapatkan pelayanan, khususnya pengguna Aplikasi Mobile JKN, agar mengisi survei kepuasan pelayanan setelah menyelesaikan kunjungan. "
        f"FKRTL juga diharapkan melakukan pemantauan secara berkala terhadap jumlah kunjungan SEP RJTL, target minimal, dan realisasi survei agar capaian pemanfaatan KESSAN dapat terus ditingkatkan."
    )

    # 3. Rating KESSAN (2 paragraf)
    rat_valid = d[d["Rating KESSAN"].notna()]
    rat_under = rat_valid[rat_valid["Rating KESSAN"] < 4.5]
    rat_na = d[d["Rating KESSAN"].isna()]
    rat_ok = len(rat_valid) - len(rat_under)
    rat_under_txt = (
        ", ".join(
            f'{r["Nama FKRTL"]} ({fmt_dec_id(r["Rating KESSAN"], 2)})'
            for _, r in rat_under.iterrows()
        )
        if len(rat_under)
        else "tidak ada"
    )
    rat_na_txt = (
        f" Selain itu, terdapat {len(rat_na)} FKRTL tanpa data rating pada file sumber ({', '.join(rat_na['Nama FKRTL'])})."
        if len(rat_na)
        else ""
    )
    g_valid = d[d["Google Review"].notna()]
    g_gt4 = int((g_valid["Google Review"] > 4.0).sum())
    g_under = g_valid[g_valid["Google Review"] < 4.5]
    g_under_items = ", ".join(
        f"{r['Nama FKRTL']} ({fmt_dec_id(r['Google Review'], 2)})"
        for _, r in g_under.iterrows()
    )
    g_under_note = (
        f" Adapun FKRTL dengan rating Google Review di bawah 4,50 yaitu {g_under_items}."
        if len(g_under)
        else ""
    )
    n[3] = (
        f"Berdasarkan Tabel 3 mengenai Rating KESSAN bulan {month_name} {year}, diketahui bahwa dari {total_fkrtl} FKRTL terdapat {rat_ok} FKRTL yang telah memenuhi target rating KESSAN minimal 4,50. "
        f"Sementara itu, terdapat {len(rat_under)} FKRTL yang belum memenuhi target, yaitu {rat_under_txt}.{rat_na_txt}\n\n"
        f"Berdasarkan pemantauan rating Google Review, sebanyak {g_gt4} dari {len(g_valid)} FKRTL yang memiliki data rating memperoleh nilai di atas 4,00.{g_under_note} "
        f"FKRTL diharapkan terus mempertahankan kualitas pelayanan, menindaklanjuti masukan peserta, serta melakukan evaluasi secara berkala guna meningkatkan kepuasan peserta JKN."
    )

    # 4. Update TT (2 paragraf ringkas dan berbobot)
    tt_num = d[d["Capaian TT"].notna()]
    tt_ok = tt_num[tt_num["Capaian TT"].map(lambda v: round_half_up(v, 0) >= 90)]
    tt_under = tt_num[tt_num["Capaian TT"].map(lambda v: round_half_up(v, 0) < 90)].sort_values(["Capaian TT", "No"])
    tt_non_ranap = d[d["TT Target Disp"] == "Non Ranap"]
    tt_na = d[(d["Capaian TT"].isna()) & (d["TT Target Disp"] != "Non Ranap")]

    if len(tt_under) == 0:
        tt_stat_txt = f"seluruh {len(tt_ok)} FKRTL telah mencapai target minimal 90%."
    elif len(tt_under) <= 6:
        under_list = _join_id([
            f'{r["Nama FKRTL"]} ({r["TT Realisasi Disp"]}/{dim} hari, {fmt_pct_id(r["Capaian TT"], 0)})'
            for _, r in tt_under.iterrows()
        ])
        tt_stat_txt = (
            f"sebanyak {len(tt_ok)} FKRTL telah mencapai target 90%, sedangkan {len(tt_under)} FKRTL belum mencapai target, yaitu {under_list}."
        )
    else:
        tt_focus = tt_under.head(5)
        focus_list = _join_id([
            f'{r["Nama FKRTL"]} ({r["TT Realisasi Disp"]}/{dim} hari, {fmt_pct_id(r["Capaian TT"], 0)})'
            for _, r in tt_focus.iterrows()
        ])
        max_under_days = tt_under["TT Realisasi Disp"].iloc[-1]
        max_under_pct = tt_under["TT Capaian Disp"].iloc[-1]
        if len(tt_ok) == 0:
            tt_stat_txt = (
                f"belum terdapat FKRTL yang mencapai target 90% (capaian tertinggi {max_under_days}/{dim} hari atau {max_under_pct}), "
                f"dengan perhatian khusus pada capaian terendah yaitu {focus_list}."
            )
        else:
            tt_stat_txt = (
                f"sebanyak {len(tt_ok)} FKRTL telah mencapai target 90%, sedangkan {len(tt_under)} FKRTL belum memenuhi target "
                f"dengan perhatian utama pada capaian terendah yaitu {focus_list}."
            )

    tt_extra_parts = []
    if len(tt_na):
        tt_extra_parts.append(f"data tidak tersedia/N/A pada {_join_id(tt_na['Nama FKRTL'])}")
    if len(tt_non_ranap):
        tt_extra_parts.append(f"status Non Ranap pada {_join_id(tt_non_ranap['Nama FKRTL'])}")
    tt_extra_txt = (" Selain itu, tercatat " + " serta ".join(tt_extra_parts) + ".") if tt_extra_parts else ""

    n[4] = (
        f"Berdasarkan Tabel 4 monitoring pembaruan (update) display ketersediaan tempat tidur bulan {month_name} {year} "
        f"(target 90% dengan pembagi {dim} hari), dari {len(tt_num)} FKRTL berdata numerik {tt_stat_txt}{tt_extra_txt}\n\n"
        f"FKRTL dengan capaian rendah maupun berstatus N/A diharapkan segera mengevaluasi kendala teknis pembaruan serta memastikan update display tempat tidur dilakukan rutin setiap hari. "
        f"Konsistensi pembaruan data sangat diperlukan agar informasi ketersediaan tempat tidur yang diakses peserta JKN dan jejaring rujukan selalu akurat serta terkini."
    )

    # 5. Jadwal Operasi (2 paragraf)
    op_ok = d[d["Op Capaian Disp"] == "100%"]
    op_non = d[d["Op Target Disp"] == "Non Operatif"]
    op_na = d[(d["Op Target Disp"] == "100%") & (d["Op Capaian Disp"] != "100%")]
    op_parts = [f"sebanyak {len(op_ok)} FKRTL operatif dicantumkan dengan capaian 100% sesuai ketentuan penilaian yang digunakan"]
    if len(op_na):
        na_desc = ", ".join(f'{r["Nama FKRTL"]} ({r["Op Capaian Disp"]})' for _, r in op_na.iterrows())
        op_parts.append(f"terdapat {len(op_na)} FKRTL tercatat belum/tidak update ({na_desc})")
    if len(op_non):
        op_parts.append(f"{len(op_non)} FKRTL berstatus Non Operatif ({', '.join(op_non['Nama FKRTL'])}) sehingga tidak dilakukan penilaian pada indikator ini")
    n[5] = (
        f"Berdasarkan Tabel 5 mengenai pembaruan (update) display jadwal tindakan operasi bulan {month_name} {year}, "
        + "; ".join(op_parts)
        + ".\n\nFKRTL diharapkan tetap menjaga konsistensi pembaruan display jadwal tindakan operasi agar informasi yang tersedia selalu terkini dan dapat dimanfaatkan oleh peserta maupun pihak terkait."
    )

    # 6. Media Informasi (1 paragraf)
    med_valid = d[d["Media Informasi"].notna()]
    med_ok = med_valid[med_valid["Media Informasi"] >= 5]
    med_under = med_valid[med_valid["Media Informasi"] < 5]
    med_under_txt = (
        " Sedangkan FKRTL dengan skor di bawah 5 yaitu "
        + ", ".join(f'{r["Nama FKRTL"]} (skor {fmt_int_id(r["Media Informasi"])}, {fmt_pct_id(r["Capaian Media"], 0)})' for _, r in med_under.iterrows())
        + "."
        if len(med_under)
        else ""
    )
    n[6] = (
        f"Berdasarkan Tabel 6 mengenai ketersediaan media informasi Program JKN, PIPP RS, NIK, dan Janji Layanan JKN bulan {month_name} {year}, "
        f"dari {total_fkrtl} FKRTL terdapat {len(med_ok)} FKRTL memperoleh realisasi skor 5 dari target skor 5 (100%).{med_under_txt} "
        f"Skor 5 merupakan nilai tertinggi dalam kriteria penilaian, yaitu tersedianya empat media informasi serta display informasi elektronik."
    )

    # 7. BBL (2 paragraf ringkas)
    bbl_non = d[d["BBL Non Persalinan"] == True]
    bbl_persalinan = d[d["BBL Non Persalinan"] == False]
    bbl_zero = bbl_persalinan[(bbl_persalinan["BBL Total"] == 0) & (bbl_persalinan["Kode PPK"] != "0169R021")]
    prima_rows = bbl_persalinan[bbl_persalinan["Kode PPK"] == "0169R021"]

    p7_sentences = []
    if len(bbl_zero):
        p7_sentences.append(
            f"Berdasarkan Tabel 7 mengenai Pemanfaatan Fitur Pendaftaran Bayi Baru Lahir pada Aplikasi SIPP, "
            f"pada periode {month_name} {year} masih terdapat FKRTL yang belum menunjukkan adanya data entry Bayi Baru Lahir, yaitu {_join_id(bbl_zero['Nama FKRTL'])}."
        )
    else:
        p7_sentences.append(
            f"Berdasarkan Tabel 7 mengenai Pemanfaatan Fitur Pendaftaran Bayi Baru Lahir pada Aplikasi SIPP, "
            f"pada periode {month_name} {year} seluruh FKRTL persalinan telah menunjukkan adanya data entry Bayi Baru Lahir."
        )

    if len(prima_rows):
        pr = prima_rows.iloc[0]
        p_tot = int(pr["BBL Total"])
        p_err = int(pr["BBL Error"])
        p_unk = int(pr["BBL Tidak Diketahui"]) if "BBL Tidak Diketahui" in pr else p_err
        if p_tot > 0 and p_unk == p_tot:
            p7_sentences.append(
                f"RS Prima Insan Mulia mulai bekerja sama dengan BPJS Kesehatan per 1 November 2026. "
                f"Pada periode pelaporan terdapat {p_tot} data pendaftaran dari RS Prima Insan Mulia, namun tanggal Entry belum terisi lengkap sehingga data tersebut dicatat pada kolom Error/Tgl Kosong."
            )
        elif p_tot > 0 and p_err > 0:
            p7_sentences.append(
                f"RS Prima Insan Mulia mulai bekerja sama dengan BPJS Kesehatan per 1 November 2026 dengan {p_tot} data pendaftaran pada periode pelaporan ({p_err} data dicatat pada kolom Error/Tgl Kosong)."
            )
        elif p_tot > 0:
            p7_sentences.append(
                f"RS Prima Insan Mulia mulai bekerja sama dengan BPJS Kesehatan per 1 November 2026 dengan {p_tot} data pendaftaran yang telah tercatat pada periode pelaporan."
            )
        else:
            p7_sentences.append(
                "RS Prima Insan Mulia mulai bekerja sama dengan BPJS Kesehatan per 1 November 2026 dan pada periode pelaporan belum terdapat data entry Bayi Baru Lahir."
            )

    if len(bbl_non):
        p7_sentences.append(
            f"Sementara itu, {_join_id(bbl_non['Nama FKRTL'])} dikategorikan sebagai FKRTL Non Persalinan."
        )

    p7_sentences.append(
        "Selain keterlambatan entry lebih dari 7 (tujuh) hari, kolom Error/Tgl Kosong mencakup data yang tanggal Entry, Approval, atau Lahir Bayi tidak lengkap serta data dengan tanggal entry sebelum tanggal lahir, dan seluruhnya tetap dimasukkan dalam Total Data sehingga tidak hilang dari evaluasi."
    )

    p7_para1 = " ".join(p7_sentences)
    p7_para2 = (
        "Sehubungan dengan hal tersebut, diharapkan seluruh FKRTL dapat memastikan kelengkapan pengisian tanggal lahir, tanggal entry, dan tanggal approval pada Aplikasi SIPP, "
        "serta melakukan entry data Bayi Baru Lahir pada hari kelahiran atau paling lambat 3 (tiga) hari setelah kelahiran guna mendukung ketepatan proses administrasi kepesertaan JKN sejak awal kelahiran."
    )
    n[7] = f"{p7_para1}\n\n{p7_para2}"

    # 8. Denda Ranap (1 paragraf)
    den_non = d[d["Denda Target Disp"] == "Non Ranap"]
    den_num = d[d["Capaian Denda"].notna()]
    den_ok = den_num[den_num["Capaian Denda"] >= 100]
    den_under = den_num[den_num["Capaian Denda"] < 100]
    den_parts = [f"{len(den_ok)} FKRTL mencapai nilai 1 (100%)"]
    if len(den_under):
        den_under_txt = ", ".join(
            f"{r['Nama FKRTL']} (nilai {r['Denda Realisasi Disp']})"
            for _, r in den_under.iterrows()
        )
        den_parts.append(f"{len(den_under)} FKRTL belum mencapai target ({den_under_txt})")
    if len(den_non):
        den_parts.append(f"{len(den_non)} FKRTL berstatus Non Ranap ({', '.join(den_non['Nama FKRTL'])})")
    n[8] = (
        f"Berdasarkan Tabel 8 mengenai Pemanfaatan Fitur Entry Denda Pelayanan Rawat Inap pada Aplikasi SIPP bulan {month_name} {year}, "
        + ", ".join(den_parts)
        + ". Diharapkan FKRTL dapat mempertahankan konsistensi dalam pemanfaatan fitur tersebut guna mendukung ketertiban administrasi dan akurasi data pelayanan rawat inap peserta JKN."
    )

    # 9. PIN (2 paragraf)
    pin_valid = d[d["PIN"].notna()]
    pin_ok = pin_valid[pin_valid["PIN"] >= 2]
    pin_under = pin_valid[pin_valid["PIN"] < 2]
    pin_under_txt = (
        " Sementara itu, FKRTL dengan skor di bawah 2 yaitu "
        + ", ".join(f'{r["Nama FKRTL"]} (skor {fmt_int_id(r["PIN"])}, {fmt_pct_id(r["Capaian PIN"], 0)})' for _, r in pin_under.iterrows())
        + "."
        if len(pin_under)
        else " Hal ini menunjukkan bahwa seluruh FKRTL telah menyediakan signage loket PIN dan petugas."
    )
    n[9] = (
        f"Berdasarkan Tabel 9 mengenai ketersediaan Loket Pelayanan Informasi BPJS Kesehatan (PIN) dan Petugas bulan {month_name} {year}, "
        f"dari {total_fkrtl} FKRTL terdapat {len(pin_ok)} FKRTL memperoleh skor maksimal 2 dari target skor 2 (100%).{pin_under_txt}\n\n"
        f"FKRTL diharapkan dapat mengoptimalkan fungsi loket PIN serta menjamin ketersediaan petugas yang kompeten dalam memberikan pelayanan informasi kepada peserta JKN secara ramah, informatif, dan profesional."
    )

    # 10. Mesin Antrean dan APM (2 paragraf)
    apm_valid = d[d["Mesin Antrean/APM"].notna()]
    apm_ok = apm_valid[apm_valid["Mesin Antrean/APM"] >= 2]
    apm_under = apm_valid[apm_valid["Mesin Antrean/APM"] < 2]
    apm_under_txt = (
        " FKRTL dengan skor di bawah 2 yaitu "
        + ", ".join(f'{r["Nama FKRTL"]} (skor {fmt_int_id(r["Mesin Antrean/APM"])}, {fmt_pct_id(r["Capaian APM"], 0)})' for _, r in apm_under.iterrows())
        + "."
        if len(apm_under)
        else " Hal ini menunjukkan bahwa seluruh FKRTL telah memiliki dan menggunakan fasilitas mesin antrean serta Anjungan Pendaftaran Mandiri (APM)."
    )
    n[10] = (
        f"Berdasarkan hasil monitoring bulan {month_name} {year}, dari {total_fkrtl} FKRTL terdapat {len(apm_ok)} FKRTL memperoleh nilai 2 dengan capaian 100% pada ketersediaan mesin antrean dan APM.{apm_under_txt}\n\n"
        f"Capaian tersebut perlu dipertahankan melalui pemantauan berkala terhadap fungsi dan pemanfaatan fasilitas. FKRTL juga diharapkan memastikan mesin antrean dan APM dapat digunakan secara optimal untuk mendukung kemudahan serta kelancaran pelayanan peserta JKN."
    )

    # 11. Respon PIPP RS (2 paragraf)
    resp_valid = d[d["Respon PIPP"].notna()]
    resp_ok = resp_valid[resp_valid["Respon PIPP"] >= 2]
    resp_under = resp_valid[resp_valid["Respon PIPP"] < 2]
    resp_under_txt = (
        ", ".join(
            f'{r["Nama FKRTL"]} (nilai {fmt_int_id(r["Respon PIPP"])} atau capaian {fmt_pct_id(r["Capaian Respon"], 0)})'
            for _, r in resp_under.iterrows()
        )
        if len(resp_under)
        else "tidak ada"
    )
    n[11] = (
        f"Berdasarkan hasil monitoring bulan {month_name} {year}, dari {total_fkrtl} FKRTL terdapat {len(resp_ok)} FKRTL yang telah mencapai nilai maksimal 2 atau capaian 100%. "
        f"Sementara itu, terdapat {len(resp_under)} FKRTL dengan nilai di bawah 2, yaitu {resp_under_txt}.\n\n"
        f"FKRTL yang belum mencapai target diharapkan melakukan evaluasi terhadap pemenuhan indikator respon PIPP RS. Monitoring dan koordinasi secara berkala perlu terus dilakukan agar seluruh indikator respon dapat terpenuhi secara optimal sehingga kualitas penanganan pengaduan dan pelayanan informasi kepada peserta JKN semakin meningkat."
    )

    # 12. Tingkat Pemahaman PIPP RS (1 paragraf)
    pem_valid = d[d["Pemahaman"].notna()]
    pem_ok = pem_valid[pem_valid["Pemahaman"] >= 75]
    pem_under = pem_valid[pem_valid["Pemahaman"] < 75]
    pem_100 = pem_valid[pem_valid["Pemahaman"] == 100]
    pem_na = d[d["Pemahaman"].isna()]
    min_val = fmt_int_id(pem_valid["Pemahaman"].min()) if len(pem_valid) else "-"
    max_val = fmt_int_id(pem_valid["Pemahaman"].max()) if len(pem_valid) else "-"
    under_txt = (
        f" Terdapat {len(pem_under)} FKRTL belum memenuhi target 75, yaitu "
        + ", ".join(f'{r["Nama FKRTL"]} ({fmt_int_id(r["Pemahaman"])})' for _, r in pem_under.iterrows())
        + "."
        if len(pem_under)
        else " Seluruh FKRTL yang memiliki nilai penilaian individu telah memenuhi target yang telah ditetapkan."
    )
    na_pem_txt = (
        f" Selain itu, {len(pem_na)} FKRTL belum memiliki nilai pada sumber ({', '.join(pem_na['Nama FKRTL'])})."
        if len(pem_na)
        else ""
    )
    n[12] = (
        f"Berdasarkan hasil monitoring bulan {month_name} {year}, dari {total_fkrtl} FKRTL sebanyak {len(pem_ok)} FKRTL telah memenuhi target penilaian individu sebesar 75. "
        f"Realisasi penilaian berada pada rentang {min_val} hingga {max_val}, dengan {len(pem_100)} FKRTL memperoleh realisasi 100.{under_txt}{na_pem_txt} "
        f"FKRTL diharapkan mempertahankan dan meningkatkan kualitas pelaksanaan tugas serta pemenuhan indikator penilaian individu agar capaian kinerja semakin optimal."
    )
    return n


def _dataframes_equivalent(df_a, df_b, numeric_cols, text_cols):
    """Bandingkan dua DataFrame secara aman terhadap perbedaan None vs '' dan int vs float."""
    if len(df_a) != len(df_b):
        return False
    a = df_a.reset_index(drop=True)
    b = df_b.reset_index(drop=True)
    for col in text_cols:
        if col in a.columns and col in b.columns:
            sa = a[col].map(parse_raw_cell)
            sb = b[col].map(parse_raw_cell)
            if not sa.equals(sb):
                return False
    for col in numeric_cols:
        if col in a.columns and col in b.columns:
            va = a[col].map(parse_num).to_numpy(dtype=float)
            vb = b[col].map(parse_num).to_numpy(dtype=float)
            if not np.allclose(va, vb, rtol=1e-9, atol=1e-9, equal_nan=True):
                return False
    return True


def make_page1_narratives(d, month_name, year):
    """Bangun narasi ringkasan halaman pertama surat secara dinamis dari hasil aktual 12 tabel."""
    total_fkrtl = len(d)
    attention = []

    # 1. Entry SIPP
    if (d["Capaian SIPP"].isna() | (d["Capaian SIPP"] < 100)).any():
        attention.append("pemanfaatan entry SIPP")
    # 2. Survei KESSAN
    if (d["Capaian KESSAN"].isna() | (d["Capaian KESSAN"] < 100)).any():
        attention.append("pemanfaatan survei KESSAN")
    # 3. Rating KESSAN
    if (d["Rating KESSAN"].isna() | (d["Rating KESSAN"] < 4.5)).any():
        attention.append("rating KESSAN pada FKRTL tertentu")
    # 4. Update TT (abaikan Non Ranap)
    tt_eval = d[d["TT Target Disp"] != "Non Ranap"]
    if len(tt_eval) and (
        tt_eval["Capaian TT"].isna()
        | tt_eval["Capaian TT"].map(lambda v: pd.isna(v) or round_half_up(v, 0) < 90)
    ).any():
        attention.append("pembaruan display ketersediaan tempat tidur")
    # 5. Jadwal Operasi (abaikan Non Operatif)
    op_eval = d[d["Op Target Disp"] != "Non Operatif"]
    if len(op_eval) and (op_eval["Op Capaian Disp"] != "100%").any():
        attention.append("pembaruan display jadwal tindakan operasi")
    # 6. Media Informasi
    if (d["Media Informasi"].isna() | (d["Media Informasi"] < 5)).any():
        attention.append("ketersediaan media informasi")
    # 7. Pendaftaran BBL (abaikan Non Persalinan)
    bbl_eval = d[d["BBL Non Persalinan"] == False]
    if len(bbl_eval) and (
        (bbl_eval["BBL Total"] == 0)
        | (bbl_eval["BBL % Risiko"].fillna(0) > 0)
        | (bbl_eval["BBL Tidak Diketahui"] > 0)
    ).any():
        attention.append("pendaftaran bayi baru lahir")
    # 8. Entry Denda Rawat Inap (abaikan Non Ranap)
    den_eval = d[d["Denda Target Disp"] != "Non Ranap"]
    if len(den_eval) and (den_eval["Capaian Denda"].isna() | (den_eval["Capaian Denda"] < 100)).any():
        attention.append("entry denda rawat inap")
    # 9. Loket PIN
    if (d["PIN"].isna() | (d["PIN"] < 2)).any():
        attention.append("ketersediaan loket PIN dan petugas")
    # 10. Mesin Antrean dan APM
    if (d["Mesin Antrean/APM"].isna() | (d["Mesin Antrean/APM"] < 2)).any():
        attention.append("ketersediaan mesin antrean dan APM")
    # 11. Respon PIPP RS
    if (d["Respon PIPP"].isna() | (d["Respon PIPP"] < 2)).any():
        attention.append("respon PIPP RS")
    # 12. Tingkat Pemahaman PIPP RS
    if (d["Pemahaman"].isna() | (d["Pemahaman"] < 75)).any():
        attention.append("tingkat pemahaman PIPP RS")

    if len(attention) == 0:
        p12 = (
            f"Berdasarkan hasil monitoring dan evaluasi indikator PIPP FKRTL bulan {month_name} {year} "
            f"sebagaimana tercantum dalam Tabel 1 sampai dengan Tabel 12 (terlampir) pada {total_fkrtl} FKRTL, "
            f"seluruh indikator telah mencapai target yang ditetapkan."
        )
        p13 = (
            f"Seluruh capaian indikator pada bulan {month_name} {year} telah menunjukkan hasil optimal "
            f"dan perlu dipertahankan secara konsisten guna menjaga mutu pelayanan kepada peserta JKN."
        )
    else:
        if len(attention) == 1:
            att_txt = attention[0]
        elif len(attention) == 2:
            att_txt = f"{attention[0]} serta {attention[1]}"
        else:
            att_txt = ", ".join(attention[:-1]) + f", serta {attention[-1]}"

        if len(attention) == 12:
            p12 = (
                f"Berdasarkan hasil monitoring dan evaluasi indikator PIPP FKRTL bulan {month_name} {year} "
                f"sebagaimana tercantum dalam Tabel 1 sampai dengan Tabel 12 (terlampir) pada {total_fkrtl} FKRTL, "
                f"masih terdapat indikator yang memerlukan peningkatan."
            )
            tail = "Seluruh indikator tersebut perlu menjadi fokus tindak lanjut perbaikan pada FKRTL yang belum memenuhi target."
        else:
            p12 = (
                f"Berdasarkan hasil monitoring dan evaluasi indikator PIPP FKRTL bulan {month_name} {year} "
                f"sebagaimana tercantum dalam Tabel 1 sampai dengan Tabel 12 (terlampir) pada {total_fkrtl} FKRTL, "
                f"terdapat indikator yang telah mencapai target dan beberapa indikator yang masih memerlukan peningkatan."
            )
            tail = "Sementara itu, sejumlah indikator lain telah menunjukkan capaian optimal dan perlu dipertahankan."

        p13 = f"Capaian yang perlu menjadi perhatian antara lain {att_txt}. {tail}"

    return p12, p13


def month_from_name(month_name):
    names = [
        "Januari", "Februari", "Maret", "April", "Mei", "Juni",
        "Juli", "Agustus", "September", "Oktober", "November", "Desember",
    ]
    for idx, nm in enumerate(names, start=1):
        if nm.lower() == str(month_name).strip().lower():
            return idx
    return 10


# ------------------ Table Builders (Dipakai bersama Preview & Word) ------------------
def build_table_rows_dict(d):
    """Bangun 12 tabel sesuai struktur dan format dokumen Word Oktober 2026."""
    tables = {}

    # Tabel 1
    tables[1] = {
        "title": "1. Pemanfaatan Entry Informasi dan Pengaduan pada Aplikasi SIPP",
        "headers": ["No.", "Nama Faskes", "Jumlah Kunjungan", "Target", "Realisasi", "Capaian"],
        "rows": [
            [
                int(r["No"]),
                r["Nama FKRTL"],
                fmt_int_id(r["SEP RJTL"]),
                fmt_int_id(r["Target SIPP"]),
                fmt_int_id(r["SIPP"]),
                fmt_pct_id(r["Capaian SIPP"], 0),
            ]
            for _, r in d.iterrows()
        ],
    }

    # Tabel 2
    tables[2] = {
        "title": "2. Pemanfaatan Survei KESSAN",
        "headers": ["No.", "Nama Faskes", "Jumlah SEP RJTL", "Target", "Realisasi", "Capaian"],
        "rows": [
            [
                int(r["No"]),
                r["Nama FKRTL"],
                fmt_int_id(r["SEP RJTL"]),
                fmt_int_id(r["Target KESSAN"]),
                fmt_int_id(r["KESSAN"]),
                fmt_pct_id(r["Capaian KESSAN"], 1),
            ]
            for _, r in d.iterrows()
        ],
    }

    # Tabel 3
    tables[3] = {
        "title": "3. Rating KESSAN",
        "headers": ["No.", "Nama FKRTL", "Target Rating KESSAN", "Rating KESSAN", "Google Review"],
        "rows": [
            [
                int(r["No"]),
                r["Nama FKRTL"],
                "4,50",
                fmt_dec_id(r["Rating KESSAN"], 2),
                fmt_dec_id(r["Google Review"], 2),
            ]
            for _, r in d.iterrows()
        ],
    }

    # Tabel 4
    tables[4] = {
        "title": "4. Update Display Ketersediaan Tempat Tidur",
        "headers": ["No.", "Nama FKRTL", "Target", "Realisasi", "Capaian"],
        "rows": [
            [
                int(r["No"]),
                r["Nama FKRTL"],
                r["TT Target Disp"],
                r["TT Realisasi Disp"],
                r["TT Capaian Disp"],
            ]
            for _, r in d.iterrows()
        ],
    }

    # Tabel 5
    tables[5] = {
        "title": "5. Update Display Jadwal Tindakan Operasi",
        "headers": ["No.", "Nama FKRTL", "Target", "Realisasi", "Capaian"],
        "rows": [
            [
                int(r["No"]),
                r["Nama FKRTL"],
                r["Op Target Disp"],
                r["Op Realisasi Disp"],
                r["Op Capaian Disp"],
            ]
            for _, r in d.iterrows()
        ],
    }

    # Tabel 6
    tables[6] = {
        "title": "6. Ketersediaan Media Informasi",
        "headers": ["No.", "Nama FKRTL", "Target", "Realisasi", "Capaian"],
        "rows": [
            [
                int(r["No"]),
                r["Nama FKRTL"],
                "5",
                fmt_int_id(r["Media Informasi"]),
                fmt_pct_id(r["Capaian Media"], 0),
            ]
            for _, r in d.iterrows()
        ],
    }

    # Tabel 7 (13 kolom sesuai Word)
    t7_rows = []
    for _, r in d.iterrows():
        if bool(r["BBL Non Persalinan"]):
            t7_rows.append([int(r["No"]), r["Nama FKRTL"]] + ["Non Persalinan"] * 11)
        else:
            t7_rows.append([
                int(r["No"]),
                r["Nama FKRTL"],
                int(r["BBL Total"]),
                int(r["BBL Tepat"]),
                int(r["BBL ≤3 Hari"]),
                int(r["BBL >3–7 Hari"]),
                int(r["BBL >7–28 Hari"]),
                int(r["BBL >28 Hari"]),
                int(r["BBL Error"]),
                fmt_pct_id(r["BBL % Tepat"], 2),
                fmt_pct_id(r["BBL % Risiko"], 2),
                str(int(round_half_up(r["BBL Total Skor"], 0))),
                fmt_dec_id(r["BBL Rata-rata Skor"], 2),
            ])
    tables[7] = {
        "title": "7. Pemanfaatan Pendaftaran Bayi Baru Lahir pada Aplikasi SIPP",
        "headers": [
            "No", "Nama Faskes", "Total Data", "Tepat Hari Lahir", "Terlambat ≤3 Hari",
            "Terlambat >3–7 Hari", "Terlambat >7–28 Hari", "Terlambat >28 Hari",
            "Error/Tgl Kosong", "% Tepat", "% Risiko (>7 hari + error)",
            "Total Skor", "Rata-rata Skor",
        ],
        "rows": t7_rows,
    }

    # Tabel 8
    tables[8] = {
        "title": "8. Pemanfaatan Entry Denda Rawat Inap pada Aplikasi SIPP",
        "headers": ["No.", "Nama FKRTL", "Target", "Realisasi", "Capaian"],
        "rows": [
            [
                int(r["No"]),
                r["Nama FKRTL"],
                r["Denda Target Disp"],
                r["Denda Realisasi Disp"],
                r["Denda Capaian Disp"],
            ]
            for _, r in d.iterrows()
        ],
    }

    # Tabel 9
    tables[9] = {
        "title": "9. Ketersediaan Loket Pelayanan Informasi BPJS Kesehatan (PIN) dan Petugas",
        "headers": ["No.", "Nama FKRTL", "Target", "Realisasi", "Capaian"],
        "rows": [
            [
                int(r["No"]),
                r["Nama FKRTL"],
                "2",
                fmt_int_id(r["PIN"]),
                fmt_pct_id(r["Capaian PIN"], 0),
            ]
            for _, r in d.iterrows()
        ],
    }

    # Tabel 10
    tables[10] = {
        "title": "10. Ketersediaan Mesin Antrean dan APM",
        "headers": ["No.", "Nama FKRTL", "Target", "Realisasi", "Capaian"],
        "rows": [
            [
                int(r["No"]),
                r["Nama FKRTL"],
                "2",
                fmt_int_id(r["Mesin Antrean/APM"]),
                fmt_pct_id(r["Capaian APM"], 0),
            ]
            for _, r in d.iterrows()
        ],
    }

    # Tabel 11
    tables[11] = {
        "title": "11. Capaian Respon PIPP Rumah Sakit (RS)",
        "headers": ["No.", "Nama FKRTL", "Target", "Realisasi", "Capaian"],
        "rows": [
            [
                int(r["No"]),
                r["Nama FKRTL"],
                "2",
                fmt_int_id(r["Respon PIPP"]),
                fmt_pct_id(r["Capaian Respon"], 0),
            ]
            for _, r in d.iterrows()
        ],
    }

    # Tabel 12
    tables[12] = {
        "title": "12. Tingkat Pemahaman PIPP RS",
        "headers": ["No.", "Nama FKRTL", "Target", "Realisasi"],
        "rows": [
            [
                int(r["No"]),
                r["Nama FKRTL"],
                "75",
                fmt_int_id(r["Pemahaman"]),
            ]
            for _, r in d.iterrows()
        ],
    }
    return tables


# ------------------ Word Generator (Menggunakan Template Oktober 2026) ------------------
def _set_paragraph_text_preserve_style(p, new_text, bold=None, font_size_pt=None, align=None):
    # Pertahankan pPr & font style run pertama bila ada
    first_rPr = None
    for r in p.runs:
        if r._r.rPr is not None:
            first_rPr = deepcopy(r._r.rPr)
            break
    # Jangan hapus paragraf yang memiliki gambar/sectPr secara tidak sengaja
    for r in list(p.runs):
        if r._r.xpath(".//w:drawing") or r._r.xpath(".//w:pict"):
            continue
        p._p.remove(r._r)
    run = p.add_run(new_text)
    if first_rPr is not None:
        run._r.insert(0, first_rPr)
    if bold is not None:
        run.bold = bold
    if font_size_pt is not None:
        run.font.size = Pt(font_size_pt)
    if align is not None:
        p.alignment = align


def _set_cell_text_preserve_format(cell, text):
    for p_extra in list(cell.paragraphs[1:]):
        cell._tc.remove(p_extra._p)
    p = cell.paragraphs[0]
    first_rPr = None
    for r in p.runs:
        if r._r.rPr is not None:
            first_rPr = deepcopy(r._r.rPr)
            break
    for r in list(p.runs):
        p._p.remove(r._r)
    run = p.add_run(str(text))
    if first_rPr is not None:
        run._r.insert(0, first_rPr)


def _insert_unknown_col_table7(tbl):
    """Sisipkan kolom 'Tidak Diketahui' pada posisi ke-9 (antara Error dan % Tepat) di Tabel 7 Word."""
    from docx.oxml.ns import qn

    tblGrid = tbl._tbl.tblGrid
    gridCols = tblGrid.findall(qn("w:gridCol"))
    # Skala ulang lebar 13 kolom menjadi 14 kolom agar muat rapi di halaman Landscape (~26,3 cm)
    widths_cm = [0.70, 3.80, 1.35, 1.55, 1.80, 1.80, 1.85, 1.65, 2.05, 1.85, 1.55, 2.35, 1.45, 1.65]
    new_gc = deepcopy(gridCols[8])
    gridCols[8].addnext(new_gc)
    for gc, w_cm in zip(tblGrid.findall(qn("w:gridCol")), widths_cm):
        gc.set(qn("w:w"), str(int(round(w_cm * 567))))

    for r_idx, tr in enumerate(tbl._tbl.findall(qn("w:tr"))):
        tcs = tr.findall(qn("w:tc"))
        if r_idx == 0 or len(tcs) == 3:
            tc_merged = tcs[2]
            tcPr = tc_merged.find(qn("w:tcPr"))
            gs = tcPr.find(qn("w:gridSpan")) if tcPr is not None else None
            if gs is not None:
                gs.set(qn("w:val"), "12")
            continue
        if len(tcs) >= 13:
            new_tc = deepcopy(tcs[8])
            tcs[8].addnext(new_tc)
            if r_idx == 1:
                _set_cell_text_preserve_format(tbl.rows[1].cells[9], "Tidak Diketahui (Tgl Kosong)")
    for r_idx, row in enumerate(tbl.rows):
        if r_idx == 0 or len(row._tr.findall(qn("w:tc"))) != 14:
            continue
        for c_idx, cell in enumerate(row.cells):
            if c_idx < len(widths_cm):
                tcPr = cell._tc.get_or_add_tcPr()
                tcW = tcPr.find(qn("w:tcW"))
                if tcW is not None:
                    tcW.set(qn("w:w"), str(int(round(widths_cm[c_idx] * 567))))


def _populate_template_table(tbl, header_rows_count, data_rows, merge_non_persalinan=False):
    """Isi ulang tabel template Word dengan mempertahankan format header & sel data."""
    template_row_idx = header_rows_count
    proto_tr = deepcopy(tbl.rows[template_row_idx]._tr)

    # Hapus semua baris data lama
    while len(tbl.rows) > header_rows_count:
        tbl._tbl.remove(tbl.rows[-1]._tr)

    for row_vals in data_rows:
        new_tr = deepcopy(proto_tr)
        tbl._tbl.append(new_tr)
        row_cells = tbl.rows[-1].cells
        if merge_non_persalinan and len(row_vals) >= 3 and str(row_vals[2]) == "Non Persalinan":
            _set_cell_text_preserve_format(row_cells[0], row_vals[0])
            _set_cell_text_preserve_format(row_cells[1], row_vals[1])
            for c_m in row_cells[2:]:
                _set_cell_text_preserve_format(c_m, "")
            merged = row_cells[2].merge(row_cells[-1])
            _set_cell_text_preserve_format(merged, "Non Persalinan")
            merged.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        else:
            for c_idx, val in enumerate(row_vals):
                if c_idx < len(row_cells):
                    _set_cell_text_preserve_format(row_cells[c_idx], val)


def _find_paragraph_containing(doc, needle):
    for p in doc.paragraphs:
        if needle in p.text:
            return p
    return None


def generate_docx(
    d,
    narratives,
    month_name,
    year,
    nomor,
    tanggal,
    penandatangan,
    template_path=TEMPLATE_DOCX_PATH,
    include_bbl_unknown_col_word=False,
):
    if not os.path.exists(template_path):
        raise FileNotFoundError(
            f"Template Word utama tidak ditemukan: {template_path}"
        )

    doc = Document(template_path)

    # 1. Perbarui metadata surat utama
    p_nomor = _find_paragraph_containing(doc, "Nomor\t:")
    if p_nomor is None:
        p_nomor = _find_paragraph_containing(doc, "Nomor")
    if p_nomor is not None:
        _set_paragraph_text_preserve_style(
            p_nomor,
            f"Nomor\t: {nomor}\t    \t \t          \t       Tegal, {tanggal}",
        )

    p_hal = _find_paragraph_containing(doc, "Hal\t")
    if p_hal is not None:
        _set_paragraph_text_preserve_style(
            p_hal,
            f"Hal\t\t: Umpan Balik Capaian Indikator PIPP RS {month_name} {year}\t",
        )

    p12_text, p13_text = make_page1_narratives(d, month_name, year)

    p_bulan_surat = _find_paragraph_containing(doc, "Berdasarkan hasil monitoring dan evaluasi indikator PIPP FKRTL")
    if p_bulan_surat is not None:
        _set_paragraph_text_preserve_style(p_bulan_surat, p12_text)

    p_perhatian_surat = _find_paragraph_containing(doc, "Capaian yang perlu menjadi perhatian")
    if p_perhatian_surat is not None:
        _set_paragraph_text_preserve_style(p_perhatian_surat, p13_text)

    p_ttd = _find_paragraph_containing(doc, "Ario Pambudi Trisnowibowo")
    if p_ttd is not None:
        _set_paragraph_text_preserve_style(p_ttd, penandatangan, bold=True)

    p_lamp_no = _find_paragraph_containing(doc, "Lampiran Surat Nomor:")
    if p_lamp_no is not None:
        _set_paragraph_text_preserve_style(p_lamp_no, f"Lampiran Surat Nomor: {nomor}")

    p_lamp_tgl = None
    for p in doc.paragraphs:
        if p.alignment == WD_ALIGN_PARAGRAPH.RIGHT and p.text.strip().startswith("Tanggal "):
            p_lamp_tgl = p
            break
    if p_lamp_tgl is not None:
        _set_paragraph_text_preserve_style(p_lamp_tgl, f"Tanggal {tanggal}")

    # Perbarui bulan/tahun pada pengantar Tabel 1 dan Tabel 2 jika ada
    p_intro1 = _find_paragraph_containing(doc, "Berikut disampaikan capaian entry SIPP FKRTL")
    if p_intro1 is not None:
        _set_paragraph_text_preserve_style(
            p_intro1,
            f"Berikut disampaikan capaian entry SIPP FKRTL bulan {month_name} {year}. Penghitungan capaian dilakukan dengan membandingkan realisasi entry SIPP terhadap target masing-masing FKRTL. Target ditetapkan sebesar 50 entry, dengan penyesuaian khusus untuk Klinik Utama An Nisaa sebanyak 10 entry dan Klinik Gumayun sebanyak 8 entry.",
        )
    p_intro2 = _find_paragraph_containing(doc, "Berikut disampaikan capaian pemanfaatan Survei Kepuasan Peserta (KESSAN)")
    if p_intro2 is not None:
        _set_paragraph_text_preserve_style(
            p_intro2,
            f"Berikut disampaikan capaian pemanfaatan Survei Kepuasan Peserta (KESSAN) pada FKRTL bulan {month_name} {year}. Target minimal survei mengikuti kolom Target Min pada rekapitulasi Excel, sedangkan realisasi menggunakan Grand Total, yaitu gabungan data SUSANA dan MJKN/QR Code. Persentase capaian dihitung dengan membandingkan realisasi terhadap target minimal.",
        )

    # 2. Isi ulang seluruh 12 tabel (Tabel 7 memakai 2 baris header, tabel lain 1 baris header)
    built_tables = build_table_rows_dict(d)
    for t_idx in range(1, 13):
        tbl = doc.tables[t_idx - 1]
        hdr_count = 2 if t_idx == 7 else 1
        rows_to_write = built_tables[t_idx]["rows"]
        if t_idx == 7:
            if include_bbl_unknown_col_word:
                _insert_unknown_col_table7(tbl)
                rows_t7_14 = []
                for idx_r, (_, rr) in enumerate(d.iterrows()):
                    br = list(rows_to_write[idx_r])
                    if bool(rr["BBL Non Persalinan"]):
                        rows_t7_14.append(br[:9] + ["Non Persalinan"] + br[9:])
                    else:
                        rows_t7_14.append(br[:9] + [int(rr["BBL Tidak Diketahui"])] + br[9:])
                rows_to_write = rows_t7_14
            elif len(tbl.rows) > 1 and len(tbl.rows[1].cells) > 8:
                _set_cell_text_preserve_format(tbl.rows[1].cells[8], "Error/Tgl Kosong")
        _populate_template_table(tbl, hdr_count, rows_to_write, merge_non_persalinan=(t_idx == 7))

    # 3. Perbarui narasi di bawah setiap tabel pada template secara terstruktur (mempertahankan kriteria penilaian)
    narrative_anchors = {
        1: ("Berdasarkan tabel di atas, dari", ["Adapun Klinik Utama An Nisaa telah mencapai target"]),
        2: ("Berdasarkan Tabel 2 mengenai Pemanfaatan Survei", ["Sehubungan dengan hal tersebut, diharapkan FKRTL yang belum memenuhi target"]),
        3: ("Berdasarkan Tabel 3 mengenai Rating KESSAN", ["Berdasarkan pemantauan rating Google Review"]),
        4: ("Berdasarkan Tabel 4 hasil monitoring pembaruan", ["FKRTL yang belum mencapai target diharapkan meningkatkan konsistensi pembaruan informasi ketersediaan tempat tidur"]),
        5: ("Berdasarkan Tabel 5 mengenai pembaruan (update) display jadwal", ["FKRTL diharapkan tetap menjaga konsistensi pembaruan display jadwal tindakan operasi"]),
        6: ("Berdasarkan Tabel 6 mengenai ketersediaan media informasi", []),
        7: ("Berdasarkan Tabel 7 mengenai Pemanfaatan Fitur Pendaftaran Bayi Baru Lahir", [
            "Selain itu, masih terdapat beberapa FKRTL dengan persentase risiko",
            "Sehubungan dengan hal tersebut, diharapkan seluruh FKRTL dapat meningkatkan kepatuhan",
        ]),
        8: ("Berdasarkan Tabel 8 mengenai Pemanfaatan Fitur Entry Denda", []),
        9: ("Berdasarkan Tabel 9 mengenai ketersediaan Loket Pelayanan Informasi", ["FKRTL diharapkan dapat mengoptimalkan fungsi loket PIN"]),
        10: ("Berdasarkan hasil monitoring bulan Oktober 2026, seluruh 32 FKRTL di wilayah Kantor Cabang Tegal", ["Capaian tersebut perlu dipertahankan melalui pemantauan berkala terhadap fungsi dan pemanfaatan fasilitas"]),
        11: ("Berdasarkan hasil monitoring bulan Oktober 2026, dari 32 FKRTL terdapat 29 FKRTL", ["FKRTL yang belum mencapai target diharapkan melakukan evaluasi terhadap pemenuhan indikator respon PIPP RS"]),
        12: ("Berdasarkan hasil monitoring bulan Oktober 2026, seluruh 32 FKRTL telah memenuhi target penilaian individu", []),
    }

    # Cari seluruh referensi paragraf sebelum memodifikasi teks agar anchor sekunder tidak bertabrakan
    resolved_targets = {}
    for idx, (primary_anchor, secondary_anchors) in narrative_anchors.items():
        p_main = _find_paragraph_containing(doc, primary_anchor)
        p_secs = []
        for sec_anchor in secondary_anchors:
            p_sec = _find_paragraph_containing(doc, sec_anchor)
            if p_sec is not None and p_sec is not p_main:
                p_secs.append(p_sec)
        resolved_targets[idx] = (p_main, p_secs)

    # Bersihkan paragraf titik nyasar '.' di template (bawah Tabel 8) tanpa mengganggu section/gambar
    stray_dots = [
        p for p in doc.paragraphs
        if p.text.strip() == "."
        and not p._p.xpath(".//w:sectPr")
        and not p._p.xpath(".//w:drawing")
        and not p._p.xpath(".//w:pict")
    ]

    for idx, (p_main, p_secs) in resolved_targets.items():
        parts = [pt.strip() for pt in str(narratives[idx]).split("\n\n") if pt.strip()]
        if not parts:
            parts = [""]
        slots = ([p_main] if p_main is not None else []) + p_secs
        for slot_i, p_slot in enumerate(slots):
            if slot_i < len(parts):
                if slot_i == len(slots) - 1 and len(parts) > len(slots):
                    text_val = "\n\n".join(parts[slot_i:])
                else:
                    text_val = parts[slot_i]
                _set_paragraph_text_preserve_style(p_slot, text_val, bold=False)
            else:
                if not p_slot._p.xpath(".//w:sectPr") and not p_slot._p.xpath(".//w:drawing") and not p_slot._p.xpath(".//w:pict"):
                    parent = p_slot._element.getparent()
                    if parent is not None:
                        parent.remove(p_slot._element)
                else:
                    _set_paragraph_text_preserve_style(p_slot, "", bold=False)

    for p_dot in stray_dots:
        parent = p_dot._element.getparent()
        if parent is not None:
            parent.remove(p_dot._element)

    out = BytesIO()
    doc.save(out)
    out.seek(0)
    return out


# ------------------ UI ------------------
def _get_auth_users():
    """Ambil daftar kredensial dari st.secrets['auth'] atau environment variable."""
    users = {}
    try:
        if "auth" in st.secrets:
            auth_cfg = st.secrets["auth"]
            if "users" in auth_cfg and isinstance(auth_cfg["users"], dict):
                for u, p in auth_cfg["users"].items():
                    if str(u).strip() and str(p):
                        users[str(u).strip()] = str(p)
            elif "username" in auth_cfg and "password" in auth_cfg:
                u = str(auth_cfg["username"]).strip()
                p = str(auth_cfg["password"])
                if u and p:
                    users[u] = p
    except Exception:
        pass

    env_u = os.environ.get("APP_USERNAME", "").strip()
    env_p = os.environ.get("APP_PASSWORD", "")
    if env_u and env_p:
        users[env_u] = env_p
    return users


def _is_cloud_runtime():
    return os.path.exists("/mount/src") or bool(os.environ.get("STREAMLIT_SHARING_MODE"))


def require_auth():
    """Gerbang login wajib untuk Streamlit Cloud (atau saat secrets/env auth dikonfigurasi)."""
    users = _get_auth_users()
    if not users:
        if _is_cloud_runtime():
            st.error(
                "Akses ditolak: konfigurasi `[auth]` pada **Streamlit App Settings → Secrets** belum diatur. "
                "Tambahkan kredensial `[auth]` terlebih dahulu agar data tidak terbuka ke publik."
            )
            st.stop()
        return None

    if st.session_state.get("_auth_user") in users:
        return st.session_state["_auth_user"]

    st.title("AUTO FEEDBACK PIPP RS")
    st.caption("Login diperlukan • BPJS Kesehatan KC Tegal")
    with st.form("login_form", clear_on_submit=False):
        in_user = st.text_input("Username")
        in_pass = st.text_input("Password", type="password")
        submitted = st.form_submit_button("Masuk", type="primary", width="stretch")

    if submitted:
        u_clean = in_user.strip()
        expected = users.get(u_clean)
        if expected is not None and hmac.compare_digest(in_pass, expected):
            st.session_state["_auth_user"] = u_clean
            st.rerun()
        else:
            st.error("Username atau password salah.")
    st.stop()


active_user = require_auth()

st.title("AUTO FEEDBACK PIPP RS")
st.caption("Otomatisasi penyusunan surat umpan balik bulanan PIPP RS • BPJS Kesehatan KC Tegal")

def _sync_fkrtl_with_toggle():
    raw_main = st.session_state.get("_raw_main")
    if raw_main is None:
        return
    inc = st.session_state.get("_include_extra_fkrtl", True)
    if inc:
        st.session_state["_selected_fkrtl"] = raw_main["Nama FKRTL"].tolist()
    else:
        st.session_state["_selected_fkrtl"] = raw_main.loc[
            ~raw_main["Is FKRTL Tambahan"], "Nama FKRTL"
        ].tolist()


with st.sidebar:
    if active_user:
        st.caption(f"Login sebagai: **{active_user}**")
        if st.button("Logout", width="stretch"):
            st.session_state.pop("_auth_user", None)
            st.rerun()
        st.divider()
    else:
        st.caption("Mode lokal (login `[auth]` belum diaktifkan di `.streamlit/secrets.toml`).")
        st.divider()

    st.header("Pengaturan laporan")
    month = st.selectbox("Bulan laporan", list(range(1, 13)), index=9, format_func=month_label)
    year = st.number_input("Tahun", min_value=2020, max_value=2100, value=2026)
    st.caption(
        f"Jumlah hari bulan **{month_label(month)} {int(year)}**: "
        f"**{days_in_month(int(year), int(month))} hari** (pembagi maksimal Update TT Tabel 4)"
    )
    nomor = st.text_input("Nomor surat", "2848/VI-09/1126")
    tanggal = st.text_input("Tanggal surat", "05 November 2026")
    signer = st.text_input("Nama penandatangan", "Ario Pambudi Trisnowibowo")

    st.divider()
    st.subheader("Opsi Penyertaan & BBL")
    include_extra_fkrtl = st.toggle(
        "Sertakan FKRTL tambahan (mis. RS Prima Insan Mulia)",
        value=True,
        key="_include_extra_fkrtl",
        on_change=_sync_fkrtl_with_toggle,
        help="Default ON agar seluruh 33 FKRTL pada Excel Capaian disertakan. Matikan jika hanya menyertakan 32 FKRTL acuan Oktober 2026.",
    )
    normalize_bbl_swap = st.toggle(
        "Koreksi format tanggal entry BBL tertukar (hanya jika pola tervalidasi)",
        value=True,
        help="Hanya aktif bila tervalidasi bukti pola DD/MM ↔ MM/DD tertukar dari data sumber BBL. Baris tanpa Tanggal Entry tetap tidak diisi (Tidak Diketahui).",
    )
    include_bbl_unknown_word = False

c1, c2 = st.columns(2)
with c1:
    main_file = st.file_uploader("1. Upload Excel Capaian Feedback", type=["xlsx"], key="main")
with c2:
    bbl_file = st.file_uploader("2. Upload Excel BBL", type=["xlsx"], key="bbl")

process_clicked = st.button("Proses Data", type="primary", width="stretch")

current_sig = (
    getattr(main_file, "name", None) if main_file else None,
    getattr(main_file, "size", 0) if main_file else 0,
    getattr(bbl_file, "name", None) if bbl_file else None,
    getattr(bbl_file, "size", 0) if bbl_file else 0,
    int(year),
    int(month),
    bool(normalize_bbl_swap),
)

if process_clicked:
    if not main_file and not bbl_file:
        st.warning("Upload minimal satu file Excel (Excel Capaian Feedback atau Excel BBL) terlebih dahulu sebelum menekan **Proses Data**.")
    else:
        try:
            raw_main, main_sheet = read_main(main_file) if main_file else (None, None)
            bbl_df, bbl_meta = (
                read_bbl(bbl_file, int(year), int(month), normalize_swapped_dates=normalize_bbl_swap)
                if bbl_file
                else (None, None)
            )
            st.session_state["_loaded_sig"] = current_sig
            st.session_state["_raw_main"] = raw_main
            st.session_state["_main_sheet"] = main_sheet
            st.session_state["_bbl_df"] = bbl_df
            st.session_state["_bbl_meta"] = bbl_meta
            st.session_state["_edited_base"] = raw_main.copy() if raw_main is not None else None
            st.session_state["_bbl_overrides"] = {}
            st.session_state["_reconciliation_log"] = []
            st.session_state["_manual_narratives"] = {}
            st.session_state["_generated_docx_state"] = None
            st.session_state["_data_version"] = st.session_state.get("_data_version", 0) + 1
            if raw_main is not None:
                if include_extra_fkrtl:
                    st.session_state["_selected_fkrtl"] = raw_main["Nama FKRTL"].tolist()
                else:
                    st.session_state["_selected_fkrtl"] = raw_main.loc[
                        ~raw_main["Is FKRTL Tambahan"], "Nama FKRTL"
                    ].tolist()
        except Exception as e:
            st.error(f"Gagal memproses file: {e}")

has_main = st.session_state.get("_raw_main") is not None
has_bbl = st.session_state.get("_bbl_df") is not None

if has_main or has_bbl:
    try:
        if st.session_state.get("_loaded_sig") != current_sig:
            st.warning(
                "File upload, bulan/tahun laporan, atau opsi koreksi tanggal BBL berubah setelah proses terakhir. "
                "Klik tombol **Proses Data** di atas untuk memproses ulang data terbaru."
            )

        bbl_df = st.session_state.get("_bbl_df")
        bbl_meta = st.session_state.get("_bbl_meta")

        if bbl_meta is not None:
            if bbl_meta.get("recovered_csv_rows", 0) > 0:
                st.info(
                    f"Pemulihan baris CSV bergeser: **{bbl_meta['recovered_csv_rows']:,}** baris lanjutan yang kolomnya bergeser ke kiri "
                    f"berhasil dikembalikan ke posisi kolom `User Entry` dan tanggal aslinya "
                    f"({bbl_meta.get('dropped_shell_rows', 0):,} baris cangkang terpotong/kosong digabungkan)."
                )
            if bbl_meta["missing_entry_count"] > 0:
                broken_note = ""
                if (
                    bbl_meta.get("broken_csv_truncated_count", 0) > 0
                    or bbl_meta.get("broken_csv_continuation_count", 0) > 0
                ):
                    broken_note = (
                        f" (termasuk **{bbl_meta['broken_csv_truncated_count']}** baris terpotong dan "
                        f"**{bbl_meta['broken_csv_continuation_count']}** baris lanjutan tergeser akibat baris baru/newline CSV di kolom teks)"
                    )
                st.warning(
                    f"PERINGATAN DATA BBL: Ditemukan **{bbl_meta['missing_entry_count']:,}** baris dari "
                    f"**{bbl_meta['total_rows']:,}** baris yang **tidak memiliki Tanggal Entry (kosong)** pada file sumber BBL{broken_note}. "
                    f"Baris tersebut diklasifikasikan ke kategori **Tidak Diketahui** (tidak diisi/dikarang) dan tetap dihitung dalam Total Data sebagai denominator."
                )

            if bbl_meta["pattern_validated"]:
                status_swap = "DITERAPKAN" if bbl_meta["applied_swap"] else "TIDAK DITERAPKAN (toggle nonaktif)"
                extra_cols_fixed = []
                if bbl_meta.get("applied_app_swap"):
                    extra_cols_fixed.append(f"`Tanggal Approval` ({bbl_meta.get('app_dt_count', 0)} sel)")
                if bbl_meta.get("applied_lahir_swap"):
                    extra_cols_fixed.append(f"`Tanggal Lahir Bayi` ({bbl_meta.get('lahir_dt_count', 0)} sel)")
                extra_txt = (
                    " Turut dinormalisasi: " + " dan ".join(extra_cols_fixed) + "."
                    if extra_cols_fixed
                    else ""
                )
                wk_txt = (
                    f" Kecocokan `Weekday of Tanggal Entry` meningkat dari {bbl_meta['weekday_before']:,} menjadi {bbl_meta['weekday_after']:,} dari {bbl_meta['weekday_total']:,} baris."
                    if bbl_meta.get("weekday_total", 0) > 0
                    else ""
                )
                st.info(
                    f"Validasi pola tanggal BBL ({status_swap}): Pada sel `datetime` Excel non-identik (`{bbl_meta.get('dt_swappable_count', bbl_meta['swap_candidate_count']):,}` sel), "
                    f"**{bbl_meta['swap_candidate_count']:,}** sel ({bbl_meta.get('swap_dt_ratio', 0.0)*100:.1f}%, atau {bbl_meta['swap_ratio']*100:.1f}% dari seluruh {bbl_meta['non_null_entry_count']:,} baris bertanggal) "
                    f"memiliki pola `day == {int(month)}` dengan {bbl_meta['distinct_swapped_days']} nilai bulan berbeda (1–12).{extra_txt}{wk_txt} "
                    f"Selisih negatif sebelum lahir turun dari {bbl_meta['neg_before']:,} menjadi {bbl_meta['neg_after']:,} baris."
                )
            elif bbl_meta["non_null_entry_count"] > 0:
                st.info(
                    f"Tanggal Entry BBL non-kosong ({bbl_meta['non_null_entry_count']:,} baris) dibaca apa adanya karena tidak ditemukan bukti pola MM/DD↔DD/MM tertukar."
                )

            if bbl_df is not None and len(bbl_df) > 0:
                st.download_button(
                    "Download Excel BBL Bersih (.xlsx)",
                    data=build_clean_bbl_excel(bbl_df, sheet_name=f"BBL_{int(year)}_{int(month):02d}"),
                    file_name=f"BBL_Bersih_{int(year)}_{int(month):02d}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )

        if not has_main and has_bbl:
            st.success(
                f"Mode BBL Saja: Data BBL terbaca {bbl_meta['total_rows']:,} baris (sheet `{bbl_meta['sheet_name']}`). "
                f"Upload Excel Capaian Feedback lalu klik **Proses Data** untuk menggabungkan ke 12 tabel dan membuat surat Word."
            )
            st.subheader("Rekapitulasi Data BBL")
            sort_choice = st.selectbox(
                "Tampilan & Urutan Faskes",
                options=[
                    ("fkrtl_33", "Sesuai Urutan 33 FKRTL (Gambar No 3)"),
                    ("fkrtl_33_plus_other", "33 FKRTL + Faskes Lainnya (Puskesmas/Lainnya di bawah)"),
                    ("by_total_desc", "Semua Faskes Entry (Urut Total Data Terbanyak)"),
                ],
                format_func=lambda opt: opt[1],
                key="bbl_only_sort_mode",
            )
            bbl_only_df = build_bbl_only_summary(bbl_df, sort_mode=sort_choice[0])
            st.dataframe(bbl_only_df, width="stretch", hide_index=True)
            st.caption(
                "Catatan: `Cek Jumlah Rincian` = penjumlahan `Tepat Hari Lahir` s.d. `Terlambat >28 Hari` + `Error/Tgl Kosong`, yang selalu sama dengan `Total Data`."
            )
            unk_rows = bbl_df[bbl_df["Tanggal Entry"].isna()]
            if len(unk_rows):
                with st.expander(f"Inspeksi {len(unk_rows):,} baris BBL dengan Tanggal Entry kosong"):
                    faskes_opts = sorted(unk_rows["User Entry Norm"].unique().tolist())
                    sel_u = st.selectbox("Pilih Kode User Entry", options=faskes_opts, key="bbl_only_unk_sel")
                    sub_u = unk_rows[unk_rows["User Entry Norm"] == sel_u]
                    cols_u = [c for c in ["User Entry", "Nama Rs Entry", "Notiket", "Nama", "Tanggal Lahir Bayi", "Tanggal Entry", "Status Deskripsi"] if c in sub_u.columns]
                    st.dataframe(_fmt_missing_preview(sub_u, cols_u), width="stretch", hide_index=True)
        else:
            raw_main = st.session_state["_raw_main"]
            main_sheet = st.session_state["_main_sheet"]

            if not has_bbl:
                st.info(
                    "Mode Capaian Feedback Saja: File Excel BBL belum diupload. Indikator 1–6 dan 8–12 tetap dihitung; "
                    "Tabel 7 BBL bernilai 0 (kecuali `Non Persalinan` atau koreksi manual) sampai file BBL diproses."
                )

            # Kontrol opsional daftar FKRTL (sinkron dengan toggle include_extra_fkrtl)
            with st.sidebar:
                all_names = raw_main["Nama FKRTL"].tolist()
                if "_selected_fkrtl" not in st.session_state:
                    _sync_fkrtl_with_toggle()
                selected_fkrtl = st.multiselect(
                    "Daftar FKRTL yang disertakan",
                    options=all_names,
                    key="_selected_fkrtl",
                )

            # Terapkan filter penyertaan FKRTL tanpa menimpa base edit
            base_for_edit = st.session_state["_edited_base"].copy()
            base_for_edit = base_for_edit[base_for_edit["Nama FKRTL"].isin(selected_fkrtl)].copy()
            base_for_edit = base_for_edit.reset_index(drop=True)

            # Pesan status & peringatan data sumber
            bbl_status_txt = (
                f"Data BBL: {bbl_meta['total_rows']} baris (sheet `{bbl_meta['sheet_name']}`)"
                if bbl_meta is not None
                else "Data BBL: belum diupload"
            )
            st.success(f"Data terbaca: {len(base_for_edit)} FKRTL (sheet `{main_sheet}`) • {bbl_status_txt}")

            extra_rows = base_for_edit[base_for_edit["Is FKRTL Tambahan"]]
            if len(extra_rows):
                st.warning(
                    "FKRTL tambahan yang belum ada pada contoh Word Oktober 2026 disertakan (default ON): "
                    + ", ".join(extra_rows["Nama FKRTL"].tolist())
                    + ". Data kosong pada FKRTL ini ditampilkan sebagai N/A (tidak dianggap 0%)."
                )

            # Proses Tab Koreksi / Data Editor terlebih dahulu secara state-driven
            # agar Preview & Narasi selalu sinkron dan TIDAK tertimpa session_state lama.
            bbl_overrides = st.session_state.get("_bbl_overrides", {})
            data = compute_indicators(
                base_for_edit, bbl_df, int(year), int(month), include_extra=True, bbl_overrides=bbl_overrides
            )
            dim = days_in_month(int(year), int(month))
            tt_over = data[data["Update TT"].map(lambda v: pd.notna(parse_num(v)) and parse_num(v) > dim)]
            if len(tt_over):
                st.warning(
                    f"Validasi Update Tempat Tidur (Tabel 4): Jumlah hari bulan {month_label(month)} {int(year)} adalah **{dim} hari**, "
                    f"namun ditemukan {len(tt_over)} FKRTL dengan nilai > {dim} hari: "
                    + ", ".join(f"{r['Nama FKRTL']} ({r['Update TT']})" for _, r in tt_over.iterrows())
                    + "."
                )

            auto_narratives = make_narratives(
                data,
                month_label(month),
                int(year),
                bbl_meta,
                include_bbl_unknown_col_word=bool(include_bbl_unknown_word),
            )

            # Sinkronisasi narasi: pakai hasil otomatis terbaru kecuali user mengedit teks narasi secara manual setelah perubahan data terakhir
            manual_narrs = st.session_state.get("_manual_narratives", {})
            narratives = {
                i: manual_narrs.get(i, auto_narratives[i])
                for i in range(1, 13)
            }

            st.subheader("Ringkasan Validasi")
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Jumlah FKRTL", len(data))
            m2.metric("Total Data BBL", bbl_meta["total_rows"] if bbl_meta else 0)
            m3.metric("BBL Tanpa Tanggal Entry", bbl_meta["missing_entry_count"] if bbl_meta else 0)
            m4.metric(
                "FKRTL Belum Capai Target SIPP",
                int((data["Capaian SIPP"].notna() & (data["Capaian SIPP"] < 100)).sum()),
            )

            tab_prev, tab_edit, tab_rekon, tab_nar = st.tabs([
                "Preview 12 Tabel (Format Word)",
                "Koreksi Data",
                "Rekonsiliasi Data",
                "Preview & Edit Narasi",
            ])

            with tab_edit:
                st.info(
                    "Edit nilai indikator pada tabel di bawah. Perubahan akan langsung menghitung ulang seluruh capaian, "
                    "rekapitulasi Tabel 1–12, dan narasi otomatis (kecuali narasi yang sudah Anda ubah manual)."
                )
                editable_cols = [
                    "No", "Nama FKRTL", "Kode PPK", "SIPP", "SEP RJTL",
                    "KESSAN", "Target KESSAN", "Rating KESSAN", "Google Review",
                    "Update TT", "Jadwal Operasi", "Media Informasi",
                    "BBL Status Excel", "Denda Ranap", "PIN",
                    "Mesin Antrean/APM", "Respon PIPP", "Pemahaman",
                ]
                edited_subset = st.data_editor(
                    base_for_edit[editable_cols],
                    width="stretch",
                    num_rows="fixed",
                    disabled=["No", "Nama FKRTL", "Kode PPK"],
                    key=f"editor_{st.session_state.get('_data_version', 0)}",
                )

                # Deteksi perubahan dengan normalisasi agar None vs '' atau int vs float tidak memicu rerun berulang
                editable_num_cols = [
                    "SIPP", "SEP RJTL", "KESSAN", "Target KESSAN",
                    "Rating KESSAN", "Google Review", "Media Informasi",
                    "PIN", "Mesin Antrean/APM", "Respon PIPP", "Pemahaman",
                ]
                editable_txt_cols = ["Update TT", "Jadwal Operasi", "BBL Status Excel", "Denda Ranap"]
                if not _dataframes_equivalent(
                    edited_subset,
                    base_for_edit[editable_cols],
                    editable_num_cols,
                    editable_txt_cols,
                ):
                    updated_full = st.session_state["_edited_base"].copy()
                    for _, erow in edited_subset.iterrows():
                        mask = updated_full["Kode PPK"] == erow["Kode PPK"]
                        for col in editable_num_cols:
                            updated_full.loc[mask, col] = parse_num(erow[col])
                        for col in editable_txt_cols:
                            updated_full.loc[mask, col] = parse_raw_cell(erow[col])
                    st.session_state["_edited_base"] = updated_full
                    st.session_state["_manual_narratives"] = {}
                    st.session_state["_generated_docx_state"] = None
                    st.rerun()

            with tab_rekon:
                st.subheader("Rekonsiliasi Perbedaan Realisasi SIPP (Excel Sumber vs Word Oktober 2026)")
                st.caption(
                    "Daftar 7 FKRTL dengan perbedaan nilai realisasi SIPP antara Excel Capaian (update 30/10/2026) dan dokumen Word Oktober 2026. "
                    "Aplikasi tidak mengubah angka sumber secara otomatis."
                )
                rekon_rows = []
                for item in AUDIT_SIPP_WORD_DIFFS:
                    match_row = data[data["Kode PPK"] == item["Kode PPK"]]
                    excel_val = match_row["SIPP"].iloc[0] if len(match_row) else np.nan
                    excel_cap = match_row["Capaian SIPP"].iloc[0] if len(match_row) else np.nan
                    raw_row = raw_main[raw_main["Kode PPK"] == item["Kode PPK"]]
                    asli_val = raw_row["SIPP"].iloc[0] if len(raw_row) else np.nan
                    rekon_rows.append({
                        "Kode PPK": item["Kode PPK"],
                        "Nama FKRTL": item["Nama FKRTL"],
                        "Nilai Asli Excel": fmt_int_id(asli_val),
                        "Nilai Aktif Saat Ini": fmt_int_id(excel_val),
                        "Capaian Aktif": fmt_pct_id(excel_cap, 0),
                        "Realisasi Word Okt 2026": fmt_int_id(item["Realisasi Word"]),
                        "Capaian Word Okt 2026": item["Capaian Word"],
                        "Selisih (Aktif - Word)": fmt_int_id(excel_val - item["Realisasi Word"]) if pd.notna(excel_val) else "N/A",
                    })
                st.dataframe(pd.DataFrame(rekon_rows), width="stretch", hide_index=True)

                st.markdown("**Fasilitas Koreksi Manual Indikator 1–6 & 8–12 (dengan Pencatatan Nilai Asli & Koreksi)**")
                rc1, rc2, rc3, rc4 = st.columns([2, 2, 1, 3])
                with rc1:
                    sel_kode = st.selectbox(
                        "Pilih FKRTL",
                        options=base_for_edit["Kode PPK"].tolist(),
                        format_func=lambda k: f"{k} — {base_for_edit.loc[base_for_edit['Kode PPK']==k, 'Nama FKRTL'].iloc[0]}",
                    )
                with rc2:
                    sel_field = st.selectbox(
                        "Indikator / Kolom",
                        options=[
                            "SIPP", "SEP RJTL", "KESSAN", "Target KESSAN",
                            "Rating KESSAN", "Google Review", "Update TT",
                            "Jadwal Operasi", "Media Informasi", "BBL Status Excel",
                            "Denda Ranap", "PIN", "Mesin Antrean/APM", "Respon PIPP", "Pemahaman",
                        ],
                    )
                with rc3:
                    cur_val = st.session_state["_edited_base"].loc[
                        st.session_state["_edited_base"]["Kode PPK"] == sel_kode, sel_field
                    ].iloc[0]
                    new_val_input = st.text_input("Nilai koreksi", value="" if pd.isna(cur_val) else str(cur_val))
                with rc4:
                    note_input = st.text_input("Catatan / alasan koreksi", value="Rekonsiliasi manual")

                if st.button("Terapkan Koreksi Manual"):
                    asli_excel = raw_main.loc[raw_main["Kode PPK"] == sel_kode, sel_field].iloc[0]
                    nama_fkrtl = raw_main.loc[raw_main["Kode PPK"] == sel_kode, "Nama FKRTL"].iloc[0]
                    parsed_new = (
                        parse_num(new_val_input)
                        if sel_field not in ("Update TT", "Jadwal Operasi", "BBL Status Excel", "Denda Ranap")
                        else new_val_input.strip()
                    )
                    st.session_state["_edited_base"].loc[
                        st.session_state["_edited_base"]["Kode PPK"] == sel_kode, sel_field
                    ] = parsed_new
                    st.session_state["_reconciliation_log"].append({
                        "Waktu": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        "Kode PPK": sel_kode,
                        "Nama FKRTL": nama_fkrtl,
                        "Indikator": sel_field,
                        "Nilai Asli (Excel)": "" if pd.isna(asli_excel) else str(asli_excel),
                        "Nilai Koreksi (Manual)": new_val_input.strip(),
                        "Catatan": note_input.strip(),
                    })
                    st.session_state["_manual_narratives"] = {}
                    st.session_state["_generated_docx_state"] = None
                    st.session_state["_data_version"] = st.session_state.get("_data_version", 0) + 1
                    st.rerun()

                st.divider()
                st.markdown("**Fasilitas Koreksi Manual Rincian BBL (Tabel 7)**")
                st.caption(
                    "Gunakan fasilitas ini hanya jika Anda memiliki data rincian lengkap (misal saat file BBL.xlsx kehilangan Tanggal Entry tanggal 13–31). "
                    "Nilai asli BBL.xlsx dan nilai koreksi akan dicatat ke Log Koreksi Manual."
                )
                persalinan_opts = data[~data["BBL Non Persalinan"]]["Kode PPK"].tolist()
                if len(persalinan_opts):
                    bc1, bc2 = st.columns([2, 3])
                    with bc1:
                        sel_bbl_kode = st.selectbox(
                            "Pilih FKRTL (Tabel 7)",
                            options=persalinan_opts,
                            format_func=lambda k: f"{k} — {data.loc[data['Kode PPK']==k, 'Nama FKRTL'].iloc[0]}",
                            key="sel_bbl_override_kode",
                        )
                    cur_bbl_row = data[data["Kode PPK"] == sel_bbl_kode].iloc[0]
                    with bc2:
                        bbl_note = st.text_input("Catatan koreksi BBL", value="Koreksi manual rincian BBL lengkap", key="bbl_ov_note")
                    b1, b2, b3, b4, b5, b6, b7 = st.columns(7)
                    ov_tepat = b1.number_input("Tepat", min_value=0, value=int(cur_bbl_row["BBL Tepat"]), key=f"ov_t0_{sel_bbl_kode}")
                    ov_t3 = b2.number_input("≤3 Hari", min_value=0, value=int(cur_bbl_row["BBL ≤3 Hari"]), key=f"ov_t3_{sel_bbl_kode}")
                    ov_t7 = b3.number_input(">3–7 Hari", min_value=0, value=int(cur_bbl_row["BBL >3–7 Hari"]), key=f"ov_t7_{sel_bbl_kode}")
                    ov_t28 = b4.number_input(">7–28 Hari", min_value=0, value=int(cur_bbl_row["BBL >7–28 Hari"]), key=f"ov_t28_{sel_bbl_kode}")
                    ov_tmore = b5.number_input(">28 Hari", min_value=0, value=int(cur_bbl_row["BBL >28 Hari"]), key=f"ov_tm_{sel_bbl_kode}")
                    ov_err = b6.number_input("Error (<Lahir)", min_value=0, value=int(cur_bbl_row["BBL Error Sebelum"]), key=f"ov_err_{sel_bbl_kode}")
                    ov_unk = b7.number_input("Tgl Kosong", min_value=0, value=int(cur_bbl_row["BBL Tidak Diketahui"]), key=f"ov_unk_{sel_bbl_kode}")

                    if st.button("Terapkan Koreksi BBL Tabel 7"):
                        asli_str = (
                            f"Total={int(cur_bbl_row['BBL Total'])}, Tepat={int(cur_bbl_row['BBL Tepat'])}, "
                            f"≤3={int(cur_bbl_row['BBL ≤3 Hari'])}, >3-7={int(cur_bbl_row['BBL >3–7 Hari'])}, "
                            f">7-28={int(cur_bbl_row['BBL >7–28 Hari'])}, >28={int(cur_bbl_row['BBL >28 Hari'])}, "
                            f"Error/Tgl Kosong={int(cur_bbl_row['BBL Error'])}"
                        )
                        new_tot = int(ov_tepat + ov_t3 + ov_t7 + ov_t28 + ov_tmore + ov_err + ov_unk)
                        kor_str = (
                            f"Total={new_tot}, Tepat={int(ov_tepat)}, ≤3={int(ov_t3)}, >3-7={int(ov_t7)}, "
                            f">7-28={int(ov_t28)}, >28={int(ov_tmore)}, Err={int(ov_err)}, Unk={int(ov_unk)}"
                        )
                        st.session_state["_bbl_overrides"][sel_bbl_kode] = {
                            "tepat": int(ov_tepat),
                            "terl3": int(ov_t3),
                            "terl7": int(ov_t7),
                            "terl28": int(ov_t28),
                            "terllebih": int(ov_tmore),
                            "err": int(ov_err),
                            "unk": int(ov_unk),
                        }
                        st.session_state["_reconciliation_log"].append({
                            "Waktu": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                            "Kode PPK": sel_bbl_kode,
                            "Nama FKRTL": cur_bbl_row["Nama FKRTL"],
                            "Indikator": "Tabel 7 BBL",
                            "Nilai Asli (Excel)": asli_str,
                            "Nilai Koreksi (Manual)": kor_str,
                            "Catatan": bbl_note.strip(),
                        })
                        st.session_state["_manual_narratives"] = {}
                        st.session_state["_generated_docx_state"] = None
                        st.rerun()

                if st.session_state.get("_reconciliation_log"):
                    st.markdown("**Log Koreksi Manual**")
                    st.dataframe(
                        pd.DataFrame(st.session_state["_reconciliation_log"]),
                        width="stretch",
                        hide_index=True,
                    )

            with tab_prev:
                built_tables = build_table_rows_dict(data)
                for t_idx in range(1, 13):
                    tbl_info = built_tables[t_idx]
                    with st.expander(f"Tabel {tbl_info['title']}", expanded=(t_idx in (1, 4, 7))):
                        if t_idx == 4:
                            st.caption(
                                f"Pembagi Capaian Tempat Tidur bulan **{month_label(month)} {int(year)}** adalah **{dim} hari** "
                                f"(contoh: Oktober = 31 hari, November = 30 hari, Februari = 28/29 hari)."
                            )
                        if t_idx == 7:
                            st.dataframe(pd.DataFrame(tbl_info["rows"], columns=tbl_info["headers"]), width="stretch", hide_index=True)
                            st.info(
                                "Penjelasan kolom `Error/Tgl Kosong`: kolom ini menggabungkan data dengan tanggal lahir/entry/approval belum lengkap (tgl kosong) "
                                "dan data tanggal entry sebelum tanggal lahir. **Total Data = Tepat + ≤3 Hari + >3–7 Hari + >7–28 Hari + >28 Hari + Error/Tgl Kosong**."
                            )
                            unk_fkrtl = data[(~data["BBL Non Persalinan"]) & (data["BBL Tidak Diketahui"] > 0)]
                            if len(unk_fkrtl) and bbl_df is not None:
                                with st.expander("Inspeksi baris BBL dengan Tanggal Entry kosong pada sumber BBL.xlsx"):
                                    sel_unk_code = st.selectbox(
                                        "Pilih FKRTL untuk melihat baris Tanggal Entry kosong",
                                        options=unk_fkrtl["Kode PPK"].tolist(),
                                        format_func=lambda k: (
                                            f"{unk_fkrtl.loc[unk_fkrtl['Kode PPK']==k, 'Nama FKRTL'].iloc[0]} "
                                            f"({int(unk_fkrtl.loc[unk_fkrtl['Kode PPK']==k, 'BBL Tidak Diketahui'].iloc[0])} dari "
                                            f"{int(unk_fkrtl.loc[unk_fkrtl['Kode PPK']==k, 'BBL Total'].iloc[0])} baris kosong)"
                                        ),
                                        key="inspect_bbl_unknown_fkrtl",
                                    )
                                    miss_rows = bbl_df[
                                        (bbl_df["User Entry Norm"] == sel_unk_code)
                                        & (bbl_df["Tanggal Entry"].isna())
                                    ]
                                    show_cols = [c for c in ["Notiket", "Nama", "Tanggal Lahir Bayi", "Tanggal Entry", "Status Deskripsi"] if c in miss_rows.columns]
                                    st.dataframe(
                                        _fmt_missing_preview(miss_rows, show_cols),
                                        width="stretch",
                                        hide_index=True,
                                    )
                            st.caption(
                                "Rumus Skor Tabel 7: Total Skor = 10×Tepat + 7×(≤3 Hari) + 4×(>3–7 Hari) + 1×(>7–28 Hari) + 0×(>28 Hari) + 0×(Error/Tgl Kosong). "
                                "Denominator % Tepat, % Risiko (>7 hari + error), dan Rata-rata Skor adalah Total Data."
                            )
                        else:
                            df_disp = pd.DataFrame(tbl_info["rows"], columns=tbl_info["headers"])
                            st.dataframe(df_disp, width="stretch", hide_index=True)
                        st.markdown(f"**Narasi Evaluasi Tabel {t_idx}:** {narratives[t_idx]}")

            with tab_nar:
                if st.button("Reset seluruh narasi ke otomatis"):
                    st.session_state["_manual_narratives"] = {}
                    st.rerun()

                for i in range(1, 13):
                    with st.expander(f"Tabel {i} — Narasi evaluasi"):
                        val_text = st.text_area(
                            f"Koreksi narasi tabel {i}",
                            value=narratives[i],
                            key=f"nar_editor_{i}_{st.session_state.get('_data_version', 0)}",
                            height=130,
                        )
                        if val_text != auto_narratives[i]:
                            st.session_state["_manual_narratives"][i] = val_text
                            narratives[i] = val_text
                        elif i in st.session_state["_manual_narratives"]:
                            del st.session_state["_manual_narratives"][i]
                            narratives[i] = auto_narratives[i]

            st.divider()
            docx_sig = (
                tuple(data["Kode PPK"].tolist()),
                int(pd.util.hash_pandas_object(data.astype(str), index=False).sum()),
                tuple((i, narratives[i]) for i in range(1, 13)),
                month_label(month),
                int(year),
                nomor,
                tanggal,
                signer,
                bool(include_bbl_unknown_word),
            )

            if len(data) == 0:
                st.warning("Tidak ada FKRTL yang dipilih. Pilih minimal satu FKRTL di sidebar untuk membuat surat.")
            else:
                if st.button("Generate dokumen Word", type="primary", width="stretch"):
                    output = generate_docx(
                        data,
                        narratives,
                        month_label(month),
                        int(year),
                        nomor,
                        tanggal,
                        signer,
                        include_bbl_unknown_col_word=bool(include_bbl_unknown_word),
                    )
                    st.session_state["_generated_docx_state"] = {
                        "sig": docx_sig,
                        "bytes": output.getvalue(),
                        "file_name": f"Surat_Umpan_Balik_PIPP_RS_{month_label(month)}_{year}.docx",
                    }

                gen_state = st.session_state.get("_generated_docx_state")
                if gen_state is not None:
                    if gen_state["sig"] != docx_sig:
                        st.info("Data, narasi, atau metadata surat berubah setelah Generate terakhir. Klik **Generate dokumen Word** untuk memperbarui file unduhan.")
                    else:
                        st.download_button(
                            "⬇️ Download Surat Umpan Balik (.docx)",
                            data=gen_state["bytes"],
                            file_name=gen_state["file_name"],
                            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                            width="stretch",
                            key="download_word_btn",
                        )
    except Exception as e:
        st.error(f"Gagal memproses file: {e}")
else:
    st.info(
        "Upload minimal satu file Excel (Capaian Feedback atau BBL) lalu klik **Proses Data** untuk memulai. "
        "Untuk menghasilkan surat Word lengkap 12 tabel, upload kedua file Excel."
    )
    st.markdown("**Alur kerja:** Upload Excel (salah satu atau keduanya) → klik Proses Data → validasi & rekonsiliasi data → preview 12 tabel dan koreksi → generate Word.")
