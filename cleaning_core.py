"""
Logika cleaning KK MOVEMENT UTANG KLAIM (versi pasangan saldo: rekening + nilai absolut).
Dipisah dari tampilan agar bisa dipakai Streamlit maupun dijalankan dari terminal/Jupyter.
Semua print() diganti pencatatan ke list `log`; semua assert diganti CleaningError.
"""
import re
import warnings
from copy import copy
from io import BytesIO

import numpy as np
import openpyxl
import pandas as pd
from openpyxl.utils import get_column_letter

warnings.filterwarnings("ignore", message="Data Validation extension")

TARGET_SHEET_OUT = "sheet proses cleaning"


class CleaningError(Exception):
    """Error proses. `detail` (opsional) berisi DataFrame pendukung, mis. tabel cek acuan."""

    def __init__(self, msg, detail=None):
        super().__init__(msg)
        self.detail = detail


# ---------------------------------------------------------------- util
def norm(x):
    if x is None or (isinstance(x, float) and pd.isna(x)):
        return ""
    return re.sub(r"\s+", " ", str(x).strip()).upper()


def norm_rek(x):
    if x is None or (isinstance(x, float) and pd.isna(x)):
        return ""
    if isinstance(x, float) and x.is_integer():
        x = int(x)
    return re.sub(r"\s+", "", str(x)).upper()


def has_value(x):
    if x is None or (isinstance(x, float) and pd.isna(x)):
        return False
    return str(x).strip() not in ("", "None", "nan", "0", "0.0")


def to_num(series):
    return pd.to_numeric(series, errors="coerce").fillna(0.0)


def find_anchor(ws, max_rows=25):
    for r in range(1, min(ws.max_row, max_rows) + 1):
        for c in range(1, ws.max_column + 1):
            if norm(ws.cell(r, c).value) == "KANWIL":
                return r, c
    return None


def L(c):
    return get_column_letter(c + 1)


def need_true(cond, msg):
    if not cond:
        raise CleaningError(msg)


# ---------------------------------------------------------- baca acuan
def baca_acuan(acuan_bytes, cabang):
    wb_ac = openpyxl.load_workbook(BytesIO(acuan_bytes), data_only=True)
    cand = [n for n in wb_ac.sheetnames if "BEBAN KLAIM" in norm(n)]
    need_true(cand, f"Sheet acuan 'Beban Klaim' tidak ditemukan. Sheet yang ada: {wb_ac.sheetnames}")
    ws = wb_ac[cand[0]]
    hdr = unit_col = None
    for r in range(1, 16):
        for c in range(1, ws.max_column + 1):
            if norm(ws.cell(r, c).value) == "UNIT KERJA":
                hdr, unit_col = r, c
                break
        if hdr:
            break
    need_true(hdr, "Header 'Unit Kerja' tidak ketemu di sheet acuan.")

    def acol(pred):
        for c in range(1, ws.max_column + 1):
            for r in range(hdr, hdr + 3):
                if pred(norm(ws.cell(r, c).value)):
                    return c
        return None

    cols = {
        "AUDITED": acol(lambda t: t.startswith("SALDO AUDITED")),
        "OR": acol(lambda t: t.startswith("NILAI OR")),
        "REAS": acol(lambda t: t.startswith("CO REAS")),
        "SETUJU": acol(lambda t: t.startswith("NILAI PERSETUJUAN")),
        "SALDO": acol(lambda t: t.startswith("SALDO UTANG KLAIM")),
    }
    hilang = [k for k, v in cols.items() if v is None]
    need_true(not hilang, f"Kolom acuan tidak ketemu di header: {hilang}")
    row = next(
        (r for r in range(hdr + 1, ws.max_row + 1) if norm(ws.cell(r, unit_col).value) == norm(cabang)),
        None,
    )
    if row is None:
        unit = sorted({norm(ws.cell(r, unit_col).value) for r in range(hdr + 1, ws.max_row + 1)} - {""})
        raise CleaningError(f"Cabang '{cabang}' tidak ada di acuan. Unit yang ada: {unit}")
    nilai = {k: float(pd.to_numeric(ws.cell(row, c).value, errors="coerce") or 0) for k, c in cols.items()}
    return cand[0], row, cols, nilai



# ------------------------------------------------- helper header (versi ringan, tanpa merge)
def _anchor_rows(rows):
    for i, row in enumerate(rows[:25]):
        for v in row:
            if norm(v) == "KANWIL":
                return i
    return None


def _hdr_rows(rows, a):
    hdr = [a]
    for i in range(a + 1, min(a + 4, len(rows))):
        if {norm(v) for v in rows[i]} & {"KANWIL", "TERJAMIN", "DATE", "MONTH"}:
            hdr.append(i)
        else:
            break
    return hdr


def _open_ro(movement_bytes):
    return openpyxl.load_workbook(BytesIO(movement_bytes), read_only=True, data_only=True)


def _ws_rows(wb, name, n=None):
    ws = wb[name]
    ws.reset_dimensions()  # beberapa file punya dimensi salah di mode read_only
    return list(ws.iter_rows(min_row=1, max_row=n, values_only=True))


def daftar_sheet(movement_bytes, preferred="KK MOVEMENT UTANG KLAIM 26"):
    """Daftar sheet + apakah punya header KANWIL. default = sheet 'preferred' kalau valid, kalau tidak sheet berheader pertama."""
    wb = _open_ro(movement_bytes)
    info = [{"name": n, "has_header": _anchor_rows(_ws_rows(wb, n, 40)) is not None} for n in wb.sheetnames]
    names = [i["name"] for i in info]
    ok = [i["name"] for i in info if i["has_header"]]
    default = preferred if preferred in ok else (ok[0] if ok else names[0])
    return info, default


def scan_header(movement_bytes, source_sheet="KK MOVEMENT UTANG KLAIM 26", n_sample=3, auto_sheet=True):
    """Baca cepat header + beberapa baris data pertama untuk dropdown kolom di UI."""
    wb = _open_ro(movement_bytes)
    rows = _ws_rows(wb, source_sheet, 60) if source_sheet in wb.sheetnames else []
    a = _anchor_rows(rows) if rows else None
    if a is None:
        need_true(auto_sheet, f"Sheet '{source_sheet}' tidak ada atau tidak punya header 'KANWIL'.")
        for n in wb.sheetnames:
            rows = _ws_rows(wb, n, 60)
            a = _anchor_rows(rows)
            if a is not None:
                source_sheet = n
                break
    need_true(a is not None, "Header 'KANWIL' tidak ditemukan di sheet mana pun.")

    hdr = _hdr_rows(rows, a)
    header_end = hdr[-1]
    n_cols = max(len(r) for r in rows[: header_end + 1 + n_sample])

    def cell(i, c):
        return norm(rows[i][c]) if c < len(rows[i]) else ""

    columns, defaults, defaults2 = [], {}, {}
    for c in range(n_cols):
        texts = [(i, cell(i, c)) for i in hdr if cell(i, c)]
        if not texts:
            continue
        sub = next((t for _, t in texts if t in ("DATE", "MONTH", "YEAR")), None)
        if sub:  # judul blok yang di-merge ada di sel paling kiri blok
            sub_row = next(i for i, t in texts if t == sub)
            block = ""
            for cc in range(c, -1, -1):
                found = [cell(i, cc) for i in hdr if i < sub_row and cell(i, cc)]
                if found:
                    block = found[0]
                    break
            label = f"{block} › {sub}" if block else sub
            if "PERSETUJUAN" in block and sub not in defaults:
                defaults[sub] = c
            if "PENGAJUAN" in block and sub not in defaults2:
                defaults2[sub] = c
        else:
            label = " ".join(t for _, t in texts)
        sample = [rows[i][c] if c < len(rows[i]) else None
                  for i in range(header_end + 1, min(header_end + 1 + n_sample, len(rows)))]
        columns.append({"idx": c, "letter": L(c), "label": f"{L(c)} — {label}", "sample": sample})
    return {"source_sheet": source_sheet, "columns": columns,
            "defaults": defaults if len(defaults) == 3 else {},
            "defaults2": defaults2 if len(defaults2) == 3 else {}}


def cari_kolom(H, n_cols):
    """Cari nomor kolom (0-based) dari teks header H = {kolom: [teks, ...]}."""
    def find_col(pred):
        for c in range(n_cols):
            if any(pred(t) for t in H.get(c, [])):
                return c
        return None

    def need(label, pred):
        c = find_col(pred)
        if c is None:
            seen = sorted({t for ts in H.values() for t in ts if len(t) > 2})[:40]
            raise CleaningError(f"Kolom '{label}' tidak ketemu di header. Header terbaca: {seen}")
        return c

    K = {
        "OR": need("Nilai OR/Nilai Beban Klaim Bulan Berjalan", lambda t: t.startswith("NILAI OR")),
        "REAS": need("Nilai Penjaminan Ulang (Coguar/Reas)", lambda t: t.startswith("NILAI PENJAMINAN ULANG")),
        "SETUJU": need("Persetujuan Klaim Bulan Berjalan", lambda t: "PERSETUJUAN KLAIM BULAN BERJALAN" in t),
        "SALDO": need("Saldo Utang Klaim Bulan Berjalan", lambda t: "SALDO UTANG KLAIM BULAN BERJALAN" in t),
        "REK": need("No. Rekening", lambda t: t.replace(" ", "") in ("NO.REKENING", "NOREKENING", "NOMORREKENING")),
        "AUDITED": find_col(lambda t: t.startswith("SALDO") and "AUDITED" in t),
        "BAYAR": find_col(lambda t: t.startswith("PEMBAYARAN KLAIM")),
        "KOREKSI": find_col(lambda t: t.startswith("KOREKSI PEMBAYARAN")),
        "NO": find_col(lambda t: t == "NO"),
        "CABANG": find_col(lambda t: t == "CABANG"),
    }
    K["NO"] = 0 if K["NO"] is None else K["NO"]
    return K


def cek_awal(movement_bytes, acuan_bytes, source_sheet):
    """Hitung sum kolom movement vs acuan (tanpa status; status ditentukan lewat status_cek + toleransi)."""
    wb = _open_ro(movement_bytes)
    need_true(source_sheet in wb.sheetnames, f"Sheet '{source_sheet}' tidak ada di file movement.")
    rows = _ws_rows(wb, source_sheet)
    a = _anchor_rows(rows)
    need_true(a is not None, f"Sheet '{source_sheet}' tidak punya header 'KANWIL'.")
    hdr = _hdr_rows(rows, a)
    header_end = hdr[-1]
    n_cols = max(len(r) for r in rows[: header_end + 1])
    H = {c: [t for t in (norm(rows[i][c]) if c < len(rows[i]) else "" for i in hdr) if t] for c in range(n_cols)}
    K = cari_kolom(H, n_cols)
    need_true(K["CABANG"] is not None, "Kolom 'CABANG' tidak ketemu di header movement.")

    data = pd.DataFrame(rows[header_end + 1:])
    need_true(not data.empty, "Tidak ada baris data di bawah header.")
    cabs = sorted({norm(x) for x in data[K["CABANG"]] if norm(x)})
    need_true(len(cabs) == 1, f"Harus tepat 1 cabang di data, ditemukan: {cabs}")
    cabang = cabs[0]
    ac_sheet, ac_row, ac_cols, ACUAN = baca_acuan(acuan_bytes, cabang)

    out = []
    for label, key, ckey in [("Saldo Audited", "AUDITED", "AUDITED"), ("Nilai OR", "OR", "OR"),
                             ("Co Reas", "REAS", "REAS"), ("Persetujuan Klaim", "SETUJU", "SETUJU"),
                             ("Saldo Utang Klaim", "SALDO", "SALDO")]:
        col = K[ckey]
        if col is None or col not in data.columns:
            out.append({"Kolom": label, "Movement": np.nan, "Acuan": ACUAN[key], "Selisih": np.nan})
            continue
        sm = float(pd.to_numeric(data[col], errors="coerce").fillna(0).sum())
        out.append({"Kolom": label, "Movement": sm, "Acuan": ACUAN[key], "Selisih": sm - ACUAN[key]})
    return {"cabang": cabang, "ac_sheet": ac_sheet, "ac_row": ac_row, "cek_df": pd.DataFrame(out),
            "n_baris": int(len(data))}


def status_cek(cek_df, toleransi):
    """Tambahkan kolom Status berdasarkan toleransi; kembalikan (df, semua_ok)."""
    d = cek_df.copy()
    stat, ok_all = [], True
    for _, r in d.iterrows():
        if pd.isna(r["Movement"]):
            stat.append("⚪ DILEWATI (kolom tidak ada)")
        elif abs(r["Selisih"]) <= toleransi:
            stat.append("✅ OK")
        else:
            stat.append("❌ TIDAK COCOK")
            ok_all = False
    d["Status"] = stat
    return d, ok_all


# ------------------------------------------------------------ proses
def jalankan_cleaning(movement_bytes, acuan_bytes, movement_name="movement.xlsx",
                      source_sheet="KK MOVEMENT UTANG KLAIM 26", tol=0.005, toleransi_acuan=100,
                      setuju_date=None, auto_sheet=True, banding_date=None):
    # tol = batas "jumlah = 0" untuk pasangan +/- (tetap 0; 0.005 hanya untuk menyerap selisih desimal float)
    log, warns = [], []
    P = log.append

    # ---- 1. sheet sumber & header
    wb_val = openpyxl.load_workbook(BytesIO(movement_bytes), data_only=True)
    if source_sheet not in wb_val.sheetnames or find_anchor(wb_val[source_sheet]) is None:
        need_true(auto_sheet, f"Sheet '{source_sheet}' tidak ada atau tidak punya header 'KANWIL'.")
        kandidat = [n for n in wb_val.sheetnames if find_anchor(wb_val[n])]
        need_true(kandidat, f"Header 'KANWIL' tidak ditemukan. Sheet yang ada: {wb_val.sheetnames}")
        source_sheet = kandidat[0]
        P(f"Sheet sumber dideteksi otomatis: '{source_sheet}'")
    ws_val = wb_val[source_sheet]

    r0, c0 = find_anchor(ws_val)
    header_end = r0
    for rng in ws_val.merged_cells.ranges:
        if rng.min_row <= r0 <= rng.max_row and rng.min_col <= c0 <= rng.max_col:
            header_end = max(header_end, rng.max_row)
    for r in range(header_end + 1, header_end + 4):
        cells = {norm(ws_val.cell(r, c).value) for c in range(1, ws_val.max_column + 1)}
        if cells & {"KANWIL", "TERJAMIN", "DATE", "MONTH"}:
            header_end = r
        else:
            break
    HEADER_ROWS = header_end
    P(f"Header: baris {r0} s/d {HEADER_ROWS} (data mulai baris {HEADER_ROWS + 1})")

    df_raw = pd.DataFrame(list(ws_val.values))
    N_COLS = df_raw.shape[1]

    H = {
        c: [t for t in (norm(ws_val.cell(r, c + 1).value) for r in range(r0, HEADER_ROWS + 1)) if t]
        for c in range(N_COLS)
    }

    DATE_BLOCKS = {
        "SP": "TANGGAL SP",
        "PERSETUJUAN": "TANGGAL PERSETUJUAN KLAIM",
        "PENGAJUAN": "TANGGAL PENGAJUAN KLAIM",
        "PEMBAYARAN": "TANGGAL PEMBAYARAN",
    }
    date_cols = {}
    for rng in ws_val.merged_cells.ranges:
        if not (r0 <= rng.min_row <= HEADER_ROWS) or (rng.max_col - rng.min_col + 1) < 3:
            continue
        judul = norm(ws_val.cell(rng.min_row, rng.min_col).value)
        for key, teks in DATE_BLOCKS.items():
            if judul != teks or key in date_cols:
                continue
            for r in range(rng.max_row + 1, HEADER_ROWS + 1):
                found = {}
                for c in range(rng.min_col, rng.max_col + 1):
                    t = norm(ws_val.cell(r, c).value)
                    if t in ("DATE", "MONTH", "YEAR"):
                        found[t] = c - 1
                if len(found) == 3:
                    date_cols[key] = found
                    break
    if setuju_date:  # dipilih manual di UI -> menggantikan hasil deteksi otomatis
        need_true(set(setuju_date) == {"DATE", "MONTH", "YEAR"}, "setuju_date harus berisi DATE, MONTH, YEAR.")
        need_true(len(set(setuju_date.values())) == 3, "Kolom Date, Month, Year Persetujuan harus 3 kolom berbeda.")
        date_cols["PERSETUJUAN"] = {k: int(v) for k, v in setuju_date.items()}
        P("Kolom tanggal Persetujuan Klaim dipilih manual: "
          + ", ".join(f"{k}={L(v)}" for k, v in date_cols["PERSETUJUAN"].items()))
    for key, teks in DATE_BLOCKS.items():
        if key not in date_cols:
            warns.append(f"Blok '{teks}' (merge + Date/Month/Year) tidak ketemu.")
    need_true("PERSETUJUAN" in date_cols, "Date/Month/Year Persetujuan Klaim wajib ada untuk pengurutan.")
    SETUJU_DATE = date_cols["PERSETUJUAN"]
    need_true(max(SETUJU_DATE.values()) < N_COLS, "Kolom tanggal yang dipilih di luar jangkauan data.")

    # ---- 2. nomor kolom dari header
    K = cari_kolom(H, N_COLS)
    COL_OR, COL_REAS, COL_SETUJU, COL_SALDO, COL_REK = K["OR"], K["REAS"], K["SETUJU"], K["SALDO"], K["REK"]
    COL_AUDITED, COL_BAYAR, COL_KOREKSI = K["AUDITED"], K["BAYAR"], K["KOREKSI"]
    COL_NO, COL_CABANG = K["NO"], K["CABANG"]

    SUM_COLS = [c for c in (COL_AUDITED, COL_OR, COL_REAS, COL_SETUJU, COL_BAYAR, COL_KOREKSI, COL_SALDO) if c is not None]
    EXC = {c for c in (COL_AUDITED, COL_BAYAR, COL_KOREKSI) if c is not None}
    EMPTY_CHECK_COLS = [c for c in range(N_COLS) if c not in EXC]

    P("Kolom tersimpan (dari header):")
    P(f"  Rekening={L(COL_REK)} | OR={L(COL_OR)} | Penjaminan Ulang={L(COL_REAS)} | "
      f"Persetujuan={L(COL_SETUJU)} | Saldo={L(COL_SALDO)}")
    for k, v in date_cols.items():
        P(f"  Tanggal {k}: Date={L(v['DATE'])}, Month={L(v['MONTH'])}, Year={L(v['YEAR'])}")
    P(f"  Dijumlahkan semua: {[L(c) for c in SUM_COLS]}")

    # ---- cek acuan (sebelum proses)
    need_true(COL_CABANG is not None, "Kolom 'CABANG' tidak ketemu di header movement.")
    _cab = sorted({norm(x) for x in df_raw.iloc[HEADER_ROWS:][COL_CABANG] if norm(x)})
    need_true(len(_cab) == 1, f"Harus tepat 1 cabang di data, ditemukan: {_cab}")
    CABANG = _cab[0]

    ac_sheet, ac_row, ac_cols, ACUAN = baca_acuan(acuan_bytes, CABANG)
    P(f"Cek acuan: cabang '{CABANG}' -> sheet '{ac_sheet}', baris {ac_row}")

    _data_raw = df_raw.iloc[HEADER_ROWS:]
    _cek = [
        ("Saldo Audited", COL_AUDITED, "AUDITED"),
        ("Nilai OR", COL_OR, "OR"),
        ("Co Reas", COL_REAS, "REAS"),
        ("Persetujuan Klaim", COL_SETUJU, "SETUJU"),
        ("Saldo Utang Klaim", COL_SALDO, "SALDO"),
    ]
    cek_rows, _gagal = [], []
    for label, col, key in _cek:
        if col is None:
            cek_rows.append({"Kolom": label, "Movement": None, "Acuan": ACUAN[key], "Selisih": None,
                             "Status": "DILEWATI (kolom tidak ada)"})
            continue
        s_mov = pd.to_numeric(_data_raw[col], errors="coerce").fillna(0).sum()
        sel = s_mov - ACUAN[key]
        ok = abs(sel) <= toleransi_acuan
        if not ok:
            _gagal.append(label)
        cek_rows.append({"Kolom": label, "Movement": s_mov, "Acuan": ACUAN[key], "Selisih": sel,
                         "Status": "OK" if ok else "TIDAK COCOK"})
    cek_df = pd.DataFrame(cek_rows)
    if _gagal:
        raise CleaningError(
            f"Sum movement tidak cocok dengan acuan (toleransi {toleransi_acuan}) di: {_gagal}. "
            "Proses dihentikan.", detail=cek_df)
    P(f"Pengecekan awal cocok (selisih <= {toleransi_acuan}), lanjut proses.")

    # ---- 3 & 4. data, urutkan
    try:
        control_value = float(df_raw.iloc[r0 - 3, COL_SALDO])
    except (TypeError, ValueError, IndexError):
        control_value = None

    _xl_rows = df_raw.index[HEADER_ROWS:] + 1  # nomor baris Excel asli
    df = df_raw.iloc[HEADER_ROWS:].reset_index(drop=True)
    df.columns = range(df.shape[1])
    df["_xl"] = _xl_rows.values
    n_awal = len(df)
    df = df[df[COL_REK].map(norm) != "NO. REKENING"].reset_index(drop=True)
    _sub = df[EMPTY_CHECK_COLS]
    _txt = _sub.astype(str).apply(lambda c: c.str.strip())
    mask_isi = (_sub.notna() & ~_txt.isin(["", "None", "nan", "0", "0.0"])).any(axis=1)
    df = df[mask_isi].reset_index(drop=True)
    n_setelah_kosong = len(df)
    P(f"Baris data awal: {n_awal} | setelah hapus baris kosong: {n_setelah_kosong}")

    for c in SUM_COLS:
        df[c] = to_num(df[c])

    # ---- 5. tanggal Persetujuan vs tanggal pembanding (mis. Pengajuan): kalau Persetujuan < pembanding -> tertukar, dibalik
    diubah_df = pd.DataFrame()
    n_dibalik = 0
    if banding_date:
        need_true(set(banding_date) == {"DATE", "MONTH", "YEAR"}, "banding_date harus berisi DATE, MONTH, YEAR.")
        _semua = list(SETUJU_DATE.values()) + list(banding_date.values())
        need_true(len(set(_semua)) == 6, "Kolom tanggal Persetujuan dan tanggal pembanding harus 6 kolom berbeda.")
        need_true(max(banding_date.values()) < N_COLS, "Kolom tanggal pembanding di luar jangkauan data.")

        def _tgl(cols):
            return pd.to_datetime(
                {"year": pd.to_numeric(df[cols["YEAR"]], errors="coerce"),
                 "month": pd.to_numeric(df[cols["MONTH"]], errors="coerce"),
                 "day": pd.to_numeric(df[cols["DATE"]], errors="coerce")}, errors="coerce")

        t1, t2 = _tgl(SETUJU_DATE), _tgl(banding_date)
        m_swap = (t1 < t2).fillna(False)  # tanggal kosong/tidak valid tidak dibandingkan
        n_dibalik = int(m_swap.sum())
        if n_dibalik:
            fm = lambda t: t[m_swap].dt.strftime("%d-%m-%Y").values
            diubah_df = pd.DataFrame({
                "Baris Excel": df.loc[m_swap, "_xl"].values,
                "No. Rekening": df.loc[m_swap, COL_REK].values,
                "Persetujuan (sebelum)": fm(t1), "Pembanding (sebelum)": fm(t2),
                "Persetujuan (sesudah)": fm(t2), "Pembanding (sesudah)": fm(t1),
            })
            for k in ("DATE", "MONTH", "YEAR"):
                ca_, cb_ = SETUJU_DATE[k], banding_date[k]
                va = df.loc[m_swap, ca_].copy()
                df.loc[m_swap, ca_] = df.loc[m_swap, cb_].values
                df.loc[m_swap, cb_] = va.values
            P(f"Tanggal dibalik (Persetujuan < pembanding): {n_dibalik} baris")

    tgl_setuju = pd.to_datetime(
        {
            "year": pd.to_numeric(df[SETUJU_DATE["YEAR"]], errors="coerce"),
            "month": pd.to_numeric(df[SETUJU_DATE["MONTH"]], errors="coerce"),
            "day": pd.to_numeric(df[SETUJU_DATE["DATE"]], errors="coerce"),
        },
        errors="coerce",
    )
    df = (
        df.assign(_tgl=tgl_setuju)
        .sort_values("_tgl", ascending=False, na_position="last", kind="stable")
        .reset_index(drop=True)
    )
    # ---- hapus baris: rekening kosong / tanggal persetujuan kosong (atau tidak valid)
    df["_rek"] = df[COL_REK].map(norm_rek)
    m_rek = df["_rek"] == ""
    m_tgl = df["_tgl"].isna() & ~m_rek  # baris yang rekening & tanggalnya kosong dihitung sekali (rekening kosong)
    m_buang = m_rek | m_tgl
    dibuang = df[m_buang]
    dibuang_df = pd.DataFrame({
        "Baris Excel": dibuang["_xl"].values,
        "Alasan": np.where(m_rek.loc[dibuang.index].values, "Rekening kosong",
                           "Tanggal persetujuan kosong/tidak valid"),
        "No. Rekening": dibuang[COL_REK].values,
        "Saldo": dibuang[COL_SALDO].values,
    })
    n_rek_kosong, n_tgl_kosong = int(m_rek.sum()), int(m_tgl.sum())
    saldo_dibuang = float(dibuang[COL_SALDO].sum())
    if m_buang.any():
        warns.append(f"{int(m_buang.sum())} baris dihapus ({n_rek_kosong} rekening kosong, {n_tgl_kosong} "
                     f"tanggal persetujuan kosong/tidak valid), total saldo baris dihapus: {saldo_dibuang:,.2f}.")
        P(f"Baris dihapus karena rekening/tanggal kosong: {int(m_buang.sum())}")
    df = df[~m_buang].reset_index(drop=True)
    need_true(len(df) > 0, "Tidak ada baris tersisa setelah menghapus baris rekening/tanggal kosong.")

    # ---- 5. debitur kembar
    df["_abs"] = df[COL_SALDO].abs().round(2)

    keys = ["_rek", "_abs"]
    grp = df.groupby(keys, sort=False)
    size = grp[COL_SALDO].transform("size")
    sums = {c: grp[c].transform("sum") for c in SUM_COLS}
    total_g = sums[COL_SALDO]
    df["_pos"] = (df[COL_SALDO] > 0)
    df["_neg"] = (df[COL_SALDO] < 0)
    all_pos = df.groupby(keys, sort=False)["_pos"].transform("all")
    all_neg = df.groupby(keys, sort=False)["_neg"].transform("all")

    first = ~df.duplicated(keys, keep="first")  # baris pertama tiap kelompok = persetujuan terbaru
    sz, ab, tg = size[first], df["_abs"][first], total_g[first]
    m_single_zero = (sz == 1) & (ab == 0)
    m_single_keep = (sz == 1) & (ab != 0)
    m_grp_zero = (sz > 1) & (tg.abs() <= tol)
    m_grp_merged = (sz > 1) & (tg.abs() > tol)
    n_single_zero = int(m_single_zero.sum())
    n_single_keep = int(m_single_keep.sum())
    n_grp_zero = int(m_grp_zero.sum())
    n_grp_merged = int(m_grp_merged.sum())

    keep_idx = df.index[first][(m_single_keep | m_grp_merged).values]
    need_true(len(keep_idx) > 0, "Tidak ada baris tersisa setelah cleaning.")
    df_final = df.loc[keep_idx].iloc[:, :N_COLS].copy()
    for c in SUM_COLS:
        df_final[c] = sums[c].loc[keep_idx].values
    df_final = df_final.reset_index(drop=True)
    df_final.iloc[:, COL_NO] = np.arange(1, len(df_final) + 1)

    sama_tanda = []
    _mg = df.index[first][m_grp_merged.values]
    for i in _mg[(all_pos.loc[_mg] | all_neg.loc[_mg]).values]:
        sama_tanda.append({"Rekening": df.at[i, "_rek"], "Jumlah baris": int(size.at[i]),
                           "Jumlah saldo": float(total_g.at[i])})

    ringkasan = {
        "Baris tanggal Persetujuan/Pembanding dibalik": n_dibalik,
        "Baris dihapus: rekening kosong": n_rek_kosong,
        "Baris dihapus: tanggal persetujuan kosong/tidak valid": n_tgl_kosong,
        "1 baris, absolut 0 -> dihapus": n_single_zero,
        "1 baris, absolut bukan 0 -> dipertahankan": n_single_keep,
        "Kelompok >1 baris, jumlah 0 -> dihapus": n_grp_zero,
        "Kelompok >1 baris, jumlah != 0 -> jadi 1 baris": n_grp_merged,
        "BARIS AKHIR": len(df_final),
    }
    if sama_tanda:
        warns.append(f"{len(sama_tanda)} kelompok >1 baris bertanda sama semua (bukan pasangan +/-), cek manual.")

    # ---- pengecekan akhir
    total_saldo = float(df_final[COL_SALDO].sum())
    sel_akhir = total_saldo - ACUAN["SALDO"]
    cek_akhir = {"total": total_saldo, "acuan": ACUAN["SALDO"], "selisih": sel_akhir,
                 "ok": abs(sel_akhir) <= toleransi_acuan, "kolom_acuan": get_column_letter(ac_cols["SALDO"])}
    if not cek_akhir["ok"]:
        raise CleaningError(
            f"Saldo hasil olahan ({total_saldo:,.2f}) tidak cocok dengan acuan ({ACUAN['SALDO']:,.2f}), "
            f"selisih {sel_akhir:,.2f}. Hasil TIDAK disimpan."
            + (f" Catatan: baris yang dihapus karena rekening/tanggal kosong bersaldo total {saldo_dibuang:,.2f}."
               if abs(saldo_dibuang) > 0 else ""),
            detail=dibuang_df if len(dibuang_df) else None)
    if control_value is not None:
        sel = total_saldo - control_value
        P(f"Angka kontrol header baris {r0 - 2}: {control_value:,.0f} -> "
          + ("SAMA" if abs(sel) < 1 else f"selisih {sel:,.2f}"))
    rumus_info = None
    if COL_AUDITED is not None and COL_BAYAR is not None and COL_KOREKSI is not None:
        chk = (df_final[COL_AUDITED] + df_final[COL_SETUJU] + df_final[COL_KOREKSI]
               - df_final[COL_BAYAR] - df_final[COL_SALDO]).abs()
        rumus_info = (int((chk < 1).sum()), len(df_final))
        P(f"Rumus saldo (Audited + Persetujuan + Koreksi - Pembayaran) cocok: {rumus_info[0]} dari {rumus_info[1]} baris")

    # ---- 7. tulis ke sheet baru (workbook di memori)
    wb_out = openpyxl.load_workbook(BytesIO(movement_bytes))
    if TARGET_SHEET_OUT in wb_out.sheetnames:
        del wb_out[TARGET_SHEET_OUT]
    ws_src = wb_out[source_sheet]
    ws_out = wb_out.create_sheet(TARGET_SHEET_OUT, index=wb_out.sheetnames.index(source_sheet) + 1)
    last_row = HEADER_ROWS + len(df_final)

    for r in range(1, HEADER_ROWS + 1):
        for c in range(1, N_COLS + 1):
            s, d = ws_src.cell(r, c), ws_out.cell(r, c)
            v = s.value
            if isinstance(v, str) and v.startswith("=SUBTOTAL"):
                v = re.sub(r"([A-Z]+)\d+:([A-Z]+)\d+\)", rf"\g<1>{HEADER_ROWS + 1}:\g<2>{last_row})", v)
            d.value = v
            if s.has_style:
                d.font, d.fill = copy(s.font), copy(s.fill)
                d.border, d.alignment = copy(s.border), copy(s.alignment)
                d.number_format = s.number_format
    for rng in ws_src.merged_cells.ranges:
        if rng.max_row <= HEADER_ROWS:
            ws_out.merge_cells(str(rng))
    for r in range(1, HEADER_ROWS + 1):
        if ws_src.row_dimensions[r].height:
            ws_out.row_dimensions[r].height = ws_src.row_dimensions[r].height
    for c in range(1, N_COLS + 1):
        sd = ws_src.column_dimensions.get(get_column_letter(c))
        if sd is not None:
            ws_out.column_dimensions[get_column_letter(c)].width = sd.width
            ws_out.column_dimensions[get_column_letter(c)].hidden = sd.hidden
    ws_out.freeze_panes = ws_src.freeze_panes

    tpl = HEADER_ROWS + 1
    col_style = [copy(ws_src.cell(tpl, c + 1)._style) if ws_src.cell(tpl, c + 1).has_style else None
                 for c in range(N_COLS)]
    data_rows = df_final.astype(object).where(df_final.notna(), None).values.tolist()
    for i, vals in enumerate(data_rows):
        r = HEADER_ROWS + 1 + i
        for c in range(N_COLS):
            v = vals[c]
            if isinstance(v, pd.Timestamp):
                v = v.to_pydatetime()
            elif isinstance(v, np.integer):
                v = int(v)
            elif isinstance(v, np.floating):
                v = float(v)
            d = ws_out.cell(r, c + 1, v)
            if col_style[c] is not None:
                d._style = copy(col_style[c])

    buf = BytesIO()
    wb_out.save(buf)

    stem = movement_name.rsplit(".", 1)[0]
    # tampilkan hasil dengan huruf kolom Excel sebagai nama kolom
    preview = df_final.copy()
    preview.columns = [L(c) for c in range(N_COLS)]

    return {
        "cabang": CABANG,
        "source_sheet": source_sheet,
        "cek_df": cek_df,
        "ringkasan": ringkasan,
        "sama_tanda": pd.DataFrame(sama_tanda),
        "dibuang": dibuang_df,
        "diubah": diubah_df,
        "cek_akhir": cek_akhir,
        "n_awal": n_awal,
        "n_setelah_kosong": n_setelah_kosong,
        "n_akhir": len(df_final),
        "preview": preview,
        "warnings": warns,
        "log": log,
        "output_bytes": buf.getvalue(),
        "output_name": f"{stem} - CLEANED v2.xlsx",
    }
