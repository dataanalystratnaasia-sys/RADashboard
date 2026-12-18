# -*- coding: utf-8 -*-
"""
DASHBOARD PENJUALAN (Streamlit)
================================
Halaman:
  1. Report All Sales        -> sheet "PENJUALAN PERBARANG STREAMLIT" (omzet = kolom Penjualan)
                                 + "DASHBOARD STREAMLIT" (data pelanggan/kota)
  2. Customer Industri       -> sheet "DP STREAMLIT" + "PELANGGAN" + "DASHBOARD STREAMLIT"
  3. Pertumbuhan Revenue     -> sheet "PENJUALAN PERBARANG STREAMLIT"

Sumber data: Google Sheets (Google Cloud service account) atau upload Excel (cadangan).

Cara menjalankan:
    pip install streamlit pandas plotly numpy openpyxl google-api-python-client google-auth
    streamlit run dashboard_penjualan.py

Setup Google Sheets: lihat bagian "SETUP" di bawah (st.secrets / .streamlit/secrets.toml).

SETUP .streamlit/secrets.toml
-----------------------------
[gsheet]
spreadsheet_id = "ID_ATAU_URL_GOOGLE_SHEET"

[gcp_service_account]
type = "service_account"
project_id = "..."
private_key_id = "..."
private_key = "-----BEGIN PRIVATE KEY-----\\n...\\n-----END PRIVATE KEY-----\\n"
client_email = "nama-sa@project-id.iam.gserviceaccount.com"
client_id = "..."
token_uri = "https://oauth2.googleapis.com/token"
(salin semua field dari file JSON key service account)

Jangan lupa: share Google Sheet ke `client_email` di atas (akses Viewer).
"""

import io
import json
import os
import pickle
import re
import time
from urllib.parse import quote
from datetime import timedelta

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

# =============================================================================
# KONFIGURASI
# =============================================================================
st.set_page_config(page_title="Dashboard Penjualan", page_icon="📊", layout="wide")

DEFAULT_FILE = "data_penjualan.xlsx"

SHEET_SALES = "DASHBOARD STREAMLIT"
SHEET_DP = "DP STREAMLIT"
SHEET_PJ = "PENJUALAN PERBARANG STREAMLIT"
SHEET_PEL = "PELANGGAN"

MONTHS_ID = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli",
             "Agustus", "September", "Oktober", "November", "Desember"]

OMZET_OPTIONS = {
    "Include PPN (kolom Total Harga)": ("Total Harga", "Include PPN"),
    "Exclude PPN (kolom Penjualan)": ("Penjualan", "Exclude PPN"),
}

st.markdown(
    """
    <style>
    [data-testid="stMetric"] {
        background: rgba(128,128,128,0.08);
        border: 1px solid rgba(128,128,128,0.2);
        padding: 12px 16px; border-radius: 10px;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# Koordinat kota/kabupaten (untuk peta). Tambahkan sendiri bila ada kota yang belum terpetakan.
CITY_COORDS = {
    # Jawa Timur
    "SURABAYA": (-7.2575, 112.7521), "SIDOARJO": (-7.4478, 112.7183), "GRESIK": (-7.1539, 112.6561),
    "MOJOKERTO": (-7.4704, 112.4338), "MALANG": (-7.9666, 112.6326), "BATU": (-7.8671, 112.5239),
    "PASURUAN": (-7.6453, 112.9075), "PROBOLINGGO": (-7.7543, 113.2159), "JEMBER": (-8.1845, 113.6681),
    "BANYUWANGI": (-8.2192, 114.3691), "KEDIRI": (-7.8480, 112.0178), "BLITAR": (-8.0954, 112.1609),
    "TULUNGAGUNG": (-8.0654, 111.9025), "MADIUN": (-7.6298, 111.5239), "NGAWI": (-7.4039, 111.4463),
    "BOJONEGORO": (-7.1502, 111.8815), "TUBAN": (-6.8976, 112.0647), "LAMONGAN": (-7.1168, 112.4167),
    "JOMBANG": (-7.5465, 112.2336), "NGANJUK": (-7.6051, 111.9033), "LUMAJANG": (-8.1335, 113.2225),
    "BONDOWOSO": (-7.9134, 113.8213), "SITUBONDO": (-7.7062, 114.0098), "PAMEKASAN": (-7.1569, 113.4749),
    "SUMENEP": (-7.0063, 113.8686), "BANGKALAN": (-7.0384, 112.7351), "SAMPANG": (-7.1861, 113.2391),
    "MAGETAN": (-7.6498, 111.3552), "PONOROGO": (-7.8651, 111.4696), "PACITAN": (-8.2063, 111.0926),
    "TRENGGALEK": (-8.0509, 111.7088),
    # Jabodetabek, Jawa Barat, Banten
    "JAKARTA": (-6.2088, 106.8456), "BOGOR": (-6.5971, 106.8060), "DEPOK": (-6.4025, 106.7942),
    "TANGERANG": (-6.1783, 106.6319), "BEKASI": (-6.2383, 106.9756), "BANDUNG": (-6.9175, 107.6191),
    "CIMAHI": (-6.8722, 107.5420), "CIREBON": (-6.7063, 108.5570), "SUKABUMI": (-6.9277, 106.9300),
    "KARAWANG": (-6.3015, 107.3076), "PURWAKARTA": (-6.5569, 107.4431), "SERANG": (-6.1104, 106.1640),
    "CILEGON": (-6.0025, 106.0111),
    # Jawa Tengah & DIY
    "SEMARANG": (-6.9667, 110.4167), "SURAKARTA": (-7.5755, 110.8243), "SOLO": (-7.5755, 110.8243),
    "YOGYAKARTA": (-7.7956, 110.3695), "JOGJA": (-7.7956, 110.3695), "SLEMAN": (-7.7325, 110.3550),
    "MAGELANG": (-7.4797, 110.2177), "SALATIGA": (-7.3305, 110.4927), "PEKALONGAN": (-6.8886, 109.6753),
    "TEGAL": (-6.8694, 109.1402), "KUDUS": (-6.8048, 110.8405), "PURWOKERTO": (-7.4242, 109.2396),
    "CILACAP": (-7.7266, 109.0099),
    # Bali & Nusa Tenggara
    "DENPASAR": (-8.6705, 115.2126), "BADUNG": (-8.5819, 115.1770), "MATARAM": (-8.5833, 116.1167),
    "KUPANG": (-10.1772, 123.6070),
    # Sumatera
    "MEDAN": (3.5952, 98.6722), "BINJAI": (3.6001, 98.4854), "PEKANBARU": (0.5071, 101.4478),
    "PADANG": (-0.9471, 100.4172), "BATAM": (1.0456, 104.0305), "JAMBI": (-1.6101, 103.6131),
    "PALEMBANG": (-2.9761, 104.7754), "BANDAR LAMPUNG": (-5.4500, 105.2667), "LAMPUNG": (-5.4500, 105.2667),
    "BENGKULU": (-3.8004, 102.2655), "BANDA ACEH": (5.5483, 95.3238), "TANJUNG PINANG": (0.9186, 104.4586),
    "PANGKAL PINANG": (-2.1316, 106.1169),
    # Kalimantan
    "PONTIANAK": (-0.0263, 109.3425), "BANJARMASIN": (-3.3194, 114.5908), "BALIKPAPAN": (-1.2379, 116.8529),
    "SAMARINDA": (-0.5022, 117.1536), "PALANGKA RAYA": (-2.2161, 113.9135),
    # Sulawesi, Maluku, Papua
    "MAKASSAR": (-5.1477, 119.4327), "MANADO": (1.4748, 124.8421), "PALU": (-0.8917, 119.8707),
    "KENDARI": (-3.9985, 122.5120), "GORONTALO": (0.5435, 123.0568), "AMBON": (-3.6954, 128.1814),
    "JAYAPURA": (-2.5916, 140.6690), "SORONG": (-0.8762, 131.2558),
}
_CITY_KEYS_SORTED = sorted(CITY_COORDS.keys(), key=len, reverse=True)


# =============================================================================
# HELPER FORMAT
# =============================================================================
def fmt_idn(n, dec=0):
    s = f"{n:,.{dec}f}"
    return s.replace(",", "§").replace(".", ",").replace("§", ".")


def fmt_rp(x):
    if x is None or pd.isna(x):
        return "-"
    a, sign = abs(x), ("-" if x < 0 else "")
    if a >= 1e12:
        return f"{sign}Rp {fmt_idn(a / 1e12, 2)} T"
    if a >= 1e9:
        return f"{sign}Rp {fmt_idn(a / 1e9, 2)} M"
    if a >= 1e6:
        return f"{sign}Rp {fmt_idn(a / 1e6, 2)} Jt"
    return f"{sign}Rp {fmt_idn(a)}"


def fmt_rp_full(x):
    return "-" if pd.isna(x) else f"{'-' if x < 0 else ''}Rp {fmt_idn(abs(x))}"


def pct_change(new, old):
    if old is None or pd.isna(old) or old == 0:
        return np.nan
    return (new - old) / abs(old) * 100


def fmt_pct(x):
    return "—" if pd.isna(x) else f"{x:+.1f}%"


def show_df(df, **kw):
    try:
        st.dataframe(df, width="stretch", hide_index=True, **kw)
    except Exception:
        st.dataframe(df, use_container_width=True, hide_index=True, **kw)


def show_fig(fig, key=None):
    try:
        st.plotly_chart(fig, width="stretch", key=key)
    except Exception:
        st.plotly_chart(fig, use_container_width=True, key=key)


def hbar(df, x, y, title, ascending=True, color=None, height=None):
    """Bar chart horizontal; nilai terbesar tampil paling atas."""
    d = df.sort_values(x, ascending=ascending).copy()
    d[y] = d[y].astype(str)
    fig = px.bar(d, x=x, y=y, orientation="h", text=x, title=title,
                 color_discrete_sequence=[color] if color else None)
    fig.update_traces(texttemplate="%{x:.3s}", textposition="outside", cliponaxis=False)
    fig.update_layout(yaxis_title=None, xaxis_title=None, margin=dict(l=10, r=30, t=50, b=10),
                      height=height or max(320, 28 * len(d) + 110))
    fig.update_yaxes(type="category", categoryorder="array", categoryarray=d[y].tolist())
    return fig


# =============================================================================
# LOAD & PREPARE DATA
# =============================================================================
def _rules():
    return [
        ("Tanggal", lambda c: c == "tanggal"),
        ("Nomor", lambda c: c.startswith("nomor")),
        ("Nama Barang", lambda c: c == "nama barang"),
        ("Kode", lambda c: c.startswith("kode")),
        ("Divisi", lambda c: c == "divisi"),
        ("Brand", lambda c: c in ("brand", "merk", "merek")),
        ("Kategori Barang", lambda c: "kategori barang" in c and not c.startswith("top")),
        ("QTY", lambda c: c in ("qty", "kuantitas")),
        ("Total Harga", lambda c: "total harga" in c),
        ("Penjualan", lambda c: c == "penjualan"),
        ("Omzet Exclude", lambda c: "omzet" in c),
        ("Kategori Pelanggan", lambda c: "kategori pelanggan" in c),
        ("Pelanggan", lambda c: c == "pelanggan"),
        ("Tenaga Penjual", lambda c: "tenaga penjual" in c and not c.startswith("nama") or c == "nama tenaga penjual"),
        ("Handphone", lambda c: "handphone" in c),
        ("Alamat", lambda c: c.startswith("alamat")),
        ("Kota", lambda c: c == "kota"),
        ("Satuan", lambda c: c == "satuan"),
        ("Tipe Transaksi", lambda c: c == "tipe transaksi"),
        ("Tahun", lambda c: c == "tahun"),
        ("Bulan", lambda c: c == "bulan"),
        ("Keterangan", lambda c: c == "keterangan"),
        ("Segment", lambda c: c == "segment"),
        ("Last Buy", lambda c: c == "last buy"),
        ("First Buy", lambda c: c == "first buy"),
        ("Frekuensi", lambda c: c == "frekuensi"),
        ("Retensi", lambda c: c == "retensi"),
    ]


def map_headers(cols):
    """Daftar nama kolom mentah -> daftar nama baku (algoritma sama dgn standardize)."""
    rules, used, out = _rules(), set(), []
    for col in cols:
        key = " ".join(str(col).split()).lower()
        new = None
        for canon, pred in rules:
            if canon not in used and pred(key):
                new = canon
                break
        if new:
            used.add(new)
            out.append(new)
        else:
            out.append(" ".join(str(col).split()))
    return out


def standardize(df):
    """Samakan nama kolom (abaikan spasi/huruf besar) ke nama baku."""
    rules, used, mapping = _rules(), set(), {}
    for col in df.columns:
        key = " ".join(str(col).split()).lower()
        new = None
        for canon, pred in rules:
            if canon not in used and pred(key):
                new = canon
                break
        if new:
            used.add(new)
            mapping[col] = new
        else:
            mapping[col] = " ".join(str(col).split())
    df = df.rename(columns=mapping)
    df = df.loc[:, ~df.columns.astype(str).str.startswith("Unnamed")]
    return df


def to_date(s):
    """Konversi ke datetime. Mendukung serial number Google Sheets/Excel maupun teks tanggal."""
    if pd.api.types.is_datetime64_any_dtype(s):
        return s
    num = pd.to_numeric(s, errors="coerce")
    out = pd.to_datetime(num, unit="D", origin="1899-12-30", errors="coerce")
    rest = out.isna() & s.notna()
    if rest.any():
        txt = s[rest].astype(str).str.strip()
        iso = txt.str.match(r"^\d{4}-\d{1,2}-\d{1,2}")          # 2024-01-05 -> tahun-bulan-hari
        parsed = pd.Series(pd.NaT, index=txt.index, dtype="datetime64[ns]")
        if iso.any():
            parsed[iso] = pd.to_datetime(txt[iso], errors="coerce")
        if (~iso).any():                                       # 05/01/2024 -> hari/bulan/tahun
            parsed[~iso] = pd.to_datetime(txt[~iso], errors="coerce", dayfirst=True)
        out[rest] = parsed
    return out


def to_num(s):
    if pd.api.types.is_numeric_dtype(s):
        return s.fillna(0)
    t = s.astype(str).str.replace(r"[^\d,.\-]", "", regex=True)
    has_comma = t.str.contains(",")
    t = t.where(~has_comma, t.str.replace(".", "", regex=False).str.replace(",", ".", regex=False))
    return pd.to_numeric(t, errors="coerce").fillna(0)


def is_blank(s):
    """True bila sel kosong / hanya spasi. Isi apa pun (termasuk '-') dianggap TERISI."""
    return s.isna() | s.astype(str).str.strip().isin(["", "nan", "None"])


def norm_name(s):
    return s.astype(str).str.upper().str.replace(r"\s+", " ", regex=True).str.strip()


def prepare(df, stats=None):
    df = standardize(df)
    if stats is not None and "Penjualan" in df.columns:        # catat sel teks yang akan dihitung 0
        is_txt = df["Penjualan"].map(lambda v: isinstance(v, str))
        stats["teks_nonangka"] = int(is_txt.sum())
        stats["contoh_teks"] = [str(x) for x in df.loc[is_txt, "Penjualan"].unique()[:5]]
    for c in ["QTY", "Total Harga", "Penjualan", "Omzet Exclude"]:
        if c in df.columns:
            df[c] = to_num(df[c])
    for c in ["Tanggal", "Last Buy", "First Buy"]:
        if c in df.columns:
            df[c] = to_date(df[c])
    for c in ["Nama Barang", "Kode", "Brand", "Kategori Barang", "Pelanggan", "Kategori Pelanggan",
              "Tenaga Penjual", "Kota", "Satuan", "Tipe Transaksi", "Segment", "Divisi"]:
        if c in df.columns:
            df[c] = df[c].fillna("-").astype(str).str.strip().replace({"nan": "-", "": "-"})
    if "Kode" in df.columns:
        df["Kode"] = df["Kode"].str.replace(r"\.0$", "", regex=True)
    return df


def process_raw(raw):
    """raw: dict {nama_sheet: DataFrame mentah} -> dict DataFrame siap pakai."""
    raw = {k.strip().upper(): v for k, v in raw.items()}
    out = {"_sheets": list(raw.keys()), "_recon": {}}
    for key, name in [("sales", SHEET_SALES), ("dp", SHEET_DP), ("pj", SHEET_PJ), ("pel", SHEET_PEL)]:
        if name in raw:
            stats = {}
            d = prepare(raw[name], stats)
            if key in ("sales", "pj") and "Tanggal" in d.columns:
                bad = d["Tanggal"].isna()
                stats["baris_dibaca"] = len(d)
                stats["baris_tanggal_invalid"] = int(bad.sum())
                if "Penjualan" in d.columns:
                    stats["sum_semua"] = float(d["Penjualan"].sum())
                    stats["sum_tanggal_invalid"] = float(d.loc[bad, "Penjualan"].sum())
                d = d.dropna(subset=["Tanggal"])
            out["_recon"][key] = stats
            if key == "sales" and "Tanggal" in d.columns:
                d["Tahun"] = d["Tanggal"].dt.year
                d["Bulan"] = d["Tanggal"].dt.month
            out[key] = d
        else:
            out[key] = None
    return out


@st.cache_data(show_spinner="Membaca file Excel...")
def load_excel(file_bytes):
    return process_raw(pd.read_excel(io.BytesIO(file_bytes), sheet_name=None))


# ---------------------------- Google Sheets ----------------------------------
GSHEET_SCOPES = ["https://www.googleapis.com/auth/spreadsheets.readonly"]
SERVICE_ACCOUNT_FILE = "service_account.json"   # alternatif lokal bila tidak pakai st.secrets
GSHEET_TIMEOUT = 300                             # detik; naikkan lagi bila koneksi sangat lambat
GSHEET_RETRIES = 6                               # percobaan ulang otomatis bila gagal/timeout
GSHEET_CHUNK_ROWS = 5000                        # baris per request (kecilkan bila masih 500/503)
GSHEET_CACHE_TTL = 3600                           # detik; data di-refresh otomatis tiap 10 menit


def get_gcp_credentials_info():
    try:
        if "gcp_service_account" in st.secrets:
            return dict(st.secrets["gcp_service_account"])
    except Exception:
        pass
    path = os.environ.get("GOOGLE_APPLICATION_CREDENTIALS", SERVICE_ACCOUNT_FILE)
    if path and os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    return None


def get_spreadsheet_id():
    raw = None
    try:
        if "gsheet" in st.secrets and "spreadsheet_id" in st.secrets["gsheet"]:
            raw = str(st.secrets["gsheet"]["spreadsheet_id"])
    except Exception:
        pass
    raw = raw or os.environ.get("GSHEET_ID")
    if not raw:
        return None
    m = re.search(r"/d/([a-zA-Z0-9\-_]+)", raw)   # boleh isi URL penuh
    return m.group(1) if m else raw.strip()


def values_to_df(values):
    if not values:
        return pd.DataFrame()
    header = [str(h).strip() for h in values[0]]
    width = max(len(header), max((len(r) for r in values[1:]), default=0))
    header += [""] * (width - len(header))
    seen, cols = {}, []
    for i, h in enumerate(header):
        h = h or f"Unnamed_{i}"
        if h in seen:
            seen[h] += 1
            h = f"{h}_{seen[h]}"
        else:
            seen[h] = 0
        cols.append(h)
    rows = [list(r) + [None] * (width - len(r)) for r in values[1:]]
    return pd.DataFrame(rows, columns=cols).replace("", np.nan)


class GSheetError(Exception):
    """Error permanen dari Google (403/404/dll) - tidak perlu di-retry."""


# Kolom (nama baku) yang benar-benar dipakai dashboard -> kolom lain tidak diunduh (hemat waktu)
GSHEET_NEEDED = {
    SHEET_SALES: {"Tanggal", "Nama Barang", "Kode", "Brand", "Kategori Barang", "QTY", "Total Harga",
                  "Penjualan", "Pelanggan", "Kategori Pelanggan", "Kota", "First Buy"},
    SHEET_DP: {"Pelanggan", "Kategori Pelanggan", "Kota", "QTY", "Omzet Exclude", "Keterangan", "First Buy"},
    SHEET_PJ: {"Tanggal", "Kode", "Nama Barang", "QTY", "Penjualan", "Tipe Transaksi"},
    SHEET_PEL: {"Pelanggan", "First Buy"},
}


def col_letter(i):
    """Index kolom 0-based -> huruf kolom Sheets (0 -> A, 26 -> AA)."""
    out, i = "", i + 1
    while i:
        i, r = divmod(i - 1, 26)
        out = chr(65 + r) + out
    return out


def fetch_gsheet(spreadsheet_id, _creds_info):
    import requests
    from google.auth.transport.requests import AuthorizedSession
    from google.oauth2.service_account import Credentials

    creds = Credentials.from_service_account_info(_creds_info, scopes=GSHEET_SCOPES)
    sess = AuthorizedSession(creds)
    base = f"https://sheets.googleapis.com/v4/spreadsheets/{spreadsheet_id}"

    def get(url, _ctx="", **params):
        last = None
        for i in range(GSHEET_RETRIES):
            try:
                r = sess.get(url, params=params, timeout=(30, GSHEET_TIMEOUT))
                if r.status_code == 200:
                    return r.json()
                if r.status_code in (429, 500, 502, 503, 504):
                    last = RuntimeError(f"HTTP {r.status_code}")
                else:
                    raise GSheetError(f"[{_ctx}] HTTP {r.status_code}: {r.text[:400]}")
            except requests.exceptions.RequestException as e:
                last = e
            time.sleep(min(60, 3 * 2 ** i))          # jeda bertahap: 3, 6, 12, 24, 48, 60 dtk
        raise GSheetError(f"[{_ctx}] gagal setelah {GSHEET_RETRIES}x percobaan: {last}")

    meta = get(base, _ctx="metadata", fields="sheets.properties(title,gridProperties(rowCount))")
    titles = {x["properties"]["title"].strip().upper(): x["properties"]["title"] for x in meta["sheets"]}
    row_counts = {x["properties"]["title"].strip().upper(): (x["properties"].get("gridProperties") or {}).get("rowCount")
                  for x in meta["sheets"]}
    wanted = [n for n in (SHEET_SALES, SHEET_DP, SHEET_PJ, SHEET_PEL) if n in titles]
    if not wanted:
        raise ValueError("Tidak ada sheet yang cocok. Sheet tersedia: " + ", ".join(titles.values()))

    raw, timings = {}, {}
    for n in wanted:
        t0 = time.time()
        q = "'" + titles[n].replace("'", "''") + "'"

        # a) baca baris header -> tentukan kolom yang dibutuhkan saja
        hdr = get(f"{base}/values/{quote(q + '!1:1', safe='')}", _ctx=f"{n} header")
        headers = [str(h).strip() for h in ((hdr.get("values") or [[]])[0])]
        names = map_headers(headers)
        idx = [i for i, nm in enumerate(names) if nm in GSHEET_NEEDED[n]] or list(range(len(headers)))
        runs = []                                   # kolom berurutan digabung jadi satu range
        for i in idx:
            if runs and i == runs[-1][1] + 1:
                runs[-1][1] = i
            else:
                runs.append([i, i])

        # b) unduh per potongan baris (sampai batas baris sheet; baris kosong di tengah tidak menghentikan proses)
        limit = row_counts.get(n)
        frames, start, empty_streak = [], 2, 0
        while True:
            if limit and start > limit:
                break
            end = start + GSHEET_CHUNK_ROWS - 1
            rngs = [f"{q}!{col_letter(a)}{start}:{col_letter(b)}{end}" for a, b in runs]
            res = get(f"{base}/values:batchGet", _ctx=f"{n} baris {start}-{end}", ranges=rngs,
                      valueRenderOption="UNFORMATTED_VALUE",      # angka tetap angka
                      dateTimeRenderOption="SERIAL_NUMBER")       # tanggal -> serial, dikonversi to_date()
            vrs = res.get("valueRanges", [])
            nrows = max((len(v.get("values", [])) for v in vrs), default=0)
            if nrows:
                empty_streak = 0
                parts = []
                for (a, b), v in zip(runs, vrs):
                    vals, w = v.get("values", []), b - a + 1
                    rows = [list(r) + [None] * (w - len(r)) for r in vals]
                    rows += [[None] * w for _ in range(nrows - len(vals))]
                    parts.append(pd.DataFrame(rows, columns=[headers[i] or f"Unnamed_{i}" for i in range(a, b + 1)]))
                frames.append(pd.concat(parts, axis=1))
            else:
                empty_streak += 1
                if not limit or empty_streak >= 2:          # 2 potongan kosong berturut-turut = akhir data
                    break
            if not limit and nrows < GSHEET_CHUNK_ROWS:
                break
            start += GSHEET_CHUNK_ROWS

        df = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame(columns=[headers[i] for i in idx])
        raw[n] = df.replace("", np.nan)
        timings[n] = (len(df), round(time.time() - t0, 1))

    out = process_raw(raw)
    out["_loaded_at"] = pd.Timestamp.now()
    out["_timings"] = timings
    return out


def _disk_cache_path(spreadsheet_id):
    return f".gsheet_cache_{spreadsheet_id[:12]}.pkl"


@st.cache_data(ttl=GSHEET_CACHE_TTL, show_spinner="Mengambil data dari Google Sheets "
                                                  "(pertama kali bisa beberapa menit)...")
def load_gsheet(spreadsheet_id, _creds_info):
    """Cache 2 lapis: memori (st.cache_data) + file di disk yang kedaluwarsa setelah GSHEET_CACHE_TTL."""
    path = _disk_cache_path(spreadsheet_id)
    try:
        if os.path.exists(path) and time.time() - os.path.getmtime(path) < GSHEET_CACHE_TTL:
            with open(path, "rb") as f:
                return pickle.load(f)
    except Exception:
        pass                                   # file cache rusak -> abaikan, ambil ulang
    out = fetch_gsheet(spreadsheet_id, _creds_info)
    try:
        with open(path + ".tmp", "wb") as f:
            pickle.dump(out, f)
        os.replace(path + ".tmp", path)
    except Exception:
        pass
    return out


def clear_gsheet_cache(spreadsheet_id):
    load_gsheet.clear()
    try:
        os.remove(_disk_cache_path(spreadsheet_id))
    except OSError:
        pass


def require(df, cols, sheet):
    if df is None:
        st.error(f"Sheet **{sheet}** tidak ditemukan di file Excel.")
        return False
    missing = [c for c in cols if c not in df.columns]
    if missing:
        st.error(f"Kolom berikut tidak ditemukan di sheet **{sheet}**: {', '.join(missing)}")
        st.caption(f"Kolom terbaca: {', '.join(map(str, df.columns))}")
        return False
    return True


PJ_REQUIRED = ["Tanggal", "Kode", "Nama Barang", "QTY", "Penjualan"]


def build_pj(pj, sales, ppn_rate, retur_types):
    """Siapkan sheet PENJUALAN PERBARANG (sumber omzet = kolom 'Penjualan').

    - Brand & Kategori Barang diambil dari sheet DASHBOARD STREAMLIT lewat Kode (sheet ini tidak punya kolom itu)
    - Omzet Exclude = Penjualan ; Omzet Include = Penjualan x (1 + PPN)
    - Omzet menjumlahkan SEMUA baris kolom Penjualan (termasuk baris retur, apa adanya)
    - Tipe Transaksi retur hanya dipakai untuk memisahkan QTY terjual vs QTY retur
    """
    if pj is None or not set(PJ_REQUIRED).issubset(pj.columns):
        return pj                                   # biarkan require() di halaman yang menampilkan errornya
    df = pj.copy()
    if "Tipe Transaksi" not in df.columns:
        df["Tipe Transaksi"] = "-"
    df["Kode"] = df["Kode"].astype(str).str.strip().str.upper()

    brand_map, cat_map = {}, {}
    if sales is not None and {"Kode", "Brand"}.issubset(sales.columns):
        bm = sales.copy()
        bm["Kode"] = bm["Kode"].astype(str).str.strip().str.upper()
        bm = bm.drop_duplicates("Kode").set_index("Kode")
        brand_map = bm["Brand"].to_dict()
        if "Kategori Barang" in bm.columns:
            cat_map = bm["Kategori Barang"].to_dict()
    df["Brand"] = df["Kode"].map(brand_map).fillna("Tidak Diketahui")
    df["Kategori Barang"] = df["Kode"].map(cat_map).fillna("Tidak Diketahui")

    is_retur = df["Tipe Transaksi"].isin(retur_types)
    base = df["Penjualan"]
    df["Is Retur"] = is_retur
    df["Omzet Exclude"] = base
    df["Omzet Include"] = df["Omzet Exclude"] * (1 + ppn_rate / 100)
    df["QTY Jual"] = np.where(is_retur, 0.0, df["QTY"])
    df["QTY Retur"] = np.where(is_retur, df["QTY"].abs(), 0.0)
    df["Tahun"] = df["Tanggal"].dt.year
    df["Bulan"] = df["Tanggal"].dt.month
    return df


def apply_filters(d, brand, year, month, cat):
    """Terapkan filter Brand/Tahun/Bulan/Kategori pada kolom yang tersedia (kosong = semua)."""
    if d is None:
        return d
    if brand and "Brand" in d.columns:
        d = d[d["Brand"].isin(brand)]
    if year and "Tahun" in d.columns:
        d = d[d["Tahun"].isin(year)]
    if month and "Bulan" in d.columns:
        d = d[d["Bulan"].isin(month)]
    if cat and "Kategori Barang" in d.columns:
        d = d[d["Kategori Barang"].isin(cat)]
    return d


# =============================================================================
# PETA
# =============================================================================
def city_key(name):
    s = re.sub(r"\s+", " ", str(name).upper()).strip()
    return re.sub(r"^(KOTA ADM\.?|KOTA|KABUPATEN|KAB\.?)\s+", "", s)


def lookup_coord(name):
    key = city_key(name)
    if key in CITY_COORDS:
        return CITY_COORDS[key]
    for k in _CITY_KEYS_SORTED:
        if k in key:
            return CITY_COORDS[k]
    return None


def render_map(df, omzet_col, omzet_label):
    g = df.groupby("Kota", as_index=False).agg(Omzet=(omzet_col, "sum"), QTY=("QTY", "sum"),
                                                Customer=("Pelanggan", "nunique"))
    coords = g["Kota"].map(lookup_coord)
    g["lat"] = coords.map(lambda c: c[0] if c else np.nan)
    g["lon"] = coords.map(lambda c: c[1] if c else np.nan)
    mapped, unmapped = g.dropna(subset=["lat"]).copy(), g[g["lat"].isna()]
    if mapped.empty:
        st.info("Belum ada kota yang bisa dipetakan. Tambahkan koordinat kota di dictionary CITY_COORDS.")
    else:
        mapped["Ukuran"] = mapped["QTY"].clip(lower=1)
        kw = dict(lat="lat", lon="lon", size="Ukuran", color="Omzet", hover_name="Kota",
                  hover_data={"Omzet": ":,.0f", "QTY": ":,.0f", "Customer": ":,", "lat": False,
                              "lon": False, "Ukuran": False},
                  size_max=45, zoom=4.2, center={"lat": -4.5, "lon": 114},
                  color_continuous_scale="Turbo", height=560,
                  labels={"Omzet": f"Omzet ({omzet_label})"})
        if hasattr(px, "scatter_map"):
            fig = px.scatter_map(mapped, map_style="carto-positron", **kw)
        else:
            fig = px.scatter_mapbox(mapped, mapbox_style="carto-positron", **kw)
        fig.update_layout(margin=dict(l=0, r=0, t=10, b=0))
        show_fig(fig, key="map_sebaran")
        st.caption("Ukuran bubble = QTY • Warna = Omzet • Arahkan kursor ke bubble untuk detail.")
    if not unmapped.empty:
        with st.expander(f"⚠️ {len(unmapped)} kota belum terpetakan (tambahkan di CITY_COORDS)"):
            show_df(unmapped[["Kota", "Omzet", "QTY"]].sort_values("Omzet", ascending=False))


# =============================================================================
# NEW CUSTOMER vs REPEAT CUSTOMER
# =============================================================================
def build_first_buy(sales, dp, pel):
    """Peta {nama pelanggan (normalisasi) -> tanggal pembelian pertama}.

    Prioritas: kolom 'First Buy' (sheet SALES, PELANGGAN, DP). Pelanggan yang tidak punya
    First Buy memakai tanggal transaksi pertamanya di sheet SALES sebagai cadangan.
    Return: (Series, jumlah_pelanggan_cadangan)
    """
    parts = []
    for d in (sales, pel, dp):
        if d is not None and {"Pelanggan", "First Buy"}.issubset(d.columns):
            t = pd.DataFrame({"k": norm_name(d["Pelanggan"]), "fb": d["First Buy"]})
            parts.append(t.dropna(subset=["fb"]))
    fb = (pd.concat(parts).groupby("k")["fb"].min() if parts
          else pd.Series(dtype="datetime64[ns]"))

    n_fallback = 0
    if sales is not None and {"Pelanggan", "Tanggal"}.issubset(sales.columns):
        t = pd.DataFrame({"k": norm_name(sales["Pelanggan"]), "fb": sales["Tanggal"]}).dropna(subset=["fb"])
        first_trx = t.groupby("k")["fb"].min()
        missing = first_trx.index.difference(fb.index)
        n_fallback = len(missing)
        fb = pd.concat([fb, first_trx.loc[missing]])
    return fb, n_fallback


def render_new_repeat(sdf, first_map, n_fallback=0, pel=None):
    """Trend jumlah New Customer vs Repeat Customer per bulan (All Pelanggan / Pelanggan Industri)."""
    st.subheader("Trend New Customer vs Repeat Customer")
    if first_map is None or first_map.empty:
        st.info("Data pembelian pertama (kolom First Buy) tidak ditemukan, chart tidak bisa dibuat.")
        return

    # Daftar pelanggan industri = sheet PELANGGAN, kolom Pelanggan
    pel_set = set()
    if pel is not None and "Pelanggan" in pel.columns:
        pel_set = set(norm_name(pel["Pelanggan"].dropna())) - {"-", ""}

    grup = st.radio("Kelompok pelanggan", ["All Pelanggan", "Pelanggan Industri"],
                    horizontal=True, key="nr_group")
    if grup == "Pelanggan Industri":
        if not pel_set:
            st.info(f"Daftar pelanggan industri tidak ditemukan (sheet {SHEET_PEL}, kolom Pelanggan).")
            return
        sdf = sdf[norm_name(sdf["Pelanggan"]).isin(pel_set)]
        if sdf.empty:
            st.warning("Tidak ada transaksi pelanggan industri untuk filter yang dipilih. Pastikan penulisan nama "
                       f"di sheet {SHEET_PEL} sama dengan sheet {SHEET_SALES}.")
            return

    a = sdf[["Pelanggan", "Tanggal"]].copy()
    a = a[a["Pelanggan"] != "-"]
    a["k"] = norm_name(a["Pelanggan"])
    a["Periode"] = a["Tanggal"].dt.to_period("M").dt.to_timestamp()
    a = a.drop_duplicates(["k", "Periode"])                 # 1 pelanggan dihitung 1x per bulan
    a["fb_bulan"] = a["k"].map(first_map).dt.to_period("M").dt.to_timestamp()
    a = a.dropna(subset=["fb_bulan"])
    if a.empty:
        st.info("Tidak ada data pelanggan untuk filter yang dipilih.")
        return

    # Bulan First Buy == bulan transaksi -> New. Bulan transaksi setelahnya -> Repeat.
    a["Tipe"] = np.where(a["fb_bulan"] >= a["Periode"], "New Customer", "Repeat Customer")
    piv = (a.groupby(["Periode", "Tipe"])["k"].nunique().unstack(fill_value=0)
             .reindex(columns=["New Customer", "Repeat Customer"], fill_value=0).sort_index())

    long = piv.reset_index().melt(id_vars="Periode", var_name="Tipe", value_name="Jumlah Customer")
    fig = px.line(long, x="Periode", y="Jumlah Customer", color="Tipe", markers=True,
                  title=f"New vs Repeat Customer • {grup}",
                  color_discrete_map={"New Customer": "#ff7f0e", "Repeat Customer": "#1f77b4"})
    fig.update_traces(hovertemplate="%{x|%b %Y}<br>%{y:,} customer<extra>%{fullData.name}</extra>")
    fig.update_xaxes(dtick="M1", tickformat="%b %Y")
    fig.update_layout(margin=dict(l=10, r=10, t=50, b=60), height=420, xaxis_title=None,
                  yaxis_title="Jumlah Customer",
                  legend=dict(orientation="h", yanchor="top", y=-0.15,
                               xanchor="center", x=0.5, title=None))
    show_fig(fig, key=f"trend_new_repeat_{grup}")

    with st.expander("Lihat tabel New vs Repeat per bulan"):
        tbl = piv.copy()
        tbl["Total Customer Aktif"] = tbl.sum(axis=1)
        tbl["% Repeat"] = tbl["Repeat Customer"] / tbl["Total Customer Aktif"].replace(0, np.nan) * 100
        tbl.insert(0, "Bulan", tbl.index.strftime("%b %Y"))
        show_df(tbl.reset_index(drop=True), column_config={
            "% Repeat": st.column_config.NumberColumn(format="%.1f%%")})
    cap = ("New = pelanggan yang bulan pembelian pertamanya (First Buy) sama dengan bulan tersebut • "
           "Repeat = pelanggan aktif yang First Buy-nya di bulan sebelumnya.")
    if grup == "Pelanggan Industri":
        cap += f" Pelanggan industri = daftar di sheet {SHEET_PEL} ({fmt_idn(len(pel_set))} nama)."
    if n_fallback:
        cap += (f" ⚠️ {fmt_idn(n_fallback)} pelanggan tidak punya First Buy, sehingga memakai tanggal "
                "transaksi pertama di sheet sales.")
    st.caption(cap)


# =============================================================================
# HALAMAN 1 - REPORT ALL SALES
# =============================================================================
def recon_panel(pj, df, recon, filters_active):
    """Panel bantu untuk mencocokkan total dashboard dengan Google Sheet."""
    with st.expander("🔍 Cek kesesuaian total dengan Google Sheet"):
        r = (recon or {}).get("pj") or {}
        tot_all = float(pj["Penjualan"].sum())
        tot_retur = float(pj.loc[pj["Is Retur"], "Penjualan"].sum())
        na = "- (klik 🔄 Refresh data di sidebar)"
        rows = [
            ("Baris data terbaca dari sheet", fmt_idn(r["baris_dibaca"]) if "baris_dibaca" in r else na),
            ("Baris dibuang karena kolom Tanggal kosong/tidak valid",
             f"{fmt_idn(r['baris_tanggal_invalid'])} baris • Σ Penjualan {fmt_rp_full(r['sum_tanggal_invalid'])}"
             if "baris_tanggal_invalid" in r else na),
            ("Sel teks (bukan angka) di kolom Penjualan → dihitung 0",
             (f"{fmt_idn(r['teks_nonangka'])} sel" + (f" • contoh: {', '.join(r['contoh_teks'])}" if r.get("contoh_teks") else ""))
             if "teks_nonangka" in r else na),
            ("Σ Penjualan semua baris yang dipakai dashboard", fmt_rp_full(tot_all)),
            ("   ↳ dari baris retur (ikut dihitung)", fmt_rp_full(tot_retur)),
            ("   ↳ dari baris bukan retur", fmt_rp_full(tot_all - tot_retur)),
            ("Total Omzet Exclude di KPI (setelah filter)", fmt_rp_full(df["Omzet Exclude"].sum())),
            ("Filter Brand/Tahun/Bulan/Kategori aktif?", "Ya - total KPI hanya sebagian data" if filters_active else "Tidak"),
        ]
        show_df(pd.DataFrame(rows, columns=["Item", "Nilai"]))
        tipe = (pj.groupby("Tipe Transaksi")
                  .agg(Baris=("Penjualan", "size"), Total_Penjualan=("Penjualan", "sum"), Dianggap_Retur=("Is Retur", "max"))
                  .reset_index().sort_values("Total_Penjualan", ascending=False))
        tipe.columns = ["Tipe Transaksi", "Baris", "Σ Penjualan", "Dianggap retur"]
        show_df(tipe)
        st.caption("Cara cek: di Google Sheet, hitung SUM kolom Penjualan (tanpa filter). "
                   "Angkanya harus sama dengan **Σ Penjualan semua baris** ditambah baris yang dibuang karena tanggal. "
                   "Omzet menjumlahkan semua baris termasuk retur, jadi selisih ke KPI hanya berasal dari filter. "
                   "Include PPN pada KPI adalah perkiraan (Penjualan × (1 + PPN)), bukan kolom Total Harga di sheet.")


def page_report_all(pj, sales, omzet_type, recon=None, first_map=None, n_fallback=0, pel=None):
    """omzet_type: 'Include' atau 'Exclude'. pj sudah diproses build_pj()."""
    st.title("📈 Report All Sales")
    ocol, label = f"Omzet {omzet_type}", f"{omzet_type} PPN"
    if not require(pj, PJ_REQUIRED, SHEET_PJ):
        return

    # ---- Filter ----
    c1, c2, c3, c4 = st.columns(4)
    sel_brand = c1.multiselect("Brand", sorted(pj["Brand"].unique()), placeholder="Semua brand")
    sel_year = c2.multiselect("Tahun", sorted(pj["Tahun"].unique()), placeholder="Semua tahun")
    sel_month = c3.multiselect("Bulan", sorted(pj["Bulan"].unique()), placeholder="Semua bulan",
                               format_func=lambda m: MONTHS_ID[int(m) - 1])
    sel_cat = c4.multiselect("Kategori", sorted(pj["Kategori Barang"].unique()), placeholder="Semua kategori")

    df = apply_filters(pj, sel_brand, sel_year, sel_month, sel_cat)
    if df.empty:
        st.warning("Tidak ada data untuk filter yang dipilih.")
        return

    # Data pelanggan/kota hanya ada di sheet DASHBOARD STREAMLIT
    sales_ok = sales is not None and {"Pelanggan", "Kategori Pelanggan", "Kota", "QTY",
                                      "Penjualan", "Total Harga"}.issubset(sales.columns)
    sdf = apply_filters(sales, sel_brand, sel_year, sel_month, sel_cat) if sales_ok else None
    scol = "Total Harga" if omzet_type == "Include" else "Penjualan"

    # ---- KPI ----
    k1, k2, k3, k4 = st.columns(4)
    inc, exc = df["Omzet Include"].sum(), df["Omzet Exclude"].sum()
    k1.metric("Total Omzet (Include PPN)", fmt_rp(inc), help=fmt_rp_full(inc))
    k2.metric("Total Omzet (Exclude PPN)", fmt_rp(exc), help=fmt_rp_full(exc))
    k3.metric("Total QTY", fmt_idn(df["QTY Jual"].sum()))
    k4.metric("Total Customer", fmt_idn(sdf["Pelanggan"].nunique()) if sdf is not None else "-",
              help=f"Dihitung dari sheet {SHEET_SALES} karena sheet {SHEET_PJ} tidak punya data pelanggan.")
    ### st.caption(f"Include PPN = Penjualan × (1 + PPN). Omzet menghitung semua baris termasuk retur. Total Customer, Kategori Pelanggan, "
    ###      f"Kota & Peta memakai sheet {SHEET_SALES} (sheet {SHEET_PJ} tidak punya kolom pelanggan/kota).")
    ### recon_panel(pj, df, recon, bool(sel_brand or sel_year or sel_month or sel_cat))
    st.divider()

    # ---- Trend ----
    st.subheader("Trend Penjualan by Omzet")
    mode = st.radio("Granularitas", ["Bulanan", "Harian"], horizontal=True, key="trend_mode")
    if mode == "Bulanan":
        grp = df["Tanggal"].dt.to_period("M").dt.to_timestamp()
    else:
        grp = df["Tanggal"].dt.normalize()
    trend = df.groupby(grp)[[ocol, "QTY Jual"]].sum().reset_index()
    trend.columns = ["Periode", "Omzet", "QTY"]
    fig = px.line(trend, x="Periode", y="Omzet", markers=True, hover_data={"QTY": ":,.0f", "Omzet": ":,.0f"},
                  labels={"Omzet": f"Omzet ({label})"})
    fig.update_layout(margin=dict(l=10, r=10, t=20, b=10), height=380)
    show_fig(fig, key="trend_omzet")

    # ---- New vs Repeat Customer ----
    if sdf is not None and not sdf.empty:
        render_new_repeat(sdf, first_map, n_fallback, pel)
    else:
        st.info(f"Trend New vs Repeat Customer membutuhkan sheet {SHEET_SALES} "
                "(tidak tersedia / kosong untuk filter ini).")

    # ---- Top SKU ----
    topn = st.slider("Jumlah Top SKU / Brand yang ditampilkan", 5, 30, 10)
    sku = df.groupby("Nama Barang", as_index=False).agg(Omzet=(ocol, "sum"), QTY=("QTY Jual", "sum"))
    a, b = st.columns(2)
    with a:
        show_fig(hbar(sku.nlargest(topn, "Omzet"), "Omzet", "Nama Barang",
                      f"Top {topn} SKU by Omzet ({label})", color="#1f77b4"), key="sku_omzet")
    with b:
        show_fig(hbar(sku.nlargest(topn, "QTY"), "QTY", "Nama Barang",
                      f"Top {topn} SKU by QTY", color="#ff7f0e"), key="sku_qty")

    # ---- Kategori pelanggan & Brand ----
    a, b = st.columns(2)
    with a:
        if sdf is not None and not sdf.empty:
            kp = sdf.groupby("Kategori Pelanggan", as_index=False)[scol].sum()
            fig = px.pie(kp, names="Kategori Pelanggan", values=scol, hole=0.55,
                         title=f"Kategori Pelanggan by Omzet ({label})")
            fig.update_traces(textinfo="percent+label", hovertemplate="%{label}<br>Rp %{value:,.0f}<br>%{percent}")
            fig.update_layout(margin=dict(l=10, r=10, t=50, b=10), height=420, showlegend=False)
            show_fig(fig, key="donut_kat")
        else:
            st.info(f"Kategori Pelanggan membutuhkan sheet {SHEET_SALES} (tidak tersedia / kosong untuk filter ini).")
    with b:
        br = df.groupby("Brand", as_index=False)["QTY Jual"].sum().rename(columns={"QTY Jual": "QTY"})
        show_fig(hbar(br.nlargest(topn, "QTY"), "QTY", "Brand", f"Top {min(topn, len(br))} Brand by QTY",
                      color="#2ca02c", height=420), key="brand_qty")

    # ---- Pivot kota & Peta (sheet DASHBOARD STREAMLIT) ----
    if sdf is None or sdf.empty:
        st.info(f"Pivot Kota dan Peta membutuhkan sheet {SHEET_SALES} (tidak tersedia / kosong untuk filter ini).")
        return
    st.subheader("Top Kota by Omzet & QTY")
    ### st.caption(f"Sumber: sheet {SHEET_SALES} (kolom {scol})")
    kota = sdf.groupby("Kota", as_index=False).agg(Omzet=(scol, "sum"), QTY=("QTY", "sum"),
                                                    Customer=("Pelanggan", "nunique"))
    kota["Kontribusi Omzet (%)"] = kota["Omzet"] / kota["Omzet"].sum() * 100
    kota = kota.sort_values("Omzet", ascending=False)
    show_df(kota, height=420, column_config={
        "Omzet": st.column_config.ProgressColumn(f"Omzet ({label})", format="%.0f", min_value=0,
                                                 max_value=float(max(kota["Omzet"].max(), 1))),
        "QTY": st.column_config.NumberColumn("QTY", format="%.0f"),
        "Customer": st.column_config.NumberColumn("Customer", format="%d"),
        "Kontribusi Omzet (%)": st.column_config.NumberColumn(format="%.1f%%"),
    })

    st.subheader("Peta Sebaran QTY & Omzet")
    render_map(sdf, scol, label)


# =============================================================================
# HALAMAN 2 - CUSTOMER INDUSTRI
# =============================================================================
def page_customer_industri(dp, sales, pel, omzet_col, omzet_label):
    st.title("🏭 Customer Industri")
    if not require(dp, ["Pelanggan", "Kategori Pelanggan", "Kota", "QTY", "Omzet Exclude"], SHEET_DP):
        return
    if "Keterangan" not in dp.columns:
        st.error(f"Kolom **Keterangan** tidak ditemukan di sheet **{SHEET_DP}**. Pastikan kolomnya ada, "
                 "lalu klik 🔄 Refresh data di sidebar.")
        return

    # ---- Customer industri = kolom Keterangan KOSONG / spasi. Terisi (mis. "-") = pelanggan umum ----
    dp = dp.copy()
    is_ind = is_blank(dp["Keterangan"])
    umum = dp[~is_ind]
    dp = dp[is_ind]
    if dp.empty:
        st.warning("Tidak ada pelanggan dengan Keterangan kosong di sheet DP STREAMLIT.")
        return

    pel_set = set()
    if pel is not None and "Pelanggan" in pel.columns:
        pel_set = set(norm_name(pel["Pelanggan"]))

    # ---- Filter ----
    c1, c2, c3 = st.columns(3)
    sel_kat = c1.multiselect("Kategori Pelanggan", sorted(dp["Kategori Pelanggan"].unique()), placeholder="Semua")
    sel_kota = c2.multiselect("Kota", sorted(dp["Kota"].unique()), placeholder="Semua")
    only_pel = c3.checkbox("Batasi juga ke pelanggan yang ada di sheet PELANGGAN", value=False,
                           disabled=not pel_set)
    df = dp
    if sel_kat:
        df = df[df["Kategori Pelanggan"].isin(sel_kat)]
    if sel_kota:
        df = df[df["Kota"].isin(sel_kota)]
    if only_pel:
        df = df[norm_name(df["Pelanggan"]).isin(pel_set)]
    if df.empty:
        st.warning("Tidak ada data untuk filter yang dipilih.")
        return

    # Daftar customer industri untuk bagian penjualan (tidak terpengaruh filter kategori/kota)
    industri = set(norm_name(dp["Pelanggan"]))
    if only_pel:
        industri &= pel_set

    # ---- KPI ----
    k1, k2, k3 = st.columns(3)
    k1.metric("Total Customer", fmt_idn(df["Pelanggan"].nunique()))
    k2.metric("Total QTY", fmt_idn(df["QTY"].sum()))
    k3.metric("Total Omzet (Exclude PPN)", fmt_rp(df["Omzet Exclude"].sum()), help=fmt_rp_full(df["Omzet Exclude"].sum()))
    st.divider()

    cust = df.groupby("Pelanggan", as_index=False).agg(
        **{"Kategori Pelanggan": ("Kategori Pelanggan", "first"), "Kota": ("Kota", "first"),
           "QTY": ("QTY", "sum"), "Omzet": ("Omzet Exclude", "sum")})
    topn = st.slider("Jumlah Top yang ditampilkan (Pelanggan, Kategori, Kota)", 5, 30, 10, key="top_cust")

    # ---- Pelanggan by QTY & Omzet ----
    st.subheader("Pelanggan by QTY & Omzet")
    a, b = st.columns(2)
    with a:
        show_fig(hbar(cust.nlargest(topn, "QTY"), "QTY", "Pelanggan", f"Top {topn} Pelanggan by QTY",
                      color="#ff7f0e"), key="cust_qty")
    with b:
        show_fig(hbar(cust.nlargest(topn, "Omzet"), "Omzet", "Pelanggan",
                      f"Top {topn} Pelanggan by Omzet (Exclude PPN)", color="#1f77b4"), key="cust_omzet")

    # ---- Kategori pelanggan ----
    # ---- Kategori pelanggan (ikut slider Top yang sama) ----
    kq = df.groupby("Kategori Pelanggan", as_index=False)["QTY"].sum()
    show_fig(hbar(kq.nlargest(topn, "QTY"), "QTY", "Kategori Pelanggan",
                  f"Top {min(topn, len(kq))} Kategori Pelanggan by QTY", color="#9467bd"), key="kat_qty")

    # ---- Kategori pelanggan by kota (lebar penuh) ----
    kota_qty = df.groupby("Kota")["QTY"].sum()
    top_kota = kota_qty.nlargest(topn).index
    kk = df[df["Kota"].isin(top_kota)].groupby(["Kota", "Kategori Pelanggan"], as_index=False)["QTY"].sum()
    fig = px.bar(kk, x="Kota", y="QTY", color="Kategori Pelanggan", barmode="stack",
                 title=f"Kategori Pelanggan by Top {min(topn, len(kota_qty))} Kota dan QTY")
    fig.update_layout(margin=dict(l=10, r=10, t=50, b=10), height=450, xaxis_title=None)
    show_fig(fig, key="kat_kota")

    # ---- Bagian penjualan pelanggan industri ----
    st.divider()
    st.subheader("Penjualan Pelanggan Industri")
    if not industri:
        st.warning("Tidak ada customer industri (Keterangan kosong) yang bisa dicocokkan, bagian ini tidak ditampilkan.")
        return
    if not require(sales, ["Pelanggan", "Brand", "Nama Barang", "QTY", "Total Harga", "Penjualan"], SHEET_SALES):
        return
    si = sales[norm_name(sales["Pelanggan"]).isin(industri)]
    if si.empty:
        st.warning("Tidak ada transaksi yang cocok. Pastikan penulisan nama pelanggan di sheet DP STREAMLIT "
                   "sama dengan sheet DASHBOARD STREAMLIT.")
        return

    brand = si.groupby("Brand", as_index=False).agg(Omzet=(omzet_col, "sum"), QTY=("QTY", "sum"))
    top3 = brand.nlargest(3, "Omzet")
    st.markdown("**🏆 Top 3 Merk yang sering dibeli (by Omzet)**")
    cols = st.columns(3)
    medals = ["🥇", "🥈", "🥉"]
    total_om = brand["Omzet"].sum()
    for i, (_, r) in enumerate(top3.iterrows()):
        cols[i].metric(f"{medals[i]} {r['Brand']}", fmt_rp(r["Omzet"]),
                       help=f"QTY {fmt_idn(r['QTY'])}")
        cols[i].caption(f"{r['Omzet'] / total_om * 100:.1f}% dari omzet industri • QTY {fmt_idn(r['QTY'])}")
    a, b = st.columns(2)
    with a:
        fig = hbar(top3, "Omzet", "Brand", f"Top 3 Brand by Omzet ({omzet_label})", color="#d62728", height=300)
        show_fig(fig, key="ind_brand")
    with b:
        sku = si.groupby("Nama Barang", as_index=False).agg(Omzet=(omzet_col, "sum"), QTY=("QTY", "sum"))
        show_fig(hbar(sku.nlargest(5, "Omzet"), "Omzet", "Nama Barang",
                      f"Top 5 SKU by Omzet ({omzet_label})", color="#17becf", height=300), key="ind_sku")


# =============================================================================
# HALAMAN 3 - PERTUMBUHAN REVENUE
# =============================================================================
def period_metrics(d):
    sold = d[d["QTY Jual"] > 0]
    qty = d["QTY Jual"].sum()
    return {
        "Omzet Include": d["Omzet Include"].sum(),
        "Omzet Exclude": d["Omzet Exclude"].sum(),
        "QTY Terjual": qty,
        "SKU Aktif": sold["Kode"].nunique(),
        "Omzet Retur Include": d.loc[d["Is Retur"], "Omzet Include"].sum(),
        "Omzet Retur Exclude": d.loc[d["Is Retur"], "Omzet Exclude"].sum(),
        "Retur (QTY)": d["QTY Retur"].sum(),
        "Retur (Jumlah Transaksi)": int(d["Is Retur"].sum()),
        "Rasio Retur (% QTY)": (d["QTY Retur"].sum() / qty * 100) if qty else 0.0,
    }


def page_growth(pj, omzet_type, ppn_rate):
    """omzet_type: 'Include' atau 'Exclude'. pj sudah diproses build_pj()."""
    st.title("🚀 Pertumbuhan Revenue")
    ### st.caption(f"Sumber: sheet {SHEET_PJ} (kolom Penjualan) • Omzet pada grafik: **{omzet_type} PPN**")
    if not require(pj, PJ_REQUIRED, SHEET_PJ):
        return
    df = pj
    ### st.caption(f"Omzet Include dihitung dari Penjualan × (1 + PPN {ppn_rate:.0f}%). "
    ###           "Omzet menghitung semua baris termasuk retur; pengaturan retur di sidebar hanya memengaruhi QTY.")
    ocol = f"Omzet {omzet_type}"

    # ---- Pilih periode ----
    dmin, dmax = df["Tanggal"].min().date(), df["Tanggal"].max().date()
    clamp = lambda d: min(max(d, dmin), dmax)
    p2_s, p2_e = dmax.replace(day=1), dmax
    prev_end = p2_s - timedelta(days=1)
    p1_s, p1_e = clamp(prev_end.replace(day=1)), clamp(prev_end)

    st.markdown("**Pilih rentang tanggal**")
    ca, cb = st.columns(2)
    r1 = ca.date_input("Periode 1 (pembanding)", value=(p1_s, p1_e), min_value=dmin, max_value=dmax, key="p1")
    r2 = cb.date_input("Periode 2 (yang dianalisis)", value=(p2_s, p2_e), min_value=dmin, max_value=dmax, key="p2")
    if not (isinstance(r1, (tuple, list)) and len(r1) == 2 and isinstance(r2, (tuple, list)) and len(r2) == 2):
        st.info("Pilih tanggal awal dan akhir untuk kedua periode.")
        return

    def slice_p(rng):
        d = df["Tanggal"].dt.date
        return df[(d >= rng[0]) & (d <= rng[1])]

    d1, d2 = slice_p(r1), slice_p(r2)
    lbl1 = f"Periode 1 ({r1[0]:%d %b %y} – {r1[1]:%d %b %y})"
    lbl2 = f"Periode 2 ({r2[0]:%d %b %y} – {r2[1]:%d %b %y})"
    if d1.empty and d2.empty:
        st.warning("Tidak ada data pada kedua periode.")
        return
    m1, m2 = period_metrics(d1), period_metrics(d2)

    # ---- KPI ----
    k1, k2, k3, k4 = st.columns(4)
    dm = pct_change(m2[ocol], m1[ocol])
    k1.metric(f"Omzet {omzet_type} PPN", fmt_rp(m2[ocol]), None if pd.isna(dm) else f"{dm:+.1f}%",
              help=f"Periode 1: {fmt_rp_full(m1[ocol])}\nPeriode 2: {fmt_rp_full(m2[ocol])}")
    ds = pct_change(m2["SKU Aktif"], m1["SKU Aktif"])
    k2.metric("SKU Aktif", fmt_idn(m2["SKU Aktif"]), None if pd.isna(ds) else f"{ds:+.1f}%",
              help=f"Periode 1: {fmt_idn(m1['SKU Aktif'])} SKU")
    dq = pct_change(m2["QTY Terjual"], m1["QTY Terjual"])
    k3.metric("QTY Terjual", fmt_idn(m2["QTY Terjual"]), None if pd.isna(dq) else f"{dq:+.1f}%",
              help=f"Periode 1: {fmt_idn(m1['QTY Terjual'])}")
    dr = pct_change(m2["Retur (QTY)"], m1["Retur (QTY)"])
    k4.metric("Retur (QTY)", fmt_idn(m2["Retur (QTY)"]), None if pd.isna(dr) else f"{dr:+.1f}%",
              delta_color="inverse", help=f"Periode 1: {fmt_idn(m1['Retur (QTY)'])}")
    st.divider()

    # ---- Tabel komparasi ----
    st.subheader("Tabel Komparasi Periode 1 vs Periode 2")
    rows = []
    for name in m1:
        a, b = m1[name], m2[name]
        if name.startswith("Omzet"):
            f = fmt_rp_full
        elif "%" in name:
            f = lambda v: f"{v:.2f}%"
        else:
            f = lambda v: fmt_idn(v)
        diff = b - a
        rows.append({"Metrik": name, lbl1: f(a), lbl2: f(b),
                     "Selisih": (f(diff) if "%" not in name else f"{diff:+.2f} poin"),
                     "Selisih (%)": "—" if "%" in name else fmt_pct(pct_change(b, a))})
    show_df(pd.DataFrame(rows))

    # ---- Brand dominan ----
    st.subheader("Merk Dominan by Omzet")
    b1 = d1.groupby("Brand")[ocol].sum().rename(lbl1)
    b2 = d2.groupby("Brand")[ocol].sum().rename(lbl2)
    bb = pd.concat([b1, b2], axis=1).fillna(0)
    top_b = bb.assign(_m=bb.max(axis=1)).nlargest(8, "_m").drop(columns="_m")
    c1, c2 = st.columns([1, 2])
    with c1:
        for lbl, s in [(lbl1, b1), (lbl2, b2)]:
            if len(s) and s.sum() != 0:
                nm = s.idxmax()
                st.metric(f"Dominan • {lbl.split(' (')[0]}", nm, f"{s.max() / s.sum() * 100:.1f}% dari omzet",
                          delta_color="off")
    with c2:
        long = top_b.reset_index().melt(id_vars="Brand", var_name="Periode", value_name="Omzet")
        fig = px.bar(long, x="Brand", y="Omzet", color="Periode", barmode="group",
                     title=f"Top Brand by Omzet ({omzet_type} PPN)")
        fig.update_layout(margin=dict(l=10, r=10, t=50, b=10), height=380, xaxis_title=None,
                          legend=dict(orientation="h", y=-0.2))
        show_fig(fig, key="g_brand")

    # ---- Trend 2 periode ----
    st.subheader("Trend Penjualan by Omzet (Perbandingan 2 Periode)")
    cum = st.checkbox("Tampilkan kumulatif", value=False)

    def daily(d, rng):
        idx = pd.date_range(rng[0], rng[1])
        s = d.groupby(d["Tanggal"].dt.normalize())[ocol].sum().reindex(idx, fill_value=0)
        return s.cumsum() if cum else s

    fig = go.Figure()
    for s, lbl, color in [(daily(d1, r1), lbl1, "#9ca3af"), (daily(d2, r2), lbl2, "#1f77b4")]:
        fig.add_trace(go.Scatter(
            x=list(range(1, len(s) + 1)), y=s.values, mode="lines+markers", name=lbl,
            line=dict(color=color, width=3), customdata=s.index.strftime("%d %b %Y"),
            hovertemplate="Hari ke-%{x} (%{customdata})<br>Rp %{y:,.0f}<extra>" + lbl.split(" (")[0] + "</extra>"))
    fig.update_layout(xaxis_title="Hari ke-", yaxis_title=f"Omzet ({omzet_type} PPN)", height=400,
                      margin=dict(l=10, r=10, t=20, b=10), legend=dict(orientation="h", y=1.12))
    show_fig(fig, key="g_trend")

    # ---- Top 5 SKU periode 2 ----
    sk1 = d1.groupby("Nama Barang")[ocol].sum().rename("P1")
    sk2 = d2.groupby("Nama Barang")[ocol].sum().rename("P2")
    sk = pd.concat([sk1, sk2], axis=1).fillna(0).reset_index().rename(columns={"index": "Nama Barang"})
    sk["Selisih"] = sk["P2"] - sk["P1"]
    sk["Selisih (%)"] = np.where(sk["P1"] > 0, sk["Selisih"] / sk["P1"].replace(0, np.nan) * 100, np.nan)

    st.subheader("Top 5 SKU by Omzet (Periode 2)")
    t5 = sk.nlargest(5, "P2")
    a, b = st.columns(2)
    with a:
        show_fig(hbar(t5, "P2", "Nama Barang", f"Top 5 SKU • {lbl2}", color="#1f77b4", height=330), key="g_top5")
    with b:
        show_df(t5.rename(columns={"P1": "Omzet P1", "P2": "Omzet P2"}), column_config={
            "Omzet P1": st.column_config.NumberColumn(format="%.0f"),
            "Omzet P2": st.column_config.NumberColumn(format="%.0f"),
            "Selisih": st.column_config.NumberColumn(format="%.0f"),
            "Selisih (%)": st.column_config.NumberColumn(format="%.1f%%")})

    # ---- SKU naik & turun ----
    st.subheader("Top 5 SKU Meningkat & Menurun (Periode 2 vs Periode 1)")
    naik = sk[sk["Selisih"] > 0].nlargest(5, "Selisih")
    turun = sk[sk["Selisih"] < 0].nsmallest(5, "Selisih")
    cfg = {"P1": st.column_config.NumberColumn("Omzet P1", format="%.0f"),
           "P2": st.column_config.NumberColumn("Omzet P2", format="%.0f"),
           "Selisih": st.column_config.NumberColumn(format="%.0f"),
           "Selisih (%)": st.column_config.NumberColumn(format="%.1f%%")}
    a, b = st.columns(2)
    with a:
        st.markdown("**📈 Top 5 SKU Meningkat**")
        if naik.empty:
            st.info("Tidak ada SKU yang meningkat.")
        else:
            show_fig(hbar(naik, "Selisih", "Nama Barang", "Kenaikan Omzet", color="#2ca02c", height=330), key="g_naik")
            show_df(naik, column_config=cfg)
    with b:
        st.markdown("**📉 Top 5 SKU Menurun**")
        if turun.empty:
            st.info("Tidak ada SKU yang menurun.")
        else:
            show_fig(hbar(turun, "Selisih", "Nama Barang", "Penurunan Omzet", ascending=False,
                          color="#d62728", height=330), key="g_turun")
            show_df(turun, column_config=cfg)


# =============================================================================
# MAIN
# =============================================================================
def main():
    st.sidebar.title("📊 Dashboard Penjualan")
    page = st.sidebar.radio("Halaman", ["Report All Sales", "Customer Industri", "Pertumbuhan Revenue"])
    st.sidebar.divider()

    creds_info, sheet_id = get_gcp_credentials_info(), get_spreadsheet_id()
    gs_ready = bool(creds_info and sheet_id)
    source = st.sidebar.radio("Sumber data", ["Google Sheets", "Upload Excel"],
                              index=0 if gs_ready else 1)

    if source == "Google Sheets":
        if not gs_ready:
            st.error("Kredensial Google belum dikonfigurasi. Isi `.streamlit/secrets.toml` "
                     "dengan `[gsheet] spreadsheet_id` dan `[gcp_service_account]` "
                     "(lihat petunjuk di bagian atas file ini).")
            st.stop()
        if st.sidebar.button("🔄 Refresh data"):
            clear_gsheet_cache(sheet_id)
        try:
            data = load_gsheet(sheet_id, creds_info)
        except Exception as e:
            st.error(f"Gagal mengambil data dari Google Sheets: {e}")
            st.caption("Cek: (1) Google Sheets API sudah di-enable di project Google Cloud, "
                       "(2) Sheet sudah di-share ke email service account, (3) spreadsheet_id benar.")
            st.stop()
        st.sidebar.caption(f"Data diperbarui: {data['_loaded_at']:%d %b %Y %H:%M} "
                           f"(auto-refresh {GSHEET_CACHE_TTL // 60} menit)")
        with st.sidebar.expander("Detail pengambilan data"):
            for n, (rows, sec) in data.get("_timings", {}).items():
                st.caption(f"{n}: {rows:,} baris • {sec} dtk")
    else:
        uploaded = st.sidebar.file_uploader("Upload file Excel", type=["xlsx", "xlsm"])
        file_bytes = None
        if uploaded is not None:
            file_bytes = uploaded.getvalue()
        elif os.path.exists(DEFAULT_FILE):
            with open(DEFAULT_FILE, "rb") as f:
                file_bytes = f.read()
            st.sidebar.caption(f"Memakai file: `{DEFAULT_FILE}`")
        if file_bytes is None:
            st.info(f"Upload file Excel di sidebar, atau letakkan `{DEFAULT_FILE}` di folder script ini.")
            st.stop()
        data = load_excel(file_bytes)

    st.sidebar.divider()
    st.sidebar.markdown("**Tipe Omzet**")
    omzet_choice = st.sidebar.radio("Tipe omzet", list(OMZET_OPTIONS.keys()), label_visibility="collapsed")
    omzet_col, omzet_label = OMZET_OPTIONS[omzet_choice]
    ppn = st.sidebar.number_input("Tarif PPN (%) — halaman 1 & 3", 0.0, 30.0, 11.0, 0.5,
                                  help="Sheet PENJUALAN PERBARANG hanya punya kolom Penjualan (Exclude). "
                                       "Omzet Include dihitung = Penjualan × (1 + PPN).")

    # Pengaturan retur untuk sheet PENJUALAN PERBARANG (dipakai halaman 1 & 3)
    pj_raw = data["pj"]
    retur_types = []
    if pj_raw is not None and "Tipe Transaksi" in pj_raw.columns:
        tipe_opts = sorted(pj_raw["Tipe Transaksi"].unique())
        default_retur = [t for t in tipe_opts if "RETUR" in t.upper() or "RETURN" in t.upper()]
        with st.sidebar.expander("⚙️ Pengaturan retur (hanya untuk QTY)"):
            retur_types = st.multiselect("Tipe Transaksi yang dianggap RETUR", tipe_opts, default=default_retur,
                                         help="Omzet tetap menghitung semua baris. Pengaturan ini hanya memisahkan "
                                              "QTY terjual dan QTY retur.")
    pj = build_pj(pj_raw, data["sales"], ppn, retur_types)
    omzet_type = "Include" if omzet_col == "Total Harga" else "Exclude"

    if page == "Report All Sales":
        first_map, n_fallback = build_first_buy(data["sales"], data["dp"], data["pel"])
        page_report_all(pj, data["sales"], omzet_type, data.get("_recon"), first_map, n_fallback, data["pel"])
    elif page == "Customer Industri":
        page_customer_industri(data["dp"], data["sales"], data["pel"], omzet_col, omzet_label)
    else:
        page_growth(pj, omzet_type, ppn)


if __name__ == "__main__":
    main()
