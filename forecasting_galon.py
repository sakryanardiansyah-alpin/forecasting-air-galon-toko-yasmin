"""
Perbandingan Metode Simple Moving Average (SMA) dan Simple Exponential Smoothing (SES)
untuk Forecasting Volume Pengisian Air Galon Harian pada Toko Yasmin.

Capstone Project (Scientific Method) - D3 Teknik Informatika, Politeknik Negeri Samarinda
Mitra: PT. MCC Bengalon (Toko Yasmin)

Alur program (mengikuti skenario UAT-1.1 s.d. UAT-1.6):
  1. Pengumpulan & pemahaman data  : membaca seluruh lembar Excel Invoice Air 2026, validasi kolom & Amount = Qty x Price
  2. Persiapan data                : isi tanggal kosong, seragamkan format tanggal & nama produk, agregasi volume harian
  3. Eksplorasi deret waktu        : grafik deret waktu, statistik ringkas, pola per hari dalam minggu
  4. Implementasi & konfigurasi    : SMA (3, 5, 7) dan SES (0,1; 0,2; 0,3; 0,5) pada data latih, pilih MAE terkecil
  5. Pengujian & perbandingan      : prediksi satu hari ke depan pada 21 hari data uji, MAE, MAPE, Lewis, Wilcoxon
  6. Kesimpulan                    : keputusan H0/H1 sesuai aturan keputusan proposal

Cara pakai:
  python forecasting_galon.py --excel "data/Invoice Air 2026.xlsx"
Hasil tersimpan di folder output/.
"""

import argparse
import os
import re
import sys

import matplotlib

matplotlib.use("Agg")
import matplotlib.dates as mdates
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from scipy.stats import wilcoxon

SMA_WINDOWS = [3, 5, 7]
SES_ALPHAS = [0.1, 0.2, 0.3, 0.5]
N_TEST = 21
SIG_LEVEL = 0.05
REQUIRED_COLS = ["No", "Date", "Product Name", "Qty", "Price", "Amount"]

BULAN = {
    "januari": 1, "jan": 1, "january": 1,
    "februari": 2, "feb": 2, "february": 2, "pebruari": 2,
    "maret": 3, "mar": 3, "march": 3, "mater": 3, "mart": 3, "maert": 3,
    "april": 4, "apr": 4,
    "mei": 5, "may": 5,
    "juni": 6, "jun": 6, "june": 6,
    "juli": 7, "jul": 7, "july": 7,
    "agustus": 8, "agu": 8, "agt": 8, "aug": 8, "august": 8,
    "september": 9, "sep": 9, "sept": 9,
    "oktober": 10, "okt": 10, "oct": 10, "october": 10,
    "november": 11, "nov": 11, "nopember": 11,
    "desember": 12, "des": 12, "dec": 12, "december": 12,
}
HARI = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu", "Minggu"]


# ----------------------------------------------------------------------------
# 1. Pengumpulan dan pemahaman data
# ----------------------------------------------------------------------------
def norm_col(c):
    return re.sub(r"\s+", " ", str(c)).strip().lower()


def find_header_row(raw):
    """Mencari baris header yang memuat kolom Date dan Qty (header tidak selalu di baris pertama)."""
    for i in range(min(len(raw), 30)):
        vals = [norm_col(v) for v in raw.iloc[i].tolist()]
        if any(v in ("date", "tanggal", "tgl") for v in vals) and any(v in ("qty", "quantity", "jumlah", "jml") for v in vals):
            return i
    return None


def load_excel(path):
    sheets = pd.read_excel(path, sheet_name=None, header=None)
    frames, info = [], []
    alias = {"no": "No", "no.": "No", "date": "Date", "tanggal": "Date", "tgl": "Date",
             "product name": "Product Name", "produk": "Product Name", "nama produk": "Product Name",
             "qty": "Qty", "quantity": "Qty", "jumlah": "Qty", "jml": "Qty",
             "price": "Price", "harga": "Price", "amount": "Amount", "total": "Amount"}
    for name, raw in sheets.items():
        h = find_header_row(raw)
        if h is None:
            info.append((name, 0, "header tidak ditemukan - dilewati"))
            continue
        df = raw.iloc[h + 1:].copy()
        df.columns = [alias.get(norm_col(c), str(c)) for c in raw.iloc[h].tolist()]
        df = df.loc[:, ~df.columns.duplicated()]
        missing = [c for c in REQUIRED_COLS if c not in df.columns]
        if "Qty" not in df.columns:
            info.append((name, 0, f"kolom kurang: {missing} - dilewati"))
            continue
        # baris transaksi = Qty dan Price berupa angka. Baris TOTAL/rekap tidak punya Price,
        # sedangkan nama produk dan tanggal pada baris transaksi boleh kosong (diisi pada tahap persiapan).
        df["Qty"] = pd.to_numeric(df["Qty"], errors="coerce")
        df["Price"] = pd.to_numeric(df.get("Price"), errors="coerce")
        df = df[df["Qty"].notna() & df["Price"].notna()].copy()
        df["Sheet"] = name
        frames.append(df)
        info.append((name, len(df), "kolom lengkap" if not missing else f"kolom kurang: {missing}"))
    data = pd.concat(frames, ignore_index=True)
    return data, info


def validate(data):
    for c in ["Price", "Amount"]:
        data[c] = pd.to_numeric(data.get(c), errors="coerce")
    data["Amount_cek"] = data["Qty"] * data["Price"]
    mismatch = data[(data["Amount"] - data["Amount_cek"]).abs() > 0.5]
    return mismatch


# ----------------------------------------------------------------------------
# 2. Persiapan data
# ----------------------------------------------------------------------------
def parse_tanggal(v, default_year=2026):
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return pd.NaT
    if isinstance(v, (pd.Timestamp,)) or hasattr(v, "year"):
        return pd.Timestamp(v).normalize()
    if isinstance(v, (int, float)):  # serial tanggal Excel
        return (pd.Timestamp("1899-12-30") + pd.Timedelta(days=float(v))).normalize()
    s = str(v).strip().lower()
    if not s or s in ("nan", "-", "none"):
        return pd.NaT
    m = re.match(r"^(\d{1,2})[\s\-/.]+([a-z]+)[\s\-/.,]*(\d{2,4})?$", s)
    if m:
        d, mon, y = m.groups()
        mo = BULAN.get(mon) or BULAN.get(mon[:3])
        if mo:
            y = int(y) if y else default_year
            y = y + 2000 if y < 100 else y
            return pd.Timestamp(year=y, month=mo, day=int(d))
    ts = pd.to_datetime(s, dayfirst=True, errors="coerce")
    return ts.normalize() if not pd.isna(ts) else pd.NaT


def prepare(data):
    log = {}
    data = data.copy()
    data["Tanggal"] = data["Date"].apply(parse_tanggal)
    kosong = data["Date"].isna() | (data["Date"].astype(str).str.strip().isin(["", "-", "nan", "None"]))
    gagal = data["Tanggal"].isna() & ~kosong
    log["tanggal_kosong"] = int(kosong.sum())
    log["tanggal_gagal_dibaca"] = data.loc[gagal, ["Sheet", "Date"]].astype(str).values.tolist()
    # tanggal yang gagal dibaca TIDAK diisi otomatis agar tidak salah masuk ke tanggal lain
    data = data[~gagal].copy()
    # tanggal kosong diisi mengikuti tanggal baris di atasnya (per lembar), sesuai konfirmasi mitra
    data["Tanggal"] = data.groupby("Sheet", sort=False)["Tanggal"].ffill()
    log["tanggal_kosong_sisa"] = int(data["Tanggal"].isna().sum())
    data = data[data["Tanggal"].notna()]

    log["produk_kosong"] = int(data["Product Name"].isna().sum())
    produk_awal = sorted(data["Product Name"].dropna().astype(str).str.strip().unique().tolist())
    # nama produk kosong dianggap Air RO (satu-satunya produk mitra pada data ini)
    data["Product Name"] = data["Product Name"].fillna("AIR RO")
    data["Produk"] = data["Product Name"].astype(str).str.strip().str.upper().replace(
        {r"^AIR\s*R[I]?O$": "Air RO", r"^AIR\s*RIO$": "Air RO"}, regex=True)
    log["produk_awal"] = produk_awal
    log["produk_akhir"] = sorted(data["Produk"].unique().tolist())

    daily = data.groupby("Tanggal")["Qty"].sum().sort_index()
    daily.index.name = "Tanggal"
    daily.name = "Volume"
    full = pd.date_range(daily.index.min(), daily.index.max(), freq="D")
    log["tanggal_tanpa_transaksi"] = [d.strftime("%d-%m-%Y") for d in full.difference(daily.index)]
    return data, daily, log


# ----------------------------------------------------------------------------
# 3. Eksplorasi deret waktu
# ----------------------------------------------------------------------------
def explore(daily, out):
    stats = daily.describe()[["count", "mean", "min", "max", "std"]]
    dow = daily.groupby(daily.index.dayofweek).mean()
    dow.index = [HARI[i] for i in dow.index]

    fig, ax = plt.subplots(figsize=(12, 4))
    ax.plot(daily.index, daily.values, marker="o", ms=3, lw=1)
    ax.set_title("Volume Pengisian Air Galon Harian - Toko Yasmin")
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%d-%m-%Y"))
    ax.set_xlabel("Tanggal")
    ax.set_ylabel("Volume (galon)")
    ax.grid(alpha=0.3)
    fig.tight_layout()
    fig.savefig(os.path.join(out, "01_deret_waktu.png"), dpi=150)
    plt.close(fig)

    fig, ax = plt.subplots(figsize=(7, 4))
    ax.bar(dow.index, dow.values, color="#3b7dd8")
    ax.set_title("Rata-rata Volume Pengisian per Hari dalam Minggu")
    ax.set_ylabel("Rata-rata volume (galon)")
    fig.tight_layout()
    fig.savefig(os.path.join(out, "02_pola_hari.png"), dpi=150)
    plt.close(fig)
    return stats, dow


# ----------------------------------------------------------------------------
# 4. Metode peramalan (prediksi satu hari ke depan)
# ----------------------------------------------------------------------------
def sma_forecast(y, n):
    """F[t] = rata-rata n data aktual sebelum t. NaN jika data belum cukup."""
    y = np.asarray(y, float)
    f = np.full(len(y), np.nan)
    for t in range(n, len(y)):
        f[t] = y[t - n:t].mean()
    return f


def ses_forecast(y, alpha):
    """F[1] = y[0]; F[t+1] = alpha*y[t] + (1-alpha)*F[t]."""
    y = np.asarray(y, float)
    f = np.full(len(y), np.nan)
    f[1] = y[0]
    for t in range(1, len(y) - 1):
        f[t + 1] = alpha * y[t] + (1 - alpha) * f[t]
    return f


def mae(a, f):
    return float(np.mean(np.abs(a - f)))


def mape(a, f):
    a, f = np.asarray(a, float), np.asarray(f, float)
    m = a != 0
    return float(np.mean(np.abs((a[m] - f[m]) / a[m])) * 100)


def lewis(m):
    if m < 10:
        return "Sangat akurat"
    if m < 20:
        return "Baik"
    if m <= 50:
        return "Layak (cukup)"
    return "Tidak akurat"


def run_models(daily, out):
    y = daily.values.astype(float)
    n = len(y)
    n_train = n - N_TEST
    start = max(SMA_WINDOWS)  # evaluasi data latih mulai pengamatan ke-8 (indeks 7)

    rows, fc = [], {}
    for w in SMA_WINDOWS:
        fc[f"SMA-{w}"] = sma_forecast(y, w)
    for a in SES_ALPHAS:
        fc[f"SES-{str(a).replace('.', ',')}"] = ses_forecast(y, a)

    tr = slice(start, n_train)
    te = slice(n_train, n)
    for k, f in fc.items():
        rows.append({
            "Konfigurasi": k,
            "Metode": k.split("-")[0],
            "MAE Latih": mae(y[tr], f[tr]),
            "MAPE Latih (%)": mape(y[tr], f[tr]),
            "MAE Uji": mae(y[te], f[te]),
            "MAPE Uji (%)": mape(y[te], f[te]),
        })
    res = pd.DataFrame(rows)
    res["Kategori Lewis (Uji)"] = res["MAPE Uji (%)"].apply(lewis)

    best_sma = res[res.Metode == "SMA"].sort_values("MAE Latih").iloc[0]["Konfigurasi"]
    best_ses = res[res.Metode == "SES"].sort_values("MAE Latih").iloc[0]["Konfigurasi"]

    test = pd.DataFrame({
        "Tanggal": daily.index[te].strftime("%d-%m-%Y"),
        "Aktual": y[te],
        f"Prediksi {best_sma}": np.round(fc[best_sma][te], 2),
        f"Prediksi {best_ses}": np.round(fc[best_ses][te], 2),
    })
    test[f"Error Abs {best_sma}"] = np.abs(test["Aktual"] - fc[best_sma][te]).round(2)
    test[f"Error Abs {best_ses}"] = np.abs(test["Aktual"] - fc[best_ses][te]).round(2)

    fig, ax = plt.subplots(figsize=(12, 4.5))
    ax.plot(daily.index[te], y[te], marker="o", lw=2, color="black", label="Aktual")
    ax.plot(daily.index[te], fc[best_sma][te], marker="s", ls="--", label=f"Prediksi {best_sma}")
    ax.plot(daily.index[te], fc[best_ses][te], marker="^", ls="--", label=f"Prediksi {best_ses}")
    ax.set_title("Prediksi vs Volume Aktual - 21 Hari Data Uji")
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%d-%m-%Y"))
    ax.set_xlabel("Tanggal")
    ax.set_ylabel("Volume (galon)")
    ax.legend()
    ax.grid(alpha=0.3)
    fig.autofmt_xdate()
    fig.tight_layout()
    fig.savefig(os.path.join(out, "03_prediksi_vs_aktual.png"), dpi=150)
    plt.close(fig)

    full = pd.DataFrame({"Tanggal": daily.index.strftime("%d-%m-%Y"), "Aktual": y,
                         "Bagian": ["Latih"] * n_train + ["Uji"] * N_TEST})
    for k, f in fc.items():
        full[f"Prediksi {k}"] = np.round(f, 2)

    # perkiraan untuk hari berikutnya setelah data terakhir (memakai seluruh data aktual)
    next_day = {}
    for w in SMA_WINDOWS:
        next_day[f"SMA-{w}"] = float(y[-w:].mean())
    for a in SES_ALPHAS:
        k = f"SES-{str(a).replace('.', ',')}"
        next_day[k] = float(a * y[-1] + (1 - a) * fc[k][-1])

    info = {"n": n, "n_train": n_train, "n_eval_train": n_train - start, "full": full, "next_day": next_day,
            "train_range": (daily.index[0], daily.index[n_train - 1]),
            "test_range": (daily.index[n_train], daily.index[-1])}
    return res, best_sma, best_ses, test, info


# ----------------------------------------------------------------------------
# 5 & 6. Uji Wilcoxon dan kesimpulan
# ----------------------------------------------------------------------------
def conclude(res, best_sma, best_ses, test):
    e_sma = test[f"Error Abs {best_sma}"].values
    e_ses = test[f"Error Abs {best_ses}"].values
    # H1: error absolut SES lebih kecil daripada SMA (uji satu sisi)
    if np.allclose(e_ses, e_sma):
        stat, p = 0.0, 1.0  # error identik -> tidak ada perbedaan
    else:
        stat, p = wilcoxon(e_ses, e_sma, alternative="less", zero_method="wilcox")
    r_sma = res.set_index("Konfigurasi").loc[best_sma]
    r_ses = res.set_index("Konfigurasi").loc[best_ses]
    lebih_kecil = (r_ses["MAE Uji"] < r_sma["MAE Uji"]) and (r_ses["MAPE Uji (%)"] < r_sma["MAPE Uji (%)"])
    if lebih_kecil and p < SIG_LEVEL:
        keputusan = "H0 ditolak, H1 diterima: error SES lebih kecil secara signifikan dibandingkan SMA."
        kalimat = "lebih kecil dibandingkan SMA, dan perbedaannya signifikan"
    elif lebih_kecil:
        keputusan = ("H0 tidak ditolak: error SES lebih kecil secara deskriptif, "
                     "tetapi perbedaannya tidak signifikan (p-value >= 0,05).")
        kalimat = "lebih kecil dibandingkan SMA, tetapi perbedaannya tidak signifikan"
    else:
        keputusan = "H1 ditolak: error SES tidak lebih kecil dibandingkan SMA."
        kalimat = "tidak lebih kecil dibandingkan SMA"
    ringkas = (f"Rata-rata prediksi SES ({best_ses}) meleset {r_ses['MAE Uji']:.2f} galon "
               f"({r_ses['MAPE Uji (%)']:.2f}%), {kalimat} "
               f"({best_sma}: {r_sma['MAE Uji']:.2f} galon / {r_sma['MAPE Uji (%)']:.2f}%).")
    return {"stat": float(stat), "p": float(p), "keputusan": keputusan, "ringkas": ringkas,
            "best_mape": float(min(r_sma["MAPE Uji (%)"], r_ses["MAPE Uji (%)"]))}


def fmt_date(d):
    return pd.Timestamp(d).strftime("%d-%m-%Y")


def main():
    ap = argparse.ArgumentParser(description="Forecasting volume pengisian air galon harian (SMA vs SES)")
    ap.add_argument("--excel", default="data/Invoice Air 2026.xlsx", help="path berkas Excel Invoice Air 2026")
    ap.add_argument("--out", default="output", help="folder hasil")
    args = ap.parse_args()

    if not os.path.exists(args.excel):
        sys.exit(f"Berkas tidak ditemukan: {args.excel}\nLetakkan berkas Excel mitra di folder data/ atau gunakan --excel.")
    os.makedirs(args.out, exist_ok=True)

    lines = []
    p = lambda s="": (print(s), lines.append(s))

    # UAT-1.1
    raw, sheet_info = load_excel(args.excel)
    mismatch = validate(raw)
    p("=" * 78)
    p("UAT-1.1  PENGUMPULAN DAN PEMAHAMAN DATA")
    p("=" * 78)
    for name, cnt, ket in sheet_info:
        p(f"  Lembar {name:<20} : {cnt:>4} baris  ({ket})")
    p(f"  Jumlah lembar di berkas  : {len(sheet_info)} (lembar berisi transaksi: {sum(1 for _, c, _ in sheet_info if c > 0)})")
    p(f"  Total baris transaksi    : {len(raw)}")
    p(f"  Total volume (galon)     : {raw['Qty'].sum():,.0f}".replace(",", "."))
    p(f"  Total nominal            : Rp{raw['Amount'].sum():,.0f}".replace(",", "."))
    p(f"  Amount != Qty x Price    : {len(mismatch)} baris")

    # UAT-1.2
    clean, daily, log = prepare(raw)
    p()
    p("UAT-1.2  PERSIAPAN DATA")
    p(f"  Tanggal kosong diisi dari baris di atasnya : {log['tanggal_kosong']} baris")
    if log["tanggal_gagal_dibaca"]:
        p(f"  PERINGATAN - tanggal tidak terbaca (baris dikeluarkan, mohon diperbaiki di Excel): "
          f"{log['tanggal_gagal_dibaca']}")
    p(f"  Nama produk kosong (diisi Air RO)          : {log['produk_kosong']} baris")
    p(f"  Nama produk sebelum diseragamkan           : {log['produk_awal']}")
    p(f"  Nama produk sesudah diseragamkan           : {log['produk_akhir']}")
    p(f"  Jumlah data volume harian                  : {len(daily)} "
      f"({fmt_date(daily.index[0])} s.d. {fmt_date(daily.index[-1])})")
    p(f"  Tanggal tanpa transaksi (tidak diisi nol)  : {log['tanggal_tanpa_transaksi'] or '-'}")
    daily.to_frame().to_csv(os.path.join(args.out, "data_volume_harian.csv"))

    # UAT-1.3
    stats, dow = explore(daily, args.out)
    p()
    p("UAT-1.3  EKSPLORASI DERET WAKTU")
    p(f"  Rata-rata : {stats['mean']:.2f} galon/hari")
    p(f"  Minimum   : {stats['min']:.0f} galon")
    p(f"  Maksimum  : {stats['max']:.0f} galon")
    p("  Rata-rata per hari dalam minggu:")
    for h, v in dow.items():
        p(f"    {h:<7}: {v:.2f}")

    # UAT-1.4 & 1.5
    res, best_sma, best_ses, test, info = run_models(daily, args.out)
    p()
    p("UAT-1.4  IMPLEMENTASI DAN PEMILIHAN KONFIGURASI")
    p(f"  Data latih : {info['n_train']} hari ({fmt_date(info['train_range'][0])} s.d. {fmt_date(info['train_range'][1])})")
    p(f"  Data uji   : {N_TEST} hari ({fmt_date(info['test_range'][0])} s.d. {fmt_date(info['test_range'][1])})")
    p(f"  Evaluasi data latih mulai pengamatan ke-8 : {info['n_eval_train']} pengamatan")
    p()
    p(res.round(2).to_string(index=False))
    p()
    p(f"  SMA terbaik (MAE latih terkecil) : {best_sma}")
    p(f"  SES terbaik (MAE latih terkecil) : {best_ses}")
    res.round(4).to_csv(os.path.join(args.out, "tabel_mae_mape.csv"), index=False)
    test.to_csv(os.path.join(args.out, "prediksi_data_uji.csv"), index=False)
    full = info["full"]
    full.to_csv(os.path.join(args.out, "prediksi_semua_konfigurasi.csv"), index=False)

    concl = conclude(res, best_sma, best_ses, test)
    p()
    p("UAT-1.5  PENGUJIAN DAN PERBANDINGAN (DATA UJI)")
    p(test.to_string(index=False))
    p()
    p(f"  Uji Wilcoxon signed-rank satu sisi ({best_ses} < {best_sma})")
    p(f"  Statistik W = {concl['stat']:.2f} ; p-value = {concl['p']:.4f} ; alpha = {SIG_LEVEL}")
    p(f"  MAPE terbaik = {concl['best_mape']:.2f}% -> kategori '{lewis(concl['best_mape'])}' (Lewis, 1982)")

    p()
    p("UAT-2.4  SAMPEL CEK PERHITUNGAN MANUAL (SMA-3 dan SES-0,3)")
    sampel = full[full["Tanggal"].isin(["03-07-2026", "04-07-2026"])]
    if len(sampel):
        p(sampel[["Tanggal", "Aktual", "Prediksi SMA-3", "Prediksi SES-0,3"]].to_string(index=False))
    else:
        p("  Tanggal 3-4 Juli 2026 tidak ada pada data; lihat prediksi_semua_konfigurasi.csv.")

    p()
    tgl_next = (daily.index[-1] + pd.Timedelta(days=1)).strftime("%d-%m-%Y")
    p(f"PERKIRAAN VOLUME PENGISIAN HARI BERIKUTNYA ({tgl_next})")
    p(f"  {best_sma} : {info['next_day'][best_sma]:.2f} galon (~{round(info['next_day'][best_sma])} galon)")
    p(f"  {best_ses} : {info['next_day'][best_ses]:.2f} galon (~{round(info['next_day'][best_ses])} galon)")
    p("  Penjelasan sederhana: SMA memakai rata-rata beberapa hari terakhir dengan bobot sama,")
    p("  sedangkan SES memakai seluruh data dengan bobot lebih besar untuk hari yang lebih baru.")

    nd = pd.DataFrame({"Konfigurasi": list(info["next_day"].keys()),
                       f"Perkiraan {tgl_next} (galon)": np.round(list(info["next_day"].values()), 2)})
    ringkas = pd.DataFrame({"Keterangan": [
        "SMA terbaik", "SES terbaik", "Statistik Wilcoxon (W)", "p-value Wilcoxon", "MAPE terbaik (%)",
        "Kategori Lewis", "Kesimpulan", "Keputusan"],
        "Nilai": [best_sma, best_ses, round(concl["stat"], 4), round(concl["p"], 4),
                  round(concl["best_mape"], 2), lewis(concl["best_mape"]), concl["ringkas"], concl["keputusan"]]})
    with pd.ExcelWriter(os.path.join(args.out, "hasil_peramalan.xlsx")) as xw:
        daily.to_frame().reset_index().assign(Tanggal=lambda d: d["Tanggal"].dt.strftime("%d-%m-%Y")) \
            .to_excel(xw, sheet_name="Data Harian", index=False)
        res.round(4).to_excel(xw, sheet_name="MAE MAPE", index=False)
        full.to_excel(xw, sheet_name="Prediksi Semua", index=False)
        test.to_excel(xw, sheet_name="Prediksi Data Uji", index=False)
        nd.to_excel(xw, sheet_name="Perkiraan Hari Berikutnya", index=False)
        ringkas.to_excel(xw, sheet_name="Kesimpulan", index=False)

    p()
    p("UAT-1.6  KESIMPULAN")
    p(f"  {concl['ringkas']}")
    p(f"  Keputusan: {concl['keputusan']}")
    p(f"  Batasan  : hasil hanya berdasarkan {info['n']} pengamatan harian dari satu rentang periode "
      f"({fmt_date(daily.index[0])} s.d. {fmt_date(daily.index[-1])}).")

    with open(os.path.join(args.out, "laporan_hasil.txt"), "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines) + "\n")
    print(f"\nSemua hasil tersimpan di folder '{args.out}/'.")


if __name__ == "__main__":
    main()
