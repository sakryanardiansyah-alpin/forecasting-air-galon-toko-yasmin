"""
Aplikasi web (Streamlit) untuk simulasi peramalan volume pengisian air galon harian Toko Yasmin.
Memakai fungsi yang sama dengan forecasting_galon.py, sehingga hasilnya identik.

Menjalankan di laptop:  streamlit run app.py
"""

import io
import re
import tempfile

import numpy as np
import pandas as pd
import streamlit as st

import forecasting_galon as fg

st.set_page_config(page_title="Forecasting Air Galon - Toko Yasmin", page_icon="💧", layout="wide")


def angka(x, d=2):
    """Format angka gaya Indonesia: 1.234,56"""
    s = f"{x:,.{d}f}"
    return s.replace(",", "#").replace(".", ",").replace("#", ".")


@st.cache_data(show_spinner=False)
def proses(file_bytes):
    raw, sheet_info = fg.load_excel(io.BytesIO(file_bytes))
    mismatch = fg.validate(raw)
    clean, daily, log = fg.prepare(raw)
    with tempfile.TemporaryDirectory() as tmp:
        stats, dow = fg.explore(daily, tmp)
        res, best_sma, best_ses, test, info = fg.run_models(daily, tmp)
    concl = fg.conclude(res, best_sma, best_ses, test)
    return raw, sheet_info, mismatch, daily, log, stats, dow, res, best_sma, best_ses, test, info, concl


def buat_excel(daily, res, info, test, concl, best_sma, best_ses, tgl_next):
    nd = pd.DataFrame({"Konfigurasi": list(info["next_day"].keys()),
                       f"Perkiraan {tgl_next} (galon)": np.round(list(info["next_day"].values()), 2)})
    ringkas = pd.DataFrame({"Keterangan": [
        "SMA terbaik", "SES terbaik", "Statistik Wilcoxon (W)", "p-value Wilcoxon", "MAPE terbaik (%)",
        "Kategori Lewis", "Kesimpulan", "Keputusan"],
        "Nilai": [best_sma, best_ses, round(concl["stat"], 4), round(concl["p"], 4),
                  round(concl["best_mape"], 2), fg.lewis(concl["best_mape"]), concl["ringkas"], concl["keputusan"]]})
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        d = daily.to_frame().reset_index()
        d["Tanggal"] = d["Tanggal"].dt.strftime("%d-%m-%Y")
        d.to_excel(xw, sheet_name="Data Harian", index=False)
        res.round(4).to_excel(xw, sheet_name="MAE MAPE", index=False)
        info["full"].to_excel(xw, sheet_name="Prediksi Semua", index=False)
        test.to_excel(xw, sheet_name="Prediksi Data Uji", index=False)
        nd.to_excel(xw, sheet_name="Perkiraan Hari Berikutnya", index=False)
        ringkas.to_excel(xw, sheet_name="Kesimpulan", index=False)
    return buf.getvalue()


# ---------------------------------------------------------------------------
st.title("💧 Forecasting Volume Pengisian Air Galon Harian")
st.caption("Perbandingan Simple Moving Average (SMA) dan Simple Exponential Smoothing (SES) — "
           "Toko Yasmin (PT. MCC Bengalon) · Capstone SM · Sakryan Ardiansyah (246152013)")

with st.sidebar:
    st.header("1. Unggah data")
    up = st.file_uploader("Berkas Excel Invoice Air 2026 (.xlsx)", type=["xlsx"])
    st.info("Berkas hanya diproses selama aplikasi dibuka dan tidak disimpan.", icon="🔒")

if up is None:
    st.subheader("Cara memakai")
    st.markdown(
        "1. Unggah berkas **Excel Invoice Air 2026** di panel kiri.\n"
        "2. Aplikasi membersihkan data, membentuk data harian, lalu menjalankan SMA (jendela 3, 5, 7) "
        "dan SES (alpha 0,1; 0,2; 0,3; 0,5).\n"
        "3. Lihat perkiraan galon untuk besok, perbandingan ketepatan, dan kesimpulan uji hipotesis.\n"
        "4. Unduh seluruh hasil dalam satu berkas Excel."
    )
    st.stop()

try:
    (raw, sheet_info, mismatch, daily, log, stats, dow, res, best_sma, best_ses,
     test, info, concl) = proses(up.getvalue())
except Exception as e:  # noqa: BLE001
    st.error(f"Berkas tidak dapat diproses. Pastikan formatnya sama dengan Invoice Air 2026 "
             f"(kolom No, Date, Product Name, Qty, Price, Amount).\n\nDetail: {e}")
    st.stop()

tgl_next = (daily.index[-1] + pd.Timedelta(days=1))
full = info["full"]

tab_ringkas, tab_data, tab_sim, tab_banding, tab_unduh = st.tabs(
    ["📌 Ringkasan", "🧹 Data", "🔮 Simulasi Metode", "⚖️ Perbandingan & Uji", "⬇️ Unduh Hasil"])

# --- Ringkasan --------------------------------------------------------------
with tab_ringkas:
    st.subheader(f"Perkiraan volume pengisian {tgl_next.strftime('%d-%m-%Y')}")
    c1, c2 = st.columns(2)
    c1.metric(f"Menurut {best_sma}", f"± {round(info['next_day'][best_sma])} galon",
              help=f"Nilai tepat: {angka(info['next_day'][best_sma])} galon")
    c2.metric(f"Menurut {best_ses}", f"± {round(info['next_day'][best_ses])} galon",
              help=f"Nilai tepat: {angka(info['next_day'][best_ses])} galon")
    st.caption("SMA memakai rata-rata beberapa hari terakhir dengan bobot sama, sedangkan SES memakai "
               "seluruh data dengan bobot lebih besar untuk hari yang lebih baru.")
    st.divider()
    st.subheader("Kesimpulan")
    st.write(re.sub(r"(\d)\.(\d)", r"\1,\2", concl["ringkas"]))
    st.success(f"**Keputusan:** {concl['keputusan']}")
    st.caption(f"Batasan: hasil hanya berdasarkan {info['n']} pengamatan harian "
               f"({daily.index[0]:%d-%m-%Y} s.d. {daily.index[-1]:%d-%m-%Y}).")

# --- Data -------------------------------------------------------------------
with tab_data:
    st.subheader("Pengumpulan dan pemahaman data")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Baris transaksi", f"{len(raw)}")
    c2.metric("Total galon", angka(raw["Qty"].sum(), 0))
    c3.metric("Total nominal", "Rp" + angka(raw["Amount"].sum(), 0))
    c4.metric("Amount ≠ Qty × Price", f"{len(mismatch)} baris")
    lembar = pd.DataFrame(sheet_info, columns=["Lembar", "Baris transaksi", "Keterangan"])
    st.dataframe(lembar[lembar["Baris transaksi"] > 0], hide_index=True, width="stretch")

    st.subheader("Persiapan data")
    st.markdown(
        f"- Tanggal kosong diisi dari baris di atasnya: **{log['tanggal_kosong']} baris**\n"
        f"- Nama produk kosong (dianggap Air RO): **{log['produk_kosong']} baris**\n"
        f"- Nama produk {', '.join(log['produk_awal'])} diseragamkan menjadi **Air RO**\n"
        f"- Terbentuk **{len(daily)} data harian** ({daily.index[0]:%d-%m-%Y} s.d. {daily.index[-1]:%d-%m-%Y})\n"
        f"- Tanggal tanpa transaksi (tidak diisi nol): **{', '.join(log['tanggal_tanpa_transaksi']) or '-'}**"
    )
    if log["tanggal_gagal_dibaca"]:
        st.warning(f"Tanggal tidak terbaca (baris dikeluarkan): {log['tanggal_gagal_dibaca']}")

    st.subheader("Eksplorasi deret waktu")
    c1, c2, c3 = st.columns(3)
    c1.metric("Rata-rata", f"{angka(stats['mean'])} galon/hari")
    c2.metric("Minimum", f"{angka(stats['min'], 0)} galon")
    c3.metric("Maksimum", f"{angka(stats['max'], 0)} galon")
    st.line_chart(daily.rename("Volume (galon)"), y_label="Galon", x_label="Tanggal")
    st.caption("Rata-rata volume per hari dalam minggu")
    st.bar_chart(pd.DataFrame({"Hari": dow.index, "Rata-rata (galon)": dow.values}).set_index("Hari"),
                 sort=False, y_label="Galon")

# --- Simulasi ---------------------------------------------------------------
with tab_sim:
    st.subheader("Coba sendiri metode dan parameternya")
    c1, c2 = st.columns([1, 2])
    with c1:
        metode = st.radio("Metode", ["SMA", "SES"], horizontal=True)
        if metode == "SMA":
            w = st.select_slider("Panjang jendela (hari)", options=fg.SMA_WINDOWS, value=fg.SMA_WINDOWS[-1])
            key = f"SMA-{w}"
        else:
            a = st.select_slider("Alpha (α)", options=fg.SES_ALPHAS, value=fg.SES_ALPHAS[0],
                                 format_func=lambda v: str(v).replace(".", ","))
            key = f"SES-{str(a).replace('.', ',')}"
        bagian = st.radio("Tampilkan", ["Data uji (21 hari)", "Seluruh data"], horizontal=True)
        r = res.set_index("Konfigurasi").loc[key]
        st.metric("MAE data uji", f"{angka(r['MAE Uji'])} galon")
        st.metric("MAPE data uji", f"{angka(r['MAPE Uji (%)'])}%", help="Kategori Lewis: " + r["Kategori Lewis (Uji)"])
        st.metric(f"Perkiraan {tgl_next:%d-%m-%Y}", f"{angka(info['next_day'][key])} galon")
    with c2:
        df = full.copy()
        if bagian.startswith("Data uji"):
            df = df[df["Bagian"] == "Uji"]
        chart = pd.DataFrame({"Aktual": df["Aktual"].values, f"Prediksi {key}": df[f"Prediksi {key}"].values},
                             index=pd.to_datetime(df["Tanggal"], format="%d-%m-%Y"))
        st.line_chart(chart, y_label="Galon", x_label="Tanggal")
        st.dataframe(df[["Tanggal", "Aktual", f"Prediksi {key}"]], hide_index=True, width="stretch",
                     height=260)

    with st.expander("Cek perhitungan manual (UAT-2.4): sampel 3–4 Juli 2026"):
        sampel = full[full["Tanggal"].isin(["03-07-2026", "04-07-2026"])]
        if len(sampel):
            st.dataframe(sampel[["Tanggal", "Aktual", "Prediksi SMA-3", "Prediksi SES-0,3"]], hide_index=True)
        else:
            st.write("Tanggal 3–4 Juli 2026 tidak ada pada data ini.")

# --- Perbandingan -----------------------------------------------------------
with tab_banding:
    st.subheader("MAE dan MAPE seluruh konfigurasi")
    st.caption(f"Data latih: {info['n_train']} hari, dievaluasi pada {info['n_eval_train']} pengamatan "
               f"(mulai pengamatan ke-8). Data uji: {fg.N_TEST} hari "
               f"({info['test_range'][0]:%d-%m-%Y} s.d. {info['test_range'][1]:%d-%m-%Y}).")
    tampil = res.drop(columns=["Metode"]).copy()
    for c in ["MAE Latih", "MAPE Latih (%)", "MAE Uji", "MAPE Uji (%)"]:
        tampil[c] = tampil[c].map(angka)
    st.dataframe(tampil, hide_index=True, width="stretch")
    st.write(f"Konfigurasi terbaik (MAE data latih terkecil): **{best_sma}** dan **{best_ses}**.")

    st.subheader(f"{best_sma} vs {best_ses} pada data uji")
    uji = test.copy()
    st.line_chart(pd.DataFrame({"Aktual": uji["Aktual"].values,
                                f"Prediksi {best_sma}": uji[f"Prediksi {best_sma}"].values,
                                f"Prediksi {best_ses}": uji[f"Prediksi {best_ses}"].values},
                               index=pd.to_datetime(uji["Tanggal"], format="%d-%m-%Y")),
                  y_label="Galon", x_label="Tanggal")
    st.dataframe(uji, hide_index=True, width="stretch")

    st.subheader("Uji Wilcoxon signed-rank (satu sisi, α = 0,05)")
    c1, c2, c3 = st.columns(3)
    c1.metric("Statistik W", angka(concl["stat"]))
    c2.metric("p-value", angka(concl["p"], 4))
    c3.metric("MAPE terbaik", f"{angka(concl['best_mape'])}%", help="Kategori Lewis: " + fg.lewis(concl["best_mape"]))
    st.success(f"**Keputusan:** {concl['keputusan']}")

# --- Unduh ------------------------------------------------------------------
with tab_unduh:
    st.subheader("Unduh hasil")
    st.download_button("⬇️ Unduh semua hasil (Excel)",
                       data=buat_excel(daily, res, info, test, concl, best_sma, best_ses, f"{tgl_next:%d-%m-%Y}"),
                       file_name="hasil_peramalan.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.download_button("⬇️ Unduh data harian (CSV)", data=daily.to_frame().to_csv().encode("utf-8"),
                       file_name="data_volume_harian.csv", mime="text/csv")
    st.download_button("⬇️ Unduh tabel MAE/MAPE (CSV)", data=res.round(4).to_csv(index=False).encode("utf-8"),
                       file_name="tabel_mae_mape.csv", mime="text/csv")
