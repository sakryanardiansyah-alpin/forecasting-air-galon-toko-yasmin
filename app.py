"""
Aplikasi web (Streamlit) untuk simulasi peramalan volume pengisian air galon harian Toko Yasmin.
Memakai fungsi yang sama dengan forecasting_galon.py, sehingga hasilnya identik.

Menjalankan di laptop:  streamlit run app.py
"""

import io
import re
import tempfile

import altair as alt
import numpy as np
import pandas as pd
import streamlit as st

import forecasting_galon as fg

st.set_page_config(page_title="Forecasting Air Galon - Toko Yasmin", page_icon="💧", layout="wide")

WARNA = {"Aktual": "#0F172A", "SMA": "#F97316", "SES": "#0284C7"}

st.markdown("""
<style>
.block-container {padding-top: 2rem;}
.banner {background: linear-gradient(120deg, #0369A1 0%, #0EA5E9 60%, #7DD3FC 100%);
  border-radius: 18px; padding: 26px 32px; color: white; margin-bottom: 18px;
  box-shadow: 0 8px 24px rgba(2,132,199,.25);}
.banner h1 {color: white; font-size: 2.1rem; margin: 0 0 4px 0; padding: 0;}
.banner p {color: #E0F2FE; margin: 0; font-size: .95rem;}
.banner .chip {display: inline-block; background: rgba(255,255,255,.18); border-radius: 999px;
  padding: 3px 12px; margin: 10px 6px 0 0; font-size: .8rem; color: white;}
.kpi {background: white; border-radius: 14px; padding: 16px 18px; border-left: 6px solid #0284C7;
  box-shadow: 0 2px 10px rgba(15,23,42,.06); height: 100%;}
.kpi .lbl {font-size: .8rem; color: #64748B; text-transform: uppercase; letter-spacing: .04em;}
.kpi .val {font-size: 1.9rem; font-weight: 700; color: #0F172A; line-height: 1.2; margin-top: 2px;}
.kpi .sub {font-size: .85rem; color: #475569; margin-top: 2px;}
.kpi.big .val {font-size: 2.8rem;}
.hasil {background: #ECFDF5; border: 1px solid #A7F3D0; border-radius: 14px; padding: 16px 20px; color: #065F46;}
.stTabs [data-baseweb="tab-list"] {gap: 6px;}
.stTabs [data-baseweb="tab"] {background: #E0F2FE; border-radius: 10px 10px 0 0; padding: 8px 16px;}
.stTabs [aria-selected="true"] {background: #0284C7; color: white;}
</style>
""", unsafe_allow_html=True)


def angka(x, d=2):
    """Format angka gaya Indonesia: 1.234,56"""
    s = f"{x:,.{d}f}"
    return s.replace(",", "#").replace(".", ",").replace("#", ".")


def kartu(label, nilai, sub="", warna="#0284C7", besar=False):
    kelas = "kpi big" if besar else "kpi"
    return (f'<div class="{kelas}" style="border-left-color:{warna}"><div class="lbl">{label}</div>'
            f'<div class="val">{nilai}</div><div class="sub">{sub}</div></div>')


def grafik(df_long, judul=""):
    """df_long: kolom Tanggal, Seri, Galon."""
    seri = list(df_long["Seri"].unique())
    warna = [WARNA["Aktual"] if s == "Aktual" else WARNA["SMA"] if "SMA" in s else WARNA["SES"] for s in seri]
    dash = [[1, 0] if s == "Aktual" else [6, 4] for s in seri]
    c = (alt.Chart(df_long, title=judul).mark_line(point=alt.OverlayMarkDef(size=45), strokeWidth=2.5)
         .encode(x=alt.X("Tanggal:T", title="Tanggal", axis=alt.Axis(format="%d-%m")),
                 y=alt.Y("Galon:Q", title="Volume (galon)", scale=alt.Scale(zero=False)),
                 color=alt.Color("Seri:N", scale=alt.Scale(domain=seri, range=warna), legend=alt.Legend(orient="top", title=None)),
                 strokeDash=alt.StrokeDash("Seri:N", scale=alt.Scale(domain=seri, range=dash), legend=None),
                 tooltip=[alt.Tooltip("Tanggal:T", format="%d-%m-%Y"), "Seri:N", alt.Tooltip("Galon:Q", format=".2f")])
         .properties(height=340).interactive())
    st.altair_chart(c, width="stretch")


def ke_long(tanggal, kolom: dict):
    d = pd.DataFrame({"Tanggal": pd.to_datetime(tanggal, format="%d-%m-%Y"), **kolom})
    return d.melt("Tanggal", var_name="Seri", value_name="Galon").dropna()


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
st.markdown("""
<div class="banner">
  <h1>💧 Forecasting Volume Pengisian Air Galon Harian</h1>
  <p>Perbandingan Simple Moving Average (SMA) dan Simple Exponential Smoothing (SES)</p>
  <span class="chip">🏪 Toko Yasmin · PT. MCC Bengalon</span>
  <span class="chip">🎓 Capstone SM · Sakryan Ardiansyah (246152013)</span>
  <span class="chip">🏫 D3 Teknik Informatika · Politeknik Negeri Samarinda</span>
</div>
""", unsafe_allow_html=True)

with st.sidebar:
    st.header("📂 Unggah data")
    up = st.file_uploader("Berkas Excel Invoice Air 2026 (.xlsx)", type=["xlsx"])
    st.info("Berkas hanya diproses selama aplikasi dibuka dan tidak disimpan.", icon="🔒")
    st.caption("Metode: SMA (jendela 3, 5, 7 hari) dan SES (α 0,1; 0,2; 0,3; 0,5) · "
               "Data latih 131 hari, data uji 21 hari · Uji Wilcoxon satu sisi α = 0,05")

if up is None:
    c1, c2, c3 = st.columns(3)
    c1.markdown(kartu("Langkah 1", "📂 Unggah", "Pilih berkas Excel Invoice Air 2026 di panel kiri"), unsafe_allow_html=True)
    c2.markdown(kartu("Langkah 2", "⚙️ Proses", "Data dibersihkan lalu SMA dan SES dijalankan otomatis", "#F97316"), unsafe_allow_html=True)
    c3.markdown(kartu("Langkah 3", "📊 Hasil", "Lihat perkiraan besok, perbandingan, dan unduh hasilnya", "#10B981"), unsafe_allow_html=True)
    st.stop()

try:
    (raw, sheet_info, mismatch, daily, log, stats, dow, res, best_sma, best_ses,
     test, info, concl) = proses(up.getvalue())
except Exception as e:  # noqa: BLE001
    st.error(f"Berkas tidak dapat diproses. Pastikan formatnya sama dengan Invoice Air 2026 "
             f"(kolom No, Date, Product Name, Qty, Price, Amount).\n\nDetail: {e}")
    st.stop()

tgl_next = daily.index[-1] + pd.Timedelta(days=1)
full = info["full"]
R = res.set_index("Konfigurasi")

tab_ringkas, tab_data, tab_sim, tab_banding, tab_unduh = st.tabs(
    ["📌 Ringkasan", "🧹 Data", "🔮 Simulasi Metode", "⚖️ Perbandingan & Uji", "⬇️ Unduh Hasil"])

# --- Ringkasan --------------------------------------------------------------
with tab_ringkas:
    st.subheader(f"Perkiraan volume pengisian {tgl_next:%d-%m-%Y}")
    c1, c2 = st.columns(2)
    c1.markdown(kartu(f"Menurut {best_sma}", f"± {round(info['next_day'][best_sma])} galon",
                      f"nilai tepat {angka(info['next_day'][best_sma])} galon", WARNA["SMA"], True), unsafe_allow_html=True)
    c2.markdown(kartu(f"Menurut {best_ses}", f"± {round(info['next_day'][best_ses])} galon",
                      f"nilai tepat {angka(info['next_day'][best_ses])} galon", WARNA["SES"], True), unsafe_allow_html=True)
    st.caption("SMA memakai rata-rata beberapa hari terakhir dengan bobot sama, sedangkan SES memakai "
               "seluruh data dengan bobot lebih besar untuk hari yang lebih baru.")

    st.subheader("Ketepatan pada 21 hari data uji")
    k1, k2, k3, k4 = st.columns(4)
    k1.markdown(kartu(f"MAE {best_ses}", f"{angka(R.loc[best_ses, 'MAE Uji'])}", "galon meleset rata-rata", WARNA["SES"]), unsafe_allow_html=True)
    k2.markdown(kartu(f"MAPE {best_ses}", f"{angka(R.loc[best_ses, 'MAPE Uji (%)'])}%", f"kategori {fg.lewis(R.loc[best_ses, 'MAPE Uji (%)'])}", WARNA["SES"]), unsafe_allow_html=True)
    k3.markdown(kartu(f"MAE {best_sma}", f"{angka(R.loc[best_sma, 'MAE Uji'])}", "galon meleset rata-rata", WARNA["SMA"]), unsafe_allow_html=True)
    k4.markdown(kartu("p-value Wilcoxon", angka(concl["p"], 4), "signifikan bila < 0,05", "#8B5CF6"), unsafe_allow_html=True)

    st.write("")
    grafik(ke_long(test["Tanggal"], {"Aktual": test["Aktual"].values,
                                     f"Prediksi {best_sma}": test[f"Prediksi {best_sma}"].values,
                                     f"Prediksi {best_ses}": test[f"Prediksi {best_ses}"].values}),
           "Prediksi vs volume aktual (data uji)")

    st.subheader("Kesimpulan")
    kalimat = re.sub(r"(\d)\.(\d)", r"\1,\2", concl["ringkas"])
    st.markdown(f'<div class="hasil"><b>{kalimat}</b><br><br>'
                f'✅ <b>Keputusan:</b> {concl["keputusan"].replace(">=", "≥")}</div>', unsafe_allow_html=True)
    st.caption(f"Batasan: hasil hanya berdasarkan {info['n']} pengamatan harian "
               f"({daily.index[0]:%d-%m-%Y} s.d. {daily.index[-1]:%d-%m-%Y}).")

# --- Data -------------------------------------------------------------------
with tab_data:
    st.subheader("Pengumpulan dan pemahaman data")
    c1, c2, c3, c4 = st.columns(4)
    c1.markdown(kartu("Baris transaksi", f"{len(raw)}", f"dari {sum(1 for x in sheet_info if x[1] > 0)} lembar"), unsafe_allow_html=True)
    c2.markdown(kartu("Total galon", angka(raw["Qty"].sum(), 0), "Maret–Juli 2026", "#10B981"), unsafe_allow_html=True)
    c3.markdown(kartu("Total nominal", "Rp" + angka(raw["Amount"].sum(), 0), "Rp13.000 per galon", "#F97316"), unsafe_allow_html=True)
    c4.markdown(kartu("Amount ≠ Qty × Price", f"{len(mismatch)} baris", "pemeriksaan nominal", "#8B5CF6"), unsafe_allow_html=True)
    lembar = pd.DataFrame(sheet_info, columns=["Lembar", "Baris transaksi", "Keterangan"])
    with st.expander("Rincian per lembar"):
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
    c1.markdown(kartu("Rata-rata", f"{angka(stats['mean'])}", "galon per hari"), unsafe_allow_html=True)
    c2.markdown(kartu("Minimum", f"{angka(stats['min'], 0)}", "galon", "#F97316"), unsafe_allow_html=True)
    c3.markdown(kartu("Maksimum", f"{angka(stats['max'], 0)}", "galon", "#10B981"), unsafe_allow_html=True)
    st.write("")
    grafik(ke_long(daily.index.strftime("%d-%m-%Y"), {"Aktual": daily.values}), "Volume pengisian harian")
    dd = pd.DataFrame({"Hari": dow.index, "Rata-rata (galon)": dow.values})
    st.altair_chart(alt.Chart(dd, title="Rata-rata volume per hari dalam minggu")
                    .mark_bar(cornerRadiusTopLeft=6, cornerRadiusTopRight=6, color="#0EA5E9")
                    .encode(x=alt.X("Hari:N", sort=list(dd["Hari"]), title=None),
                            y=alt.Y("Rata-rata (galon):Q", scale=alt.Scale(zero=False)),
                            tooltip=["Hari", alt.Tooltip("Rata-rata (galon):Q", format=".2f")])
                    .properties(height=300), width="stretch")

# --- Simulasi ---------------------------------------------------------------
with tab_sim:
    st.subheader("Coba sendiri metode dan parameternya")
    c1, c2 = st.columns([1, 2.4])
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
        r = R.loc[key]
        warna = WARNA["SMA"] if metode == "SMA" else WARNA["SES"]
        st.markdown(kartu("MAE data uji", f"{angka(r['MAE Uji'])}", "galon", warna), unsafe_allow_html=True)
        st.write("")
        st.markdown(kartu("MAPE data uji", f"{angka(r['MAPE Uji (%)'])}%", "kategori " + r["Kategori Lewis (Uji)"], warna), unsafe_allow_html=True)
        st.write("")
        st.markdown(kartu(f"Perkiraan {tgl_next:%d-%m-%Y}", f"{angka(info['next_day'][key])}", "galon", warna), unsafe_allow_html=True)
    with c2:
        df = full if bagian == "Seluruh data" else full[full["Bagian"] == "Uji"]
        grafik(ke_long(df["Tanggal"], {"Aktual": df["Aktual"].values, f"Prediksi {key}": df[f"Prediksi {key}"].values}),
               f"Aktual vs Prediksi {key}")
        st.dataframe(df[["Tanggal", "Aktual", f"Prediksi {key}"]], hide_index=True, width="stretch", height=240)

    with st.expander("🧮 Cek perhitungan manual (UAT-2.4): sampel 3–4 Juli 2026"):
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
    terbaik = {best_sma, best_ses}
    st.dataframe(tampil.style.apply(lambda row: ["background-color:#DBEAFE;font-weight:600" if row["Konfigurasi"] in terbaik else "" for _ in row], axis=1),
                 hide_index=True, width="stretch")
    st.write(f"Konfigurasi terbaik (MAE data latih terkecil, disorot biru): **{best_sma}** dan **{best_ses}**.")

    bar = res.assign(Warna=res["Metode"].map({"SMA": WARNA["SMA"], "SES": WARNA["SES"]}))
    st.altair_chart(alt.Chart(bar, title="MAPE data uji per konfigurasi (%)")
                    .mark_bar(cornerRadiusTopLeft=6, cornerRadiusTopRight=6)
                    .encode(x=alt.X("Konfigurasi:N", sort=None, title=None),
                            y=alt.Y("MAPE Uji (%):Q", title="MAPE (%)"),
                            color=alt.Color("Warna:N", scale=None),
                            tooltip=["Konfigurasi", alt.Tooltip("MAE Uji:Q", format=".2f"), alt.Tooltip("MAPE Uji (%):Q", format=".2f")])
                    .properties(height=280), width="stretch")

    st.subheader(f"{best_sma} vs {best_ses} pada data uji")
    st.dataframe(test, hide_index=True, width="stretch")

    st.subheader("Uji Wilcoxon signed-rank (satu sisi, α = 0,05)")
    c1, c2, c3 = st.columns(3)
    c1.markdown(kartu("Statistik W", angka(concl["stat"]), "21 pasang error absolut", "#8B5CF6"), unsafe_allow_html=True)
    c2.markdown(kartu("p-value", angka(concl["p"], 4), "signifikan bila < 0,05", "#8B5CF6"), unsafe_allow_html=True)
    c3.markdown(kartu("MAPE terbaik", f"{angka(concl['best_mape'])}%", "kategori " + fg.lewis(concl["best_mape"]) + " (Lewis, 1982)", "#10B981"), unsafe_allow_html=True)
    st.write("")
    st.markdown(f'<div class="hasil">✅ <b>Keputusan:</b> {concl["keputusan"].replace(">=", "≥")}</div>', unsafe_allow_html=True)

# --- Unduh ------------------------------------------------------------------
with tab_unduh:
    st.subheader("Unduh hasil")
    c1, c2, c3 = st.columns(3)
    with c1:
        st.markdown(kartu("Lengkap", "📊 Excel", "6 sheet: data, MAE/MAPE, prediksi, kesimpulan"), unsafe_allow_html=True)
        st.download_button("⬇️ Unduh semua hasil (Excel)",
                           data=buat_excel(daily, res, info, test, concl, best_sma, best_ses, f"{tgl_next:%d-%m-%Y}"),
                           file_name="hasil_peramalan.xlsx", width="stretch",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    with c2:
        st.markdown(kartu("Data", "📄 CSV", "152 data volume harian", "#10B981"), unsafe_allow_html=True)
        st.download_button("⬇️ Unduh data harian (CSV)", data=daily.to_frame().to_csv().encode("utf-8"),
                           file_name="data_volume_harian.csv", mime="text/csv", width="stretch")
    with c3:
        st.markdown(kartu("Tabel", "📄 CSV", "MAE dan MAPE 7 konfigurasi", "#F97316"), unsafe_allow_html=True)
        st.download_button("⬇️ Unduh tabel MAE/MAPE (CSV)", data=res.round(4).to_csv(index=False).encode("utf-8"),
                           file_name="tabel_mae_mape.csv", mime="text/csv", width="stretch")
