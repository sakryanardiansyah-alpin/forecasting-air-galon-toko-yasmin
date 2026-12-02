# Forecasting Volume Pengisian Air Galon Harian — Toko Yasmin

**Perbandingan Metode Simple Moving Average (SMA) dan Simple Exponential Smoothing (SES) untuk Forecasting Volume Pengisian Air Galon Harian pada Toko Yasmin**

| | |
|---|---|
| Jenis Capstone | SM (Scientific Method) |
| Mitra | PT. MCC Bengalon (Toko Yasmin) |
| Developer | Sakryan Ardiansyah — NIM 246152013 |
| Program Studi | D3 Teknik Informatika, Politeknik Negeri Samarinda |
| Tahun | 2026 |

## Deskripsi

Program peramalan berbasis Python yang mengolah data transaksi isi ulang air galon dari berkas Excel *Invoice Air 2026* menjadi data volume pengisian harian, lalu meramalkan volume satu hari ke depan dan membandingkan ketepatan metode SMA dan SES.

## Fitur (sesuai skenario UAT)

| ID UAT | Tahap | Yang dilakukan program |
|---|---|---|
| UAT-1.1 | Pengumpulan & pemahaman data | Membaca semua lembar Excel, menghitung baris, total galon & nominal, mengecek `Amount = Qty × Price` |
| UAT-1.2 | Persiapan data | Mengisi tanggal kosong dari baris di atasnya, menyeragamkan format tanggal (termasuk salah ketik seperti "2 Mater 2026"), menyeragamkan nama produk menjadi *Air RO*, menjumlahkan volume per tanggal (tanggal tanpa transaksi tidak diisi nol) |
| UAT-1.3 | Eksplorasi deret waktu | Grafik deret waktu, statistik ringkas (rata-rata, min, maks), rata-rata per hari dalam minggu |
| UAT-1.4 | Implementasi & pemilihan konfigurasi | Pembagian data berurutan waktu (131 hari latih, 21 hari uji); SMA jendela 3/5/7 dan SES α 0,1/0,2/0,3/0,5; evaluasi data latih mulai pengamatan ke-8; konfigurasi terbaik = MAE latih terkecil |
| UAT-1.5 | Pengujian & perbandingan | Prediksi satu hari ke depan pada 21 hari data uji, MAE & MAPE, kategori MAPE Lewis (1982), uji Wilcoxon signed-rank satu sisi (α = 0,05), grafik prediksi vs aktual |
| UAT-1.6 | Kesimpulan | Keputusan H0/H1 sesuai aturan keputusan proposal + batasan hasil |
| UAT-2.1 | Fungsional | Seluruh tahap berjalan berurutan dari membaca Excel sampai hasil uji Wilcoxon |
| UAT-2.2 | Tampilan hasil | Tabel MAE/MAPE, grafik prediksi vs aktual, dan **perkiraan volume untuk hari berikutnya** dengan penjelasan sederhana |
| UAT-2.3 | Konsistensi | Tanpa unsur acak — hasil identik setiap kali dijalankan ulang |
| UAT-2.4 | Keakuratan perhitungan | Prediksi seluruh konfigurasi per tanggal disimpan; sampel 3–4 Juli 2026 (SMA-3 & SES-0,3) ditampilkan untuk dicocokkan dengan hitungan manual |
| UAT-2.5 | Ekspor hasil | Hasil diekspor ke Excel (`.xlsx`), CSV, dan gambar (`.png`) |

### Rumus

- **SMA**: `F(t) = (Y(t-1) + Y(t-2) + ... + Y(t-n)) / n`
- **SES**: `F(t+1) = α·Y(t) + (1-α)·F(t)`, dengan `F(2) = Y(1)`
- **MAE** = rata-rata |aktual − prediksi|
- **MAPE** = rata-rata |aktual − prediksi| / aktual × 100%
- Tanggal tanpa transaksi (21 Maret 2026) tidak diisi nol, sehingga deret waktu berisi 152 pengamatan berurutan.
- **Kriteria Lewis**: < 10% sangat akurat, 10–20% baik, 20–50% layak, > 50% tidak akurat

### Hipotesis

- **H0**: error prediksi SES tidak lebih kecil secara signifikan dibandingkan SMA.
- **H1**: error prediksi SES lebih kecil secara signifikan dibandingkan SMA.

H1 diterima jika MAE dan MAPE SES lebih kecil **dan** p-value Wilcoxon < 0,05. Jika lebih kecil tetapi p-value ≥ 0,05, keunggulan SES hanya deskriptif (H0 tidak ditolak). Jika tidak lebih kecil, H1 ditolak.

## Cara Menjalankan

1. Instal Python 3.10 atau lebih baru.
2. Instal library:
   ```bash
   pip install -r requirements.txt
   ```
3. Letakkan berkas Excel mitra di `data/Invoice Air 2026.xlsx`.
4. Jalankan:
   ```bash
   python forecasting_galon.py --excel "data/Invoice Air 2026.xlsx"
   ```

## Versi Web (Streamlit)

Aplikasi juga tersedia dalam bentuk web (`app.py`): unggah berkas Excel, lalu lihat ringkasan data,
coba metode SMA/SES dengan parameter berbeda, bandingkan MAE/MAPE dan uji Wilcoxon, serta unduh hasilnya.
Berkas Excel hanya diproses selama aplikasi dibuka dan tidak disimpan.

Menjalankan di laptop:
```bash
pip install -r requirements.txt
streamlit run app.py
```

## Hasil (folder `output/`)

| Berkas | Isi |
|---|---|
| `hasil_peramalan.xlsx` | Semua hasil dalam satu berkas Excel (data harian, MAE/MAPE, prediksi, perkiraan hari berikutnya, kesimpulan) |
| `laporan_hasil.txt` | Ringkasan seluruh tahap UAT |
| `prediksi_semua_konfigurasi.csv` | Prediksi ke-7 konfigurasi untuk setiap tanggal (untuk cek manual) |
| `data_volume_harian.csv` | Data deret waktu volume pengisian harian |
| `tabel_mae_mape.csv` | MAE & MAPE seluruh konfigurasi (data latih dan data uji) |
| `prediksi_data_uji.csv` | Prediksi SMA & SES terbaik vs aktual selama 21 hari data uji |
| `01_deret_waktu.png` | Grafik deret waktu volume harian |
| `02_pola_hari.png` | Rata-rata volume per hari dalam minggu |
| `03_prediksi_vs_aktual.png` | Grafik prediksi vs volume aktual pada data uji |

## Catatan Keamanan Data

Program hanya **membaca** berkas Excel mitra dan tidak pernah mengubahnya. Semua hasil ditulis ke folder `output/`.
Tanggal yang tidak dapat dibaca tidak diisi otomatis, tetapi ditampilkan sebagai peringatan agar diperbaiki di Excel.

## Struktur Repository

```
.
├── forecasting_galon.py   # program utama (Command Prompt)
├── app.py                 # versi web (Streamlit)
├── requirements.txt
├── data/                  # berkas Excel Invoice Air 2026
└── output/                # hasil (dibuat otomatis)
```

## Link Repository

https://github.com/sakryanardiansyah-alpin/forecasting-air-galon-toko-yasmin
