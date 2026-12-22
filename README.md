# Business Intelligence & Decision Support System Delivo Solo (Multi-Ekspedisi)

Dashboard interaktif Streamlit untuk **Delivo Solo** (Kelompok H, Program Studi Sains Data SDT 5A, UIN Raden Mas Said Surakarta). Seluruh filter (`Rentang tanggal`, `Mitra ekspedisi`, `Segmen pengirim`, `Horizon proyeksi`, dan `Metode seleksi SARIMA`) memperbarui KPI, grafik, evaluasi DSS, simulasi kapasitas H-1, pemodelan SARIMA, serta rekomendasi secara dinamis.

## Struktur Repositori
| Berkas | Fungsi |
| --- | --- |
| `app_bi_delivo.py` | Aplikasi utama Streamlit (4 tab: `Ringkasan & Target Q4`, `Evaluasi & Simulasi H-1`, `Peramalan SARIMA`, `Rekomendasi`). |
| `apps_script_kimball_etl.gs` | Pipeline ETL batch Google Apps Script (`LockService`, normalisasi 5 ekspedisi, API `doPost` bertoken). |
| `data/02_DataWarehouse_MultiKurir_Rumus.xlsx` | Tabel Star Schema Kimball Q3 2026 (`5.092` resi valid, `Rp 242.649.546`, selisih nol). |
| `data/01_Staging_ETL_MultiKurir_Rumus_Clean.xlsx` | Salinan staging bersih (`0` galat rumus `#REF!`, sheet `QUARANTINE` 113 baris). |
| `data/peak_hours_daily.csv` | Agregat jam sibuk per tanggal (`Lion`, `WAHANA`, `TIKI`) tanpa data mentah pelanggan. |
| `target_realistis_delivo.json` | Target bertahap Q4 2026 berbasis riset BPS RI & IMARC/Ken Research (`Rp 287 jt` / `5.620` resi). |
| `.streamlit/config.toml` | Pengunci tema terang (*light mode*) agar grafik konsisten di semua perangkat. |

## Menjalankan di Lokal
```powershell
pip install -r requirements.txt
streamlit run app_bi_delivo.py
```

## Deploy di Streamlit Community Cloud
1. Buka [share.streamlit.io](https://share.streamlit.io/) dan masuk dengan akun GitHub ini.
2. Pilih **Create app** -> pilih repositori `anwarrohmadi2006/delivo-solo-bi-dashboard`, branch `main`, Main file path `app_bi_delivo.py`.
3. (Opsional) Pada **Advanced settings -> Secrets**, salin isi `.streamlit/secrets.toml.example` bila ingin mengaktifkan kata sandi atau koneksi API Apps Script.
4. Klik **Deploy**.
