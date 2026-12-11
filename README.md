# NextGen Analytics — Learning Center Dashboard

Dashboard analitik interaktif NextGen.

## Fitur

Aplikasi memiliki lima halaman:
1. **Ringkasan** — KPI siswa, siswa aktif, kelas, program, sesi, catatan presensi, tingkat kehadiran, dan tren bulanan.
2. **Siswa & Program** — komposisi siswa menurut jenjang/status dan ringkasan pendaftaran per program.
3. **Analisis Presensi** — distribusi status, tren kehadiran, kelas, hari, jenjang, dan distribusi persentase kehadiran per siswa.
4. **Performa Pembelajaran** — distribusi nilai pembelajaran per sesi, rata-rata per mata pelajaran/jenjang, serta scatter plot kehadiran dan nilai per siswa.
5. **Tutor & Jadwal** — jumlah sesi dan jam mengajar tutor, heatmap jadwal mingguan, serta indikasi awal bentrok jadwal.

Visualisasi utama menggunakan **Plotly** melalui `st.plotly_chart()` untuk bar chart, stacked bar, line chart, scatter plot, dan histogram. **Seaborn/Matplotlib** digunakan untuk heatmap jadwal mingguan. Tema awal aplikasi adalah light mode; kartu KPI tetap menggunakan warna adaptif ketika pengguna beralih ke dark mode.

## Struktur proyek

```text
NextGen-Dashboard/
├── dashboard.py
├── .streamlit/
│   └── config.toml
├── data/
│   └── NextGen_Dataset.xlsx
├── Capstone_Project_NextGen_Dataset_A26_CS009.ipynb
├── README.md
├── requirements.txt
└── url.txt
```

## Persyaratan dan versi library

Versi yang sudah dikonfirmasi dari daftar `pip list` pada environment Python pengguna:

| Package | Versi |
|---|---:|
| Python | 3.14.6 |
| Streamlit | 1.66.1 |
| Pandas | 3.1.0 |
| NumPy | 2.4.6 |
| Matplotlib | 3.11.2 |
| Seaborn | 0.13.2 |
| Plotly | 7.2.0 |
| Openpyxl | 3.1.5 |

## Instalasi

Buka terminal pada folder proyek, aktifkan environment Python yang benar, lalu jalankan:

```bash
python -m pip install -r requirements.txt
```

Untuk memasang package yang belum terpasang secara terpisah:

```bash
python -m pip install plotly openpyxl
```

Periksa versi yang terpasang:

```bash
python -m pip show plotly openpyxl
```

Setelah versi diketahui, ganti baris `plotly` dan `openpyxl` di `requirements.txt` menjadi format `package==versi` agar dependency dapat direproduksi.

## Menjalankan dashboard

Pastikan file Excel berada di `data/NextGen_Dataset.xlsx`, kemudian jalankan:

```bash
python -m streamlit run dashboard.py
```

