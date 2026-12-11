# NextGen Analytics — Learning Center Dashboard

Dashboard analitik interaktif untuk Capstone Project NextGen Tim A26-CS009.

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
| Streamlit | 1.66.1 |
| Pandas | 3.1.0 |
| NumPy | 2.4.6 |
| Matplotlib | 3.11.2 |
| Seaborn | 0.13.2 |

Plotly dan OpenPyXL belum muncul pada `pip list` yang dikirim pengguna. Keduanya dicantumkan tanpa pin versi sementara agar tidak mengarang nomor versi. Setelah diinstal, periksa versi aktual dan pin di `requirements.txt`.

IPython tidak dicantumkan karena notebook analisis dijalankan melalui Google Colab. Matplotlib dan Seaborn tetap dicantumkan untuk menjaga kompatibilitas dependensi notebook bila notebook dijalankan di luar Colab.

## Tema dan tampilan

- Aplikasi dibuka dengan tema **light** secara default melalui `.streamlit/config.toml`.
- Kartu KPI menggunakan warna teks dan latar berbasis variabel tema Streamlit agar tetap terbaca ketika pengguna beralih ke dark mode.
- Footer konsisten pada seluruh halaman: `NextGen Analytics · A26-CS009 · Streamlit 1.66.1`.
- Grafik stacked menampilkan label total di atas atau di samping batang untuk memudahkan pembacaan.
- Insight deskriptif ditampilkan di bawah scatter plot dan heatmap jadwal.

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

`python -m streamlit` dapat digunakan sebagai alternatif untuk menjalankan Streamlit melalui interpreter aktif. Jika executable diblokir kebijakan keamanan perangkat, jangan menonaktifkan kebijakan tersebut; minta administrator perangkat memeriksa izin eksekusinya.

Dashboard biasanya dapat diakses melalui `http://localhost:8501`.

## Sumber data dan prinsip pengolahan

- Workbook dibaca langsung menggunakan `pandas.read_excel(..., sheet_name=None, engine="openpyxl")`.
- Semua sheet dibaca sebagai referensi. Tabel operasional yang dipakai untuk visual analitik adalah `tutor`, `mata_pelajaran`, `kelas`, `jadwal`, `kode_kelas_mapel`, `siswa`, `pendaftaran`, `sesi`, dan `presensi`.
- `README`, `data_dictionary`, `perlu_konfirmasi`, dan `qc_report` digunakan untuk memahami struktur, definisi, aturan, dan catatan kualitas data.
- Sheet `orang_tua` dan `users` tidak digunakan untuk visual analitik.
- Dataset diperlakukan sebagai satu kesatuan. Aplikasi tidak memisahkan data berdasarkan `sumber_data` dan tidak memberi label asal data pada visual.
- Workbook sumber tidak diubah. Aplikasi tidak membuat file CSV salinan seperti `main_data.csv`.
- Join fakta presensi divalidasi menggunakan relasi many-to-one. Satu baris fakta tetap satu `presensi_id`; join yang mengubah jumlah baris atau menggandakan primary key akan menghentikan pemrosesan dengan pesan error.
- Unit analisis pendaftaran adalah `enrollment_id`; jumlah siswa menggunakan `student_code` unik.
- KPI siswa dan kelas berasal dari data master dan tidak dibatasi tanggal aktivitas. Aktivitas sesi/presensi menggunakan `sesi.tanggal`. Pendaftaran menggunakan `pendaftaran.tgl_masuk`.
- Jadwal adalah master jadwal mingguan yang berulang. Jadwal tidak dianggap sebagai catatan aktivitas harian dan tidak dipotong oleh periode Start Date/End Date.
- Tingkat kehadiran dihitung sebagai `jumlah presensi hadir / seluruh catatan presensi × 100%`. Penyebut mencakup hadir, sakit, izin, dan alpha.
- `nilai` merupakan penilaian pembelajaran per sesi dengan skala 1–5, bukan nilai ujian/nilai akhir. Nilai kosong dikecualikan dari perhitungan rata-rata.
- Korelasi Pearson antara kehadiran dan rata-rata nilai adalah analisis deskriptif, bukan bukti sebab-akibat.

## Filter dan validasi tanggal

Start Date dan End Date bersifat **opsional**:

- Keduanya kosong: gunakan seluruh periode data.
- Hanya Start Date diisi: gunakan data sejak Start Date sampai akhir data pada tabel terkait.
- Hanya End Date diisi: gunakan data dari awal data pada tabel terkait sampai End Date.
- Keduanya diisi: gunakan rentang inklusif dari Start Date sampai End Date.
- Start Date lebih besar daripada End Date: tampilkan pesan kesalahan yang informatif dan pertahankan filter terakhir yang valid.

Tanggal diterapkan sesuai konteks analisis: aktivitas sesi/presensi memakai `sesi.tanggal`, pendaftaran memakai `pendaftaran.tgl_masuk`, sedangkan KPI master siswa/kelas dan jadwal mingguan tidak diperlakukan sebagai aktivitas harian. Filter Jenjang, Program, dan Kelas secara default mencakup semua kategori. Filter Status Presensi hanya memengaruhi grafik distribusi status; tingkat kehadiran tetap memakai semua status sebagai penyebut. Filter Tutor pada halaman Tutor & Jadwal memengaruhi aktivitas tutor, heatmap, dan daftar indikasi bentrok.

## Privasi dan catatan interpretasi

- Nama lengkap siswa/orang tua, email, data akun, catatan pribadi guru, dan URL foto tidak ditampilkan.
- Identitas siswa pada analisis detail menggunakan `student_code`.
- Nama tutor ditampilkan untuk analisis beban kerja dan jadwal.
- Tidak ada data keuangan yang dianalisis.
- Potensi bentrok dihitung dari interval waktu jadwal utama dan penugasan tutor utama/pendamping. Hasilnya hanya **indikasi awal** yang perlu diverifikasi kepada PIC. Tabel menampilkan nama tutor, hari, rentang jam, kelas terkait, dan jumlah kelas.
- Workbook tidak menyediakan field khusus yang menyatakan sebuah bentrok telah dikonfirmasi PIC. Oleh karena itu dashboard hanya menampilkan kelompok indikasi dan jumlah tutor yang terindikasi, bukan menyimpulkan bahwa bentrok telah dikonfirmasi.
- Heatmap hanya memprioritaskan jadwal utama berstatus `terkonfirmasi` dan `sesuai_jurnal`.

### Catatan workbook

1. Sheet `README` menyebut 145 baris siswa dan 145 pendaftaran, sedangkan isi aktual sheet `siswa` dan `pendaftaran` pada workbook yang disertakan masing-masing berisi 146 baris data. Dashboard menghitung berdasarkan isi aktual workbook.
2. Sheet `qc_report` yang disertakan berisi 92 pemeriksaan dan mencatat 0 pelanggaran.
3. Sheet `perlu_konfirmasi` memuat hal-hal yang masih perlu diverifikasi kepada PIC, termasuk jadwal yang berpotensi bentrok dan sejumlah asumsi jadwal/jenjang.
4. Pastikan persetujuan penggunaan/publikasi data telah diperoleh sebelum repository atau dashboard dibuat publik.

## Pengujian yang disarankan

1. Buka dashboard tanpa mengisi tanggal; semua KPI dan grafik harus langsung tampil.
2. Terapkan hanya Start Date.
3. Terapkan hanya End Date.
4. Terapkan Start Date dan End Date yang valid.
5. Uji Start Date lebih besar daripada End Date.
6. Terapkan rentang yang tidak memiliki aktivitas; aplikasi harus menampilkan informasi data kosong tanpa crash.
7. Uji kombinasi Jenjang, Program, dan Kelas.
8. Uji filter status presensi dan tutor.
9. Pastikan jumlah catatan presensi tetap berdasarkan `presensi_id` unik dan tidak bertambah akibat join.
