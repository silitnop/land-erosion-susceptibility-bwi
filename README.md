# Land Erosion Susceptibility Analysis — Kabupaten Banyuwangi

Proyek tugas **Quantitative GIS Analysis**. Topik: **Land Erosion Susceptibility Analysis** (topik G), studi area **Kabupaten Banyuwangi, Jawa Timur**.

Analisis mengidentifikasi dan mengkuantifikasi tingkat potensi erosi lahan berdasarkan **slope, curah hujan, dan tutupan lahan**, lalu mengestimasi **populasi yang tinggal di area rentan erosi** per kecamatan.

> Ini analisis *susceptibility* (kerentanan), **bukan** perhitungan kehilangan tanah USLE/RUSLE.

---

## Info Proyek

| Item | Nilai |
|---|---|
| Topik | Land Erosion Susceptibility Analysis |
| Studi area | Kabupaten Banyuwangi, Jawa Timur |
| Luas studi area | ±3.574 km² |
| Extent | 113,83–114,60°E ; -8,78 s.d. -7,88°S |
| Unit analisis | Kecamatan (34 poligon, 21 nama unik) |
| CRS analisis | **EPSG:32750** (WGS 84 / UTM zone 50S) |
| CRS sumber | EPSG:4326 (WGS 84) |
| Resolusi DEM | ±30 m (1 arc-second, SRTM) |
| Software | QGIS (utama), Python/GeoPandas (opsional) |

---

## Struktur Folder

```
Land-Erosion Analysis/
├── Data Tugas/                 # DATA MENTAH DARI DOSEN — JANGAN DIUBAH (ignored)
│   ├── Administrasi/           # batas kab/kec + Penduduk
│   ├── Elevasi/                # DEM SRTM Jatim
│   ├── Lahan/                  # tutupan lahan
│   ├── OSM Jawa/               # sungai & danau (opsional)
│   └── Rainfall/               # titik curah hujan (CSV)
│
├── 01_Prepared/                # hasil ekstraksi & persiapan data (ignored)
│   ├── Vector/                 # batas BWI, kecamatan, land cover terpotong
│   ├── Raster/                 # DEM terpotong & reproject
│   └── Rainfall/               # titik hujan sekitar BWI
│
├── 02_Analysis/                # hasil analisis antara (ignored)
│   ├── Terrain/                # slope, aspect, klasifikasi elevasi
│   ├── Rainfall/               # IDW, Kriging, hasil validasi
│   ├── LandCover/              # reclass + rasterize skor erosi
│   ├── Susceptibility/         # raster & vektor ESI
│   └── Population/             # populasi area-weighted per kelas
│
├── 03_Output/                  # deliverable akhir (di-track)
│   ├── Maps/                   # Map 1–5 (PNG) + project QGIS (.qgz)
│   ├── Tables/                 # Table 1–5 (CSV)
│   ├── Graphs/                 # Graph 1–3 (PNG, dibuat make_graphs.py)
│   └── Report/                 # laporan.pdf + .docx + figures/
│
├── 04_Scripts/                 # skrip Python/QGIS
│   ├── build_project.py        # bangun project .qgz (QGIS Python)
│   ├── make_maps.py            # export Map 1–5 (QGIS Python)
│   ├── make_graphs.py          # Graph 1–3 (matplotlib)
│   ├── make_flowchart.py       # diagram alur untuk laporan
│   ├── make_report.py          # rakit DOCX + PDF lewat Word COM
│   ├── verify_data.py          # cek checksum Data Tugas/
│   └── data_checksums.sha256   # hash 37 file data mentah
│
├── docs/                       # brief tugas (Tugas GIS.docx)
├── .env.example                # contoh konfigurasi path/CRS (salin ke .env)
├── .gitignore
├── requirements.txt            # dependensi Python opsional
├── README.md
└── TODO.md                     # checklist progres
```

**Aturan:** folder `Data Tugas/` read-only. Semua hasil tulis ke `01_Prepared/` ke atas.

**Data tidak terpakai** (Jateng, roads, places, pois) sudah dipindah ke `Desktop\unused dataset GIS\` (±1,34 GB), bukan dihapus. Kalau butuh, tinggal balikin.

### Setup Python (opsional)

QGIS tetap tools utama. Kalau mau skrip Python/GeoPandas di luar QGIS:

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
copy .env.example .env
```

`Data Tugas/`, `01_Prepared/`, dan `02_Analysis/` di-ignore Git karena ukurannya besar dan bisa dibangun ulang. Output kecil di `03_Output/` tetap di-track.

| Di-track Git | Di-ignore Git |
|---|---|
| `04_Scripts/`, `docs/`, README, TODO, `.env.example` | `Data Tugas/` (±708 MB) |
| `03_Output/Maps/*.png` + `land_erosion_bwi.qgz` | `01_Prepared/` (±24 MB) |
| `03_Output/Tables/*.csv` | `02_Analysis/` (±527 MB) |
| `03_Output/Graphs/*.png` | `*.tif`, `*.gpkg`, `*.aux.xml` |
| `03_Output/Report/laporan.pdf` + `.docx` | `__pycache__/`, `.env`, `~$*` |
| `03_Output/Report/figures/flowchart.png` | `03_Output/Report/figures/*_crop.png` |

`*_crop.png` adalah peta yang dipangkas marginnya; dibuat otomatis oleh
`make_report.py` kalau belum ada atau sudah kedaluwarsa.

---

## Dataset yang Digunakan

| Kebutuhan | File | Keterangan |
|---|---|---|
| Batas kabupaten | `Administrasi/Jatim_Kab.shp` | filter `KAB_KOTA = 'BANYUWANGI'` |
| Batas kecamatan + populasi | `Administrasi/Jatim_Kec.shp` | field `KECAMATAN`, `Penduduk` |
| Elevasi / slope / aspect | `Elevasi/Jatim_Elev.tif` | SRTM ±30 m, nodata 32767 |
| Curah hujan | `Rainfall/jatim_rain.csv` | 3.700 titik; 386 di sekitar BWI |
| Tutupan lahan | `Lahan/Jatim_Lahan.shp` | 18 kelas di field `Name` |
| Opsional: sungai/danau | `OSM Jawa/rivers.shp`, `lakes.shp` | jika menambah parameter proximity |

Tidak dipakai: `roads.shp`, `places.shp`, `pois.shp`, seluruh dataset Jawa Tengah.

---

## Alur Kerja

1. **Persiapan** — ekstrak Banyuwangi dari data provinsi, reproject ke EPSG:32750, hitung luas & kepadatan dari geometri (bukan field `Luas`).
2. **Terrain** — clip DEM dengan buffer 2 km, derive **slope** dan **aspect**, klasifikasikan elevasi & slope.
3. **Curah hujan** — interpolasi **IDW** dan **Kriging**, bandingkan lewat **LOOCV/RMSE**, pilih yang terbaik, clip ke batas BWI.
4. **Tutupan lahan** — reklasifikasi 18 kelas menjadi skor kerentanan 1–5, rasterize ke grid DEM.
5. **Skoring & overlay** — slope, land cover, dan rainfall masing-masing diskor 1–5, lalu:
   `ESI = 0,45 × Slope + 0,35 × LandCover + 0,20 × Rainfall`
   Klasifikasi akhir 5 kelas (natural breaks).
6. **Statistik & populasi** — zonal statistics per kecamatan, populasi area-weighted per kelas kerentanan.
7. **Output** — peta, tabel, grafik, laporan.

### Parameter

| Parameter | Bobot | Metode |
|---|---|---|
| Slope | 45% | Klasifikasi 0–8 / 8–15 / 15–25 / 25–45 / >45° |
| Land cover | 35% | Skor 1 (hutan) – 5 (tanah terbuka/tambang) |
| Rainfall | 20% | Natural breaks dari hasil interpolasi |

### Output Wajib

| Kode | Output |
|---|---|
| Map 1–5 | Slope; Rainfall; Land cover; Erosion susceptibility; Population by class |
| Table 1–5 | Area per slope; Avg rainfall per slope; ESI per kecamatan; Pop per class; Pop high-ESI per kecamatan |
| Graph 1–3 | Slope composition per kecamatan; Avg rainfall per slope; % pop high-ESI per kecamatan |

---

## Konvensi Penamaan

| Jenis | Pola | Contoh |
|---|---|---|
| Vektor | `bwi_<tema>.gpkg` | `bwi_kec.gpkg`, `bwi_esi.gpkg` |
| Raster | `bwi_<tema>_<res>.tif` | `bwi_slope_30m.tif`, `bwi_rain_idw.tif` |
| Tabel | `tab<n>_<tema>.csv` | `tab1_slope_area.csv` |
| Peta | `map<n>_<tema>.png` | `map4_esi.png` |
| Grafik | `graph<n>_<tema>.png` | `graph3_pop_high_esi.png` |

---

## Catatan Kualitas Data (tulis di bagian limitasi laporan)

1. **Kecamatan tidak bersih** — 34 poligon, hanya **21 nama unik** (aslinya 25 kecamatan). Ada nama duplikat dan sliver < 0,2 km². Perlu dissolve per nama; ambil `Penduduk` dari poligon dominan.
2. **Field `Luas`** tidak konsisten dengan geometri (364.532 vs 3.574 km², kemungkinan hektar). Hitung luas dari geometri di UTM 50S.
3. **Unit rainfall** — brief menyebut mm/tahun, tetapi nilai 5–501 (rata-rata **234,87** pada 210 titik terpilih) lebih konsisten sebagai **cm/tahun**. **Asumsi yang dipakai:** `Rain` dibaca sebagai cm/tahun, lalu dikonversi ke mm/tahun dengan `Rain_mm = Rain × 10` → rata-rata **±2.348,65 mm/tahun**. Kolom asli `Rain` tetap disimpan apa adanya; analisis memakai `Rain_mm`.
4. **DEM** memiliki piksel laut (nilai ≤ 0) — mask sebelum statistik.
5. **Populasi dummy** — total 4,83 juta (semua fitur) / ±3,09 juta (poligon dominan), jauh di atas populasi riil. Sebutkan bahwa hasil populasi adalah estimasi ilustratif.
6. **Titik hujan** — dipakai buffer **15 km** dari batas kabupaten → **210 titik** (100 di dalam BWI, 110 di luar). Angka 386 di brief berasal dari radius lebih besar; sebutkan radius yang dipakai di laporan.
7. **Aspect & NoData** — tool *Aspect* (GDAL) tidak menulis nilai NoData; piksel di luar cakupan DEM awalnya ikut tertulis `0°` (utara) sehingga seluruh bounding box tampak valid. Sudah diperbaiki: NoData diset `-9999` mengikuti mask DEM, jumlah piksel valid jadi 4.897.901 (sama dengan DEM). Area datar tetap `0°`.
8. **Tutupan lahan** — sumber `Jatim_Lahan.shp` punya **118 geometri invalid**; sudah diperbaiki dengan *Fix geometries* sebelum clip. Hasil: **497 fitur**, **17 kelas** (dari 19 kelas Jawa Timur; `Hutan Rawa Primer` dan `Pertambangan` tidak ada di BWI), luas **3.568,26 km²** = **99,84%** luas kabupaten (3.574,17 km²). Geometri masih bertipe `MultiPolygon Z` dengan Z = 0.
9. **Validasi interpolasi hujan (LOOCV)** — variogram spherical menunjukkan **nugget 80% dari sill**, artinya variasi jarak dekat sangat besar dan korelasi spasial lemah. RMSE hasil leave-one-out: Kriging exponential **1.428,6 mm**, Kriging spherical 1.441,8, IDW p=1 1.441,5, **IDW p=2 1.545,3**, IDW p=3 1.644,1, TIN linear 1.718,9 (196 dari 210 titik). Standar deviasi data hanya ±1.421 mm, jadi model hampir tidak lebih baik dari menebak rata-rata. **Metode terpilih: IDW p=2** — kriging memang RMSE-nya sedikit lebih baik, tetapi permukaannya kolaps mendekati rata-rata sehingga tidak berguna untuk membedakan wilayah. Kriging dihitung di luar QGIS menggunakan `pykrige` karena QGIS tidak menyediakan tool kriging tanpa SAGA/GRASS.

---

## Status

Lihat [TODO.md](TODO.md) untuk progres dan langkah berikutnya.

## Membangun Ulang Output

Semua skrip memakai path relatif terhadap lokasi file skrip, jadi aman
dijalankan dari folder mana pun.

```bash
# Graph 1-3 (butuh matplotlib, rasterio, geopandas)
python 04_Scripts\make_graphs.py
python 04_Scripts\make_graphs.py --only graph1   # satu grafik saja

# Diagram alur laporan
python 04_Scripts\make_flowchart.py

# Laporan DOCX + PDF (butuh pywin32 + Microsoft Word)
python 04_Scripts\make_report.py --nama "Nama Mahasiswa" --nim "12345678"
```

Peta (`Map 1–5`) dan project QGIS dibuat lewat **QGIS Python**, bukan Python
biasa:

```text
QGIS -> Python Console -> Open Script
  04_Scripts\make_maps.py      # export map1_slope.png ... map5_pop.png
  04_Scripts\build_project.py  # bangun 03_Output/Maps/land_erosion_bwi.qgz
```

Urutan rebuild yang disarankan: `build_project.py` → `make_maps.py` →
`make_graphs.py` → `make_flowchart.py` → `make_report.py`. Peta, grafik, dan
diagram alur harus ada sebelum laporan dirakit.

### Laporan

Laporan lengkap (`03_Output/Report/laporan.pdf` + `laporan.docx`) dibangun
dengan:

```bash
python 04_Scripts\make_report.py --nama "Nama Mahasiswa" --nim "12345678"
```

Skrip ini membaca CSV di `03_Output/Tables`, peta di `03_Output/Maps`, grafik
di `03_Output/Graphs`, memangkas margin putih peta ke
`03_Output/Report/figures/*_crop.png`, lalu menyusun DOCX lewat Word COM dan
mengekspor PDF. Tanpa argumen `--nama`/`--nim`, halaman judul memakai
placeholder `[Nama Mahasiswa]` / `[NIM]`.

