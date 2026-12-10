# TODO — Land Erosion Susceptibility Analysis (Banyuwangi)

Checklist kerja. Tandai `[x]` kalau selesai. Urutan dari atas ke bawah.

**Legenda:** `P1` wajib · `P2` penting · `P3` opsional/nilai tambah

---

## 0. Setup

- [x] `P1` Konfirmasi CRS analisis: **EPSG:32750** (UTM 50S); sumber data EPSG:4326
- [x] `P1` Cek folder `Data Tugas/` lengkap dan tidak diubah
- [x] `P1` Baseline checksum `Data Tugas/` → `04_Scripts/data_checksums.sha256`; verifikasi dengan `python 04_Scripts/verify_data.py`
- [x] `P2` Simpan project QGIS di `03_Output/Maps/` (mis. `land_erosion_bwi.qgz`)

## 1. Data Preparation

- [x] `P1` Ekstrak Kabupaten Banyuwangi dari `Jatim_Kab.shp` → `01_Prepared/Vector/bwi_kab.gpkg`
- [x] `P1` Ekstrak kecamatan Banyuwangi (filter atribut `KAB_KOTA`, bukan select by location) → `bwi_kec.gpkg`
- [x] `P1` Bereskan kecamatan duplikat/sliver (34 fitur → 21 poligon dominan); `Penduduk` dari poligon dominan
- [x] `P1` Hitung `area_km2` & `density` dari geometri UTM 50S (field `Luas` tidak dipakai)
- [x] `P1` Clip/reproject DEM Jatim → `01_Prepared/Raster/bwi_dem_30m.tif` (buffer 2 km, pixel 30 m)
- [x] `P1` Filter titik hujan dalam buffer 10–15 km BWI → `01_Prepared/Rainfall/bwi_rain_pts.gpkg`
- [x] `P1` Clip tutupan lahan → `01_Prepared/Vector/bwi_lahan.gpkg` (497 fitur, 17 kelas, 3.568,26 km²)
- [x] `P2` Tentukan & catat asumsi unit rainfall (cm/th → `Rain_mm = Rain × 10`, rata-rata ±2.348,65 mm/th)
- [x] `P1` Tambah field `Rain_mm` di `bwi_rain_pts.gpkg` (mean 2.348,65 mm/th, 210/210 terisi)

## 2. Terrain Analysis

- [x] `P1` Slope (derajat) → `02_Analysis/Terrain/bwi_slope_30m.tif` (0–76,23°, mean 7,45°)
- [x] `P1` Aspect → `02_Analysis/Terrain/bwi_aspect_30m.tif` (0–359,82°, NoData -9999 diperbaiki)
- [x] `P1` Klasifikasi elevasi (<100, 100–500, 500–1000, >1000 m) → `bwi_elev_class.tif`
- [x] `P1` Klasifikasi slope (0–8, 8–15, 15–25, 25–45, >45°) → `bwi_slope_class.tif`
- [x] `P2` Klasifikasi aspect (8 arah + flat) → `bwi_aspect_class.tif` (kelas 1–8 + 9 datar)
- [x] `P1` Statistik luas & % per kelas slope (Table 1) → `03_Output/Tables/tab1_slope_area.csv`


## 3. Rainfall Interpolation

- [x] `P1` Interpolasi **IDW** (power 2) → `02_Analysis/Rainfall/bwi_rain_idw.tif` (2.991 × 3.471, 30 m, sejajar DEM)
- [x] `P1` Pembanding **TIN linear** → `bwi_rain_tin.tif` + **Kriging** (LOOCV via `pykrige`, tanpa raster)
- [x] `P1` Validasi **LOOCV → RMSE**, metode terpilih: **IDW p=2** (RMSE 1.545 mm; kriging 1.429 mm tapi kolaps ke rata-rata)
- [x] `P1` Clip hasil terbaik ke batas BWI → `bwi_rain_30m.tif` (2.991 × 3.471, sejajar DEM, 3.971.268 px)
- [x] `P1` Rata-rata rainfall per kelas slope (Table 2) → `03_Output/Tables/tab2_rain_slope.csv` (mean 2.416 / 2.364 / 2.293 / 2.289 / 2.477 mm; total 3.971.268 px)

## 4. Land Cover

- [x] `P1` Reclass 17 kelas → skor 1–5 via field `skor` di `bwi_lahan.gpkg` (hutan → tanah terbuka/tambang)
- [x] `P1` Mask tubuh air, rawa, tambak (4 kelas, 27,18 km² → -9999)
- [x] `P1` Rasterize skor ke grid DEM → `02_Analysis/LandCover/bwi_lc_score.tif` (2.991 × 3.471; px 1.231.137 / 1.745.789 / 411.502 / 475.464 / 70.623; total 3.934.515)
- [x] `P1` Skor hujan 1–5 (ambang tetap 1500/2000/2500/3000 mm, `min <= value < max`, NoData -9999) → `02_Analysis/Rainfall/bwi_rain_score.tif` (px 224.245 / 483.364 / 1.674.652 / 1.252.683 / 336.324)
- [x] `P1` Skor slope 1–5 = pakai `bwi_slope_class.tif` langsung (1 = 0–8°, 5 = >45°), tanpa reclass

## 5. Erosion Susceptibility

- [x] `P1` Raster calculator: `ESI = 0,45×Slope + 0,35×LandCover + 0,20×Rainfall` → `02_Analysis/Susceptibility/bwi_esi_raw.tif` (min 1,000 / max 5,000 / mean 2,094; valid 3.934.515 px; 64 nilai unik)
- [x] `P1` Klasifikasi 5 kelas (natural breaks / Jenks: 1,625 / 2,025 / 2,375 / 2,875) → `02_Analysis/Susceptibility/bwi_esi.tif` (px 534.753 / 1.443.492 / 897.685 / 854.156 / 204.429)
- [x] `P1` Raster to vector: polygonize → Fix geometries → `bwi_esi.gpkg` (54.889 fitur) → Intersect × `bwi_kec` → `bwi_esi_kec.gpkg` (55.534 fitur, 3.539,65 km²)
- [x] `P2` Uji sensitivitas bobot alternatif (mis. 50/30/20) untuk diskusi
- [x] `P1` Luas & % per kelas ESI (Table 3, Table 4) → `tab3_esi_kec.csv` (104 baris), `tab4_pop_esi.csv` (5 baris)

## 6. Populasi & Statistik per Kecamatan

- [x] `P1` Intersect ESI vektor × `bwi_kec` → luas tiap kelas per kecamatan (Table 3) → `tab3_esi_kec.csv` (104 baris, total 3.539,65 km²)
- [x] `P1` Populasi area-weighted: `Penduduk × (luas_kelas_di_kec / luas_kec)`
- [x] `P1` Total populasi & % per kelas ESI (Table 4) → `tab4_pop_esi.csv` (259.196 / 1.296.497 / 690.182 / 703.017 / 93.554; total 3.042.447)
- [x] `P1` Populasi kelas *high* per kecamatan + % (Table 5) → `tab5_pop_high_kec.csv` (21 baris, total 796.570; GLAGAH 42,8% · GIRI 5,0%)
- [x] `P1` Komposisi slope per kecamatan (Graph 1) → `03_Output/Graphs/graph1_slope_kec.png` (zonal histogram, 21 kec × 5 kelas, total 3.573,68 km²)
- [x] `P1` Rata-rata rainfall per kelas slope (Graph 2) → `03_Output/Graphs/graph2_rain_slope.png`
- [x] `P1` % populasi high-ESI per kecamatan (Graph 3) → `03_Output/Graphs/graph3_pop_high_esi.png`

## 7. Peta

Semua peta wajib: judul, legenda, skala, north arrow, sumber, CRS.

- [x] `P1` Map 1 — Slope classification → `03_Output/Maps/map1_slope.png`
- [x] `P1` Map 2 — Rainfall distribution → `map2_rain.png`
- [x] `P1` Map 3 — Land cover classification → `map3_lc.png`
- [x] `P1` Map 4 — Erosion susceptibility classification → `map4_esi.png`
- [x] `P1` Map 5 — Population distribution by susceptibility class → `map5_pop.png`
- [ ] `P2` Peta pendukung: elevasi, aspect (raster sudah ada, peta belum dibuat)

## 8. Laporan

- [x] `P1` Bab 1 — Introduction & problem description
- [x] `P1` Bab 2 — Study area description (Banyuwangi)
- [x] `P1` Bab 3 — Data sources & preparation
- [x] `P1` Bab 4 — Methodology & workflow + **flowchart**
- [x] `P1` Bab 5 — Results (5 peta, 5 tabel, 3 grafik)
- [x] `P1` Bab 6 — Discussion & interpretation (jawab 5 pertanyaan)
- [x] `P1` Bab 7 — Conclusions (terstruktur per rumusan masalah)
- [ ] `P1` Cantumkan **nama & NIM** di halaman judul — masih placeholder `[Nama Mahasiswa]` / `[NIM]`; jalankan `make_report.py --nama "..." --nim "..."`
- [x] `P1` Tulis limitasi: asumsi populasi uniform, data dummy, unit rainfall, kualitas batas kecamatan
- [x] `P1` Sebutkan CRS + semua sumber data
- [x] `P1` Export PDF → `03_Output/Report/laporan.pdf` (29 halaman, 13 tabel)

## 9. Final Check

- [x] `P1` Semua angka di tabel/grafik konsisten dengan peta (cek silang Tabel 7–12 vs peta)
- [x] `P1` Semua output tersimpan di folder yang benar
- [x] `P1` File `Data Tugas/` tetap utuh (`verify_data.py`: 37 OK, 0 berubah)
- [x] `P1` Submit PDF

## 10. Rapikan Repo (GitHub)

- [x] `P1` Pindahkan `make_maps.py` ke `04_Scripts/`
- [x] `P1` Hapus file sekali pakai: `fix_map4.py`, `2.qgz`, `*.qmd`, `__pycache__/`
- [x] `P1` Tambah `04_Scripts/make_graphs.py` (Graph 1-3 dari raster + CSV)
- [x] `P1` Path skrip dibuat relatif (`Path(__file__).resolve().parents[1]`)
- [x] `P1` Update `.gitignore`, `.env.example`, `requirements.txt`
- [x] `P1` Update README: struktur folder, daftar skrip, cara rebuild, tracked vs ignored
- [x] `P1` Pindahkan brief tugas ke `docs/Tugas GIS.docx`
- [x] `P1` Regenerasi grafik + laporan (29 halaman) setelah skrip baru
- [ ] `P2` `git init` + commit pertama
- [ ] `P2` Putuskan: hapus data besar dari disk atau cukup di-ignore Git
