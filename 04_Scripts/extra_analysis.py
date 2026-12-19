# -*- coding: utf-8 -*-
"""Analisis tambahan untuk revisi laporan.

Menghasilkan:
- 02_Analysis/Terrain/bwi_elev_class.tif  (5 kelas elevasi, mask kabupaten)
- 02_Analysis/Terrain/bwi_aspect_class.tif (8 arah + datar lereng < 2°, mask kabupaten)
- 03_Output/Tables/tab7b_elevasi_area.csv
- 03_Output/Tables/tab7c_aspect_area.csv
- 02_Analysis/Susceptibility/sens_permukiman/*.tif (uji sensitivitas skor permukiman)
- 03_Output/Tables/tab6_sensitivitas_permukiman.csv
"""
import csv
from pathlib import Path

import geopandas as gpd
import numpy as np
import rasterio
from rasterio.features import rasterize

ROOT = Path(__file__).resolve().parents[1]
TER = ROOT / "02_Analysis" / "Terrain"
SUSC = ROOT / "02_Analysis" / "Susceptibility"
RAIN = ROOT / "02_Analysis" / "Rainfall"
LC = ROOT / "02_Analysis" / "LandCover"
TAB = ROOT / "03_Output" / "Tables"
VEC = ROOT / "01_Prepared" / "Vector"
NODATA = -9999
CELL_KM2 = 900.0 / 1_000_000.0  # 30 m x 30 m dalam km²


def read(rel):
    with rasterio.open(ROOT / rel) as src:
        return src.read(1), src.profile


def write_raster(path, arr, profile):
    path.parent.mkdir(parents=True, exist_ok=True)
    profile = profile.copy()
    profile.update(dtype=arr.dtype, nodata=NODATA, compress="deflate")
    with rasterio.open(path, "w", **profile) as dst:
        dst.write(arr, 1)


def main():
    dem, dem_prof = read("01_Prepared/Raster/bwi_dem_30m.tif")
    slope_deg, _ = read("02_Analysis/Terrain/bwi_slope_30m.tif")
    aspect, _ = read("02_Analysis/Terrain/bwi_aspect_30m.tif")
    rain30, rain_prof = read("02_Analysis/Rainfall/bwi_rain_30m.tif")
    mask = rain30 != NODATA  # batas kabupaten pada grid analisis (3.971.268 piksel)

    # ---- elevasi 5 kelas (nilai < 0 tetap masuk kelas 0-100 m) -------------
    elev = np.full(dem.shape, NODATA, dtype=np.int16)
    elev[mask & (dem < 100)] = 1
    elev[mask & (dem >= 100) & (dem < 500)] = 2
    elev[mask & (dem >= 500) & (dem < 1000)] = 3
    elev[mask & (dem >= 1000) & (dem < 2000)] = 4
    elev[mask & (dem >= 2000)] = 5
    write_raster(TER / "bwi_elev_class.tif", elev, rain_prof)

    elev_defs = [
        (1, "0-100", "0-100 m"),
        (2, "100-500", "100-500 m"),
        (3, "500-1000", "500-1.000 m"),
        (4, "1000-2000", "1.000-2.000 m"),
        (5, ">2000", "> 2.000 m"),
    ]
    total = int(mask.sum())
    rows = []
    for k, rentang, label in elev_defs:
        n = int((elev == k).sum())
        rows.append([k, label, f"{n * CELL_KM2:.4f}", f"{100 * n / total:.2f}", n])
    with open(TAB / "tab7b_elevasi_area.csv", "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["kelas", "rentang", "luas_km2", "persen", "piksel"])
        w.writerows(rows)
        w.writerow(["Total", "", f"{total * CELL_KM2:.4f}", "100.00", total])

    # ---- aspect: 8 arah + datar (lereng < 2°) ------------------------------
    asp = np.full(dem.shape, NODATA, dtype=np.int16)
    flat = mask & (slope_deg < 2.0)
    direction = mask & ~flat
    shifted = (aspect.astype("float64") + 22.5) % 360.0
    idx = np.clip(np.floor(shifted / 45.0), 0, 7).astype(np.int16) + 1
    asp[direction] = idx[direction]
    asp[flat] = 9
    write_raster(TER / "bwi_aspect_class.tif", asp, rain_prof)

    aspect_defs = [
        (1, "Utara"), (2, "Timur Laut"), (3, "Timur"), (4, "Tenggara"),
        (5, "Selatan"), (6, "Barat Daya"), (7, "Barat"), (8, "Barat Laut"),
        (9, "Datar (lereng < 2°)"),
    ]
    rows = []
    for k, label in aspect_defs:
        n = int((asp == k).sum())
        rows.append([k, label, f"{n * CELL_KM2:.4f}", f"{100 * n / total:.2f}", n])
    with open(TAB / "tab7c_aspect_area.csv", "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["kelas", "arah", "luas_km2", "persen", "piksel"])
        w.writerows(rows)
        w.writerow(["Total", "", f"{total * CELL_KM2:.4f}", "100.00", total])

    # ---- uji sensitivitas skor permukiman ----------------------------------
    lc, lc_prof = read("02_Analysis/LandCover/bwi_lc_score.tif")
    rain_score, _ = read("02_Analysis/Rainfall/bwi_rain_score.tif")
    slope_score, _ = read("02_Analysis/Terrain/bwi_slope_class.tif")
    esi_raw, raw_prof = read("02_Analysis/Susceptibility/bwi_esi_raw.tif")
    esi_cls, cls_prof = read("02_Analysis/Susceptibility/bwi_esi.tif")

    kec = gpd.read_file(VEC / "bwi_kec.gpkg", layer="bwi_kec")
    with rasterio.open(ROOT / "01_Prepared/Raster/bwi_dem_30m.tif") as src:
        tr, shape, crs = src.transform, src.shape, src.crs
    kec = kec.to_crs(crs)
    rid = rasterize(
        ((geom, i) for i, geom in enumerate(kec.geometry, 1)),
        out_shape=shape, transform=tr, fill=0, dtype="int32",
    )
    lahan = gpd.read_file(VEC / "bwi_lahan.gpkg", layer="bwi_lahan").to_crs(crs)
    perm = lahan[lahan["Name"] == "Permukiman"]
    perm_mask = rasterize(
        ((geom, 1) for geom in perm.geometry),
        out_shape=shape, transform=tr, fill=0, dtype="uint8",
    ).astype(bool)

    valid = (lc != NODATA) & (slope_score > 0) & (rain_score > 0)

    def classify(raw):
        out = np.zeros(raw.shape, dtype=np.int16)
        out[raw <= 1.625] = 1
        out[(raw > 1.625) & (raw <= 2.025)] = 2
        out[(raw > 2.025) & (raw <= 2.375)] = 3
        out[(raw > 2.375) & (raw <= 2.875)] = 4
        out[raw > 2.875] = 5
        return out

    pop = {str(r.KECAMATAN).upper(): float(r.Penduduk) for r in kec.itertuples()}
    area = {str(r.KECAMATAN).upper(): float(r.area_km2) for r in kec.itertuples()}
    name_by_id = {i: str(r.KECAMATAN).upper() for i, r in enumerate(kec.itertuples(), 1)}

    def hitung_penduduk(classes, valid_mask):
        alloc = 0.0
        high = 0.0
        for i, name in name_by_id.items():
            m = valid_mask & (rid == i)
            if not m.any():
                continue
            cnt = np.bincount(classes[m], minlength=6)
            total_km2 = cnt.sum() * CELL_KM2
            high_km2 = (cnt[4] + cnt[5]) * CELL_KM2
            alloc += pop[name] * total_km2 / area[name]
            high += pop[name] * high_km2 / area[name]
        return alloc, high, 100.0 * high / alloc

    out_dir = SUSC / "sens_permukiman"
    out_dir.mkdir(parents=True, exist_ok=True)
    sens_rows = []
    for score in (4, 3, 2):
        lc_mod = lc.copy()
        if score != 4:
            lc_mod[valid & perm_mask & (lc == 4)] = score
        raw = (0.45 * slope_score.astype("float32")
               + 0.35 * lc_mod.astype("float32")
               + 0.20 * rain_score.astype("float32"))
        cls = np.full(shape, NODATA, dtype=np.int16)
        cls[valid] = classify(raw[valid])
        if score == 4:
            write_raster(out_dir / "bwi_lc_score_perm4.tif", lc_mod, lc_prof)
            write_raster(out_dir / "bwi_esi_raw_perm4.tif", np.where(valid, raw, NODATA).astype("float32"), raw_prof)
            write_raster(out_dir / "bwi_esi_perm4.tif", cls, cls_prof)
        else:
            write_raster(out_dir / f"bwi_lc_score_perm{score}.tif", lc_mod, lc_prof)
            write_raster(out_dir / f"bwi_esi_raw_perm{score}.tif", np.where(valid, raw, NODATA).astype("float32"), raw_prof)
            write_raster(out_dir / f"bwi_esi_perm{score}.tif", cls, cls_prof)
        alloc, high, pct = hitung_penduduk(cls, valid)
        sens_rows.append([score, f"{alloc:.0f}", f"{high:.0f}", f"{pct:.2f}"])
        if score == 4:
            # cek terhadap hasil resmi
            print(f"skor 4 (asli): allocated={alloc:,.0f} high={high:,.0f} pct={pct:.2f}%")
        else:
            print(f"skor {score}: allocated={alloc:,.0f} high={high:,.0f} pct={pct:.2f}%")

    with open(TAB / "tab6_sensitivitas_permukiman.csv", "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["skor_permukiman", "penduduk_teralokasi", "penduduk_tinggi_sangat_tinggi", "proporsi_persen"])
        w.writerows(sens_rows)

    print("selesai")


if __name__ == "__main__":
    main()
