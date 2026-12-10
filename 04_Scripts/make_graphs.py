# -*- coding: utf-8 -*-
"""Buat ulang Graph 1-3 untuk laporan (PNG 200 dpi).

Jalankan dengan Python yang punya matplotlib + rasterio + geopandas:

    python 04_Scripts/make_graphs.py
    python 04_Scripts/make_graphs.py --only graph1

Input:
  - 02_Analysis/Terrain/bwi_slope_class.tif + 01_Prepared/Vector/bwi_kec.gpkg
    (Graph 1: komposisi kelas lereng per kecamatan)
  - 03_Output/Tables/tab2_rain_slope.csv  (Graph 2)
  - 03_Output/Tables/tab5_pop_high_kec.csv (Graph 3)

Output: 03_Output/Graphs/graph1_slope_kec.png, graph2_rain_slope.png,
        graph3_pop_high_esi.png
"""
import argparse
import csv
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np

ROOT = Path(__file__).resolve().parents[1]
TAB = ROOT / "03_Output" / "Tables"
GRA = ROOT / "03_Output" / "Graphs"
KEC_GPKG = ROOT / "01_Prepared" / "Vector" / "bwi_kec.gpkg"
SLOPE_TIF = ROOT / "02_Analysis" / "Terrain" / "bwi_slope_class.tif"

DPI = 200
# Palet RdYlGn terbalik: hijau (datar) -> merah (sangat curam)
C_SLOPE = ["#1a9850", "#91cf60", "#fee08b", "#fc8d59", "#d73027"]
C_RAIN = "#2c7fb8"
C_POP = "#c0392b"

plt.rcParams.update({
    "font.size": 11,
    "axes.titlesize": 13,
    "axes.labelsize": 12,
    "xtick.labelsize": 11,
    "ytick.labelsize": 11,
})


def n0(x):
    """1163 -> '1.163' (pemisah ribuan gaya Indonesia)."""
    s = f"{float(x):,.0f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def n1(x):
    """42.809 -> '42,8'."""
    s = f"{float(x):,.1f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def read_csv(name):
    with open(TAB / name, encoding="utf-8-sig") as fh:
        return list(csv.DictReader(fh))


def slope_per_kec():
    """Hitung proporsi luas tiap kelas lereng per kecamatan dari raster."""
    import geopandas as gpd
    import rasterio
    from rasterio.features import rasterize

    with rasterio.open(SLOPE_TIF) as src:
        arr = src.read(1)
        transform = src.transform
        nodata = src.nodata
        crs = src.crs

    kec = gpd.read_file(KEC_GPKG, layer="bwi_kec", columns=["KECAMATAN"])
    kec = kec.to_crs(crs)
    ids = np.arange(1, len(kec) + 1, dtype="int32")
    rid = rasterize(
        ((geom, i) for geom, i in zip(kec.geometry, ids)),
        out_shape=arr.shape, transform=transform, fill=0, dtype="int32")

    valid = np.isfinite(arr) & (arr != nodata) & (arr >= 1) & (arr <= 5) & (rid > 0)
    combo = (rid[valid].astype(np.int64) - 1) * 5 + (arr[valid].astype(np.int64) - 1)
    counts = np.bincount(combo, minlength=len(kec) * 5).reshape(len(kec), 5)

    agg = {}
    for i, name in enumerate(kec["KECAMATAN"]):
        agg.setdefault(name, np.zeros(5))
        agg[name] += counts[i]
    rows = []
    for name, c in agg.items():
        rows.append((name, c / c.sum() * 100))
    return rows


def graph1():
    rows = slope_per_kec()
    # Urut naik berdasarkan porsi kelas 25-45 + >45, supaya yang paling curam
    # tampil paling atas (matplotlib barh menggambar dari bawah ke atas).
    rows.sort(key=lambda r: r[1][3] + r[1][4])
    names = [r[0] for r in rows]
    pct = np.array([r[1] for r in rows])
    labels = ["0-8\u00b0", "8-15\u00b0", "15-25\u00b0", "25-45\u00b0", ">45\u00b0"]

    fig, ax = plt.subplots(figsize=(7.9, 7.11))
    y = np.arange(len(names))
    left = np.zeros(len(names))
    for k, (lab, col) in enumerate(zip(labels, C_SLOPE)):
        ax.barh(y, pct[:, k], left=left, height=0.8, color=col, label=lab,
                edgecolor="white", linewidth=0.3)
        left += pct[:, k]

    ax.set_yticks(y)
    ax.set_yticklabels(names)
    ax.set_xlim(0, 100)
    ax.set_xticks(np.arange(0, 101, 20))
    ax.set_xlabel("Proporsi luas kecamatan (%)")
    ax.set_title("Komposisi kelas kemiringan lereng per kecamatan\n"
                 "Kabupaten Banyuwangi")
    ax.xaxis.grid(True, linestyle="--", alpha=0.5)
    ax.set_axisbelow(True)
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.075), ncol=5,
              frameon=False, title="Kelas lereng", fontsize=10,
              title_fontsize=10)

    out = GRA / "graph1_slope_kec.png"
    fig.tight_layout()
    fig.savefig(out, dpi=DPI, bbox_inches="tight")
    plt.close(fig)
    print(f"[OK] {out}")


def graph2():
    rows = {r["zone"]: r for r in read_csv("tab2_rain_slope.csv")}
    labels = ["0-8\u00b0", "8-15\u00b0", "15-25\u00b0", "25-45\u00b0", ">45\u00b0"]
    means = [float(rows[str(z)]["mean"]) for z in range(1, 6)]

    fig, ax = plt.subplots(figsize=(6.9, 4.095))
    x = np.arange(len(labels))
    ax.bar(x, means, width=0.66, color=C_RAIN, edgecolor="black", linewidth=0.8)
    for xi, m in zip(x, means):
        ax.text(xi, m + max(means) * 0.015, n0(m), ha="center", va="bottom",
                fontsize=10.5)

    ax.set_xticks(x)
    ax.set_xticklabels(labels)
    ax.set_ylim(0, max(means) * 1.10)
    ax.set_xlabel("Kelas kemiringan lereng")
    ax.set_ylabel("Curah hujan rata-rata (mm/tahun)")
    ax.set_title("Rata-rata curah hujan per kelas kemiringan lereng\n"
                 "Kabupaten Banyuwangi")
    ax.yaxis.grid(True, linestyle="--", alpha=0.5)
    ax.set_axisbelow(True)
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)

    out = GRA / "graph2_rain_slope.png"
    fig.tight_layout()
    fig.savefig(out, dpi=DPI, bbox_inches="tight")
    plt.close(fig)
    print(f"[OK] {out}")


def graph3():
    rows = read_csv("tab5_pop_high_kec.csv")
    rows.sort(key=lambda r: float(r["new_pct"]))  # paling tinggi di atas
    names = [r["KECAMATAN"] for r in rows]
    pct = [float(r["new_pct"]) for r in rows]

    fig, ax = plt.subplots(figsize=(6.9, 6.9))
    y = np.arange(len(names))
    ax.barh(y, pct, height=0.75, color=C_POP, edgecolor="black", linewidth=0.6)
    for yi, p in zip(y, pct):
        ax.text(p + 0.8, yi, n1(p), va="center", fontsize=10)

    ax.set_yticks(y)
    ax.set_yticklabels(names)
    ax.set_xlim(0, 50)
    ax.set_xticks(np.arange(0, 51, 10))
    ax.set_xlabel("Populasi kelas Tinggi + Sangat Tinggi\n"
                  "(% dari penduduk kecamatan)")
    ax.set_title("Persentase penduduk pada kelas kerentanan tinggi\n"
                 "Kabupaten Banyuwangi")
    ax.xaxis.grid(True, linestyle="--", alpha=0.5)
    ax.set_axisbelow(True)
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)

    out = GRA / "graph3_pop_high_esi.png"
    fig.tight_layout()
    fig.savefig(out, dpi=DPI, bbox_inches="tight")
    plt.close(fig)
    print(f"[OK] {out}")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--only", choices=["graph1", "graph2", "graph3"],
                    help="buat satu grafik saja")
    args = ap.parse_args()
    GRA.mkdir(parents=True, exist_ok=True)

    todo = {"graph1": graph1, "graph2": graph2, "graph3": graph3}
    for name, fn in todo.items():
        if args.only and args.only != name:
            continue
        try:
            fn()
        except FileNotFoundError as exc:
            print(f"[SKIP] {name}: input tidak ditemukan ({exc.filename})")


if __name__ == "__main__":
    main()
