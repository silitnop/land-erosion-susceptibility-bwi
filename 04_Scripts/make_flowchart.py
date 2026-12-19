# -*- coding: utf-8 -*-
"""Bikin diagram alur (flowchart) metodologi untuk laporan. Output PNG 200 dpi."""
import os
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch

OUT = str(Path(__file__).resolve().parents[1] / "03_Output" / "Report" / "figures")
os.makedirs(OUT, exist_ok=True)

C_IN = "#d9ead3"      # input
C_PROC = "#cfe2f3"    # proses
C_CORE = "#fff2cc"    # inti
C_OUT = "#fce5cd"     # output
EDGE = "#333333"

fig, ax = plt.subplots(figsize=(7.6, 9.9), dpi=220)
ax.set_xlim(0, 1)
ax.set_ylim(0, 1)
ax.axis("off")


def box(x, y, w, h, text, color, fs=9.2, bold=False):
    p = FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.008,rounding_size=0.012",
                       linewidth=1.2, edgecolor=EDGE, facecolor=color, zorder=2)
    ax.add_patch(p)
    ax.text(x + w / 2, y + h / 2, text, ha="center", va="center", fontsize=fs,
            zorder=3, linespacing=1.4, fontweight="bold" if bold else "normal")
    return (x, y, w, h)


def arrow(x1, y1, x2, y2, lw=1.3):
    ax.add_patch(FancyArrowPatch((x1, y1), (x2, y2), arrowstyle="-|>",
                                 mutation_scale=12, linewidth=lw,
                                 color=EDGE, zorder=1, shrinkA=0, shrinkB=0))


# ---------------------------------------------------------------- kolom utama
cx, cw = 0.28, 0.44
b1 = box(cx, 0.882, cw, 0.075,
         "DATA MASUKAN\nDEM SRTM 30 m\nTutupan lahan Kementerian Kehutanan 2011\n210 titik curah hujan simulasi (radius 15 km)",
         C_IN, fs=8.0)
b2 = box(cx, 0.788, cw, 0.066,
         "PRA-PENGOLAHAN\nClip & proyeksi ke EPSG:32750\nperbaikan geometri", C_PROC, fs=8.9)
arrow(cx + cw / 2, b1[1], cx + cw / 2, b2[1] + b2[3])

# cabang tiga
bw = 0.29
xs = [0.045, 0.355, 0.665]
branch = [
    ("LERENG\nSlope dari DEM\n5 kelas (0–8° … >45°)\nskor 1–5", xs[0]),
    ("CURAH HUJAN\nIDW power 2\n5 kelas (1.500–3.000 mm)\nskor 1–5", xs[1]),
    ("TUTUPAN LAHAN\n17 kelas → skor 1–5\n(1 hutan, 5 tanah terbuka)", xs[2]),
]
bb = [box(x, 0.638, bw, 0.098, txt, C_PROC, fs=8.3) for txt, x in branch]

# garis distribusi dari b2 ke tiga kotak
ytop = b2[1]
yline = 0.763
ax.plot([cx + cw / 2, cx + cw / 2], [ytop, yline], color=EDGE, lw=1.3, zorder=1)
ax.plot([bb[0][0] + bw / 2, bb[2][0] + bw / 2], [yline, yline], color=EDGE, lw=1.3, zorder=1)
for b in bb:
    arrow(b[0] + bw / 2, yline, b[0] + bw / 2, b[1] + b[3])

# merge ke overlay
ybot = 0.612
ax.plot([bb[0][0] + bw / 2, bb[2][0] + bw / 2], [ybot, ybot], color=EDGE, lw=1.3, zorder=1)
for b in bb:
    ax.plot([b[0] + bw / 2, b[0] + bw / 2], [b[1], ybot], color=EDGE, lw=1.3, zorder=1)

b4 = box(cx, 0.508, cw, 0.074,
         "OVERLAY BERBOBOT\nESI = 0,45·Lereng + 0,35·Tutupan\n+ 0,20·Hujan",
         C_CORE, fs=9.2)
arrow(cx + cw / 2, ybot, cx + cw / 2, b4[1] + b4[3])

b5 = box(cx, 0.408, cw, 0.074,
         "KLASIFIKASI JENKS (5 KELAS)\nambang 1,625 · 2,025 · 2,375 · 2,875\nSangat Rendah → Sangat Tinggi",
         C_CORE, fs=8.3)
arrow(cx + cw / 2, b4[1], cx + cw / 2, b5[1] + b5[3])

b6 = box(cx, 0.312, cw, 0.066,
         "RASTER → VEKTOR\nPolygonize · fix geometry\nintersect batas kecamatan", C_PROC, fs=8.9)
arrow(cx + cw / 2, b5[1], cx + cw / 2, b6[1] + b6[3])

b7 = box(cx, 0.200, cw, 0.086,
         "STATISTIK ZONAL & POPULASI\nLuas kelas per kecamatan\npopulasi area-weighted", C_PROC, fs=8.9)
arrow(cx + cw / 2, b6[1], cx + cw / 2, b7[1] + b7[3])

b8 = box(cx, 0.088, cw, 0.082,
         "OUTPUT\n7 peta · 15 tabel · 4 grafik · laporan PDF", C_OUT, fs=9.2)
arrow(cx + cw / 2, b7[1], cx + cw / 2, b8[1] + b8[3])

ax.text(0.5, 0.972, "Alur Analisis Kerentanan Erosi Lahan Kabupaten Banyuwangi",
        ha="center", va="center", fontsize=11.5, fontweight="bold")

ax.text(0.5, 0.040,
        "Catatan: metode interpolasi dipilih lewat LOOCV (IDW p=2, RMSE 1.545 mm/tahun).\n"
        "Curah hujan merupakan data simulasi; populasi berasal dari atribut Penduduk Jatim_Kec.shp dan bersifat dummy.",
        ha="center", va="center", fontsize=7.4, color="#444444", style="italic", linespacing=1.5)

fig.subplots_adjust(left=0.01, right=0.99, top=0.99, bottom=0.01)
out = os.path.join(OUT, "flowchart.png")
fig.savefig(out, dpi=220, facecolor="white")
print("saved", out, os.path.getsize(out) // 1024, "KB")
