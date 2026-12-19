# -*- coding: utf-8 -*-
"""
Generator laporan PDF: baca tabel CSV, susun DOCX via Word COM, export PDF.
Jalankan dengan Python yang punya pywin32 + Microsoft Word:

    python 04_Scripts\\make_report.py
    python 04_Scripts\\make_report.py --nama "Nama Mahasiswa" --nim "123456"
"""
import csv
import os
import sys
import argparse
from pathlib import Path

import win32com.client as win32
import pyogrio
from PIL import Image

ap = argparse.ArgumentParser()
ap.add_argument("--nama", default="Sultan Naufal Ghatfan El Anwary")
ap.add_argument("--nim", default="2802459241")
ap.add_argument("--kelas", default="LB01")
ap.add_argument("--out", default="laporan_GIS_Sultan",
                help="nama berkas keluaran tanpa ekstensi di 03_Output/Report")
ARGS = ap.parse_args()
NAMA = ARGS.nama
NIM = ARGS.nim
KELAS = ARGS.kelas
OUT_BASE = ARGS.out

BASE = Path(__file__).resolve().parents[1]
TAB = BASE / "03_Output" / "Tables"
MAP = BASE / "03_Output" / "Maps"
GRA = BASE / "03_Output" / "Graphs"
REP = BASE / "03_Output" / "Report"
FIG = REP / "figures"

CM = 28.3465  # points per cm


# ------------------------------------------------------------------ number fmt
def n1(x):
    s = f"{float(x):,.1f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def n0(x):
    s = f"{float(x):,.0f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def n2(x):
    s = f"{float(x):,.2f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


from decimal import Decimal, ROUND_HALF_UP


def d1(x):
    q = Decimal(str(x)).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)
    return f"{q:,.1f}".replace(",", "X").replace(".", ",").replace("X", ".")


def d2(x):
    q = Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    return f"{q:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def pcsv(s):
    return str(s).replace(".", ",")


# ------------------------------------------------------------------ data
def read_csv(name):
    with open(os.path.join(TAB, name), encoding="utf-8-sig") as fh:
        return list(csv.DictReader(fh))


tab1 = read_csv("tab1_slope_area.csv")
tab2 = read_csv("tab2_rain_slope.csv")
tab3 = read_csv("tab3_esi_kec.csv")
tab4 = read_csv("tab4_pop_esi.csv")
tab5 = read_csv("tab5_pop_high_kec.csv")
tab7b = read_csv("tab7b_elevasi_area.csv")
tab7c = read_csv("tab7c_aspect_area.csv")
tab6sens = read_csv("tab6_sensitivitas_permukiman.csv")
ELEV = {r["kelas"]: r for r in tab7b}
ASPEK = {r["kelas"]: r for r in tab7c}
SENS = {r["skor_permukiman"]: r for r in tab6sens}

KEC_DF = pyogrio.read_dataframe(
    os.path.join(BASE, r"01_Prepared\Vector\bwi_kec.gpkg"),
    columns=["KECAMATAN", "Penduduk", "area_km2", "density"]).sort_values("KECAMATAN")

# pivot luas ESI per kecamatan
KEC = sorted({r["KECAMATAN"] for r in tab3})
PIV = {k: {c: 0.0 for c in "12345"} for k in KEC}
for r in tab3:
    PIV[r["KECAMATAN"]][r["kelas"]] += float(r["sum"])
PIV_TOT = {c: sum(PIV[k][c] for k in KEC) for c in "12345"}
LUAS_ESI = sum(PIV_TOT.values())

RAIN = {r["zone"]: r for r in tab2}
POP = {r["kelas"]: r for r in tab4}
POP_TOT = sum(float(r["sum"]) for r in tab4)
POP_HIGH = sum(float(r["sum"]) for r in tab5)

# ------------------------------------------------------------------ Word setup
word = win32.DispatchEx("Word.Application")
word.Visible = False
word.DisplayAlerts = 0
doc = word.Documents.Add()
doc.PageSetup.PageWidth = 21.0 * CM
doc.PageSetup.PageHeight = 29.7 * CM
doc.PageSetup.TopMargin = 2.5 * CM
doc.PageSetup.BottomMargin = 2.5 * CM
doc.PageSetup.LeftMargin = 3.0 * CM
doc.PageSetup.RightMargin = 2.5 * CM

styles = doc.Styles

normal = styles("Normal")
normal.Font.Name = "Times New Roman"
normal.Font.Size = 11
normal.ParagraphFormat.Alignment = 3
normal.ParagraphFormat.FirstLineIndent = 1.0 * CM
normal.ParagraphFormat.SpaceBefore = 0
normal.ParagraphFormat.SpaceAfter = 6
normal.ParagraphFormat.LineSpacingRule = 0

for nm, size in (("Heading 1", 14), ("Heading 2", 12), ("Heading 3", 11)):
    st = styles(nm)
    st.Font.Name = "Times New Roman"
    st.Font.Size = size
    st.Font.Bold = True
    st.Font.Italic = False
    st.Font.Color = 0
    st.Font.AllCaps = False
    st.ParagraphFormat.FirstLineIndent = 0
    st.ParagraphFormat.Alignment = 1 if nm == "Heading 1" else 0
    st.ParagraphFormat.KeepWithNext = True
    st.ParagraphFormat.SpaceBefore = 0 if nm == "Heading 1" else 14
    st.ParagraphFormat.SpaceAfter = 18 if nm == "Heading 1" else 6
    st.ParagraphFormat.PageBreakBefore = (nm == "Heading 1")

cap = styles("Caption")
cap.Font.Name = "Times New Roman"
cap.Font.Size = 9
cap.Font.Italic = False
cap.Font.Color = 0
cap.ParagraphFormat.Alignment = 1
cap.ParagraphFormat.FirstLineIndent = 0
cap.ParagraphFormat.SpaceBefore = 4
cap.ParagraphFormat.SpaceAfter = 10
cap.ParagraphFormat.LineSpacingRule = 0

CUSTOM_STYLES = {}
for nm in ("Caption Gambar", "Caption Tabel"):
    st = styles.Add(nm, 1)
    st.Font.Name = "Times New Roman"
    st.Font.Size = 9
    st.Font.Italic = False
    st.Font.Color = 0
    st.ParagraphFormat.Alignment = 1
    st.ParagraphFormat.FirstLineIndent = 0
    st.ParagraphFormat.SpaceBefore = 4
    st.ParagraphFormat.SpaceAfter = 10
    st.ParagraphFormat.LineSpacingRule = 0
    CUSTOM_STYLES[nm] = st
for _i in range(1, styles.Count + 1):
    _ = styles(_i).NameLocal

for nm in ("List Bullet", "List Bullet 2"):
    st = styles(nm)
    st.Font.Name = "Times New Roman"
    st.Font.Size = 11
    st.ParagraphFormat.SpaceAfter = 3
    st.ParagraphFormat.LineSpacingRule = 0

# ------------------------------------------------------------------ helpers
def _last_par():
    doc.Content.InsertParagraphAfter()
    return doc.Paragraphs(doc.Paragraphs.Count)


def P(text="", style=None, bold=False, italic=False, size=None, align=None,
      before=None, after=None, indent=None, keep=False):
    p = _last_par()
    if text:
        p.Range.Text = text
    st = CUSTOM_STYLES.get(style) if style in CUSTOM_STYLES else (styles(style) if style else styles("Normal"))
    p.Style = st
    if bold:
        p.Range.Font.Bold = True
    if italic:
        p.Range.Font.Italic = True
    if size:
        p.Range.Font.Size = size
    # Reset ke format style, supaya paragraf tidak mewarisi format paragraf
    # sebelumnya (mis. rata tengah / indentasi dari rumus).
    pf = st.ParagraphFormat
    al = pf.Alignment
    p.Format.Alignment = align if align is not None else (al if al in (0, 1, 2, 3) else 3)
    p.Format.SpaceBefore = before if before is not None else pf.SpaceBefore
    p.Format.SpaceAfter = after if after is not None else pf.SpaceAfter
    p.Format.FirstLineIndent = indent if indent is not None else pf.FirstLineIndent
    p.Format.LeftIndent = pf.LeftIndent
    p.Format.RightIndent = pf.RightIndent
    p.Format.KeepWithNext = keep
    return p


def H1(text):
    p = P(text, style="Heading 1")
    return p


def H2(text, newpage=False):
    p = P(text, style="Heading 2")
    if newpage:
        p.Format.PageBreakBefore = True
    return p


def H3(text):
    return P(text, style="Heading 3", after=4)


def BULLETS(items):
    for it in items:
        P(it, style="List Bullet")


def NUM(items, start=1):
    for i, it in enumerate(items, start):
        p = P("%d.\t%s" % (i, it), indent=-0.6 * CM)
        p.Format.LeftIndent = 0.9 * CM


def PAGEBREAK():
    rng = doc.Content
    rng.Collapse(0)
    rng.InsertBreak(7)


def CAPTION(text, keep=False, kind="tabel"):
    style = "Caption Gambar" if kind == "gambar" else "Caption Tabel"
    p = P(text, style=style)
    p.Format.KeepWithNext = keep
    # TC field tersembunyi agar caption masuk ke Daftar Gambar / Daftar Tabel
    rng = p.Range
    rng.Collapse(0)
    ident = "G" if kind == "gambar" else "T"
    safe = text.replace('"', "'")
    doc.Fields.Add(rng, -1, 'TC "%s" \\f %s \\l 1' % (safe, ident))
    return p


def SUMBER(text):
    if not text:
        return None
    if not text.startswith("Sumber:"):
        text = "Sumber: " + text
    p = P(text, size=9, italic=True, align=0, indent=0, before=2, after=10)
    p.Format.LineSpacingRule = 0
    return p


def CATATAN(text):
    p = P(text, size=9, italic=True, align=0, indent=0, before=0, after=10)
    p.Format.LineSpacingRule = 0
    return p


def IMG(path, width_cm, caption, max_h_cm=17.0, source=None):
    im = Image.open(path)
    ratio = im.height / im.width
    w = width_cm
    h = w * ratio
    if h > max_h_cm:
        h = max_h_cm
        w = h / ratio
    last = doc.Paragraphs.Last
    if last.Range.Text.strip():
        p = P("", indent=0)
    else:
        p = last
    p.Format.Alignment = 1
    p.Format.FirstLineIndent = 0
    p.Format.LeftIndent = 0
    p.Format.RightIndent = 0
    p.Format.SpaceAfter = 0
    p.Format.SpaceBefore = 0
    p.Format.KeepWithNext = True
    rng = p.Range
    rng.Collapse(1)
    shp = doc.InlineShapes.AddPicture(path, False, True, rng)
    shp.Width = w * CM
    shp.Height = h * CM
    CAPTION(caption, keep=bool(source), kind="gambar")
    if source:
        SUMBER(source)
    return shp


def map_crop(name):
    """Peta 03_Output/Maps dipangkas margin putihnya agar tampil lebih besar."""
    src = os.path.join(MAP, name + ".png")
    dst = os.path.join(FIG, name + "_crop.png")
    if os.path.exists(dst) and os.path.getmtime(dst) >= os.path.getmtime(src):
        return dst
    from PIL import ImageChops
    im = Image.open(src).convert("RGB")
    bg = Image.new("RGB", im.size, (255, 255, 255))
    bbox = ImageChops.difference(im, bg).getbbox()
    pad = 24
    box = (max(0, bbox[0] - pad), max(0, bbox[1] - pad),
           min(im.width, bbox[2] + pad), min(im.height, bbox[3] + pad))
    os.makedirs(FIG, exist_ok=True)
    im.crop(box).save(dst)
    return dst


HEAD_FILL = 235 + 235 * 256 + 235 * 65536   # abu-abu muda


def TABLE(headers, rows, widths, aligns=None, font=8.5, total_row=False,
          caption=None, header_fill=HEAD_FILL, source=None, note=None):
    if caption:
        CAPTION(caption, keep=True, kind="tabel")
    ncol = len(headers)
    rng = doc.Content
    rng.Collapse(0)
    tbl = doc.Tables.Add(rng, len(rows) + 1, ncol)
    tbl.PreferredWidthType = 2
    tbl.PreferredWidth = 100
    tbl.Rows.Alignment = 1
    tbl.Range.Font.Name = "Times New Roman"
    tbl.Range.Font.Size = font
    tbl.Range.ParagraphFormat.FirstLineIndent = 0
    tbl.Range.ParagraphFormat.SpaceBefore = 0
    tbl.Range.ParagraphFormat.SpaceAfter = 0
    tbl.Range.ParagraphFormat.LineSpacingRule = 0
    tbl.TopPadding = 1.5
    tbl.BottomPadding = 1.5
    tbl.LeftPadding = 3
    tbl.RightPadding = 3
    tbl.Borders.InsideLineStyle = 1
    tbl.Borders.OutsideLineStyle = 1
    tbl.Borders.InsideLineWidth = 4
    tbl.Borders.OutsideLineWidth = 8
    tbl.Borders.InsideColor = 0
    tbl.Borders.OutsideColor = 0
    for j, w in enumerate(widths, 1):
        tbl.Columns(j).Width = w * CM
    for j, htxt in enumerate(headers, 1):
        cell = tbl.Cell(1, j)
        cell.Range.Text = str(htxt)
        cell.Range.Font.Bold = True
        cell.Range.ParagraphFormat.Alignment = 1
        cell.VerticalAlignment = 1
        cell.Shading.BackgroundPatternColor = header_fill
    tbl.Rows(1).HeadingFormat = True
    tbl.Rows(1).AllowBreakAcrossPages = False
    for i, row in enumerate(rows, 2):
        for j, val in enumerate(row, 1):
            cell = tbl.Cell(i, j)
            cell.Range.Text = str(val)
            cell.VerticalAlignment = 1
            if aligns and j <= len(aligns):
                cell.Range.ParagraphFormat.Alignment = aligns[j - 1]
            if total_row and i == len(rows) + 1:
                cell.Range.Font.Bold = True
                cell.Shading.BackgroundPatternColor = 245 + 245 * 256 + 245 * 65536
    if source:
        SUMBER(source)
    if note:
        CATATAN(note)
    return tbl


# ------------------------------------------------------------------ COVER
P("", align=1, indent=0, before=0, after=8)
P("", align=1, indent=0, before=0, after=8)
P("", align=1, indent=0, before=18, after=8)
P("Analisis Kerentanan Erosi Lahan Kabupaten Banyuwangi, Jawa Timur Menggunakan Overlay "
  "Berbobot dan Interpolasi Curah Hujan Berbasis Sistem Informasi Geografis",
  size=14, bold=True, align=1, indent=0, before=0, after=8)
P("Studi Kasus: Topik G - Land Erosion Susceptibility Analysis", bold=True,
  align=1, indent=0, before=0, after=8)
P("", align=1, indent=0, before=0, after=8)
P("Quantitative GIS Analysis", size=13, bold=True, align=1, indent=0, before=0, after=8)
P("", align=1, indent=0, before=0, after=8)
P("Tugas Individu", bold=True, align=1, indent=0, before=0, after=8)
P("Name:", bold=True, align=1, indent=0, before=0, after=8)
P(NAMA, align=1, indent=0, before=0, after=8)
P("NIM:", bold=True, align=1, indent=0, before=0, after=8)
P(NIM, align=1, indent=0, before=0, after=8)
P("", align=1, indent=0, before=0, after=8)
P("Class Program: " + KELAS, bold=True, align=1, indent=0, before=0, after=8)
P("", align=1, indent=0, before=0, after=8)
P("UNIVERSITAS BINA NUSANTARA", size=14, bold=True, align=1, indent=0, before=0, after=8)
P("COMPUTER SCIENCE", size=14, bold=True, align=1, indent=0, before=0, after=8)
P("2026, ODD SEMESTER", size=14, bold=True, align=1, indent=0, before=0, after=8)
P("", align=1, indent=0, before=150, after=0)
PAGEBREAK()

# ------------------------------------------------------------------ TOC
P("DAFTAR ISI", size=14, bold=True, align=1, indent=0, before=0, after=18)
rng = doc.Content
rng.Collapse(0)
toc = doc.TablesOfContents.Add(rng, True, 1, 2)
for nm, size in (("TOC 1", 10.5), ("TOC 2", 10.5)):
    st = styles(nm)
    st.Font.Name = "Times New Roman"
    st.Font.Size = size
    st.ParagraphFormat.SpaceAfter = 0
    st.ParagraphFormat.LineSpacingRule = 0
P("", after=0)

# ------------------------------------------------------------------ DAFTAR GAMBAR & TABEL
PAGEBREAK()
P("DAFTAR GAMBAR", size=14, bold=True, align=1, indent=0, before=0, after=18)
rng = doc.Content
rng.Collapse(0)
doc.Fields.Add(rng, -1, 'TOC \\h \\z \\f G')
P("", after=0)

PAGEBREAK()
P("DAFTAR TABEL", size=14, bold=True, align=1, indent=0, before=0, after=18)
rng = doc.Content
rng.Collapse(0)
doc.Fields.Add(rng, -1, 'TOC \\h \\z \\f T')
P("", after=0)

# ================================================================== BAB 1
H1("BAB 1  PENDAHULUAN")

H2("1.1  Latar Belakang")
P("Erosi lahan merupakan proses pelepasan dan pengangkutan partikel tanah oleh air atau angin "
  "yang berlangsung secara alami, tetapi dapat dipercepat oleh perubahan tutupan lahan dan "
  "aktivitas manusia. Proses ini dipengaruhi oleh tiga kelompok faktor utama, yaitu energi "
  "penyebab erosi (curah hujan dan limpasan permukaan), kondisi medan (terutama kemiringan "
  "lereng), serta daya tahan permukaan (tutupan lahan dan praktik pengelolaan). Ketika ketiga "
  "faktor tersebut berada pada kondisi yang merugikan, laju erosi dapat melampaui laju "
  "pembentukan tanah, sehingga produktivitas lahan menurun, sedimentasi meningkat, dan risiko "
  "banjir serta longsor di hilir ikut naik.")
P("Kabupaten Banyuwangi memiliki kondisi fisik yang sangat beragam. Bagian barat laut didominasi "
  "oleh pegunungan dan perbukitan vulkanik, termasuk kawasan Gunung Raung dan dataran tinggi "
  "Ijen, dengan kemiringan lereng yang curam. Bagian tengah hingga selatan berupa dataran rendah "
  "dan dataran aluvial yang relatif datar, sementara pesisir timur dan selatan berbatasan "
  "langsung dengan Selat Bali dan Samudra Hindia. Keragaman tersebut membuat Banyuwangi menjadi "
  "wilayah yang menarik untuk kajian erosi: di satu sisi terdapat hutan dan perkebunan di wilayah "
  "curam, di sisi lain terdapat sawah, pertanian lahan kering, permukiman, dan kawasan terbuka "
  "yang terus berkembang.")
P("Tekanan terhadap lahan di Banyuwangi cukup nyata. Perluasan permukiman, pembukaan lahan untuk "
  "pertanian dan perkebunan, serta aktivitas penambangan dan wisata dapat mengurangi tutupan "
  "vegetasi pada lereng yang peka terhadap erosi. Informasi mengenai lokasi dan luas wilayah yang "
  "rentan menjadi penting agar penanganan dapat diprioritaskan secara tepat, bukan hanya "
  "berdasarkan perkiraan. Sistem Informasi Geografis (SIG) memungkinkan penggabungan beberapa "
  "parameter spasial secara terukur sehingga kerentanan dapat dipetakan dan dikuantifikasi.")
P("Kajian ini menggunakan pendekatan indeks kerentanan erosi (Erosion Susceptibility Index, ESI) "
  "yang menyusun skor kemiringan lereng, tutupan lahan, dan curah hujan dalam satu formula "
  "berbobot. Perlu ditegaskan bahwa indeks ini menunjukkan potensi relatif suatu wilayah terhadap "
  "erosi, bukan laju kehilangan tanah dalam satuan ton per hektar per tahun sebagaimana pada "
  "USLE/RUSLE. Dengan demikian, hasil kajian lebih sesuai digunakan untuk perencanaan prioritas "
  "dan pembandingan antarwilayah, bukan untuk perhitungan teknis konservasi tanah pada skala "
  "petak.")

H2("1.2  Rumusan Masalah")
P("Berdasarkan latar belakang di atas, kajian ini menjawab lima pertanyaan berikut.")
NUM([
    "Di mana dan berapa luas wilayah Kabupaten Banyuwangi yang memiliki kerentanan erosi tinggi "
    "dan sangat tinggi berdasarkan kombinasi lereng, tutupan lahan, dan curah hujan?",
    "Kecamatan mana yang paling terekspos, baik dilihat dari luas wilayah rentan maupun dari "
    "jumlah penduduk yang tinggal di dalamnya?",
    "Tutupan lahan apa yang paling berkontribusi terhadap tingginya kelas kerentanan, dan "
    "bagaimana peran tutupan hutan dalam menekan kerentanan?",
    "Seberapa besar pengaruh pemberian skor tinggi pada kelas permukiman terhadap proporsi "
    "penduduk yang dikategorikan berada di kelas tinggi, dan apakah hal ini berpotensi "
    "menggelembungkan hasil?",
    "Intervensi apa yang paling diprioritaskan, dan di kecamatan mana intervensi tersebut perlu "
    "difokuskan?",
])

H2("1.3  Tujuan")
BULLETS([
    "Menyusun peta sebaran kemiringan lereng, curah hujan, dan tutupan lahan Kabupaten Banyuwangi "
    "pada resolusi 30 m.",
    "Menghitung dan mengklasifikasikan indeks kerentanan erosi ke dalam lima kelas menggunakan "
    "metode natural breaks (Jenks).",
    "Mengkuantifikasi luas setiap kelas kerentanan per kecamatan serta estimasi jumlah penduduk "
    "yang tinggal pada kelas tinggi dan sangat tinggi.",
    "Merumuskan prioritas intervensi konservasi tanah berdasarkan hasil analisis dan "
    "keterbatasannya.",
])

H2("1.4  Ruang Lingkup dan Batasan")
BULLETS([
    "Wilayah kajian adalah seluruh administrasi Kabupaten Banyuwangi, Jawa Timur, seluas "
    "±3.574 km², dengan unit analisis 21 kecamatan.",
    "Parameter yang dipakai terbatas pada tiga faktor: kemiringan lereng, tutupan lahan, dan "
    "curah hujan tahunan. Faktor lain seperti jenis tanah, panjang lereng, dan praktik konservasi "
    "tidak dimasukkan karena keterbatasan data.",
    "Analisis dilakukan pada resolusi raster 30 m dengan sistem koordinat EPSG:32750 "
    "(WGS 84 / UTM zone 50S).",
    "Hasil berupa kelas kerentanan relatif (1–5), bukan laju erosi aktual, dan belum divalidasi "
    "terhadap pengukuran erosi lapangan.",
])

H2("1.5  Sistematika Penulisan")
P("Laporan ini disusun dalam tujuh bab dengan urutan sebagai berikut.")
NUM([
    "Bab 1 Pendahuluan memuat latar belakang, rumusan masalah, tujuan, ruang lingkup, dan "
    "sistematika penulisan.",
    "Bab 2 Wilayah Studi menguraikan letak dan batas administrasi, kondisi fisik, serta "
    "kependudukan Kabupaten Banyuwangi.",
    "Bab 3 Data dan Persiapan Data menjelaskan sumber data, sistem koordinat, tahap persiapan, "
    "dan kualitas data yang dipakai.",
    "Bab 4 Metodologi memaparkan alur analisis, penurunan setiap parameter, pembobotan, "
    "klasifikasi, dan estimasi populasi.",
    "Bab 5 Hasil dan Pembahasan menyajikan tujuh peta, delapan tabel, dan empat grafik beserta "
    "interpretasi angkanya.",
    "Bab 6 Diskusi dan Interpretasi membahas pola kerentanan, kecamatan yang paling terekspos, "
    "peran tutupan lahan, uji sensitivitas, dan keterbatasan kajian.",
    "Bab 7 Kesimpulan merangkum jawaban atas rumusan masalah serta saran untuk kajian lanjutan.",
])

# ================================================================== BAB 2
H1("BAB 2  WILAYAH STUDI")

H2("2.1  Letak dan Batas Administrasi")
P("Kabupaten Banyuwangi terletak di ujung paling timur Provinsi Jawa Timur, pada posisi sekitar "
  "113,83°–114,60° BT dan 7,88°–8,78° LS. Wilayah ini berbatasan dengan Kabupaten Situbondo di "
  "sebelah utara, Kabupaten Bondowoso di barat laut, Kabupaten Jember di sebelah barat, Selat "
  "Bali di sebelah timur, dan Samudra Hindia di sebelah selatan. Banyuwangi merupakan kabupaten "
  "terluas di Jawa Timur dan dikenal sebagai pintu masuk utama dari Pulau Bali melalui pelabuhan "
  "Ketapang.")
P("Secara administratif, wilayah kajian terdiri atas 21 kecamatan setelah proses pembersihan "
  "geometri. Jumlah ini lebih sedikit dari jumlah kecamatan resmi karena data batas yang "
  "digunakan memuat beberapa poligon duplikat dan sliver. Kecamatan dengan wilayah terluas "
  "adalah Pasanggaran (±588 km²), Tegal Dlimo (±579 km²), dan Wongsorejo (±406 km²), sedangkan "
  "kecamatan terkecil adalah Giri (±22,5 km²) dan Banyuwangi (±41 km²). Ringkasan karakteristik "
  "wilayah studi disajikan pada Tabel 1.")

rows = [
    ["Luas wilayah (raster 30 m)", "3.574,14 km²"],
    ["Jumlah kecamatan", "21"],
    ["Total penduduk (data atribut)", n0(3087511) + " jiwa"],
    ["Kepadatan rata-rata", n0(3087511 / 3573.71) + " jiwa/km²"],
    ["Elevasi", "0 – 3.273 m dpl"],
    ["Kemiringan lereng", "0 – 76,23° (rata-rata 7,45°)"],
    ["Curah hujan terinterpolasi", "52 – 4.994 mm/tahun (rata-rata 2.385,52 mm)"],
    ["Sistem koordinat analisis", "EPSG:32750 (WGS 84 / UTM 50S)"],
    ["Resolusi raster", "30 m (2.991 × 3.471 piksel)"],
    ["Kelas tutupan lahan", "17 kelas (setelah masking tubuh air)"],
]
TABLE(["Parameter", "Nilai"], rows, [6.5, 9.0], aligns=[0, 0], font=9.5,
      caption="Tabel 1. Ringkasan karakteristik wilayah studi.",
      source="DEM SRTM 30 m (2014); BIG (2008); data curah hujan simulasi, diolah.")

H2("2.2  Kondisi Fisik")
P("Bentang lahan Banyuwangi tersusun dari dataran pantai di timur dan selatan, dataran aluvial "
  "di bagian tengah, serta pegunungan dan perbukitan vulkanik di barat laut. Elevasi wilayah "
  "berkisar dari 0 m di pesisir hingga ±3.273 m di kawasan Gunung Raung. Berdasarkan DEM 30 m, "
  "35,4% wilayah berada di bawah 100 m, 43,5% berada pada 100–500 m, dan 7,4% berada di atas "
  "1.000 m. Bagian utara dan barat laut dengan elevasi tinggi umumnya "
  "juga memiliki kemiringan lereng yang besar.")
P("Kemiringan lereng merupakan faktor yang paling membedakan wilayah. Hasil analisis menunjukkan "
  "bahwa 65,9% wilayah tergolong datar (0–8°) dan hanya 5,5% yang tergolong curam hingga sangat "
  "curam (di atas 25°). Meskipun kecil secara proporsi, wilayah curam tersebut terkonsentrasi di "
  "kecamatan-kecamatan pegunungan dan berpotensi menjadi sumber erosi yang penting karena "
  "kecepatan aliran permukaan meningkat tajam seiring bertambahnya kemiringan.")
P("Curah hujan tahunan hasil interpolasi berkisar antara 52 mm hingga 4.994 mm, dengan rata-rata "
  "2.385,52 mm. Pola umumnya menunjukkan nilai yang lebih tinggi di wilayah pegunungan barat laut "
  "dan menurun ke arah dataran rendah timur, walaupun sebarannya tidak sepenuhnya mulus karena "
  "keterbatasan kerapatan titik hujan. Nilai ekstrem rendah sekitar 52 mm berasal dari satu titik "
  "pengamatan yang jauh lebih kering daripada titik di sekitarnya dan perlu diperlakukan sebagai "
  "outlier.")
P("Tutupan lahan didominasi oleh hutan dan perkebunan. Hutan menutupi sekitar 31,3% wilayah, "
  "sedangkan kelompok perkebunan, HTI, dan sawah menutupi sekitar 44,4%. Pertanian lahan kering "
  "dan permukiman bersama-sama mencakup sekitar 12,1%, dan tanah terbuka sekitar 1,8%. Tubuh air, "
  "rawa, dan tambak seluas ±27,18 km² dikeluarkan dari analisis karena bukan lahan yang mengalami "
  "erosi permukaan.")

H2("2.3  Kependudukan")
P("Data atribut penduduk pada shapefile administrasi menunjukkan total 3.087.511 jiwa untuk 21 "
  "kecamatan, dengan kepadatan rata-rata ±864 jiwa/km². Penduduk terkonsentrasi di kecamatan "
  "perkotaan dan pesisir, seperti Giri (3.734 jiwa/km²), Cluring (3.680 jiwa/km²), Banyuwangi "
  "(3.449 jiwa/km²), Srono (2.839 jiwa/km²), dan Muncar (2.661 jiwa/km²). Sebaliknya, kecamatan "
  "luas di bagian barat dan barat laut seperti Pasanggaran (257 jiwa/km²), Tegal Dlimo "
  "(309 jiwa/km²), Kalibaru (458 jiwa/km²), dan Wongsorejo (463 jiwa/km²) memiliki kepadatan "
  "rendah.")
P("Perlu dicatat bahwa nilai penduduk pada dataset tugas bersifat dummy dan tidak sepenuhnya "
  "sama dengan publikasi resmi. Total penduduk seluruh fitur (34 poligon) mencapai sekitar 4,83 "
  "juta jiwa, jauh di atas angka riil, sehingga setelah duplikat dan sliver dibersihkan angka "
  "turun menjadi 3,09 juta jiwa. Karena itu, estimasi jumlah penduduk pada kelas kerentanan "
  "dalam laporan ini harus dibaca sebagai ilustrasi sebaran relatif, bukan angka absolut untuk "
  "perencanaan.")

rows = []
for _, r in KEC_DF.iterrows():
    rows.append([r["KECAMATAN"].title(), n2(r["area_km2"]), n0(r["Penduduk"]), n0(r["density"])])
rows.append(["Total / rata-rata", n2(KEC_DF["area_km2"].sum()), n0(KEC_DF["Penduduk"].sum()),
             n0(KEC_DF["Penduduk"].sum() / KEC_DF["area_km2"].sum())])
TABLE(["Kecamatan", "Luas (km²)", "Penduduk (jiwa)", "Kepadatan (jiwa/km²)"], rows,
      [5.0, 3.4, 3.6, 3.5], aligns=[0, 2, 2, 2], font=8.6, total_row=True,
      caption="Tabel 2. Luas, jumlah penduduk, dan kepadatan penduduk per kecamatan.",
      source="BIG (2008, penduduk dummy), diolah.")


# ================================================================== BAB 3
H1("BAB 3  DATA DAN PERSIAPAN DATA")

H2("3.1  Sumber Data")
P("Kajian ini menggunakan lima kelompok data yang seluruhnya berasal dari dataset tugas. Data "
  "mentah disimpan pada folder Data Tugas dan tidak diubah; seluruh hasil pengolahan ditulis ke "
  "folder 01_Prepared, 02_Analysis, dan 03_Output. Ringkasan sumber data disajikan pada Tabel 3.")

rows = [
    ["1", "Batas kabupaten dan kecamatan", "Administrasi/Jatim_Kab.shp, Jatim_Kec.shp",
     "Shapefile, EPSG:4326", "Unit analisis, luas, dan atribut Penduduk", "BIG (2008)"],
    ["2", "Model elevasi digital", "Elevasi/Jatim_Elev.tif",
     "GeoTIFF SRTM ±30 m, EPSG:4326", "Turunan slope dan aspect", "SRTM 1 arc-second (2014)"],
    ["3", "Tutupan lahan", "Lahan/Jatim_Lahan.shp",
     "Shapefile, EPSG:4326", "Skor kerentanan tutupan lahan", "Kementerian Kehutanan (2011)"],
    ["4", "Titik curah hujan", "Rainfall/jatim_rain.csv",
     "CSV, 3.700 titik", "Interpolasi curah hujan tahunan", "Data curah hujan simulasi"],
    ["5", "Sungai dan danau (opsional)", "OSM Jawa/rivers.shp, lakes.shp",
     "Shapefile, EPSG:4326", "Tidak dipakai dalam perhitungan ESI", "OpenStreetMap (2023)"],
]
TABLE(["No", "Data", "Berkas", "Format / CRS", "Kegunaan", "Sumber"], rows,
      [0.8, 2.7, 3.3, 2.3, 3.2, 3.2], aligns=[1, 0, 0, 0, 0, 0], font=7.8,
      caption="Tabel 3. Sumber data yang digunakan dalam analisis.",
      source="BIG (2008); SRTM 1 arc-second (2014); Kementerian Kehutanan (2011); "
             "data curah hujan simulasi; OpenStreetMap (2023), diolah.")

H2("3.2  Sistem Koordinat dan Resolusi")
P("Seluruh data sumber menggunakan sistem koordinat geografis WGS 84 (EPSG:4326) dengan satuan "
  "derajat. Karena perhitungan luas, jarak, dan kemiringan memerlukan satuan metrik, seluruh data "
  "diproyeksikan ke WGS 84 / UTM zone 50S (EPSG:32750) yang mencakup wilayah Jawa Timur bagian "
  "timur. Pada proyeksi ini, satu piksel DEM berukuran 30 × 30 m atau 900 m², sehingga konversi "
  "jumlah piksel ke luas dilakukan dengan mengalikan 900 m².")
P("Raster analisis disusun pada grid yang sama dengan DEM, yaitu 2.991 kolom × 3.471 baris. "
  "Kesamaan grid ini penting agar operasi raster (overlay, zonal statistics, dan raster to "
  "vector) tidak memerlukan resampling ulang yang dapat menggeser batas antar kelas.")

H2("3.3  Persiapan Data")
P("Persiapan dilakukan secara bertahap untuk memastikan setiap lapisan memiliki geometri yang "
  "valid dan konsisten.")
BULLETS([
    "Administrasi. Kabupaten Banyuwangi diekstrak dari Jatim_Kab.shp berdasarkan atribut "
    "KAB_KOTA. Kecamatan diekstrak dari Jatim_Kec.shp dengan filter atribut yang sama, lalu "
    "diperiksa secara manual. Data awal memuat 34 poligon dengan hanya 21 nama kecamatan unik; "
    "poligon duplikat dan sliver di bawah 0,2 km² digabungkan, dan atribut Penduduk diambil dari "
    "poligon dominan. Luas dan kepadatan dihitung dari geometri di UTM 50S karena field Luas pada "
    "data sumber tidak konsisten.",
    "Elevasi. DEM dipotong dengan buffer 2 km di sekitar batas kabupaten agar analisis tepi tidak "
    "terganggu, kemudian diproyeksikan dan diresample ke piksel 30 m. Nilai NoData asli 32767 "
    "diganti menjadi -9999, dan piksel laut (nilai ≤ 0) dikeluarkan dari statistik.",
    "Tutupan lahan. Sebanyak 118 geometri tidak valid diperbaiki dengan Fix geometries, kemudian "
    "data dipotong ke batas kabupaten. Hasilnya 497 fitur dengan 17 kelas dan luas 3.568,26 km² "
    "atau 99,84% luas kabupaten. Empat kelas perairan (tubuh air, rawa, tambak, semak belukar "
    "rawa) diberi nilai -9999 agar tidak dianggap sebagai lahan kering.",
    "Curah hujan. Dari 3.700 titik pada jatim_rain.csv, dipilih 210 titik yang berada dalam "
    "radius 15 km dari batas kabupaten (100 titik di dalam, 110 di luar). Nilai curah hujan "
    "dibaca sebagai cm/tahun dan dikonversi menjadi mm/tahun dengan mengalikan 10, sehingga "
    "rata-rata titik menjadi ±2.348,65 mm/tahun.",
])

H2("3.4  Kualitas Data dan Asumsi Awal")
P("Beberapa keterbatasan data telah diidentifikasi sejak tahap persiapan dan perlu diingat ketika "
  "membaca hasil. Pertama, brief menyatakan data curah hujan berada dalam satuan mm/tahun, tetapi "
  "nilai pada berkas hanya berkisar 5–501. Nilai sebesar itu tidak masuk akal sebagai curah hujan "
  "tahunan Banyuwangi (mm/tahun), sehingga dalam kajian ini nilai tersebut diperlakukan sebagai "
  "cm/tahun dan dikonversi dengan faktor 10 agar skor curah hujan berbasis ambang absolut "
  "(1.500–3.000 mm) tetap bermakna. Data hujan juga merupakan data simulasi untuk latihan, "
  "sehingga hasil interpolasi dibaca sebagai keluaran latihan analisis spasial, bukan kondisi "
  "curah hujan riil. Kedua, "
  "atribut penduduk bersifat dummy dan totalnya tidak sama dengan publikasi resmi. Ketiga, batas "
  "kecamatan pada data sumber tidak sepenuhnya bersih sehingga jumlah kecamatan menjadi 21, bukan "
  "25. Keempat, data tutupan lahan hanya mewakili satu periode dan tidak menangkap perubahan "
  "musiman. Asumsi dan keterbatasan ini dibahas lebih lanjut pada Subbab 6.7.")

P("Sebelum analisis dimulai, integritas data mentah diverifikasi dengan checksum SHA-256 untuk "
  "seluruh berkas pada folder Data Tugas dan hasilnya dicatat pada "
  "04_Scripts/data_checksums.sha256. Verifikasi diulang pada akhir pekerjaan untuk memastikan "
  "tidak ada berkas yang berubah. Pemeriksaan konsistensi juga dilakukan pada hasil antara: "
  "seluruh raster analisis memiliki dimensi 2.991 × 3.471 piksel dengan extent dan resolusi yang "
  "sama, luas kabupaten hasil raster (3.574,14 km²) berselisih hanya 0,01% terhadap luas hasil "
  "hitung geometri vektor (3.573,71 km²), dan luas tutupan lahan setelah pemotongan mencapai "
  "3.568,26 km² atau 99,84% luas kabupaten.")
P("Secara ringkas, ada empat asumsi utama yang dipakai dalam kajian ini. Satuan curah hujan "
  "dibaca sebagai cm/tahun lalu dikonversi dengan faktor 10, sehingga rata-rata titik menjadi "
  "2.348,65 mm/tahun yang masih berada dalam rentang iklim Jawa Timur bagian timur. Penduduk "
  "dianggap tersebar merata di dalam setiap kecamatan. Pembobotan 45/35/20 dianggap mewakili "
  "peran relatif ketiga faktor dan diuji melalui analisis sensitivitas pada Subbab 6.6. Kelas "
  "perairan dianggap bukan permukaan yang mengalami erosi sehingga dikeluarkan dari analisis. "
  "Setiap asumsi dibahas kembali pada Subbab 6.4 dan 6.7 beserta implikasinya terhadap cara "
  "membaca hasil.")

# ================================================================== BAB 4
H1("BAB 4  METODOLOGI")

H2("4.1  Kerangka Kerja")
P("Alur analisis disusun dalam empat tahap besar: persiapan data, penurunan parameter, overlay "
  "berbobot, dan klasifikasi serta statistik. Data masukan terdiri atas DEM, tutupan lahan, dan "
  "titik curah hujan. Ketiga parameter diturunkan menjadi skor 1–5 pada grid 30 m yang sama, lalu "
  "digabungkan dengan bobot tertentu menjadi indeks kerentanan erosi. Indeks tersebut "
  "diklasifikasikan ke dalam lima kelas, diubah menjadi vektor, dan diiris dengan batas kecamatan "
  "untuk keperluan statistik dan estimasi populasi. Alur lengkap ditunjukkan pada Gambar 1.")
IMG(os.path.join(FIG, "flowchart.png"), 15.2,
    "Gambar 1. Diagram alur analisis kerentanan erosi lahan Kabupaten Banyuwangi.", max_h_cm=18.7)

H2("4.2  Analisis Terrain")
P("Kemiringan lereng diturunkan dari DEM menggunakan algoritma Horn yang tersedia pada tool "
  "Slope di QGIS. Algoritma ini menghitung gradien elevasi dari delapan piksel tetangga sehingga "
  "lebih stabil pada medan bergelombang dibandingkan operator sederhana. Hasil slope dinyatakan "
  "dalam derajat dengan rentang 0–76,23° dan rata-rata 7,45°.")
P("Kemiringan kemudian diklasifikasikan menjadi lima kelas yang mengikuti kelas kemiringan yang "
  "umum dipakai dalam analisis medan, yaitu 0–8° (datar), 8–15° (landai), 15–25° (sedang), "
  "25–45° (curam), dan di atas 45° (sangat curam). Kelas 1 sampai 5 dipakai langsung sebagai skor "
  "lereng, sehingga lereng datar memperoleh skor 1 dan lereng sangat curam memperoleh skor 5.")
P("Aspect dan kelas elevasi juga diturunkan dari DEM dan disajikan pada Subbab 5.2 dan 5.3 "
  "sebagai informasi pendukung. Keduanya tidak dimasukkan ke dalam formula ESI: elevasi sudah "
  "terwakili oleh lereng, sedangkan pengaruh aspect terhadap erosi tidak dapat dipisahkan dengan "
  "baik pada data yang tersedia dan relatif kecil di lintang sekitar 8° LS.")

H2("4.3  Interpolasi Curah Hujan")
P("Curah hujan tahunan diinterpolasi dari 210 titik pengamatan ke seluruh grid 30 m. Metode utama "
  "yang dipakai adalah Inverse Distance Weighting (IDW) dengan power 2, yang menghitung nilai "
  "suatu lokasi sebagai rata-rata berbobot dari titik-titik di sekitarnya, dengan bobot "
  "berbanding terbalik terhadap kuadrat jarak. IDW dipilih karena sederhana, tidak memerlukan "
  "asumsi distribusi, dan menghasilkan permukaan yang mudah dijelaskan. Data curah hujan "
  "merupakan data simulasi untuk keperluan latihan, sehingga hasil interpolasi tidak mencerminkan "
  "kondisi curah hujan aktual.")
P("Untuk memastikan pilihan metode, dilakukan validasi leave-one-out cross validation (LOOCV). "
  "Setiap titik dikeluarkan satu per satu, diinterpolasi dari titik lainnya, lalu selisihnya "
  "dihitung. Metode pembanding meliputi IDW power 1, 2, dan 3, TIN linear, serta kriging "
  "exponential dan spherical. Hasilnya disajikan pada Tabel 4.")

rows = [
    ["Kriging exponential", "1.428,6", "RMSE terendah, tetapi permukaan kolaps ke rata-rata"],
    ["Kriging spherical", "1.441,8", "Sama, variasi spasial sangat lemah"],
    ["IDW power 1", "1.441,5", "Terlalu halus, cenderung merata"],
    ["IDW power 2 (dipakai)", "1.545,3", "Keseimbangan antara detail lokal dan stabilitas"],
    ["IDW power 3", "1.644,1", "Terlalu tajam di sekitar titik (bullseye)"],
    ["TIN linear", "1.718,9", "Hanya 196 dari 210 titik yang berhasil divalidasi"],
]
TABLE(["Metode", "RMSE (mm/tahun)", "Catatan"], rows, [4.6, 3.4, 7.5],
      aligns=[0, 1, 0], font=9,
      caption="Tabel 4. Perbandingan RMSE hasil LOOCV antar metode interpolasi.",
      source="data curah hujan simulasi (210 titik), diolah.")

P("Kriging memang menghasilkan RMSE sedikit lebih rendah, tetapi variogram menunjukkan nugget "
  "sekitar 80% dari sill. Artinya, variasi curah hujan pada jarak dekat sangat besar dan korelasi "
  "spasialnya lemah, sehingga permukaan kriging hampir datar dan tidak mampu membedakan wilayah. "
  "Standar deviasi data mencapai ±1.421 mm, sedangkan RMSE seluruh metode berkisar 1.429–1.719 mm. "
  "Artinya tidak ada metode yang lebih baik daripada sekadar memakai nilai rata-rata sebagai "
  "prediksi: kriging hanya setara, sedangkan IDW dan TIN justru sedikit lebih buruk. Kondisi ini "
  "wajar untuk data simulasi dengan korelasi spasial yang lemah. Karena itu pemilihan metode "
  "tidak didasarkan pada RMSE semata, melainkan pada kemampuan mempertahankan variasi spasial. "
  "IDW power 2 dipilih karena menghasilkan permukaan yang masih membedakan wilayah, sedangkan "
  "kriging menghasilkan permukaan hampir datar. Hasil interpolasi dibaca sebagai keluaran latihan "
  "analisis spasial, bukan prediksi curah hujan riil.")
P("Hasil interpolasi kemudian dipotong ke batas kabupaten. Nilai minimum dan maksimumnya adalah "
  "52 mm dan 4.994 mm per tahun, dengan rata-rata 2.385,52 mm. Nilai sangat rendah di sekitar "
  "satu titik perlu diperlakukan sebagai outlier, sedangkan pola melingkar (bullseye) di sekitar "
  "titik hujan merupakan konsekuensi khas metode IDW.")

H2("4.4  Skoring Tutupan Lahan")
P("Tutupan lahan dikelompokkan menjadi lima skor berdasarkan perkiraan daya tahan permukaan "
  "terhadap erosi. Hutan memperoleh skor terendah karena tajuk dan serasahnya melindungi tanah, "
  "sedangkan tanah terbuka memperoleh skor tertinggi karena hampir tidak memiliki pelindung. "
  "Pemberian skor disajikan pada Tabel 5.")

rows = [
    ["1", "Sangat rendah", "Hutan Lahan Kering Primer, Hutan Lahan Kering Sekunder, Hutan Mangrove Primer, Hutan Mangrove Sekunder",
     "Tajuk rapat, akar kuat, serasah tebal"],
    ["2", "Rendah", "HTI, Perkebunan, Sawah",
     "Vegetasi menutup sebagian besar permukaan, ada pengelolaan"],
    ["3", "Sedang", "Pertanian Lahan Kering Bercampur Semak, Semak/Belukar, Savana",
     "Penutupan tidak kontinu, permukaan kadang terbuka"],
    ["4", "Tinggi", "Pertanian Lahan Kering, Permukiman",
     "Tanah sering terbuka, aliran permukaan tidak terhambat"],
    ["5", "Sangat tinggi", "Tanah Terbuka",
     "Hampir tanpa vegetasi, sangat mudah tererosi"],
]
TABLE(["Skor", "Kategori", "Kelas tutupan lahan", "Pertimbangan"], rows,
      [1.4, 2.9, 6.9, 4.3], aligns=[1, 0, 0, 0], font=8.6,
      caption="Tabel 5. Skor kerentanan untuk 17 kelas tutupan lahan.",
      source="Kementerian Kehutanan (2011), diolah.")

P("Kelas perairan, yaitu Tubuh Air, Rawa, Tambak, dan Semak/Belukar Rawa, tidak diberi skor dan "
  "dikeluarkan dari analisis. Kelas-kelas tersebut bukan permukaan tanah yang mengalami erosi, "
  "sehingga memasukkannya akan menurunkan indeks secara semu. Skor tutupan lahan kemudian "
  "dirasterkan ke grid DEM sehingga setiap piksel memiliki satu nilai 1–5.")

H2("4.5  Overlay Berbobot")
P("Ketiga skor digabungkan dengan formula linear berbobot berikut:")
P("ESI = 0,45 × Skor Lereng + 0,35 × Skor Tutupan Lahan + 0,20 × Skor Curah Hujan",
  align=1, bold=True, indent=0, before=4, after=8)
P("Bobot tersebut mencerminkan peran masing-masing faktor. Kemiringan lereng diberi bobot "
  "terbesar karena merupakan pengendali utama kecepatan aliran permukaan dan energi angkut. "
  "Tutupan lahan diberi bobot kedua karena menentukan seberapa besar tanah terlindungi dari "
  "tumbukan butir hujan dan aliran permukaan. Curah hujan diberi bobot lebih kecil karena "
  "sebarannya relatif luas dan tidak sekuat dua faktor lain dalam membedakan lokasi pada skala "
  "kecamatan. Pembobotan ini bersifat expert judgement dan bukan hasil kalibrasi statistik "
  "terhadap data erosi terukur.")
P("Karena setiap skor berada pada rentang 1–5 dan jumlah bobot sama dengan 1, nilai ESI juga "
  "berada pada rentang 1–5. Rata-rata ESI hasil perhitungan adalah 2,094, dengan 64 nilai unik "
  "yang mencerminkan kombinasi diskret ketiga skor. Sebagai pemeriksaan konsistensi, rata-rata "
  "berbobot lereng (1,586), tutupan lahan (2,087), dan curah hujan (3,249) menghasilkan "
  "0,45(1,586) + 0,35(2,087) + 0,20(3,249) = 2,093, yang sesuai dengan rata-rata ESI.")

H2("4.6  Klasifikasi dan Estimasi Populasi")
P("Nilai ESI diklasifikasikan menjadi lima kelas menggunakan natural breaks (Jenks). Metode ini "
  "memilih batas kelas yang meminimalkan variasi di dalam kelas dan memaksimalkan variasi antar "
  "kelas, sehingga batas yang terbentuk mengikuti pengelompokan alami nilai ESI. Batas yang "
  "diperoleh adalah 1,625; 2,025; 2,375; dan 2,875, dengan label Sangat Rendah, Rendah, Sedang, "
  "Tinggi, dan Sangat Tinggi.")
P("Raster hasil klasifikasi diubah menjadi poligon, diperbaiki geometrinya, lalu diiris dengan "
  "batas kecamatan. Dari proses ini diperoleh 55.534 fitur yang mencakup 3.539,65 km². Luas "
  "setiap kelas dihitung dengan menjumlahkan field luas pada atribut hasil irisan. Selisih "
  "sekitar 34 km² terhadap luas kabupaten berasal dari kelas perairan yang dikeluarkan serta "
  "perbedaan generalisasi raster ke vektor.")
P("Estimasi jumlah penduduk pada setiap kelas dilakukan secara area-weighted, yaitu jumlah "
  "penduduk suatu kecamatan dikalikan dengan proporsi luas kelas tersebut di dalam kecamatan:",
  keep=True)
P("Penduduk kelas k di kecamatan i = Penduduk(i) × Luas kelas k(i) / Luas kecamatan(i)",
  align=1, indent=0, bold=True, before=4, after=8)
P("Pendekatan ini mengasumsikan bahwa penduduk terdistribusi merata di seluruh wilayah kecamatan. "
  "Asumsi tersebut tentu tidak sepenuhnya benar karena penduduk cenderung terkonsentrasi di "
  "permukiman dan dekat jalan, tetapi merupakan pendekatan yang lazim dipakai ketika data "
  "penduduk hanya tersedia pada tingkat kecamatan. Total penduduk yang berhasil dialokasikan "
  "adalah 3.042.447 jiwa, atau sekitar 98,5% dari total atribut, karena sebagian kecil wilayah "
  "kecamatan tertutup perairan dan tidak memiliki kelas ESI.")

H2("4.7  Implementasi Perangkat Lunak")
P("Seluruh pengolahan dikerjakan di QGIS 3.40 dengan bantuan beberapa tool bawaan dan skrip "
  "Python (PyQGIS) untuk pekerjaan berulang seperti pembuatan legenda dan tata letak peta. "
  "Rangkaian tool yang dipakai pada setiap tahap diringkas pada Tabel 6.")

rows = [
    ["Ekstraksi & proyeksi", "Select by attribute, Clip, Warp (Reproject)",
     "bwi_kab, bwi_kec, bwi_dem_30m"],
    ["Turunan terrain", "Slope (algoritma Horn), Aspect", "bwi_slope_30m, bwi_aspect_30m"],
    ["Interpolasi hujan", "IDW power 2 (210 titik), Clip raster", "bwi_rain_30m"],
    ["Skor tematik", "Reclassify by table, Rasterize (field skor)",
     "bwi_slope_class, bwi_rain_score, bwi_lc_score"],
    ["Overlay berbobot", "Raster calculator", "bwi_esi_raw"],
    ["Klasifikasi & vektor", "Natural breaks, Polygonize, Fix geometries", "bwi_esi"],
    ["Statistik & populasi", "Intersect, Zonal statistics, Field calculator",
     "bwi_esi_kec, tab3–tab5"],
]
TABLE(["Tahap", "Tool QGIS", "Keluaran"], rows, [3.4, 8.2, 3.9],
      aligns=[0, 0, 0], font=8.4,
      caption="Tabel 6. Tool QGIS yang dipakai pada setiap tahap analisis.",
      source="analisis QGIS 3.40, diolah.")

P("Konsistensi grid dijaga dengan menjalankan seluruh operasi raster pada extent, resolusi, dan "
  "sistem koordinat yang sama dengan DEM 30 m. Tidak ada resampling antar tahap, sehingga posisi "
  "piksel selalu dapat dibandingkan satu sama lain. Operasi vektor baru dilakukan setelah raster "
  "final terbentuk, yaitu pada tahap polygonize dan intersect dengan batas kecamatan, agar luas "
  "setiap kelas dapat dihitung langsung dari geometri dalam satuan meter.")
P("Perhitungan luas memakai geometri hasil proyeksi UTM 50S, bukan field luas bawaan data sumber. "
  "Pendekatan ini dipilih karena field luas pada shapefile administrasi tidak konsisten dengan "
  "geometri setelah penggabungan poligon. Nilai luas yang dilaporkan pada Bab 5 karena itu "
  "merupakan luas hasil hitung ulang, sehingga totalnya dapat berbeda sedikit dari luas resmi "
  "kabupaten.")

# ================================================================== BAB 5
H1("BAB 5  HASIL DAN PEMBAHASAN")

H2("5.1  Kemiringan Lereng")
P("Peta kelas kemiringan lereng disajikan pada Gambar 2. Sebagian besar wilayah Banyuwangi "
  "berada pada kelas datar hingga landai. Kelas 0–8° menutupi 2.354,78 km² atau 65,88% wilayah, "
  "diikuti kelas 8–15° seluas 565,60 km² (15,82%) dan kelas 15–25° seluas 456,18 km² (12,76%). "
  "Kelas curam 25–45° mencakup 190,56 km² (5,33%), sedangkan kelas sangat curam di atas 45° hanya "
  "7,02 km² (0,20%). Secara total, wilayah dengan kemiringan di atas 25° mencakup 197,58 km² atau "
  "5,53% kabupaten.")
IMG(map_crop("map1_slope"), 15.4,
    "Gambar 2. Peta kelas kemiringan lereng Kabupaten Banyuwangi (Map 1).")

rows = []
for r in tab1[:-1]:
    rows.append([r["kelas"], r["rentang_slope_deg"].replace("-", "–") + "°",
                 r["keterangan"], n0(r["piksel"]), n2(r["luas_km2"]), n2(r["persen"]).replace(",00", ",0")])
tot = tab1[-1]
rows.append(["Total", "", "", n0(tot["piksel"]), n2(tot["luas_km2"]), n2(tot["persen"]).replace(",00", ",0")])
TABLE(["Kelas", "Rentang", "Keterangan", "Piksel", "Luas (km²)", "%"], rows,
      [1.5, 2.8, 3.2, 2.9, 3.0, 2.1], aligns=[1, 1, 0, 2, 2, 2], font=9,
      total_row=True,
      caption="Tabel 7. Luas dan persentase kelas kemiringan lereng (Table 1).",
      source="DEM SRTM 30 m (2014), diolah.")

P("Sebaran spasial kelas curam sangat terkonsentrasi. Kelas 4 dan 5 sebagian besar berada di "
  "bagian barat laut dan utara, terutama di Kecamatan Glenmore, Kalibaru, Sempu, Pasanggaran, "
  "dan Wongsorejo, serta sebagian Glagah dan Songgon. Wilayah tersebut berbatasan dengan kawasan "
  "Gunung Raung dan dataran tinggi Ijen. Bercak kecil juga muncul pada tebing pesisir selatan. "
  "Sebaliknya, dataran rendah di bagian tengah, timur, dan selatan hampir seluruhnya berada pada "
  "kelas 1–2.")
P("Grafik komposisi lereng per kecamatan (Gambar 3) memperjelas pola tersebut. Kecamatan dengan "
  "proporsi kelas curam tertinggi adalah Glagah, Kalibaru, Glenmore, Sempu, dan Pasanggaran, "
  "sedangkan kecamatan pesisir seperti Muncar, Srono, dan Cluring didominasi kelas datar. "
  "Perbedaan ini penting karena menunjukkan bahwa risiko erosi tidak tersebar merata, melainkan "
  "mengikuti konfigurasi relief.")
IMG(os.path.join(GRA, "graph1_slope_kec.png"), 13.5,
    "Gambar 3. Komposisi luas kelas kemiringan lereng per kecamatan (Graph 1).", max_h_cm=13.5,
    source="DEM SRTM 30 m (2014), diolah.")

# ------------------------------------------------------------------ 5.2 Elevasi
H2("5.2  Elevasi", newpage=True)
P("Peta kelas elevasi disajikan pada Gambar 3b (Map 1b). Elevasi wilayah dikelompokkan menjadi "
  "lima kelas, yaitu 0–100 m, 100–500 m, 500–1.000 m, 1.000–2.000 m, dan di atas 2.000 m. Kelas "
  "100–500 m mencakup " + d2(ELEV["2"]["luas_km2"]) + " km² (" + d1(ELEV["2"]["persen"]) + "%), "
  "diikuti kelas 0–100 m seluas " + d2(ELEV["1"]["luas_km2"]) + " km² (" + d1(ELEV["1"]["persen"]) +
  "%). Wilayah di atas 1.000 m mencakup " +
  d2(Decimal(ELEV["4"]["luas_km2"]) + Decimal(ELEV["5"]["luas_km2"])) + " km² (" +
  d1(Decimal(ELEV["4"]["persen"]) + Decimal(ELEV["5"]["persen"])) + "%) dan terkonsentrasi di "
  "kompleks Ijen–Raung di bagian barat laut, sedangkan kelas di atas 2.000 m hanya seluas " +
  d2(ELEV["5"]["luas_km2"]) + " km² di sekitar puncak.")
P("Dataran rendah di bawah 100 m memanjang di pesisir timur dan selatan, yaitu Kecamatan "
  "Banyuwangi, Muncar, Purwoharjo, Rogojampi, Bangorejo, Cluring, Srono, Kabat, dan Gambiran, "
  "serta bagian selatan Tegal Dlimo dan Pasanggaran. Pola ini berkaitan langsung dengan sebaran "
  "lereng pada Subbab 5.1: sebagian besar kelas lereng curam (> 25°) berada pada elevasi di atas "
  "500 m, sedangkan dataran rendah di bawah 100 m hampir seluruhnya berlereng datar (91,6% berada "
  "pada kelas 0–8°). Karena pengaruh elevasi terhadap erosi sudah terwakili oleh lereng, elevasi "
  "tidak dimasukkan sebagai faktor tersendiri dalam ESI agar tidak terjadi penghitungan ganda "
  "(double counting). Elevasi dipakai sebagai konteks untuk membaca sebaran kerentanan di wilayah "
  "pegunungan.")
IMG(map_crop("map1b_elev"), 15.4,
    "Gambar 3b. Peta kelas elevasi Kabupaten Banyuwangi (Map 1b).")

rows = []
for k in ("1", "2", "3", "4", "5"):
    r = ELEV[k]
    rent = r["rentang"].replace("-", "–")
    rows.append([rent, d2(r["luas_km2"]), pcsv(r["persen"])])
rows.append(["Total", d2(ELEV["Total"]["luas_km2"]), "100,0"])
TABLE(["Kelas elevasi", "Luas (km²)", "%"], rows, [7.0, 4.25, 4.25],
      aligns=[0, 2, 2], font=9, total_row=True,
      caption="Tabel 7b. Luas dan persentase kelas elevasi.",
      source="SRTM 1 arc-second (2014), diolah.")

# ------------------------------------------------------------------ 5.3 Aspect
H2("5.3  Aspect", newpage=True)
P("Peta kelas aspect disajikan pada Gambar 3c (Map 1c). Aspect diklasifikasikan menjadi delapan "
  "arah mata angin ditambah kelas datar (lereng < 2°). Arah hadap lereng yang paling luas adalah "
  "Tenggara (" + d2(ASPEK["4"]["luas_km2"]) + " km²), diikuti Timur (" + d2(ASPEK["3"]["luas_km2"]) +
  " km²) dan Selatan (" + d2(ASPEK["5"]["luas_km2"]) + " km²), sedangkan yang paling sempit adalah "
  "Barat Laut (" + d2(ASPEK["8"]["luas_km2"]) + " km²). Kelas datar mencakup " +
  d2(ASPEK["9"]["luas_km2"]) + " km² (" + d1(ASPEK["9"]["persen"]) + "%) dan terkonsentrasi di "
  "dataran rendah pesisir serta bagian selatan. Sebaran ini mengikuti kemiringan umum dataran "
  "Banyuwangi dari kaki Ijen–Raung menuju Selat Bali dan Samudra Hindia.")
P("Aspect tidak dimasukkan ke dalam ESI karena dua alasan. Pertama, Banyuwangi berada pada lintang "
  "sekitar 8° LS sehingga perbedaan penyinaran antar-arah hadap kecil. Kedua, pengaruh aspect "
  "terhadap erosi bersifat tidak langsung (melalui kelembapan dan vegetasi) dan tidak dapat "
  "dipisahkan dengan data yang tersedia. Aspect disajikan sebagai informasi pendukung untuk "
  "membaca konteks medan.")
IMG(map_crop("map1c_aspect"), 15.4,
    "Gambar 3c. Peta kelas aspect Kabupaten Banyuwangi (Map 1c).")

rows = []
for k in ("1", "2", "3", "4", "5", "6", "7", "8", "9"):
    r = ASPEK[k]
    arah = "Datar (lereng < 2°)" if k == "9" else r["arah"]
    rows.append([arah, d2(r["luas_km2"]), pcsv(r["persen"])])
rows.append(["Total", d2(ASPEK["Total"]["luas_km2"]), "100,0"])
TABLE(["Arah", "Luas (km²)", "%"], rows, [7.0, 4.25, 4.25],
      aligns=[0, 2, 2], font=9, total_row=True,
      caption="Tabel 7c. Luas dan persentase kelas aspect.",
      source="SRTM 1 arc-second (2014), diolah.")

IMG(os.path.join(GRA, "graph3b_elev_aspect.png"), 14.6,
    "Gambar 3d. Komposisi luas kelas elevasi dan aspect Kabupaten Banyuwangi (Graph 3b).",
    max_h_cm=11.0, source="SRTM 1 arc-second (2014), diolah.")

# ------------------------------------------------------------------ 5.4 Curah Hujan
H2("5.4  Curah Hujan", newpage=True)
P("Peta distribusi curah hujan disajikan pada Gambar 4. Hasil interpolasi IDW menunjukkan "
  "rata-rata 2.385,52 mm/tahun dengan rentang 52–4.994 mm. Sebanyak 42,2% wilayah berada pada "
  "kelas 2.000–2.500 mm, 31,5% pada 2.500–3.000 mm, 12,2% pada 1.500–2.000 mm, 8,5% di atas "
  "3.000 mm, dan 5,6% di bawah 1.500 mm. Pola umumnya menunjukkan curah hujan lebih tinggi di "
  "wilayah pegunungan barat laut dan menurun ke arah pesisir timur, meskipun terdapat variasi "
  "lokal yang cukup besar.")
IMG(map_crop("map2_rain"), 15.4,
    "Gambar 4. Peta distribusi curah hujan Kabupaten Banyuwangi (Map 2).")

P("Hubungan antara curah hujan dan kemiringan lereng tidak bersifat monoton. Tabel 8 menunjukkan "
  "bahwa rata-rata curah hujan pada kelas lereng 1 sampai 4 berkisar 2.289–2.416 mm, sedangkan "
  "kelas 5 justru memiliki rata-rata tertinggi (2.476,62 mm). Perbedaan antar kelas relatif kecil "
  "dibandingkan rentang data, sehingga curah hujan bukan faktor pembeda yang kuat pada skala "
  "kecamatan. Hal ini masuk akal karena pola hujan lebih ditentukan oleh elevasi dan posisi "
  "terhadap arah angin (orografi) daripada oleh kemiringan lereng itu sendiri.")

rows = []
for z in ("1", "2", "3", "4", "5"):
    r = RAIN[z]
    rows.append([z, {"1": "0–8", "2": "8–15", "3": "15–25", "4": "25–45", "5": ">45"}[z] + "°",
                 n2(r["mean"]), n1(r["min"]), n1(r["max"]), n2(r["luas_km2"])])
TABLE(["Kelas lereng", "Rentang", "Rata-rata (mm)", "Min (mm)", "Maks (mm)", "Luas (km²)"],
      rows, [2.2, 2.6, 3.0, 2.7, 2.8, 2.9], aligns=[1, 1, 2, 2, 2, 2], font=9,
      caption="Tabel 8. Rata-rata curah hujan per kelas kemiringan lereng (Table 2).",
      source="DEM SRTM 30 m (2014); data curah hujan simulasi, diolah.")

IMG(os.path.join(GRA, "graph2_rain_slope.png"), 13.6,
    "Gambar 5. Rata-rata curah hujan pada setiap kelas kemiringan lereng (Graph 2).", max_h_cm=11.5,
    source="DEM SRTM 30 m (2014); data curah hujan simulasi, diolah.")

P("Pola melingkar (bullseye) di sekitar beberapa titik hujan terlihat pada peta, terutama di "
  "wilayah dengan nilai di bawah 1.500 mm. Pola ini bukan lubang data, melainkan konsekuensi "
  "langsung dari metode IDW yang memberi bobot sangat besar pada titik terdekat. Keberadaan "
  "outlier kering sekitar 52 mm memperkuat munculnya lingkaran nilai rendah tersebut. Untuk "
  "keperluan pemetaan kerentanan, pola ini tidak mengubah kesimpulan utama karena pengaruh curah "
  "hujan dalam formula hanya 20%, tetapi perlu disebut sebagai keterbatasan visual.")

H2("5.5  Tutupan Lahan", newpage=True)
P("Peta tutupan lahan disajikan pada Gambar 6. Hutan masih menempati porsi terbesar, yaitu "
  "1.108,0 km² atau 31,3% wilayah analisis. Kelompok HTI, perkebunan, dan sawah menutupi "
  "1.571,2 km² (44,4%), sehingga secara keseluruhan lahan bervegetasi mencakup lebih dari tiga "
  "perempat wilayah. Pertanian lahan kering dan permukiman mencakup 427,9 km² (12,1%), sedangkan "
  "tanah terbuka 63,6 km² (1,8%). Sisanya berupa kelas perairan yang dikeluarkan dari analisis.")
IMG(map_crop("map3_lc"), 15.4,
    "Gambar 6. Peta klasifikasi tutupan lahan Kabupaten Banyuwangi (Map 3).")

P("Dari sudut kerentanan, distribusi skor tutupan lahan menunjukkan bahwa 31,3% wilayah memiliki "
  "skor 1 (hutan), 44,4% skor 2 (HTI, perkebunan, sawah), 10,5% skor 3 (semak, savana, pertanian "
  "campur semak), 12,1% skor 4 (pertanian lahan kering dan permukiman), dan 1,8% skor 5 (tanah "
  "terbuka). Kombinasi skor 4 dan 5 mencakup 491,5 km² atau 13,9% wilayah, dan kelompok inilah "
  "yang paling berkontribusi meningkatkan nilai ESI ketika berada pada lereng yang miring.")

rows = [
    ["1", "Hutan (primer, sekunder, mangrove)", n2(1108.0), "31,3"],
    ["2", "HTI, perkebunan, sawah", n2(1571.2), "44,4"],
    ["3", "Semak/belukar, savana, pertanian campur semak", n2(370.4), "10,5"],
    ["4", "Pertanian lahan kering, permukiman", n2(427.9), "12,1"],
    ["5", "Tanah terbuka", n2(63.6), "1,8"],
    ["Total", "", n2(3541.1), "100,0"],
]
TABLE(["Skor", "Kelompok tutupan lahan", "Luas (km²)", "%"], rows,
      [1.6, 9.0, 2.8, 2.1], aligns=[1, 0, 2, 2], font=9, total_row=True,
      caption="Tabel 9. Distribusi luas menurut skor kerentanan tutupan lahan.",
      source="Kementerian Kehutanan (2011), diolah.")

P("Sebaran tutupan lahan memperlihatkan pola yang khas. Hutan terkonsentrasi di bagian barat laut "
  "dan kawasan konservasi, sedangkan sawah dan permukiman mendominasi dataran rendah tengah dan "
  "pesisir. Perkebunan banyak dijumpai pada kaki lereng dan wilayah perbukitan. Tanah terbuka "
  "muncul sebagai bercak-bercak kecil yang tersebar, umumnya terkait aktivitas penambangan, "
  "lahan kosong, atau permukaan yang baru dibuka.")

P("Pola tersebut menjadi lebih jelas bila dihitung per kecamatan. Hutan terkonsentrasi di "
  "kecamatan bagian barat: Tegal Dlimo (66,2% wilayahnya berhutan), Pasanggaran (52,7%), "
  "Songgon (37,0%), Wongsorejo (30,7%), dan Glenmore (27,6%). Sebaliknya, Genteng, Gambiran, "
  "Cluring, Srono, Rogojampi, Kabat, Giri, dan Banyuwangi hampir tidak memiliki hutan karena "
  "hampir seluruh wilayahnya sudah menjadi sawah, permukiman, atau pertanian lahan kering. "
  "Tutupan berskor 4-5 justru terpusat di dataran tengah dan selatan, dengan proporsi tertinggi "
  "di Bangorejo (35,0%), Genteng (32,8%), Muncar (30,7%), Gambiran (28,3%), dan Purwoharjo "
  "(28,3%). Kombinasi ini menjelaskan mengapa dua wilayah dengan karakter berbeda sama-sama "
  "muncul pada kelas kerentanan tinggi: bagian barat laut karena lereng dan tutupan non-hutan, "
  "sedangkan dataran tengah dan selatan karena dominasi permukiman dan pertanian lahan kering "
  "meskipun lerengnya relatif datar.")


H2("5.6  Kerentanan Erosi")
P("Peta kerentanan erosi hasil overlay berbobot disajikan pada Gambar 7. Kelas Sangat Rendah "
  "mencakup 481,0 km² (13,6%), Rendah 1.298,8 km² (36,7%), Sedang 807,6 km² (22,8%), Tinggi "
  "768,4 km² (21,7%), dan Sangat Tinggi 183,9 km² (5,2%). Dengan demikian, kelas Tinggi dan "
  "Sangat Tinggi bersama-sama mencakup 952,3 km² atau 26,9% wilayah yang dianalisis.")
IMG(map_crop("map4_esi"), 15.4,
    "Gambar 7. Peta kelas kerentanan erosi Kabupaten Banyuwangi (Map 4).")

P("Kelas Rendah mendominasi karena sebagian besar wilayah berupa dataran dengan tutupan "
  "vegetasi. Kelas Tinggi dan Sangat Tinggi membentuk pola memanjang di bagian barat laut dan "
  "utara, mengikuti wilayah dengan lereng miring hingga curam yang tutupan lahannya bukan hutan, "
  "serta di beberapa bagian pesisir utara dan selatan yang memiliki kombinasi tutupan lahan "
  "terbuka dan curah hujan relatif tinggi. Kelas Sangat Rendah terkonsentrasi di dataran rendah "
  "dengan hutan atau perkebunan rapat.")
P("Tabel 10 menyajikan luas setiap kelas per kecamatan. Kecamatan dengan luas kelas Tinggi dan "
  "Sangat Tinggi terbesar adalah Wongsorejo (165,9 km²), Pasanggaran (138,5 km²), Tegal Dlimo "
  "(130,9 km²), Kalibaru (82,4 km²), dan Glenmore (73,1 km²). Kelima kecamatan ini menyumbang "
  "sekitar 62% dari seluruh luas kelas tinggi. Namun, jika dilihat dari proporsi terhadap luas "
  "kecamatan, urutan tertinggi ditempati Glagah (42,8%), Wongsorejo (41,4%), Bangorejo (38,8%), "
  "Kalibaru (38,6%), dan Banyuwangi (32,5%).")

rows = []
for k in sorted(KEC, key=lambda x: -(PIV[x]["4"] + PIV[x]["5"])):
    p = PIV[k]
    tot_k = sum(p.values())
    cells = []
    for c in "12345":
        pct = 100 * p[c] / tot_k if tot_k else 0
        cells.append(n1(p[c]) + " (" + n1(pct) + "%)")
    rows.append([k.title()] + cells +
                [n1(tot_k), n1(100 * (p["4"] + p["5"]) / tot_k if tot_k else 0)])
cells_tot = []
for c in "12345":
    cells_tot.append(n1(PIV_TOT[c]) + " (" + n1(100 * PIV_TOT[c] / LUAS_ESI) + "%)")
rows.append(["Total"] + cells_tot +
            [n1(LUAS_ESI), n1(100 * (PIV_TOT["4"] + PIV_TOT["5"]) / LUAS_ESI)])
TABLE(["Kecamatan", "Sangat Rendah", "Rendah", "Sedang", "Tinggi", "Sangat Tinggi",
       "Total (km²)", "% Tinggi+"], rows,
      [2.4, 1.85, 2.05, 1.85, 1.85, 1.85, 1.8, 1.85],
      aligns=[0, 2, 2, 2, 2, 2, 2, 2], font=7.2, total_row=True,
      caption="Tabel 10. Luas kelas kerentanan erosi per kecamatan, km² (% luas kecamatan) (Table 3).",
      source="DEM SRTM 30 m, Kementerian Kehutanan (2011), data curah hujan simulasi, diolah.",
      note="Catatan: total luas Kecamatan Banyuwangi pada Tabel 10 hanya 35,5 km² dari luas "
           "administrasi 41,04 km² karena kelas perairan (tubuh air, rawa, tambak, semak/belukar "
           "rawa) dikeluarkan dari analisis.")

P("Estimasi penduduk pada setiap kelas disajikan pada Tabel 11. Sebanyak 1.296.497 jiwa (42,61%) "
  "berada pada kelas Rendah dan 690.182 jiwa (22,69%) pada kelas Sedang. Kelas Tinggi menampung "
  "703.017 jiwa (23,11%), sedangkan kelas Sangat Tinggi hanya 93.554 jiwa (3,07%). Kelas Sangat "
  "Rendah menampung 259.196 jiwa (8,52%). Secara total, 796.571 jiwa atau 26,18% dari penduduk "
  "yang berhasil dialokasikan (25,8% dari total penduduk atribut) tinggal di kelas Tinggi dan "
  "Sangat Tinggi.")

rows = []
label = {"1": "Sangat Rendah", "2": "Rendah", "3": "Sedang", "4": "Tinggi", "5": "Sangat Tinggi"}
area = {"1": PIV_TOT["1"], "2": PIV_TOT["2"], "3": PIV_TOT["3"], "4": PIV_TOT["4"], "5": PIV_TOT["5"]}
for c in "12345":
    rows.append([label[c], n1(area[c]), n1(100 * area[c] / LUAS_ESI),
                 n0(POP[c]["sum"]), n1(POP[c]["pct"])])
rows.append(["Total", n1(LUAS_ESI), "100,0", n0(POP_TOT), "100,0"])
TABLE(["Kelas", "Luas (km²)", "% Luas", "Penduduk (jiwa)", "% Penduduk"], rows,
      [3.6, 2.9, 2.1, 3.6, 3.3], aligns=[0, 2, 2, 2, 2], font=9, total_row=True,
      caption="Tabel 11. Luas dan estimasi penduduk menurut kelas kerentanan (Table 4).",
      source="DEM SRTM 30 m; Kementerian Kehutanan (2011); data curah hujan simulasi; "
             "BIG (2008, penduduk dummy), diolah.")

H2("5.7  Sebaran Penduduk pada Kelas Tinggi", newpage=True)
P("Peta sebaran penduduk yang tinggal pada kelas Tinggi dan Sangat Tinggi disajikan pada "
  "Gambar 8. Peta ini menggunakan jumlah absolut per kecamatan, sehingga kecamatan luas dengan "
  "populasi besar akan tampak menonjol meskipun proporsinya tidak selalu tinggi.")
IMG(map_crop("map5_pop"), 15.4,
    "Gambar 8. Peta sebaran penduduk pada kelas kerentanan tinggi per kecamatan (Map 5).")

rows = []
for r in sorted(tab5, key=lambda x: -float(x["sum"])):
    rows.append([r["KECAMATAN"].title(), n0(r["Penduduk"]), n0(r["sum"]), n1(r["new_pct"])])
rows.append(["Total", n0(3087511), n0(POP_HIGH), n1(100 * POP_HIGH / 3087511)])
TABLE(["Kecamatan", "Penduduk", "Penduduk kelas Tinggi+", "% dari penduduk kec."],
      rows, [4.2, 3.6, 4.4, 3.3], aligns=[0, 2, 2, 2], font=8.2, total_row=True,
      caption="Tabel 12. Jumlah dan persentase penduduk pada kelas Tinggi dan Sangat Tinggi per kecamatan (Table 5).",
      source="BIG (2008, penduduk dummy); hasil analisis ESI, diolah.")

P("Lima kecamatan dengan jumlah penduduk kelas tinggi terbesar adalah Bangorejo (77.257 jiwa), "
  "Wongsorejo (76.887 jiwa), Glagah (55.260 jiwa), Cluring (54.794 jiwa), dan Kalipuro (51.553 "
  "jiwa). Kelima kecamatan tersebut menampung 315.751 jiwa atau 39,6% dari seluruh penduduk pada "
  "kelas tinggi. Bila dilihat dari proporsi terhadap penduduk kecamatan, urutan teratas ditempati "
  "Glagah (42,8%), Wongsorejo (40,9%), Bangorejo (38,8%), dan Kalibaru (38,6%). Sebaliknya, Giri "
  "hanya memiliki 5,0% penduduk pada kelas tinggi karena wilayahnya kecil, datar, dan didominasi "
  "permukiman padat dengan tutupan yang relatif rapat.")
IMG(os.path.join(GRA, "graph3_pop_high_esi.png"), 14.2,
    "Gambar 9. Persentase penduduk pada kelas kerentanan tinggi per kecamatan (Graph 3).", max_h_cm=14.0,
    source="BIG (2008, penduduk dummy); hasil analisis ESI, diolah.")

P("Perbandingan antara Tabel 10 dan Tabel 12 menunjukkan bahwa luas wilayah rentan tidak selalu "
  "sebanding dengan jumlah penduduk yang terekspos. Wongsorejo memiliki luas kelas tinggi "
  "terbesar dan penduduk terekspos terbanyak kedua, sedangkan Bangorejo memiliki luas kelas "
  "tinggi yang lebih kecil tetapi penduduk terekspos paling banyak karena kepadatan dan jumlah "
  "penduduknya lebih tinggi. Glagah menarik karena proporsi penduduk terekspos tertinggi (42,8%) "
  "meskipun luas wilayahnya hanya 137 km².")

# ================================================================== BAB 6
H1("BAB 6  DISKUSI DAN INTERPRETASI")

H2("6.1  Di Mana Kerentanan Tinggi Terkonsentrasi?")
P("Kerentanan tinggi tidak tersebar merata, melainkan membentuk sabuk di bagian barat laut dan "
  "utara yang mengikuti kaki pegunungan, serta bercak-bercak di pesisir. Pola ini merupakan "
  "hasil interaksi tiga faktor. Di wilayah barat laut, lereng miring hingga curam bertemu dengan "
  "tutupan lahan berupa perkebunan, pertanian lahan kering, dan permukiman, sehingga dua faktor "
  "utama (lereng dan tutupan lahan) sama-sama bernilai tinggi. Di pesisir, lereng relatif datar "
  "tetapi tutupan lahan terbuka dan curah hujan lokal yang tinggi cukup untuk mengangkat sebagian "
  "wilayah ke kelas Tinggi.")
P("Secara absolut, Wongsorejo, Pasanggaran, dan Tegal Dlimo mendominasi karena wilayahnya luas. "
  "Ketiganya memiliki wilayah datar yang luas, tetapi juga mengandung bagian miring dan tutupan "
  "lahan yang kurang protektif. Sebaliknya, Glagah, Kalibaru, dan Glenmore menonjol secara "
  "proporsional: lebih dari sepertiga hingga hampir separuh wilayahnya berada pada kelas tinggi. "
  "Untuk perencanaan, keduanya penting: kecamatan luas membutuhkan program yang tersebar, "
  "sedangkan kecamatan dengan proporsi tinggi membutuhkan penanganan yang lebih intensif per "
  "satuan luas.")

H2("6.2  Kecamatan Mana yang Paling Terekspos Penduduknya?")
P("Dari sisi jumlah penduduk, prioritas tertinggi adalah Bangorejo, Wongsorejo, Glagah, Cluring, "
  "dan Kalipuro. Kelima kecamatan ini menampung hampir 40% penduduk yang tinggal di kelas tinggi. "
  "Bangorejo dan Wongsorejo layak menjadi prioritas utama karena jumlah penduduk tereksposnya "
  "hampir sama besar (±77 ribu jiwa) meskipun karakter wilayahnya berbeda. Glagah memiliki "
  "proporsi tertinggi (42,8%), yang berarti hampir separuh penduduknya tinggal di wilayah yang "
  "rentan, sehingga program mitigasi di kecamatan ini berdampak pada proporsi penduduk terbesar.")
P("Sebaliknya, Giri, Singojuruh, dan Rogojampi memiliki proporsi penduduk terekspos yang rendah. "
  "Giri hanya 5,0% karena wilayahnya kecil dan datar dengan tutupan permukiman yang relatif "
  "rapat. Pola ini menunjukkan bahwa kedekatan dengan pusat kota tidak otomatis berarti aman; "
  "yang menentukan adalah kombinasi lereng, tutupan, dan hujan di sekitar permukiman tersebut.")

H2("6.3  Tutupan Lahan Apa yang Paling Berkontribusi?")
P("Tutupan lahan yang paling meningkatkan kerentanan adalah tanah terbuka (skor 5) dan pertanian "
  "lahan kering (skor 4). Tanah terbuka memang hanya 1,8% wilayah, tetapi per satuan luas "
  "memberikan kontribusi terbesar karena hampir tidak memiliki pelindung permukaan. Pertanian "
  "lahan kering lebih luas (sekitar 428 km² bersama permukiman) dan tersebar di wilayah miring, "
  "sehingga kontribusinya besar secara kumulatif. Sebaliknya, hutan yang menutupi 31,3% wilayah "
  "menjadi penyeimbang utama: tanpa hutan, proporsi kelas tinggi akan jauh lebih besar.")
P("Implikasinya, menjaga hutan yang tersisa di wilayah curam sama pentingnya dengan merehabilitasi "
  "lahan terbuka. Konversi hutan menjadi pertanian atau permukiman pada lereng di atas 25° akan "
  "menaikkan skor tutupan lahan dari 1 menjadi 4–5, yang cukup untuk menggeser satu hingga dua "
  "kelas kerentanan. Sebaliknya, penghijauan pada lahan terbuka dan penerapan agroforestri pada "
  "pertanian lahan kering dapat menurunkan skor secara signifikan.")

H2("6.4  Apakah Skor Permukiman Menggelembungkan Kelas Tinggi?")
P("Pemberian skor 4 pada permukiman memang berpotensi menggelembungkan hasil. Pada dataran dengan "
  "lereng skor 1 dan curah hujan skor 3, permukiman menghasilkan ESI = 0,45(1) + 0,35(4) + "
  "0,20(3) = 2,45, yang sudah masuk kelas Tinggi. Artinya, permukiman datar dengan hujan sedang "
  "otomatis dikategorikan tinggi meskipun secara fisik tidak miring. Inilah sebabnya kelas Tinggi "
  "menampung 23,11% penduduk, hampir menyamai kelas Sedang (22,69%).")
P("Namun, efek tersebut tidak merambat ke kelas Sangat Tinggi. Kelas Sangat Tinggi hanya "
  "menampung 3,07% penduduk karena untuk mencapainya diperlukan kombinasi lereng curam atau "
  "tutupan lahan skor 5. Dengan demikian, angka 26,18% penduduk yang berhasil dialokasikan pada "
  "kelas Tinggi dan Sangat Tinggi sebaiknya dibaca sebagai batas atas (upper bound) eksposur, "
  "bukan angka riil. Sebagai uji tambahan, skor permukiman diturunkan dari 4 menjadi 3 dan 2. "
  "Proporsi penduduk yang berada di kelas Tinggi dan Sangat Tinggi berubah dari 26,18% menjadi "
  + n2(SENS["3"]["proporsi_persen"]) + "% (skor 3) dan " + n2(SENS["2"]["proporsi_persen"]) +
  "% (skor 2). Hasil ini menunjukkan bahwa skor 4 pada permukiman menggelembungkan proporsi "
  "penduduk terekspos cukup besar, yaitu sekitar 10,9 poin persentase pada skor 3 dan 12,5 poin "
  "persentase pada skor 2; meskipun demikian, sekitar " + n1(SENS["2"]["proporsi_persen"]) +
  "% penduduk masih berada pada kelas Tinggi dan Sangat Tinggi akibat faktor lereng dan tutupan "
  "lahan, sehingga angka 26,18% tetap harus dibaca sebagai batas atas eksposur, bukan angka riil. "
  "Untuk kajian lanjut, pemisahan kelas permukiman dari kelas pertanian lahan kering akan "
  "memperbaiki akurasi.")

H2("6.5  Intervensi Apa yang Diprioritaskan?")
P("Berdasarkan pola spasial dan besarnya eksposur, prioritas intervensi dapat diarahkan sebagai "
  "berikut.")
BULLETS([
    "Konservasi lereng di Glenmore, Kalibaru, Sempu, dan Pasanggaran: terasering, guludan, "
    "penanaman vegetasi penutup tanah, dan agroforestri pada lereng 15–45°. Wilayah ini memiliki "
    "proporsi kelas tinggi besar dan merupakan hulu beberapa sungai.",
    "Rehabilitasi lahan terbuka dan pertanian lahan kering di Wongsorejo dan Tegal Dlimo: "
    "penghijauan, mulsa, dan pengaturan pola tanam untuk mengurangi permukaan terbuka, terutama "
    "pada bagian yang berlereng.",
    "Mitigasi berbasis permukiman di Bangorejo, Glagah, dan Cluring: perbaikan drainase, "
    "biopori, sumur resapan, dan ruang terbuka hijau untuk mengurangi limpasan di kawasan yang "
    "padat penduduk dan berdekatan dengan wilayah rentan.",
    "Pengendalian tanah terbuka: identifikasi dan pemantauan bercak tanah terbuka seluas "
    "63,6 km², terutama yang berada di lereng miring, agar tidak meluas menjadi sumber sedimen.",
    "Integrasi ke dalam perencanaan tata ruang: menghindari izin konversi lahan pada lereng di "
    "atas 25° dan mempertahankan hutan sebagai kawasan lindung.",
])

H2("6.6  Sensitivitas terhadap Perubahan Bobot")
P("Untuk menguji ketahanan hasil, dilakukan uji sensitivitas dengan mengubah bobot menjadi "
  "50% lereng, 30% tutupan lahan, dan 20% curah hujan. Perubahan ini merepresentasikan pandangan "
  "yang lebih menekankan faktor topografi. Dengan batas kelas yang sama, sekitar 16,64% piksel "
  "berpindah kelas, terutama di sekitar batas kelas. Distribusi luas berubah dari "
  "13,6/36,7/22,8/21,7/5,2% menjadi 14,0/40,2/19,7/19,4/6,8%.")
P("Perubahan tersebut tidak mengubah kesimpulan utama: kelas tinggi dan sangat tinggi tetap "
  "berkisar seperempat wilayah, dan kecamatan yang menonjol tetap sama. Kelas Sangat Tinggi justru "
  "sedikit bertambah karena tambahan bobot pada lereng. Dengan demikian, hasil cukup robust "
  "terhadap variasi bobot yang wajar, tetapi batas antar kelas pada wilayah dengan nilai "
  "mendekati ambang perlu ditafsirkan secara hati-hati.")

H2("6.7  Keterbatasan dan Asumsi", newpage=True)
P("Beberapa keterbatasan perlu diperhatikan agar hasil tidak ditafsirkan melampaui kemampuannya.")
BULLETS([
    "Populasi bersifat dummy dan diasumsikan tersebar merata di dalam kecamatan. Penduduk "
    "sebenarnya cenderung terkonsentrasi di permukiman, sehingga estimasi area-weighted dapat "
    "melebih-lebihkan atau mengurangi eksposur pada lokasi tertentu.",
    "Brief menyatakan data curah hujan berada dalam satuan mm/tahun, tetapi nilai pada berkas "
    "hanya 5–501 sehingga diperlakukan sebagai cm/tahun dan dikonversi ke mm/tahun dengan faktor "
    "10; data hujan juga merupakan data simulasi untuk latihan. Jika nilai pada berkas memang "
    "mm/tahun, seluruh skor hujan menjadi 1 dan faktor hujan tidak lagi membedakan wilayah; "
    "kajian ini menganggap konversi diperlukan.",
    "Kualitas batas kecamatan tidak sepenuhnya bersih. Data awal berisi 34 poligon dengan 21 nama "
    "unik, termasuk duplikat dan sliver; penggabungan dan pemilihan poligon dominan dapat "
    "menimbulkan kesalahan kecil pada luas dan atribut penduduk.",
    "Interpolasi curah hujan memiliki korelasi spasial lemah (nugget ±80% sill), sehingga "
    "permukaan IDW menampilkan pola bullseye dan sensitif terhadap outlier, termasuk titik kering "
    "sekitar 52 mm.",
    "Resolusi raster 30 m menghasilkan ribuan poligon kecil pada peta kerentanan. Generalisasi "
    "dengan majority filter tidak dilakukan karena akan mengubah kelas, luas, tabel, dan grafik "
    "yang sudah dihitung.",
    "Indeks ESI bersifat aditif dan berbobot expert judgement, bukan hasil kalibrasi terhadap "
    "erosi terukur. Wilayah sangat curam yang masih berhutan pun dapat memperoleh kelas tinggi, "
    "sehingga indeks ini menunjukkan potensi fisik, bukan laju erosi aktual.",
    "Data tutupan lahan mewakili satu periode dan tidak menangkap perubahan musiman atau dinamika "
    "pembukaan lahan terbaru.",
])

P("Dengan berbagai keterbatasan tersebut, hasil analisis tetap dapat dipakai sebagai kerangka awal penentuan prioritas, selama angka luas dan jumlah penduduk dibaca sebagai estimasi relatif. Validasi lapangan pada beberapa kecamatan prioritas, penggunaan data penduduk yang lebih rinci (misalnya berbasis bangunan atau blok sensus), serta titik curah hujan yang lebih rapat akan meningkatkan ketelitian pada kajian lanjutan.")

# ================================================================== BAB 7
H1("BAB 7  KESIMPULAN")

P("Analisis kerentanan erosi lahan Kabupaten Banyuwangi dengan overlay berbobot lereng (45%), "
  "tutupan lahan (35%), dan curah hujan (20%) menghasilkan 952,3 km² (26,9%) wilayah pada kelas "
  "Tinggi dan Sangat Tinggi. Kelas ini membentuk sabuk di barat laut dan utara mengikuti kaki "
  "pegunungan, serta bercak di pesisir dan dataran tengah-selatan yang didominasi permukiman dan "
  "pertanian lahan kering. Secara absolut, Wongsorejo (165,9 km²), Pasanggaran (138,5 km²), dan "
  "Tegal Dlimo (130,9 km²) paling luas, sedangkan proporsi tertinggi ada di Glagah (42,8%), "
  "Wongsorejo (41,4%), Bangorejo (38,8%), dan Kalibaru (38,6%). Sekitar 796.571 jiwa (26,18%) "
  "diperkirakan tinggal di kelas Tinggi dan Sangat Tinggi, terbanyak di Bangorejo, Wongsorejo, "
  "dan Glagah. Angka ini dibaca sebagai batas atas karena skor permukiman yang tinggi.")

P("Tanah terbuka dan pertanian lahan kering paling meningkatkan kerentanan, sedangkan hutan "
  "menjadi penyeimbang utama sehingga konversi hutan pada lereng di atas 25° perlu dihindari. "
  "Prioritas intervensi berbeda menurut wilayah: konservasi lereng di kecamatan pegunungan, "
  "rehabilitasi lahan terbuka di Wongsorejo dan Tegal Dlimo, serta pengelolaan limpasan di "
  "kecamatan padat penduduk seperti Bangorejo, Glagah, dan Cluring. Mengingat data penduduk dan "
  "curah hujan bersifat dummy atau simulasi, seluruh angka merupakan estimasi relatif untuk "
  "penentuan prioritas, bukan angka final perencanaan teknis.")

# ================================================================== PUSTAKA
H1("DAFTAR PUSTAKA")
refs = [
    "Badan Pusat Statistik Kabupaten Banyuwangi. (2024). Kabupaten Banyuwangi dalam Angka 2024. BPS Kabupaten Banyuwangi.",
    "Cressie, N. A. C. (1993). Statistics for Spatial Data (Revised ed.). John Wiley & Sons.",
    "Jenks, G. F. (1967). The data model concept in statistical mapping. International Yearbook of Cartography, 7, 186–190.",
    "Moore, I. D., & Burch, G. J. (1986). Physical basis of the length-slope factor in the Universal Soil Loss Equation. Soil Science Society of America Journal, 50(5), 1294–1298.",
    "QGIS Development Team. (2024). QGIS User Guide (Version 3.40). Open Source Geospatial Foundation.",
    "Renard, K. G., Foster, G. R., Weesies, G. A., McCool, D. K., & Yoder, D. C. (1997). Predicting Soil Erosion by Water: A Guide to Conservation Planning with the Revised Universal Soil Loss Equation (RUSLE). USDA Agriculture Handbook No. 703.",
    "Shepard, D. (1968). A two-dimensional interpolation function for irregularly-spaced data. Proceedings of the 1968 ACM National Conference, 517–524.",
    "Van Zuidam, R. A. (1985). Aerial Photo-Interpretation in Terrain Analysis and Geomorphologic Mapping. Smits Publishers.",
    "Wischmeier, W. H., & Smith, D. D. (1978). Predicting Rainfall Erosion Losses: A Guide to Conservation Planning. USDA Agriculture Handbook No. 537.",
]
for r in refs:
    p = P(r, indent=-0.9 * CM)
    p.Format.LeftIndent = 0.9 * CM
    p.Format.SpaceAfter = 6

# ================================================================== LAMPIRAN
H1("LAMPIRAN  DAFTAR BERKAS OUTPUT")
P("Seluruh hasil analisis disimpan pada folder 03_Output dengan struktur berikut. Setiap berkas "
  "diberi nama sesuai tema agar mudah ditelusuri kembali.")

rows = [
    ["Peta", "map1_slope.png", "Kelas kemiringan lereng", "03_Output/Maps"],
    ["Peta", "map1b_elev.png", "Kelas elevasi", "03_Output/Maps"],
    ["Peta", "map1c_aspect.png", "Kelas aspect", "03_Output/Maps"],
    ["Peta", "map2_rain.png", "Distribusi curah hujan (IDW)", "03_Output/Maps"],
    ["Peta", "map3_lc.png", "Klasifikasi tutupan lahan", "03_Output/Maps"],
    ["Peta", "map4_esi.png", "Kelas kerentanan erosi", "03_Output/Maps"],
    ["Peta", "map5_pop.png", "Penduduk pada kelas tinggi", "03_Output/Maps"],
    ["Tabel", "tab1_slope_area.csv", "Luas dan % kelas lereng", "03_Output/Tables"],
    ["Tabel", "tab2_rain_slope.csv", "Hujan rata-rata per kelas lereng", "03_Output/Tables"],
    ["Tabel", "tab3_esi_kec.csv", "Luas kelas ESI per kecamatan", "03_Output/Tables"],
    ["Tabel", "tab4_pop_esi.csv", "Luas dan penduduk per kelas ESI", "03_Output/Tables"],
    ["Tabel", "tab5_pop_high_kec.csv", "Penduduk kelas tinggi per kecamatan", "03_Output/Tables"],
    ["Tabel", "tab6_sensitivitas_permukiman.csv", "Uji sensitivitas skor permukiman", "03_Output/Tables"],
    ["Tabel", "tab7b_elevasi_area.csv", "Luas dan % kelas elevasi", "03_Output/Tables"],
    ["Tabel", "tab7c_aspect_area.csv", "Luas dan % kelas aspect", "03_Output/Tables"],
    ["Grafik", "graph1_slope_kec.png", "Komposisi lereng per kecamatan", "03_Output/Graphs"],
    ["Grafik", "graph2_rain_slope.png", "Hujan rata-rata per kelas lereng", "03_Output/Graphs"],
    ["Grafik", "graph3_pop_high_esi.png", "Persentase penduduk kelas tinggi", "03_Output/Graphs"],
    ["Grafik", "graph3b_elev_aspect.png", "Komposisi elevasi dan aspect", "03_Output/Graphs"],
    ["Laporan", OUT_BASE + ".docx, " + OUT_BASE + ".pdf", "Laporan lengkap", "03_Output/Report"],
    ["Proyek", "land_erosion_bwi.qgz", "Proyek QGIS dan 7 layout peta", "03_Output/Maps"],
]
TABLE(["Jenis", "Berkas", "Isi", "Lokasi"], rows, [1.9, 5.4, 5.6, 2.6],
      aligns=[0, 0, 0, 0], font=8.4,
      caption="Tabel 13. Daftar berkas output utama.",
      source="dokumentasi proyek, diolah.")

P("Berkas raster antara (slope, kelas lereng, interpolasi hujan, skor tutupan lahan, dan ESI) "
  "tersimpan pada folder 02_Analysis, sedangkan data hasil persiapan seperti batas administrasi, "
  "DEM, dan tutupan lahan tersimpan pada folder 01_Prepared. Data mentah pada folder Data Tugas "
  "tidak diubah sepanjang proses.")

# ================================================================== finish
doc.Sections(1).PageSetup.DifferentFirstPageHeaderFooter = True
footer = doc.Sections(1).Footers(1)
fr = footer.Range
fr.Text = "Halaman "
fr.Collapse(0)
doc.Fields.Add(fr, 33)
footer.Range.Font.Name = "Times New Roman"
footer.Range.Font.Size = 9
footer.Range.ParagraphFormat.Alignment = 1

doc.Repaginate()
# Perbarui seluruh field TOC (Daftar Isi, Daftar Gambar, Daftar Tabel)
for _pass in range(3):
    try:
        for _i in range(1, doc.Fields.Count + 1):
            try:
                _f = doc.Fields(_i)
                _code = str(_f.Code.Text)
                if "TOC" in _code or "PAGE" in _code:
                    _f.Update()
            except Exception:
                pass
    except Exception as e:
        print("Update field gagal pada pass", _pass, ":", e)
    doc.Repaginate()

os.makedirs(REP, exist_ok=True)
out_docx = OUT_BASE + ".docx"
out_pdf = OUT_BASE + ".pdf"
docx_path = os.path.join(REP, out_docx)
pdf_path = os.path.join(REP, out_pdf)
doc.SaveAs2(docx_path, FileFormat=16)
doc.SaveAs2(pdf_path, FileFormat=17)
pages = doc.ComputeStatistics(2)
doc.Close(False)
word.Quit()

print("Selesai.")
print("  DOCX : %s (%.1f KB)" % (docx_path, os.path.getsize(docx_path) / 1024))
print("  PDF  : %s (%.1f KB)" % (pdf_path, os.path.getsize(pdf_path) / 1024))
print("  Halaman: %d" % pages)
