# -*- coding: utf-8 -*-
"""
Bangun 5 peta (Map 1-5) otomatis, lengkap dengan legenda, skala, north arrow,
judul, sumber, lalu export PNG 300 dpi.

Cara pakai di QGIS:
  Python Console -> ikon "Show Editor" -> tombol folder (Open Script)
  -> pilih file ini -> Run Script

Output: 03_Output\\Maps\\map1_slope.png ... map5_pop.png
"""
import os
import csv
import traceback
from pathlib import Path

from qgis.core import (
    QgsProject, QgsPrintLayout, QgsLayoutItemMap, QgsLayoutItemLegend,
    QgsLayoutItemLabel, QgsLayoutItemScaleBar, QgsLayoutItemPicture,
    QgsLayoutPoint, QgsLayoutSize, QgsUnitTypes, QgsLayoutExporter,
    QgsRectangle, QgsVectorLayer, QgsRasterLayer, QgsColorRampShader,
    QgsRasterShader, QgsSingleBandPseudoColorRenderer,
    QgsCategorizedSymbolRenderer, QgsRendererCategory, QgsFillSymbol,
    QgsSingleSymbolRenderer, QgsInvertedPolygonRenderer,
    QgsGraduatedSymbolRenderer, QgsRendererRange, QgsField, QgsFeature,
    QgsGeometry, Qgis, QgsVectorFileWriter, QgsPalLayerSettings,
    QgsTextFormat, QgsVectorLayerSimpleLabeling, QgsLayoutMeasurement,
)
from qgis.PyQt.QtGui import QFont, QColor
from qgis.PyQt.QtCore import Qt, QVariant

# ------------------------------------------------------------------ konfigurasi
try:
    BASE = str(Path(__file__).resolve().parents[1])
except NameError:  # dijalankan langsung dari QGIS Python Console
    BASE = os.getcwd()
VEC = os.path.join(BASE, r"01_Prepared\Vector")
PRAS = os.path.join(BASE, r"01_Prepared\Raster")
TER = os.path.join(BASE, r"02_Analysis\Terrain")
RAIN = os.path.join(BASE, r"02_Analysis\Rainfall")
SUSC = os.path.join(BASE, r"02_Analysis\Susceptibility")
OUT = os.path.join(BASE, r"03_Output\Maps")
TAB = os.path.join(BASE, r"03_Output\Tables")

PROJ = QgsProject.instance()
mm = QgsUnitTypes.LayoutMillimeters
PW, PH = 297.0, 210.0          # A4 landscape
MARGIN = 10.0
TOP = 30.0
BOT = 16.0

GRUP = "peta"
KAB_NAME = "Batas Kabupaten Banyuwangi"
KEC_NAME = "Kecamatan Banyuwangi"


def ok(m):
    print("[OK]    " + m)


def step(m):
    print("\n=== " + m)


def fail(m, exc=None):
    print("[GAGAL] " + m)
    if exc is not None:
        traceback.print_exc()


# --------------------------------------------------------------------- helper
def get_layer(name):
    hits = PROJ.mapLayersByName(name)
    return hits[0] if hits else None


def peta_group():
    root = PROJ.layerTreeRoot()
    g = root.findGroup(GRUP)
    if g is None:
        g = root.addGroup(GRUP)
    return g


def attach(layer, to_bottom=True):
    PROJ.addMapLayer(layer, False)
    g = peta_group()
    if to_bottom:
        g.addLayer(layer)          # append = paling bawah
    else:
        g.insertLayer(0, layer)
    n = PROJ.layerTreeRoot().findLayer(layer.id())
    if n:
        n.setCustomProperty("showFeatureCount", 0)
        n.setItemVisibilityChecked(False)
    return layer


def ensure_vector(name, path, layername):
    lyr = get_layer(name)
    if lyr:
        return lyr
    lyr = QgsVectorLayer(path + "|layername=" + layername, name, "ogr")
    if not lyr.isValid():
        raise RuntimeError("gagal buka " + path)
    return attach(lyr)


def ensure_raster(name, path):
    lyr = get_layer(name)
    if lyr:
        return lyr
    lyr = QgsRasterLayer(path, name, "gdal")
    if not lyr.isValid():
        raise RuntimeError("gagal buka " + path)
    return attach(lyr)


def no_feature_count():
    for n in PROJ.layerTreeRoot().findLayers():
        n.setCustomProperty("showFeatureCount", 0)


def style_kec(lyr):
    sym = QgsFillSymbol.createSimple({
        "style": "no",
        "outline_color": "85,85,85,255",
        "outline_width": "0.3",
        "outline_width_unit": "MM",
        "outline_style": "dash",
    })
    lyr.setRenderer(QgsSingleSymbolRenderer(sym))


def style_kab(lyr):
    inner = QgsSingleSymbolRenderer(QgsFillSymbol.createSimple({
        "color": "255,255,255,255",
        "style": "solid",
        "outline_color": "0,0,0,255",
        "outline_width": "0.6",
        "outline_width_unit": "MM",
        "outline_style": "solid",
    }))
    inv = QgsInvertedPolygonRenderer(inner)
    lyr.setRenderer(inv)


def style_hillshade(lyr):
    r = lyr.renderer()
    if r is None or "hillshade" not in type(r).__name__.lower():
        from qgis.core import QgsHillshadeRenderer
        h = QgsHillshadeRenderer(lyr.dataProvider(), 1, 315.0, 45.0)
        h.setZFactor(1.0)
        lyr.setRenderer(h)


def style_discrete(lyr, items, vmin, vmax):
    """items: [(nilai_batas_bawah, '#rrggbb', 'label'), ...]"""
    shader = QgsColorRampShader()
    shader.setMinimumValue(vmin)
    shader.setMaximumValue(vmax)
    for enum_holder, attr in ((Qgis, "ShaderInterpolationMethod"), (QgsColorRampShader, None)):
        try:
            if attr:
                shader.setColorRampType(getattr(getattr(Qgis, attr), "Discrete"))
            else:
                shader.setColorRampType(QgsColorRampShader.Discrete)
            break
        except Exception:
            continue
    lst = []
    for val, hexcol, lab in items:
        lst.append(QgsColorRampShader.ColorRampItem(val, QColor(hexcol), lab))
    shader.setColorRampItemList(lst)
    try:
        shader.setClip(True)
    except Exception:
        pass
    rs = QgsRasterShader()
    rs.setRasterShaderFunction(shader)
    rend = QgsSingleBandPseudoColorRenderer(lyr.dataProvider(), 1, rs)
    try:
        rend.setClassificationMin(vmin)
        rend.setClassificationMax(vmax)
    except Exception:
        pass
    lyr.setRenderer(rend)


def style_categorized(lyr, field, colors):
    cats = []
    for name, hexcol in colors.items():
        sym = QgsFillSymbol.createSimple({
            "color": hexcol,
            "style": "solid",
            "outline_style": "no",
            "outline_width": "0",
        })
        cats.append(QgsRendererCategory(name, sym, name))
    lyr.setRenderer(QgsCategorizedSymbolRenderer(field, cats))


def style_graduated(lyr, field, spec):
    """spec: [(lo, hi, '#rrggbb', 'label'), ...]"""
    rngs = []
    for lo, hi, hexcol, lab in spec:
        sym = QgsFillSymbol.createSimple({
            "color": hexcol,
            "style": "solid",
            "outline_color": "110,110,110,255",
            "outline_width": "0.15",
            "outline_width_unit": "MM",
        })
        rngs.append(QgsRendererRange(lo, hi, sym, lab))
    lyr.setRenderer(QgsGraduatedSymbolRenderer(field, rngs))


def enable_labels(lyr, field):
    s = QgsPalLayerSettings()
    s.fieldName = field
    try:
        s.isExpression = False
    except Exception:
        pass
    f = QgsTextFormat()
    f.setSize(7)
    f.setColor(QColor(40, 40, 40))
    s.setFormat(f)
    lyr.setLabeling(QgsVectorLayerSimpleLabeling(s))
    lyr.setLabelsEnabled(True)


def ensure_kec_style(lyr):
    """Kalau layer kecamatan belum bergaya garis putus-putus, pasang gayanya."""
    try:
        sym = lyr.renderer().symbol()
        sl = sym.symbolLayer(0)
        if sl.brushStyle() == Qt.NoBrush:
            return
    except Exception:
        pass
    style_kec(lyr)


# ---------------------------------------------------------------- layer input
step("Siapkan layer")

kab = ensure_vector(KAB_NAME, os.path.join(VEC, "bwi_kab.gpkg"), "bwi_kab")
kec = ensure_vector(KEC_NAME, os.path.join(VEC, "bwi_kec.gpkg"), "bwi_kec")
ensure_kec_style(kec)
if "inverted" not in type(kab.renderer()).__name__.lower():
    style_kab(kab)

dem = ensure_raster("DEM 30 m", os.path.join(PRAS, "bwi_dem_30m.tif"))
style_hillshade(dem)

elevasi = ensure_raster("Kelas Elevasi", os.path.join(TER, "bwi_elev_class.tif"))
style_discrete(elevasi, [
    (0.5, "#ffffcc", "0\u2013100 m"),
    (1.5, "#fed976", "100\u2013500 m"),
    (2.5, "#feb24c", "500\u20131.000 m"),
    (3.5, "#fd8d3c", "1.000\u20132.000 m"),
    (4.5, "#bd0026", "> 2.000 m"),
], 0.5, 5.5)

aspek = ensure_raster("Kelas Aspect", os.path.join(TER, "bwi_aspect_class.tif"))
style_discrete(aspek, [
    (0.5, "#4575b4", "Utara"),
    (1.5, "#74add1", "Timur Laut"),
    (2.5, "#abd9e9", "Timur"),
    (3.5, "#fee090", "Tenggara"),
    (4.5, "#fdae61", "Selatan"),
    (5.5, "#f46d43", "Barat Daya"),
    (6.5, "#d73027", "Barat"),
    (7.5, "#a50026", "Barat Laut"),
    (8.5, "#cccccc", "Datar (lereng < 2\u00b0)"),
], 0.5, 9.5)

lereng = ensure_raster("Kelas Lereng", os.path.join(TER, "bwi_slope_class.tif"))
style_discrete(lereng, [
    (0.5, "#1a9850", "0\u20138\u00b0"),
    (1.5, "#91cf60", "8\u201315\u00b0"),
    (2.5, "#fee08b", "15\u201325\u00b0"),
    (3.5, "#fc8d59", "25\u201345\u00b0"),
    (4.5, "#d73027", "> 45\u00b0"),
], 0.5, 5.5)

hujan = ensure_raster("Curah Hujan", os.path.join(RAIN, "bwi_rain_30m.tif"))
style_discrete(hujan, [
    (0.0, "#c6dbef", "< 1.500 mm"),
    (1500.0, "#9ecae1", "1.500 \u2013 2.000 mm"),
    (2000.0, "#6baed6", "2.000 \u2013 2.500 mm"),
    (2500.0, "#3182bd", "2.500 \u2013 3.000 mm"),
    (3000.0, "#08519c", "> 3.000 mm"),
], 0.0, 6000.0)

lahan = ensure_vector("Tutupan Lahan", os.path.join(VEC, "bwi_lahan.gpkg"), "bwi_lahan")
style_categorized(lahan, "Name", {
    "Hutan Lahan Kering Primer": "#1b5e20",
    "Hutan Lahan Kering Sekunder": "#43a047",
    "Hutan Mangrove Primer": "#004d40",
    "Hutan Mangrove Sekunder": "#00897b",
    "Hutan Tanaman Industri (HTI)": "#7cb342",
    "Perkebunan": "#aed581",
    "Sawah": "#dce775",
    "Savana": "#fdd835",
    "Semak/Belukar": "#c0ca33",
    "Pertanian Lahan Kering Bercampur dengan Semak": "#bcaaa4",
    "Pertanian Lahan Kering": "#ffb74d",
    "Permukiman": "#e53935",
    "Tanah Terbuka": "#8d6e63",
    "Tubuh Air": "#1e88e5",
    "Rawa": "#4dd0e1",
    "Tambak": "#80cbc4",
    "Semak/Belukar Rawa": "#a5d6a7",
})

# --- penduduk pada kelas Tinggi + Sangat Tinggi (join tab5 -> bwi_kec)
pop_path = os.path.join(SUSC, "bwi_pop_high_kec.gpkg")
if not os.path.exists(pop_path):
    with open(os.path.join(TAB, "tab5_pop_high_kec.csv"), encoding="utf-8-sig") as fh:
        nilai = {}
        for row in csv.DictReader(fh):
            nilai[row["KECAMATAN"].strip().upper()] = float(row["sum"])
    src = QgsVectorLayer(os.path.join(VEC, "bwi_kec.gpkg") + "|layername=bwi_kec", "tmp", "ogr")
    mem = QgsVectorLayer("MultiPolygon?crs=" + src.crs().authid(), "pop", "memory")
    mem.dataProvider().addAttributes([
        QgsField("KECAMATAN", QVariant.String),
        QgsField("pop_high", QVariant.Double),
    ])
    mem.updateFields()
    fitur = []
    for f in src.getFeatures():
        nf = QgsFeature(mem.fields())
        nf.setGeometry(QgsGeometry(f.geometry()))
        nf["KECAMATAN"] = f["KECAMATAN"]
        nf["pop_high"] = nilai.get(str(f["KECAMATAN"]).strip().upper(), 0.0)
        fitur.append(nf)
    mem.dataProvider().addFeatures(fitur)
    opt = QgsVectorFileWriter.SaveVectorOptions()
    opt.driverName = "GPKG"
    opt.layerName = "bwi_pop_high_kec"
    QgsVectorFileWriter.writeAsVectorFormatV3(mem, pop_path, PROJ.transformContext(), opt)
    ok("bwi_pop_high_kec.gpkg dibuat (%d kecamatan)" % len(fitur))

pop = ensure_vector("Penduduk Rentan", pop_path, "bwi_pop_high_kec")
style_graduated(pop, "pop_high", [
    (0, 15000, "#ffffb2", "< 15.000"),
    (15000, 30000, "#fecc5c", "15.000 \u2013 30.000"),
    (30000, 45000, "#fd8d3c", "30.000 \u2013 45.000"),
    (45000, 60000, "#f03b20", "45.000 \u2013 60.000"),
    (60000, 1e12, "#bd0026", "> 60.000"),
])
try:
    enable_labels(pop, "KECAMATAN")
except Exception as e:
    fail("label kecamatan", e)

no_feature_count()
ok("layer siap: %s" % ", ".join(l.name() for l in (kab, kec, dem, elevasi, aspek, lereng, hujan, lahan, pop)))


# ------------------------------------------------------------------ layout
def fit_extent(ext, aspect):
    w, h = ext.width(), ext.height()
    cx = (ext.xMinimum() + ext.xMaximum()) / 2.0
    cy = (ext.yMinimum() + ext.yMaximum()) / 2.0
    if w / h > aspect:
        w = h * aspect
    else:
        h = w / aspect
    return QgsRectangle(cx - w / 2.0, cy - h / 2.0, cx + w / 2.0, cy + h / 2.0)


def new_layout(name):
    lm = PROJ.layoutManager()
    for L in list(lm.layouts()):
        if L.name().lower() == name.lower():
            print("  [dbg] removing layout", L.name(), flush=True)
            lm.removeLayout(L)
            print("  [dbg] removed", flush=True)
            break
    print("  [dbg] creating layout", flush=True)
    lay = QgsPrintLayout(PROJ)
    print("  [dbg] created", flush=True)
    lay.initializeDefaults()
    print("  [dbg] defaults", flush=True)
    lay.setName(name)
    print("  [dbg] name", flush=True)
    lay.pageCollection().page(0).setPageSize(QgsLayoutSize(PW, PH, mm))
    print("  [dbg] page size", flush=True)
    lm.addLayout(lay)
    print("  [dbg] added layout", flush=True)
    return lay


def place(item, x, y, w, h):
    item.attemptMove(QgsLayoutPoint(x, y, mm))
    item.attemptResize(QgsLayoutSize(w, h, mm))


def qfont(pt, bold=False, italic=False):
    f = QFont("Arial")
    try:
        f.setPointSizeF(float(pt))
    except Exception:
        f.setPointSize(int(round(pt)))
    f.setBold(bold)
    f.setItalic(italic)
    return f


def set_legend_font(lg, item_pt, title_pt):
    for comp, size, bold in (("SymbolLabel", item_pt, False), ("Title", title_pt, True)):
        f = qfont(size, bold=bold)
        holder = getattr(Qgis, "LegendComponent", None)
        ok_done = False
        if holder is not None and hasattr(holder, comp):
            try:
                lg.setStyleFont(getattr(holder, comp), f)
                ok_done = True
            except Exception:
                pass
        if not ok_done:
            try:
                from qgis.core import QgsLegendStyle
                if hasattr(QgsLegendStyle, comp):
                    lg.setStyleFont(getattr(QgsLegendStyle, comp), f)
            except Exception:
                pass


def hide_simple_nodes(lg, tree):
    """Buang node judul bawaan raster ('Band 1 (Gray)') dari legenda."""
    try:
        from qgis.core import QgsMapLayerLegendUtils, QgsSimpleLegendNode
    except Exception:
        return
    for nl in tree.findLayers():
        try:
            nodes = lg.model().layerLegendNodes(nl)
        except Exception:
            continue
        order = [i for i, nd in enumerate(nodes) if not isinstance(nd, QgsSimpleLegendNode)]
        if 0 < len(order) < len(nodes):
            try:
                QgsMapLayerLegendUtils.setLegendNodeOrder(nl, order)
                lg.model().refreshLayerLegend(nl)
            except Exception as e:
                fail("hapus judul band", e)


def build(name, title, subtitle, visible_names, legend_names, legend_title,
          out_png, columns=1, item_pt=9):
    step("Bangun " + name)

    ids = set()
    for n in visible_names:
        l = get_layer(n)
        if l is None:
            raise RuntimeError("layer tidak ada: " + n)
        ids.add(l.id())
    for n in PROJ.layerTreeRoot().findLayers():
        n.setItemVisibilityChecked(n.layerId() in ids)
        n.setCustomProperty("showFeatureCount", 0)
    p = PROJ.layerTreeRoot().findLayer(kab.id())
    while p is not None:
        p.setItemVisibilityChecked(True)
        p = p.parent()

    dbg = lambda m: print("  [dbg] " + m, flush=True)
    dbg("new_layout")
    lay = new_layout(name)
    dbg("new_layout ok")

    ext = kab.extent()
    ext = ext.buffered(0.02 * max(ext.width(), ext.height()))
    ratio = ext.width() / ext.height()

    LEG_W = 54.0 if columns == 1 else 86.0
    avail_w = PW - 2 * MARGIN - LEG_W - 10
    avail_h = PH - TOP - BOT
    map_h = avail_h
    map_w = map_h * ratio
    if map_w > avail_w:
        map_w = avail_w
        map_h = map_w / ratio

    block_w = map_w + 10 + LEG_W
    x0 = (PW - block_w) / 2.0
    map_y = TOP + (avail_h - map_h) / 2.0

    m = QgsLayoutItemMap(lay)
    lay.addLayoutItem(m)
    place(m, x0, map_y, map_w, map_h)
    dbg("m extent")
    m.setExtent(fit_extent(ext, map_w / map_h))
    m.setBackgroundEnabled(True)
    m.setBackgroundColor(QColor(255, 255, 255))
    m.setFrameEnabled(True)
    m.setFrameStrokeWidth(QgsLayoutMeasurement(0.25, mm))
    dbg("m configured")

    # ------------------------------------------------ legenda
    lg = QgsLayoutItemLegend(lay)
    lay.addLayoutItem(lg)
    place(lg, x0 + map_w + 10, map_y, LEG_W, map_h)
    try:
        lg.setLinkedMap(m)
    except Exception:
        pass
    try:
        lg.setAutoUpdateModel(False)      # -> QGIS bikin salinan privat pohon layer
        cloned = (lg.autoUpdateModel() is False)
    except Exception:
        cloned = False

    lg.setTitle(legend_title)
    try:
        lg.setColumnCount(columns)
        lg.setColumnSpace(3)
        lg.setSymbolWidth(7)
        lg.setSymbolHeight(4)
    except Exception:
        pass
    set_legend_font(lg, item_pt, 11)
    dbg("legend font set")

    if cloned:
        try:
            tree = lg.model().rootGroup()
            for ch in list(tree.children()):
                tree.removeChildNode(ch)
            for nm in legend_names:
                l = get_layer(nm)
                if l is not None:
                    tree.addLayer(l)
            for nl in tree.findLayers():
                nl.setCustomProperty("showFeatureCount", 0)
                nl.setCustomProperty("legend/title-style", "hidden")
            hide_simple_nodes(lg, tree)
        except Exception as e:
            fail("rapikan legenda", e)
    else:
        fail("auto-update legenda tidak bisa dimatikan (legenda apa adanya)")

    try:
        lg.updateLegend()
        lg.adjustBoxSize()
    except Exception:
        pass
    dbg("legend ready")

    # ------------------------------------------------ judul & teks
    f_t = qfont(15 if len(title) < 48 else 13, bold=True)
    t = QgsLayoutItemLabel(lay)
    lay.addLayoutItem(t)
    t.setText(title)
    t.setFont(f_t)
    t.setHAlign(Qt.AlignHCenter)
    t.setVAlign(Qt.AlignVCenter)
    place(t, MARGIN, 8, PW - 2 * MARGIN, 11)

    f_s = qfont(9, italic=True)
    s = QgsLayoutItemLabel(lay)
    lay.addLayoutItem(s)
    s.setText(subtitle)
    s.setFont(f_s)
    s.setHAlign(Qt.AlignHCenter)
    s.setVAlign(Qt.AlignVCenter)
    place(s, MARGIN, 19.5, PW - 2 * MARGIN, 6)

    f_o = qfont(6.2)
    o = QgsLayoutItemLabel(lay)
    lay.addLayoutItem(o)
    o.setText("Sumber: SRTM 1 arc-second (2014); Kementerian Kehutanan (2011); data curah hujan simulasi; "
              "BIG (2008, penduduk dummy). | Sistem koordinat: EPSG:32750 (WGS 84 / UTM 50S) | "
              "Analisis: QGIS 3.40")
    o.setFont(f_o)
    o.setHAlign(Qt.AlignHCenter)
    o.setVAlign(Qt.AlignVCenter)
    place(o, MARGIN, PH - 12, PW - 2 * MARGIN, 5)
    dbg("labels done")

    # ------------------------------------------------ skala + north arrow
    sb = QgsLayoutItemScaleBar(lay)
    lay.addLayoutItem(sb)
    place(sb, x0 + 2, map_y + map_h - 15, 60, 12)
    try:
        sb.setStyle("Single Box")
        sb.setLinkedMap(m)
        sb.setUnits(Qgis.DistanceUnit.Kilometers)
        sb.setNumberOfSegments(2)
        sb.setNumberOfSegmentsLeft(0)
    except Exception as e:
        fail("setelan skala", e)
    try:
        sb.setFont(qfont(8))
    except Exception:
        pass
    try:
        sb.applyDefaultSize(Qgis.DistanceUnit.Kilometers)
    except Exception as e:
        fail("ukuran skala", e)
    dbg("scalebar done")

    pic = QgsLayoutItemPicture(lay)
    lay.addLayoutItem(pic)
    try:
        pic.setPicturePath(":/images/north_arrows/layout_default_north_arrow.svg")
        pic.setLinkedMap(m)
        for code in ("QgsLayoutItemPicture.NorthMode.GridNorth", "QgsLayoutItemPicture.GridNorth"):
            try:
                pic.setNorthMode(eval(code))
                break
            except Exception:
                continue
    except Exception as e:
        fail("north arrow", e)
    place(pic, x0 + map_w - 19, map_y + 3, 16, 16)
    dbg("north done")

    lay.refresh()
    dbg("layout refreshed")

    png = os.path.join(OUT, out_png)
    if os.path.exists(png):
        os.remove(png)
    exp = QgsLayoutExporter(lay)
    st = QgsLayoutExporter.ImageExportSettings()
    st.dpi = 300
    st.generateWorldFile = False
    res = exp.exportToImage(png, st)
    if res == QgsLayoutExporter.Success:
        ok("%s -> %.0f KB" % (out_png, os.path.getsize(png) / 1024.0))
    else:
        fail("exportToImage kode %s (%s)" % (res, out_png))


# --------------------------------------------------------------------- driver
PETA = [
    dict(name="map1_slope", out="map1_slope.png",
         title="Kelas Kemiringan Lereng Kabupaten Banyuwangi",
         sub="Klasifikasi lima kelas dari DEM SRTM 30 m; skor 1 (datar) sampai 5 (sangat terjal)",
         visible=["Kelas Lereng", KAB_NAME, KEC_NAME],
         legend=["Kelas Lereng"], legend_title="Kelas Lereng", columns=1, pt=9),
    dict(name="map1b_elev", out="map1b_elev.png",
         title="Kelas Elevasi Kabupaten Banyuwangi",
         sub="Klasifikasi lima kelas dari DEM SRTM 30 m; 0\u2013100 m hingga di atas 2.000 m",
         visible=["Kelas Elevasi", KAB_NAME, KEC_NAME],
         legend=["Kelas Elevasi"], legend_title="Kelas Elevasi", columns=1, pt=9),
    dict(name="map1c_aspect", out="map1c_aspect.png",
         title="Kelas Aspect (Arah Hadap Lereng) Kabupaten Banyuwangi",
         sub="Delapan arah mata angin dan kelas datar (lereng < 2\u00b0) dari DEM SRTM 30 m",
         visible=["Kelas Aspect", KAB_NAME, KEC_NAME],
         legend=["Kelas Aspect"], legend_title="Kelas Aspect", columns=1, pt=8.5),
    dict(name="map2_rain", out="map2_rain.png",
         title="Distribusi Curah Hujan Kabupaten Banyuwangi",
         sub="Interpolasi IDW (power 2) dari 210 titik hujan; rerata 2.385 mm/tahun",
         visible=["Curah Hujan", KAB_NAME, KEC_NAME],
         legend=["Curah Hujan"], legend_title="Curah Hujan", columns=1, pt=9),
    dict(name="map3_lc", out="map3_lc.png",
         title="Klasifikasi Tutupan Lahan Kabupaten Banyuwangi",
         sub="Tutupan lahan Kementerian Kehutanan (2011); skor kerentanan 1 (hutan) sampai 5 (tanah terbuka)",
         visible=["Tutupan Lahan", KAB_NAME, KEC_NAME],
         legend=["Tutupan Lahan"], legend_title="Tutupan Lahan", columns=2, pt=7),
    dict(name="map4_esi", out="map4_esi.png",
         title="Kerentanan Erosi Kabupaten Banyuwangi",
         sub="Indeks Kerentanan Erosi  =  0,45 \u00d7 Lereng  +  0,35 \u00d7 Tutupan Lahan  +  0,20 \u00d7 Curah Hujan",
         visible=["DEM 30 m", "bwi_esi_dissolved", KAB_NAME, KEC_NAME],
         legend=["bwi_esi_dissolved"], legend_title="Kelas Kerentanan", columns=1, pt=9),
    dict(name="map5_pop", out="map5_pop.png",
         title="Sebaran Penduduk pada Kelas Kerentanan Tinggi",
         sub="Jumlah penduduk di kelas Tinggi + Sangat Tinggi per kecamatan "
             "(total 796.571 jiwa atau 26,2% dari 3.042.447 jiwa)",
         visible=["Penduduk Rentan", KAB_NAME, KEC_NAME],
         legend=["Penduduk Rentan"], legend_title="Penduduk (jiwa)", columns=1, pt=9),
]

hasil = []
for cfg in PETA:
    try:
        build(cfg["name"], cfg["title"], cfg["sub"], cfg["visible"],
              cfg["legend"], cfg["legend_title"], cfg["out"],
              columns=cfg["columns"], item_pt=cfg["pt"])
        hasil.append((cfg["out"], "ok"))
    except Exception as e:
        fail("peta " + cfg["name"], e)
        hasil.append((cfg["out"], "GAGAL"))

# ------------------------------------------------------- rapikan nama file
try:
    # kembalikan tampilan kanvas ke peta kerentanan (Map 4)
    want = set()
    for nm in ("DEM 30 m", "bwi_esi_dissolved", KAB_NAME, KEC_NAME):
        l = get_layer(nm)
        if l is not None:
            want.add(l.id())
    for n in PROJ.layerTreeRoot().findLayers():
        n.setItemVisibilityChecked(n.layerId() in want)
except Exception as e:
    fail("kembalikan tampilan kanvas", e)

try:
    for f in os.listdir(OUT):
        low = f.lower()
        if f != low and low.endswith(".png"):
            src = os.path.join(OUT, f)
            tmp = src + ".tmp"
            os.rename(src, tmp)
            os.rename(tmp, os.path.join(OUT, low))
except Exception as e:
    fail("rename file", e)

# ------------------------------------------------------------- simpan project
try:
    if PROJ.write():
        ok("project tersimpan (ketujuh layout ikut tersimpan)")
    else:
        fail("project gagal disimpan")
except Exception as e:
    fail("simpan project", e)

print("\n===== RINGKASAN =====")
for f, st in hasil:
    print("  %-18s %s" % (f, st))
print("SELESAI.")
