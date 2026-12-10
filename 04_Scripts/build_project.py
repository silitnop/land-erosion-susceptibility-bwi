"""Rebuild 03_Output/Maps/land_erosion_bwi.qgz from prepared layers.

Run with QGIS' own Python:
    "D:\\Program Files\\Qgis\\bin\\python-qgis-ltr.bat" 04_Scripts\\build_project.py
"""

from pathlib import Path
import random
import sys

from qgis.core import (
    QgsApplication,
    QgsCategorizedSymbolRenderer,
    QgsCoordinateReferenceSystem,
    QgsFillSymbol,
    QgsHillshadeRenderer,
    QgsMarkerSymbol,
    QgsProject,
    QgsRasterLayer,
    QgsRectangle,
    QgsReferencedRectangle,
    QgsRendererCategory,
    QgsVectorLayer,
)

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "03_Output" / "Maps" / "land_erosion_bwi.qgz"
CRS = "EPSG:32750"


def vector(rel: str, name: str) -> QgsVectorLayer:
    layer = QgsVectorLayer(str(ROOT / rel), name, "ogr")
    if not layer.isValid():
        raise RuntimeError(f"vector layer invalid: {rel}")
    return layer


def raster(rel: str, name: str) -> QgsRasterLayer:
    layer = QgsRasterLayer(str(ROOT / rel), name, "gdal")
    if not layer.isValid():
        raise RuntimeError(f"raster layer invalid: {rel}")
    return layer


def style_boundary(layer: QgsVectorLayer) -> None:
    sym = QgsFillSymbol.createSimple(
        {"style": "no", "outline_color": "#d7301f", "outline_width": "0.5"}
    )
    layer.renderer().setSymbol(sym)


def style_kecamatan(layer: QgsVectorLayer) -> None:
    sym = QgsFillSymbol.createSimple(
        {"style": "no", "outline_color": "#666666", "outline_width": "0.25"}
    )
    layer.renderer().setSymbol(sym)


def style_rain_points(layer: QgsVectorLayer) -> None:
    sym = QgsMarkerSymbol.createSimple(
        {"name": "circle", "size": "1.4", "color": "#1f6fd0", "outline_style": "no"}
    )
    layer.renderer().setSymbol(sym)


def style_landcover(layer: QgsVectorLayer, field: str = "Name") -> None:
    idx = layer.fields().indexOf(field)
    values = sorted({f[field] for f in layer.getFeatures()})
    renderer = QgsCategorizedSymbolRenderer(field)
    random.seed(42)
    for value in values:
        color = "#%02x%02x%02x" % (
            random.randint(40, 210),
            random.randint(40, 210),
            random.randint(40, 210),
        )
        sym = QgsFillSymbol.createSimple(
            {"color": color, "outline_color": "#ffffff", "outline_width": "0.05"}
        )
        renderer.addCategory(QgsRendererCategory(value, sym, str(value)))
    layer.setRenderer(renderer)


def style_hillshade(layer: QgsRasterLayer) -> None:
    layer.setRenderer(QgsHillshadeRenderer(layer.dataProvider(), 1, 315, 45))


def main() -> int:
    app = QgsApplication([], False)
    app.initQgis()
    try:
        project = QgsProject.instance()
        project.clear()
        project.setCrs(QgsCoordinateReferenceSystem(CRS))
        project.setTitle("Land Erosion Susceptibility - Kabupaten Banyuwangi")
        project.writeEntry("Paths", "Absolute", False)

        root = project.layerTreeRoot()

        # --- raw / read-only data -------------------------------------------
        g_raw = root.addGroup("00_Data Mentah")
        raw_layers = [
            (raster("Data Tugas/Elevasi/Jatim_Elev.tif", "DEM SRTM Jatim"), False),
            (vector("Data Tugas/Lahan/Jatim_Lahan.shp", "Tutupan Lahan Jatim"), False),
        ]
        for layer, visible in raw_layers:
            if hasattr(layer, "setReadOnly"):
                layer.setReadOnly(True)
            project.addMapLayer(layer, False)
            node = g_raw.addLayer(layer)
            node.setItemVisibilityChecked(visible)

        # --- prepared -------------------------------------------------------
        g_prep = root.addGroup("01_Prepared")
        landcover = vector("01_Prepared/Vector/bwi_lahan.gpkg", "Tutupan Lahan BWI")
        style_landcover(landcover)
        kab = vector("01_Prepared/Vector/bwi_kab.gpkg", "Batas Kabupaten Banyuwangi")
        style_boundary(kab)
        kec = vector("01_Prepared/Vector/bwi_kec.gpkg", "Kecamatan Banyuwangi")
        style_kecamatan(kec)
        rain = vector("01_Prepared/Rainfall/bwi_rain_pts.gpkg", "Titik Hujan (210)")
        style_rain_points(rain)
        buf2 = vector("01_Prepared/Vector/bwi_buffer_2km.gpkg", "Buffer 2 km")
        buf15 = vector("01_Prepared/Vector/bwi_buffer_15km.gpkg", "Buffer 15 km")
        dem = raster("01_Prepared/Raster/bwi_dem_30m.tif", "DEM 30 m")
        style_hillshade(dem)

        # added bottom -> top
        for layer in [landcover, dem, buf2, buf15, kab, kec, rain]:
            project.addMapLayer(layer, False)
            g_prep.addLayer(layer)

        # --- placeholders ---------------------------------------------------
        root.addGroup("02_Analysis")
        root.addGroup("03_Output")

        extent = project.viewSettings().setDefaultViewExtent
        bounds = kab.extent()
        extent(QgsReferencedRectangle(QgsRectangle(bounds), kab.crs()))

        OUT.parent.mkdir(parents=True, exist_ok=True)
        ok = project.write(str(OUT))
        print("saved:", OUT, "| ok:", ok)
        print("layers:", len(project.mapLayers()))
        return 0 if ok else 1
    finally:
        app.exitQgis()


if __name__ == "__main__":
    sys.exit(main())
