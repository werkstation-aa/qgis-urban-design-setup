"""Terrain group: one warped DEM clip and three styled duplicates of it.

Elevation (green to brown-red pseudocolour), contour lines (a raster renderer,
no contour vector), hillshade (placed under every terrain layer) and a slope
raster in percent. The DEM is a raw unprojected download or a local file, clipped
to the page the boundary is shown on and warped to the chosen projected CRS."""

import math
import os
from pathlib import Path

from osgeo import gdal
from qgis.PyQt.QtGui import QColor
from qgis.core import (
    QgsColorRampShader, QgsCoordinateReferenceSystem, QgsCoordinateTransform, QgsProject,
    QgsRasterBandStats, QgsRasterLayer, QgsRasterShader, QgsRectangle,
    QgsSingleBandPseudoColorRenderer,
)

gdal.UseExceptions()

FRAMES_MM = {"A3": (420.0, 297.0), "16:9": (13.3333 * 25.4, 7.5 * 25.4)}
FRAMES_MM["Both"] = (max(w for w, _ in FRAMES_MM.values()), max(h for _, h in FRAMES_MM.values()))
GLO30 = "https://copernicus-dem-30m.s3.amazonaws.com"
NODATA = -9999
NAMES = {"elevation": "Terrain Elevation", "contour": "Terrain Contour",
         "hillshade": "Terrain Hillshade", "slope": "Terrain Slope (%)"}
# lowest to highest: green, yellow-green, sand, brown, brown-red
RAMP = ((0.0, "#1a7a3a"), (0.25, "#8cc152"), (0.5, "#e6df9a"), (0.75, "#b9783f"), (1.0, "#7a2e1d"))
CONTOUR_STEPS = (1, 2, 5, 10, 20, 25, 50, 100, 200, 250, 500)
OPTIONS = ["COMPRESS=DEFLATE", "TILED=YES"]


def clip_extent(boundary, crs, scale, frame):
    """The ground area of the page at 1:scale centred on the boundary, grown to hold
    the whole boundary, plus 5% so slope and hillshade have data at the page edge."""
    to_crs = QgsCoordinateTransform(boundary.crs(), crs, QgsProject.instance())
    box = to_crs.transformBoundingBox(boundary.extent())
    page_w, page_h = (mm / 1000.0 * scale for mm in FRAMES_MM[frame])
    width = max(page_w, box.width() * 1.1) * 1.05
    height = max(page_h, box.height() * 1.1) * 1.05
    c = box.center()
    return QgsRectangle(c.x() - width / 2, c.y() - height / 2, c.x() + width / 2, c.y() + height / 2)


def fetch_glo30(extent, crs, folder):
    """Raw unprojected Copernicus GLO-30 elevations around the extent, as a GeoTIFF."""
    wgs84 = QgsCoordinateReferenceSystem("EPSG:4326")
    box = QgsCoordinateTransform(crs, wgs84, QgsProject.instance()).transformBoundingBox(extent.buffered(1000))
    tiles = []
    for lat in range(math.floor(box.yMinimum()), math.floor(box.yMaximum()) + 1):
        for lon in range(math.floor(box.xMinimum()), math.floor(box.xMaximum()) + 1):
            name = "Copernicus_DSM_COG_10_%s%02d_00_%s%03d_00_DEM" % (
                "N" if lat >= 0 else "S", abs(lat), "E" if lon >= 0 else "W", abs(lon))
            url = "/vsicurl/%s/%s/%s.tif" % (GLO30, name, name)
            try:
                gdal.Open(url)
            except RuntimeError:
                print("  no GLO-30 tile at %d, %d (sea or outside coverage)" % (lat, lon))
                continue
            tiles.append(url)
    if not tiles:
        raise ValueError("No Copernicus GLO-30 tiles cover the boundary. Choose a local DEM file instead.")
    print("Downloading %d GLO-30 tile(s) for the clip ..." % len(tiles))
    raw = str(folder / "Terrain_DEM_raw_GLO30.tif")
    vrt = gdal.BuildVRT("", tiles)
    gdal.Translate(raw, vrt, projWin=(box.xMinimum(), box.yMaximum(), box.xMaximum(), box.yMinimum()),
                   creationOptions=OPTIONS)
    return raw


def _nice_interval(relief):
    wanted = max(relief, 1.0) / 25.0
    return next((s for s in CONTOUR_STEPS if s >= wanted), CONTOUR_STEPS[-1])


def _elevation_layer(path):
    layer = QgsRasterLayer(path, NAMES["elevation"])
    if not layer.isValid():
        raise ValueError("The warped DEM could not be opened: " + path)
    stats = layer.dataProvider().bandStatistics(1, QgsRasterBandStats.All, layer.extent(), 0)
    low, high = stats.minimumValue, stats.maximumValue
    if not low <= high < 1e9:
        raise ValueError("The DEM has no elevation values inside the clip. Check that it covers the boundary.")
    if high <= low:
        high = low + 1
    shader = QgsColorRampShader(low, high)
    shader.setColorRampType(QgsColorRampShader.Interpolated)
    items = []
    for part, colour in RAMP:
        value = low + (high - low) * part
        items.append(QgsColorRampShader.ColorRampItem(value, QColor(colour), "%d m" % round(value)))
    shader.setColorRampItemList(items)
    raster_shader = QgsRasterShader()
    raster_shader.setRasterShaderFunction(shader)
    layer.setRenderer(QgsSingleBandPseudoColorRenderer(layer.dataProvider(), 1, raster_shader))
    layer.renderer().setOpacity(0.65)   # lets the hillshade underneath show relief
    return layer, low, high


def _styled(path, name, qml):
    layer = QgsRasterLayer(path, name)
    if not layer.isValid():
        raise ValueError("Cannot open " + path)
    message, ok = layer.loadNamedStyle(qml)
    if not ok:
        raise ValueError("Cannot apply %s: %s" % (os.path.basename(qml), message))
    return layer


def build(project, out_dir, boundary, crs, source, scale, frame, styles_dir, group_name):
    """Create the files and the four layers. Returns a one-line summary."""
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    qml = {k: os.path.join(styles_dir, "Terrain_%s.qml" % k.capitalize())
           for k in ("hillshade", "contour", "slope")}
    for path in qml.values():
        if not os.path.isfile(path):
            raise ValueError("Missing style file: " + path)

    extent = clip_extent(boundary, crs, scale, frame)
    print("Clip %.1f x %.1f km in %s for 1:%d %s" % (extent.width() / 1000, extent.height() / 1000,
                                                      crs.authid(), scale, frame))
    raw = source or fetch_glo30(extent, crs, out_dir)

    # Layers from a previous run hold their files open: drop them first.
    old = [l for l in project.mapLayers().values() if l.name() in NAMES.values()]
    project.removeMapLayers([l.id() for l in old])
    dem, slope = str(out_dir / "Terrain_DEM.tif"), str(out_dir / "Terrain_Slope_pct.tif")
    print("Clipping and warping to %s ..." % crs.authid())
    gdal.Warp(dem, raw, options=gdal.WarpOptions(
        format="GTiff", dstSRS=crs.toWkt(), resampleAlg="bilinear", dstNodata=NODATA,
        outputBounds=(extent.xMinimum(), extent.yMinimum(), extent.xMaximum(), extent.yMaximum()),
        xRes=None if source else 30, yRes=None if source else 30, creationOptions=OPTIONS))
    print("Slope in percent ...")
    gdal.DEMProcessing(slope, dem, "slope", options=gdal.DEMProcessingOptions(
        slopeFormat="percent", computeEdges=True, creationOptions=OPTIONS))

    elevation, low, high = _elevation_layer(dem)
    contour = _styled(dem, NAMES["contour"], qml["contour"])
    hillshade = _styled(dem, NAMES["hillshade"], qml["hillshade"])
    slope_layer = _styled(slope, NAMES["slope"], qml["slope"])
    interval = _nice_interval(high - low)
    renderer = contour.renderer()
    if hasattr(renderer, "setContourInterval"):
        renderer.setContourInterval(interval)
        renderer.setContourIndexInterval(interval * 5)
    print("Elevation %d to %d m, contours every %d m (index every %d m)" % (low, high, interval, interval * 5))

    root = project.layerTreeRoot()
    group = next((g for g in root.findGroups() if g.name() == group_name), None) or root.addGroup(group_name)
    group.setItemVisibilityChecked(True)
    for layer in (hillshade, slope_layer, elevation, contour):
        project.addMapLayer(layer, False)
    # top to bottom: contour, slope (off), elevation, then hillshade under all of them
    for position, layer in enumerate((contour, slope_layer, elevation)):
        group.insertLayer(position, layer).setItemVisibilityChecked(layer is not slope_layer)
    group.addLayer(hillshade)
    return "Terrain: %s clipped to %.1f x %.1f km, slope layer switched off" % (
        crs.authid(), extent.width() / 1000, extent.height() / 1000)
