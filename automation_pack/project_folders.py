"""R1 project directories, local dataset discovery and non-destructive layer placement."""

import os
import re
from collections import defaultdict
from pathlib import Path

from qgis.core import QgsLayerTree, QgsProviderRegistry, QgsRasterLayer, QgsVectorLayer, QgsWkbTypes


DIVIDER = "-" * 60
GROUPS = (
    "Top Overlays", "POI", "Survey · Points", "Benchmark · Points", DIVIDER,
    "AOI", "Regulation · Lines", "Design · Lines", DIVIDER,
    "Infra · Network", "Network", "Survey · Lines", "Natural · Watercourses", "Terrain · Contours", DIVIDER,
    "Disaster", "Analysis", "Regulation · Zones", DIVIDER,
    "Man Made", "Infra · Sites", "Design · Plans", "Survey · Areas", "Benchmark · Areas", "Natural · Areas",
    DIVIDER, "Terrain · Surface", "Orthophoto / LiDAR", "Basemaps",
)
TOP_FOLDERS = (
    "01 QGIS Project", "02 Datasets", "03 Symbology", "04 Layout", "05 Exports", "06 References",
    "07 Scripts", "08 Spatial Bookmarks", "09 Requests", "10 KMZ", "11 XLS", "12 UDGL",
    "13 Parametric", "14 Submission",
)
DATASETS = {
    "01 AOI": ("AOI",),
    "02 POI": ("POI",),
    "03 Network": ("Network",),
    "04 Natural": ("Natural · Watercourses", "Natural · Areas"),
    "05 Man Made": ("Man Made",),
    "06 Disaster": ("Disaster",),
    "07 Terrain": ("Terrain · Contours", "Terrain · Surface", "Orthophoto / LiDAR"),
    "08 Regulation": ("Regulation · Lines", "Regulation · Zones"),
    "09 Analysis": ("Analysis",),
    "10 Design": ("Design · Lines", "Design · Plans"),
    "11 Survey": ("Survey · Points", "Survey · Lines", "Survey · Areas", "Orthophoto / LiDAR"),
    "12 Infra": ("Infra · Network", "Infra · Sites"),
    "13 Benchmark": ("Benchmark · Points", "Benchmark · Areas"),
}
VECTOR = {".shp", ".gpkg", ".geojson", ".json", ".kml", ".kmz", ".gml", ".fgb", ".tab", ".mif", ".gdb",
          ".sqlite", ".dxf", ".gpx"}
RASTER = {".tif", ".tiff", ".img", ".vrt", ".asc", ".jp2", ".dem", ".ecw", ".gpkg", ".mbtiles"}


def prepare(root, create):
    if not str(root or "").strip():
        raise ValueError("Choose a project directory.")
    root = Path(root).expanduser().resolve()
    dirs = [root / name for name in TOP_FOLDERS]
    dirs.extend(root / "02 Datasets" / name for name in DATASETS)
    if create:
        for path in dirs:
            if path.exists() and not path.is_dir():
                raise ValueError(f"A file occupies the required directory {path}")
        for path in dirs:
            path.mkdir(parents=True, exist_ok=True)
    else:
        missing = [str(p.relative_to(root)) for p in dirs if not p.is_dir()]
        if missing:
            raise ValueError("Missing R1 directories: " + ", ".join(missing))
    return root


def _destination(path, detail, provider):
    folder = next((p.name for p in path.parents if p.name in DATASETS), None)
    options = DATASETS.get(folder, ())
    if len(options) == 1:
        return options[0]
    if not options:
        return None
    if provider == "gdal":
        name = f"{path.stem} {detail.name()}".lower()
        if re.search(r"ortho|lidar|aerial|foto[ _-]*udara|drone|uav", name):
            return "Orthophoto / LiDAR" if "Orthophoto / LiDAR" in options else None
        if "Terrain · Surface" in options and re.search(r"\b(?:dem|dtm|dsm|elevation|terrain)\b", name.replace("_", " ")):
            return "Terrain · Surface"
        return None
    geometry = QgsWkbTypes.geometryType(detail.wkbType())
    candidates = {
        QgsWkbTypes.PointGeometry: ("Survey · Points", "Benchmark · Points", "Infra · Sites"),
        QgsWkbTypes.LineGeometry: ("Natural · Watercourses", "Terrain · Contours", "Regulation · Lines",
                                  "Design · Lines", "Survey · Lines", "Infra · Network"),
        QgsWkbTypes.PolygonGeometry: ("Natural · Areas", "Regulation · Zones", "Design · Plans",
                                     "Survey · Areas", "Infra · Sites", "Benchmark · Areas"),
    }.get(geometry, ())
    return next((group for group in candidates if group in options), None)


def scan(directory):
    directory = Path(directory).expanduser().resolve()
    if (directory / "02 Datasets").is_dir():
        directory = directory / "02 Datasets"
    if not directory.is_dir():
        raise ValueError(f"Dataset directory does not exist: {directory}")
    registry = QgsProviderRegistry.instance()
    for base, dirs, files in os.walk(directory):
        stores = [d for d in dirs if d.lower().endswith(".gdb")]
        dirs[:] = sorted(d for d in dirs if d not in stores)
        for filename in sorted(files + stores):
            path = Path(base, filename)
            suffix = path.suffix.lower()
            for provider, supported in (("ogr", VECTOR), ("gdal", RASTER)):
                if suffix not in supported:
                    continue
                metadata = registry.providerMetadata(provider)
                if not metadata:
                    continue
                for detail in metadata.querySublayers(str(path)):
                    yield detail.name() or path.stem, detail.uri(), provider, _destination(path, detail, provider)


def _source_key(registry, provider, uri, sublayers):
    parts = registry.decodeUri(provider, uri)
    source = parts.get("path")
    if not source:
        return provider, uri
    path = os.path.normcase(os.path.realpath(source))
    name = parts.get("layerName")
    if provider == "ogr" and not name and Path(path).suffix.lower() in {".gpkg", ".gdb", ".sqlite", ".kml", ".kmz", ".dxf", ".gpx"}:
        if path not in sublayers:
            sublayers[path] = {d.layerNumber(): d.name() for d in registry.providerMetadata("ogr").querySublayers(source)}
        name = sublayers[path].get(int(parts.get("layerId") or 0))
    if provider == "ogr" and Path(path).suffix.lower() in {".shp", ".geojson", ".json", ".fgb"}:
        name = None
    return provider, path, name, parts.get("geometryType"), parts.get("layerName") if provider == "gdal" else None


def not_loaded(project, found):
    """Scan rows whose source no layer of the project uses yet."""
    registry, sublayers = QgsProviderRegistry.instance(), {}
    loaded = {_source_key(registry, layer.providerType(), layer.source(), sublayers)
              for layer in project.mapLayers().values() if layer.providerType() in ("ogr", "gdal")}
    return [row for row in found if _source_key(registry, row[2], row[1], sublayers) not in loaded]


def _ordered_groups(root):
    available = defaultdict(list)
    for child in root.children():
        if QgsLayerTree.isGroup(child):
            available[child.name()].append(child)
    destinations = {}
    for index, name in enumerate(GROUPS):
        if available[name]:
            group = available[name].pop(0)
            if root.children().index(group) != index:
                copy = group.clone()
                root.insertChildNode(index, copy)
                root.removeChildNode(group)
                group = copy
        else:
            group = root.insertGroup(index, name)
            group.setExpanded(False)
        if name != DIVIDER:
            destinations[name] = group
    return destinations


def sync(project, selected_rows):
    """Move all existing styles/clones of each selected source to its chosen group."""
    registry = QgsProviderRegistry.instance()
    sublayers, plan = {}, {}
    for name, uri, provider, group in selected_rows:
        if group not in GROUPS or group == DIVIDER:
            raise ValueError(f"Choose a destination group for {name}.")
        if provider not in ("ogr", "gdal"):
            raise ValueError(f"Unsupported local provider: {provider}")
        key = _source_key(registry, provider, uri, sublayers)
        if key in plan and plan[key][3] != group:
            raise ValueError(f"Multiple destination groups selected for {name}.")
        plan[key] = (name, uri, provider, group)

    existing = defaultdict(list)
    for layer in project.mapLayers().values():
        provider = layer.providerType()
        if provider in ("ogr", "gdal"):
            existing[_source_key(registry, provider, layer.source(), sublayers)].append(layer)

    additions = {}
    for key, (name, uri, provider, group) in plan.items():
        if key not in existing:
            cls = QgsRasterLayer if provider == "gdal" else QgsVectorLayer
            layer = cls(uri, name, provider)
            if not layer.isValid():
                raise ValueError(f"Cannot open {name}: {uri}")
            additions[key] = layer

    root = project.layerTreeRoot()
    groups = _ordered_groups(root)
    report = dict(added=0, moved=0, reused=0)
    nodes = defaultdict(list)
    for node in root.findLayers():
        nodes[node.layerId()].append(node)
    for key, (_, _, _, group) in plan.items():
        target = groups[group]
        if key in additions:
            layer = additions[key]
            project.addMapLayer(layer, False)
            target.addLayer(layer)
            report["added"] += 1
            continue
        for layer in existing[key]:
            report["reused"] += 1
            if not nodes[layer.id()]:
                target.addLayer(layer)
            for node in nodes[layer.id()]:
                if node.parent() != target:
                    target.addChildNode(node.clone())
                    node.parent().removeChildNode(node)
                    report["moved"] += 1
    return report
