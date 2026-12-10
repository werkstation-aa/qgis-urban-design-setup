"""Find shared layer sources and relink selected layers in place."""

import os
from collections import defaultdict
from urllib.parse import urlsplit

from qgis.PyQt.QtCore import Qt
from qgis.PyQt.QtWidgets import (
    QComboBox, QDialog, QDialogButtonBox, QFileDialog, QFormLayout, QHBoxLayout,
    QLabel, QLineEdit, QListWidget, QListWidgetItem, QMessageBox, QPushButton, QVBoxLayout,
)
from qgis.core import (
    QgsDataProvider, QgsMapLayerStyle, QgsProject, QgsProviderRegistry,
    QgsRasterLayer, QgsVectorLayer,
)


def source_groups(project, folders):
    registry = QgsProviderRegistry.instance()
    groups = defaultdict(list)
    for layer in project.mapLayers().values():
        if not isinstance(layer, (QgsVectorLayer, QgsRasterLayer)):
            continue
        provider = layer.providerType()
        parts = registry.decodeUri(provider, layer.source())
        path = parts.get("path")
        if provider in ("ogr", "gdal") and isinstance(path, str) and os.path.isabs(path):
            if path.lower().startswith(("/vsi", "//vsi")):
                continue
            path = os.path.normpath(path)
            location = os.path.dirname(path) if folders else path
            key = ("folder" if folders else "file", os.path.normcase(location))
        elif not folders and provider in ("arcgisfeatureserver", "arcgismapserver", "wfs", "wms"):
            location = parts.get("url")
            if not isinstance(location, str) or not location.startswith(("http://", "https://")):
                continue
            path = location
            key = ("service", location)
        else:
            continue
        groups[key].append((layer, path))
    return {key: rows for key, rows in groups.items() if len(rows) > 1}


def display_location(kind, path):
    if kind != "service":
        return path
    url = urlsplit(path)
    return f"{url.scheme}://{url.netloc.rsplit('@', 1)[-1]}{url.path}"


def change_source(layer, uri):
    options = QgsDataProvider.ProviderOptions()
    options.transformContext = QgsProject.instance().transformContext()
    layer.setDataSource(uri, layer.name(), layer.providerType(), options)


def relink(kind, rows, destination):
    registry = QgsProviderRegistry.instance()
    plan = []
    for layer, old_path in rows:
        if layer.isEditable():
            raise ValueError(f"Finish editing {layer.name()} before changing its source.")
        target = os.path.join(destination, os.path.basename(old_path)) if kind == "folder" else destination
        if kind != "service" and not os.path.exists(target):
            raise ValueError(f"Missing replacement: {target}")
        old_uri = layer.source()
        provider = layer.providerType()
        parts = registry.decodeUri(provider, old_uri)
        parts["url" if kind == "service" else "path"] = target
        uri = registry.encodeUri(provider, parts)
        cls = QgsVectorLayer if isinstance(layer, QgsVectorLayer) else QgsRasterLayer
        probe = cls(uri, layer.name(), provider)
        if not probe.isValid():
            raise ValueError(f"Could not open the replacement for {layer.name()}.")
        if layer.isValid() and isinstance(layer, QgsVectorLayer):
            required = {f.name(): f.type() for f in layer.dataProvider().fields()}
            fields = {f.name(): f.type() for f in probe.dataProvider().fields()}
            if layer.geometryType() != probe.geometryType() or not required.items() <= fields.items():
                raise ValueError(f"Geometry or field types differ for {layer.name()}.")
        elif layer.isValid() and layer.bandCount() != probe.bandCount():
            raise ValueError(f"Band counts differ for {layer.name()}.")
        style = QgsMapLayerStyle()
        style.readFromLayer(layer)
        plan.append((layer, old_uri, uri, style, layer.isValid()))

    applied = []
    try:
        for item in plan:
            layer, _, uri, style, _ = item
            applied.append(item)
            change_source(layer, uri)
            if not layer.isValid():
                raise ValueError(f"Could not relink {layer.name()}.")
            style.writeToLayer(layer)
            layer.triggerRepaint()
    except Exception as error:
        failed = []
        for layer, old_uri, _, style, was_valid in reversed(applied):
            try:
                change_source(layer, old_uri)
                style.writeToLayer(layer)
                if was_valid and not layer.isValid():
                    failed.append(layer.name())
            except Exception:
                failed.append(layer.name())
        if failed:
            raise ValueError("Check sources after rollback: " + ", ".join(failed)) from error
        raise
    QgsProject.instance().setDirty(True)


class DataManager(QDialog):
    def __init__(self, parent):
        super().__init__(parent)
        self.setWindowTitle("Data Manager")
        self.resize(640, 390)
        layout = QVBoxLayout(self)
        form = QFormLayout()
        layout.addLayout(form)
        self.mode = QComboBox()
        self.mode.addItems(["Same file or service URL", "Files in the same folder"])
        form.addRow("Match layers by", self.mode)
        self.group = QComboBox()
        form.addRow("Shared source", self.group)
        self.layers = QListWidget()
        form.addRow("Layers to change", self.layers)
        self.target = QLineEdit()
        self.browse = QPushButton("Browse…")
        row = QHBoxLayout()
        row.addWidget(self.target)
        row.addWidget(self.browse)
        form.addRow("Replacement", row)
        self.status = QLabel()
        self.status.setWordWrap(True)
        layout.addWidget(self.status)
        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        self.apply = buttons.button(QDialogButtonBox.Ok)
        self.apply.setText("Change sources")
        layout.addWidget(buttons)
        self.mode.currentIndexChanged.connect(self.scan)
        self.group.currentIndexChanged.connect(self.show_layers)
        self.browse.clicked.connect(self.choose)
        self.layers.itemChanged.connect(self.preview)
        self.target.textChanged.connect(self.preview)
        buttons.accepted.connect(self.submit)
        buttons.rejected.connect(self.reject)
        self.scan()

    def scan(self):
        self.groups = source_groups(QgsProject.instance(), self.mode.currentIndex() == 1)
        self.group.blockSignals(True)
        self.group.clear()
        for key, rows in sorted(self.groups.items()):
            self.group.addItem(f"{display_location(*key)} ({len(rows)} layers)", key)
        self.group.blockSignals(False)
        self.show_layers()

    def show_layers(self):
        self.layers.clear()
        key = self.group.currentData()
        self.target.clear()
        self.browse.setEnabled(bool(key and key[0] != "service"))
        self.target.setEnabled(bool(key))
        for layer, path in self.groups.get(key, []):
            label = layer.name() if key[0] != "folder" else f"{layer.name()}  ({os.path.basename(path)})"
            item = QListWidgetItem(label)
            item.setCheckState(Qt.Checked)
            self.layers.addItem(item)
        self.preview()

    def selected(self):
        return [row for i, row in enumerate(self.groups.get(self.group.currentData(), []))
                if self.layers.item(i) and self.layers.item(i).checkState() == Qt.Checked]

    def preview(self):
        key = self.group.currentData()
        target = self.target.text().strip()
        count = len(self.selected())
        valid = False
        if not key:
            message = "No shared sources found for this match option."
        else:
            remote = key[0] == "service"
            valid = bool(target and (target.startswith(("http://", "https://")) if remote else os.path.isabs(target)))
            valid = valid and (target if remote else os.path.normcase(os.path.normpath(target))) != key[1]
            message = f"{count} selected. "
            message += {"folder": "The new folder must contain the same filenames.",
                        "file": "Choose the replacement dataset.",
                        "service": "Enter the replacement service URL."}[key[0]]
        self.status.setText(message)
        self.apply.setEnabled(bool(count and valid))

    def choose(self):
        kind, old = self.group.currentData()
        if kind == "folder" or os.path.isdir(old):
            path = QFileDialog.getExistingDirectory(self, "Replacement folder", os.path.dirname(old))
        else:
            path, _ = QFileDialog.getOpenFileName(self, "Replacement dataset", os.path.dirname(old))
        if path:
            self.target.setText(path)

    def submit(self):
        rows = self.selected()
        try:
            relink(self.group.currentData()[0], rows, self.target.text().strip())
        except Exception as error:
            QMessageBox.warning(self, "Data Manager", str(error))
            return
        self.accept()
