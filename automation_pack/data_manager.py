"""Relink layers that share a source, and review temporary and missing layers before removing them."""

import os
from collections import defaultdict
from urllib.parse import urlsplit

from qgis.PyQt.QtCore import QDir, Qt
from qgis.PyQt.QtWidgets import (
    QComboBox, QDialog, QDialogButtonBox, QFileDialog, QFormLayout, QHBoxLayout,
    QLabel, QLineEdit, QListWidget, QListWidgetItem, QMessageBox, QPushButton, QTableWidget,
    QTableWidgetItem, QTabWidget, QVBoxLayout, QWidget,
)
from qgis.core import (
    QgsDataProvider, QgsMapLayer, QgsMapLayerStyle, QgsProject, QgsProviderRegistry,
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


def in_temp_folder(path):
    """QgsMapLayer.isTemporary() misses Windows paths written with backslashes."""
    def norm(value):
        return os.path.normcase(os.path.normpath(value))
    return norm(path).startswith(norm(QDir.tempPath()) + os.sep)


def cleanup_rows(project):
    """Temporary and missing layers, in Layers panel order; layers outside the panel come last."""
    registry = QgsProviderRegistry.instance()
    root = project.layerTreeRoot()
    order = {layer_id: i for i, layer_id in enumerate(root.findLayerIds())}
    rows = []
    for layer in sorted(project.mapLayers().values(), key=lambda l: order.get(l.id(), len(order))):
        provider = layer.providerType()
        parts = registry.decodeUri(provider, layer.source())
        path, url = parts.get("path"), parts.get("url")
        local = (provider in ("ogr", "gdal") and isinstance(path, str) and os.path.isabs(path)
                 and not path.lower().startswith(("/vsi", "//vsi")))
        # A layer stays valid when its file is deleted while the project is open.
        if provider == "memory":
            problem = "Temporary"
        elif not layer.isValid() or (local and not os.path.exists(path)):
            problem = "Missing"
        elif layer.isTemporary() or (local and in_temp_folder(path)):
            problem = "Temporary"
        else:
            continue
        features = layer.featureCount() if problem == "Temporary" and isinstance(layer, QgsVectorLayer) else 0
        if provider == "memory":
            details = f"{features:,} {'feature' if features == 1 else 'features'}, not saved to a file"
        elif local:
            details = os.path.normpath(path)
            if problem == "Temporary":
                details = "File in the temp folder: " + details
        elif isinstance(url, str) and url.startswith(("http://", "https://")):
            details = "Service could not be opened: " + display_location("service", url)
        else:
            details = layer.publicSource()
        node = root.findLayer(layer.id())
        groups = []
        parent = node.parent() if node else None
        while parent is not None and parent.parent() is not None:
            groups.insert(0, parent.name())
            parent = parent.parent()
        locked = ""
        if layer.isEditable():
            locked = "Finish editing this layer before removing it."
        elif not layer.flags() & QgsMapLayer.Removable:
            locked = "The project settings protect this layer from removal."
        rows.append({
            "id": layer.id(), "name": layer.name(), "problem": problem, "details": details,
            "group": "/".join(groups) if node else "Not in the Layers panel",
            "features": features, "locked": locked,
            "zoom": layer.isValid() and layer.isSpatial() and not layer.extent().isNull(),
        })
    return rows


class CleanUp(QWidget):
    """Review temporary and missing layers, then remove the ticked ones from the project."""

    FILTERS = [("Temporary and missing", ""), ("Temporary", "Temporary"), ("Missing", "Missing")]

    def __init__(self, iface, removed, close):
        super().__init__()
        self.iface = iface
        self.removed = removed
        self.rows = []
        layout = QVBoxLayout(self)
        top = QHBoxLayout()
        label = QLabel("Show")
        top.addWidget(label)
        self.filter = QComboBox()
        for text, problem in self.FILTERS:
            self.filter.addItem(text, problem)
        label.setBuddy(self.filter)
        top.addWidget(self.filter)
        top.addStretch(1)
        select_all, clear = QPushButton("Select all"), QPushButton("Clear")
        top.addWidget(select_all)
        top.addWidget(clear)
        layout.addLayout(top)
        self.table = QTableWidget(0, 4)
        self.table.setHorizontalHeaderLabels(["Layer", "Group", "Problem", "Details"])
        self.table.horizontalHeader().setStretchLastSection(True)
        self.table.setSelectionBehavior(QTableWidget.SelectRows)
        self.table.setSelectionMode(QTableWidget.SingleSelection)
        self.table.setAccessibleName("Temporary and missing layers")
        layout.addWidget(self.table)
        self.status = QLabel()
        self.status.setWordWrap(True)
        layout.addWidget(self.status)
        bottom = QHBoxLayout()
        self.zoom, refresh = QPushButton("Zoom to layer"), QPushButton("Refresh")
        self.remove, done = QPushButton("Remove selected…"), QPushButton("Close")
        bottom.addWidget(self.zoom)
        bottom.addWidget(refresh)
        bottom.addStretch(1)
        bottom.addWidget(self.remove)
        bottom.addWidget(done)
        layout.addLayout(bottom)
        for button in (select_all, clear, self.zoom, refresh, self.remove, done):
            button.setAutoDefault(False)  # Enter in the table must not press a button
        self.filter.currentIndexChanged.connect(self.apply_filter)
        select_all.clicked.connect(lambda: self.tick(Qt.Checked))
        clear.clicked.connect(lambda: self.tick(Qt.Unchecked))
        self.table.itemChanged.connect(self.update_status)
        self.table.itemSelectionChanged.connect(self.update_status)
        self.zoom.clicked.connect(self.zoom_to_layer)
        refresh.clicked.connect(self.scan)
        self.remove.clicked.connect(self.submit)
        done.clicked.connect(close)
        self.scan()

    def scan(self):
        self.rows = cleanup_rows(QgsProject.instance())
        self.table.blockSignals(True)
        self.table.clearSelection()
        self.table.setRowCount(len(self.rows))
        for i, row in enumerate(self.rows):
            details = f"{row['locked']} {row['details']}".strip()
            for col, text in enumerate((row["name"], row["group"], row["problem"], details)):
                item = QTableWidgetItem(text)
                item.setToolTip(text)
                item.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                if col == 0 and not row["locked"]:
                    item.setFlags(item.flags() | Qt.ItemIsUserCheckable)
                    item.setCheckState(Qt.Unchecked)
                self.table.setItem(i, col, item)
        for col in range(3):
            self.table.resizeColumnToContents(col)
            self.table.setColumnWidth(col, min(self.table.columnWidth(col), 220))
        self.table.blockSignals(False)
        self.apply_filter()

    def apply_filter(self):
        wanted = self.filter.currentData()
        for i, row in enumerate(self.rows):
            self.table.setRowHidden(i, bool(wanted) and row["problem"] != wanted)
        self.update_status()

    def tick(self, state):
        self.table.blockSignals(True)
        for i, row in enumerate(self.rows):
            if not row["locked"] and not self.table.isRowHidden(i):
                self.table.item(i, 0).setCheckState(state)
        self.table.blockSignals(False)
        self.update_status()

    def selected(self):
        """Ticked rows on screen: a row hidden by the filter is never removed."""
        return [row for i, row in enumerate(self.rows)
                if not row["locked"] and not self.table.isRowHidden(i)
                and self.table.item(i, 0).checkState() == Qt.Checked]

    def current(self):
        lines = self.table.selectionModel().selectedRows()
        if lines and not self.table.isRowHidden(lines[0].row()):
            return self.rows[lines[0].row()]
        return None

    def update_status(self):
        shown = sum(1 for i in range(len(self.rows)) if not self.table.isRowHidden(i))
        count = len(self.selected())
        if not shown:
            self.status.setText("No layers to review.")
        else:
            self.status.setText(f"{count} of {shown} selected. A missing layer may only be on a disconnected drive "
                                "or an offline service. To keep a temporary layer, save it to a file first.")
        self.remove.setEnabled(bool(count))
        row = self.current()
        self.zoom.setEnabled(bool(row and row["zoom"]))

    def zoom_to_layer(self):
        row = self.current()
        layer = QgsProject.instance().mapLayer(row["id"]) if row else None
        if layer is not None:
            self.iface.setActiveLayer(layer)
            self.iface.zoomToActiveLayer()

    def confirm(self, rows):
        count = len(rows)
        names = [f"{row['name']} ({row['problem'].lower()})" for row in rows]
        text = "\n".join(names[:12])
        if count > 12:
            text += f"\nand {count - 12} more, listed under Show Details"
        filled = sum(1 for row in rows if row["features"] > 0)
        if filled:
            text += (f"\n\n{filled} temporary {'layer contains' if filled == 1 else 'layers contain'} features. "
                     "Features not saved to a file are lost for good.")
        text += "\n\nFiles on disk are not deleted."
        box = QMessageBox(QMessageBox.Warning, "Data Manager",
                          f"Remove {count} {'layer' if count == 1 else 'layers'} from the project?",
                          QMessageBox.Cancel, self)
        box.setTextFormat(Qt.PlainText)
        box.setInformativeText(text)
        if count > 12:
            box.setDetailedText("\n".join(names))
        remove = box.addButton("Remove", QMessageBox.DestructiveRole)
        box.setDefaultButton(QMessageBox.Cancel)
        box.exec_()
        return box.clickedButton() is remove

    def submit(self):
        rows = self.selected()
        if not rows or not self.confirm(rows):
            return
        project = QgsProject.instance()
        project.removeMapLayers([row["id"] for row in rows])
        project.setDirty(True)
        self.scan()
        self.removed()


class DataManager(QDialog):
    def __init__(self, iface, parent):
        super().__init__(parent)
        self.setWindowTitle("Data Manager")
        self.resize(760, 460)
        self.tabs = QTabWidget()
        QVBoxLayout(self).addWidget(self.tabs)
        page = QWidget()
        self.tabs.addTab(page, "Relink")
        layout = QVBoxLayout(page)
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
        # Relink rows hold layer objects, so they are rebuilt after a removal.
        self.cleanup = CleanUp(iface, removed=self.scan, close=self.reject)
        self.tabs.addTab(self.cleanup, "Clean up")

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
