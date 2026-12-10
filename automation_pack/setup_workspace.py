"""Project directory inputs, local source matching and terrain options."""

from pathlib import Path
import os

from qgis.PyQt.QtCore import Qt
from qgis.PyQt.QtWidgets import (
    QCheckBox, QComboBox, QFileDialog, QFormLayout, QHBoxLayout, QLabel, QLineEdit,
    QPushButton, QTableWidget, QTableWidgetItem, QToolButton, QVBoxLayout, QWidget,
)
from qgis.core import QgsMapLayerProxyModel, QgsProject, QgsUnitTypes
from qgis.gui import QgsMapLayerComboBox, QgsProjectionSelectionWidget

from . import project_folders as folders


class WorkspacePanel(QWidget):
    def __init__(self, parent):
        super().__init__(parent)
        self.project = QgsProject.instance()
        self.scanned = None
        self.root_field = QLineEdit()
        self.shared = QLineEdit()
        self.project_name = QLineEdit()
        self.project_name.setPlaceholderText("Defaults to the project folder name")
        self.mode = QComboBox()
        self.mode.addItems(["Create R1 project folders", "Sync existing R1 folders", "Layer setup only (legacy)"])
        self.layout_box = QVBoxLayout(self)
        form = QFormLayout()
        self.layout_box.addLayout(form)
        form.addRow("Setup mode", self.mode)
        self.path_row(form, "Project root", self.root_field, directory=True)
        form.addRow("New project name", self.project_name)
        self.path_row(form, "Shared GIS directory (optional)", self.shared, directory=True)
        self.scan_button = QPushButton("Scan available datasets")
        form.addRow(self.scan_button)
        self.scan_button.clicked.connect(self.scan)
        self.table = QTableWidget(0, 3)
        self.table.setHorizontalHeaderLabels(["Load / sync", "Layer group", "Source"])
        self.table.horizontalHeader().setStretchLastSection(True)
        self.layout_box.addWidget(self.table)
        self.notice = QLabel()
        self.notice.setWordWrap(True)
        self.layout_box.addWidget(self.notice)
        self.root_field.textChanged.connect(self.invalidate)
        self.shared.textChanged.connect(self.invalidate)
        self.reset_project()

    def reset_project(self):
        project = self.project
        saved = Path(project.fileName()) if project.fileName() else None
        root = project.readEntry("UrbanDesignSetup", "r1Root", "")[0]
        if saved and saved.parent.name == "01 QGIS Project":
            root = str(saved.parent.parent)
        self.root_field.setText(root)
        self.shared.setText(project.readEntry("UrbanDesignSetup", "sharedDirectory", "")[0])
        self.project_name.setText(saved.stem if saved else "")
        self.project_name.setEnabled(not saved)
        self.mode.setCurrentIndex(1 if root else (2 if saved else 0))
        self.invalidate()

    def invalidate(self):
        self.scanned = None
        self.table.setRowCount(0)
        self.notice.setText("Scan to review files in 02 Datasets and the optional shared directory.")

    def path_row(self, form, label, edit, directory=False):
        row = QHBoxLayout()
        row.addWidget(edit, 1)
        browse = QToolButton()
        browse.setText("…")
        browse.setAccessibleName("Browse " + label)
        def choose():
            if directory:
                path = QFileDialog.getExistingDirectory(self, label, edit.text())
            else:
                path, _ = QFileDialog.getOpenFileName(self, label, edit.text(), "Raster datasets (*.*)")
            if path:
                edit.setText(path)
        browse.clicked.connect(choose)
        row.addWidget(browse)
        form.addRow(label, row)

    def scan(self):
        self.invalidate()
        try:
            root = self.root_path()
            shared = self.shared.text().strip()
            places = [(root / "02 Datasets", False)]
            if shared:
                if not Path(shared).is_dir():
                    raise ValueError("The shared GIS directory does not exist.")
                places.append((Path(shared), True))
            seen = set()
            for path, external in places:
                if not path.is_dir():
                    continue
                for name, uri, provider, group in folders.scan(path):
                    if (uri, provider) in seen:
                        continue
                    seen.add((uri, provider))
                    row = self.table.rowCount()
                    self.table.insertRow(row)
                    item = QTableWidgetItem(name)
                    item.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable | Qt.ItemIsUserCheckable)
                    item.setData(Qt.UserRole, (name, uri, provider))
                    item.setCheckState(Qt.Checked if group and not external else Qt.Unchecked)
                    self.table.setItem(row, 0, item)
                    combo = QComboBox()
                    combo.addItem("Choose group")
                    combo.addItems([g for g in folders.GROUPS if g != "-" * 60])
                    if group:
                        combo.setCurrentText(group)
                    self.table.setCellWidget(row, 1, combo)
                    source = QTableWidgetItem(uri)
                    source.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                    source.setToolTip(uri)
                    self.table.setItem(row, 2, source)
            self.table.resizeColumnToContents(0)
            self.table.setColumnWidth(1, 190)
            self.scanned = True
            self.notice.setText(f"{len(seen)} local datasets found. Tick the sources and check their groups.")
        except Exception as error:
            self.notice.setText(str(error))

    def root_path(self):
        value = self.root_field.text().strip()
        if not value or not Path(value).is_absolute():
            raise ValueError("Enter an absolute project root path. For a new folder you can type its name.")
        return Path(value)

    def choices(self):
        if self.scanned is None:
            self.scan()
            if self.scanned is None:
                raise ValueError(self.notice.text())
            if self.table.rowCount():
                raise ValueError("Review the detected datasets on the Project folders tab, then run setup.")
        rows = []
        for i in range(self.table.rowCount()):
            item = self.table.item(i, 0)
            if item.checkState() == Qt.Checked:
                group = self.table.cellWidget(i, 1)
                if not group.currentIndex():
                    raise ValueError("Choose a group for " + item.text())
                rows.append((*item.data(Qt.UserRole), group.currentText()))
        return rows

    def project_file(self, root):
        if self.project.fileName():
            return None
        name = self.project_name.text().strip() or root.name
        if not name or any(c in name for c in '<>:"/\\|?*') or name in (".", ".."):
            raise ValueError("Enter a project filename without a directory.")
        filename = name if name.lower().endswith(".qgz") else name + ".qgz"
        path = root / "01 QGIS Project" / filename
        if path.exists():
            raise ValueError(f"Open the existing project in QGIS or choose another name: {path}")
        return str(path)


class TerrainPanel(QWidget):
    def __init__(self, workspace):
        super().__init__()
        form = QFormLayout(self)
        self.enabled = QCheckBox("Build terrain for the boundary")
        form.addRow(self.enabled)
        self.source = QLineEdit()
        self.source.setPlaceholderText("Blank downloads Copernicus GLO-30 (surface elevations)")
        workspace.path_row(form, "Raw DEM (elevations in metres)", self.source)
        self.boundary = QgsMapLayerComboBox()
        self.boundary.setFilters(QgsMapLayerProxyModel.PolygonLayer)
        self.boundary.setAllowEmptyLayer(True, "Use the Project Setup boundary")
        self.boundary.setLayer(None)
        form.addRow("Terrain boundary", self.boundary)
        self.crs_mode = QComboBox()
        self.crs_mode.addItems(["Project CRS", "Boundary CRS", "Choose a projected CRS"])
        form.addRow("DEM target CRS", self.crs_mode)
        self.custom_crs = QgsProjectionSelectionWidget()
        self.custom_crs.setCrs(QgsProject.instance().crs())
        self.custom_crs.setVisible(False)
        self.crs_mode.currentIndexChanged.connect(lambda i: self.custom_crs.setVisible(i == 2))
        form.addRow(self.custom_crs)
        self.scale = QComboBox()
        self.scale.addItem("1:40,000", 40000)
        self.scale.addItem("1:20,000", 20000)
        self.frame = QComboBox()
        for text, value in [("Cover A3 and widescreen", "Both"), ("A3 landscape (420 × 297 mm)", "A3"),
                            ("PowerPoint widescreen (13⅓ × 7½ in)", "16:9")]:
            self.frame.addItem(text, value)
        form.addRow("Map scale", self.scale)
        form.addRow("Full-bleed frame", self.frame)
        note = QLabel("The clip covers the page around the boundary. Elevation, contours and hillshade share the warped DEM. Slope is a separate percent raster.")
        note.setWordWrap(True)
        form.addRow(note)

    def inputs(self, boundary):
        layer = self.boundary.currentLayer() or boundary
        if not layer or not layer.isValid() or layer.extent().isEmpty():
            raise ValueError("Choose a valid polygon boundary for terrain.")
        modes = [QgsProject.instance().crs(), layer.crs(), self.custom_crs.crs()]
        crs = modes[self.crs_mode.currentIndex()]
        if not crs.isValid() or crs.isGeographic() or crs.mapUnits() != QgsUnitTypes.DistanceMeters:
            raise ValueError("For terrain, choose a projected CRS in metres, such as the local UTM zone.")
        path = self.source.text().strip()
        if path and not os.path.isfile(path):
            raise ValueError("The local DEM file does not exist.")
        return layer, crs, path, self.scale.currentData(), self.frame.currentData()
