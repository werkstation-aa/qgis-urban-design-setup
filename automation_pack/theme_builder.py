"""Build saved map themes from a common base and one content layer each."""

from qgis.PyQt.QtCore import Qt
from qgis.PyQt.QtWidgets import (
    QComboBox, QDialog, QDialogButtonBox, QFormLayout, QHeaderView, QLabel,
    QMessageBox, QTableWidget, QTableWidgetItem, QVBoxLayout,
)
from qgis.core import QgsLayerTree, QgsLayerTreeModel, QgsProject


def group_paths(node):
    names = []
    parent = node.parent()
    while parent and parent.parent():
        names.insert(0, parent.name())
        parent = parent.parent()
    return {"/".join(names[:i]) for i in range(1, len(names) + 1)}


def build_themes(project, base, choices):
    collection = project.mapThemeCollection()
    if base not in collection.mapThemes():
        raise ValueError("Choose a saved basemap theme.")
    used = {name.casefold() for name in collection.mapThemes()}
    root = project.layerTreeRoot()
    plans = []
    for layer_id, name in choices:
        name = name.strip()
        if not name or name.casefold() in used:
            raise ValueError("Give each new theme a unique, unused name.")
        used.add(name.casefold())
        node = root.findLayer(layer_id)
        if not node or not node.layer():
            raise ValueError("A selected layer has been removed.")
        record = collection.mapThemeState(base)
        records = record.layerRecords()
        visible = {entry.layer().id() for entry in records if entry.layer() and entry.isVisible}
        if layer_id in visible:
            raise ValueError(f"{node.name()} is already visible in the base theme.")
        branch = node
        while branch.parent():
            parent = branch.parent()
            if parent.isMutuallyExclusive():
                for sibling in parent.children():
                    if sibling == branch:
                        continue
                    ids = sibling.findLayerIds() if hasattr(sibling, "findLayerIds") else [sibling.layerId()]
                    if visible.intersection(ids):
                        raise ValueError(f"{node.name()} conflicts with a visible layer in {parent.name()}.")
            branch = parent

        scratch = QgsLayerTree()
        copy = node.clone()
        scratch.addChildNode(copy)
        copy.setItemVisibilityChecked(True)
        model = QgsLayerTreeModel(scratch)
        content = collection.createThemeFromCurrentState(scratch, model).layerRecords()[0]
        checked = record.checkedGroupNodes() | group_paths(node)
        kept = []
        for entry in records:
            layer = entry.layer()
            if not layer or layer.id() == layer_id:
                continue
            other = root.findLayer(layer.id())
            if not entry.isVisible and other and group_paths(other) <= checked:
                continue
            kept.append(entry)
        record.setLayerRecords(kept + [content])
        record.setCheckedGroupNodes(checked)
        plans.append((name, record))
    for name, record in plans:
        collection.insert(name, record)
    if plans:
        project.setDirty(True)


class ThemeBuilder(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Theme Builder")
        self.resize(560, 400)
        self.project = QgsProject.instance()
        layout = QVBoxLayout(self)
        form = QFormLayout()
        self.base = QComboBox()
        self.base.addItems(self.project.mapThemeCollection().mapThemes())
        form.addRow("Basemap theme", self.base)
        layout.addLayout(form)
        layout.addWidget(QLabel("Choose one content layer per new theme. Edit the names in the right column."))
        self.table = QTableWidget(0, 2)
        self.table.setHorizontalHeaderLabels(["Content layer", "New theme name"])
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.table.verticalHeader().hide()
        layout.addWidget(self.table)
        self.status = QLabel()
        self.status.setWordWrap(True)
        layout.addWidget(self.status)
        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        self.create = buttons.button(QDialogButtonBox.Ok)
        self.create.setText("Create themes")
        layout.addWidget(buttons)
        self.base.currentIndexChanged.connect(self.refresh)
        self.table.itemChanged.connect(self.validate)
        buttons.accepted.connect(self.submit)
        buttons.rejected.connect(self.reject)
        self.refresh()

    def refresh(self):
        self.table.blockSignals(True)
        self.table.setRowCount(0)
        collection = self.project.mapThemeCollection()
        visible = {layer.id() for layer in collection.mapThemeVisibleLayers(self.base.currentText())}
        seen = set(visible)
        for node in self.project.layerTreeRoot().findLayers():
            layer = node.layer()
            if not self.base.count() or not layer or not layer.isSpatial() or layer.id() in seen:
                continue
            seen.add(layer.id())
            row = self.table.rowCount()
            self.table.insertRow(row)
            item = QTableWidgetItem(node.name())
            item.setData(Qt.UserRole, layer.id())
            item.setToolTip(layer.name() + " (" + layer.id() + ")")
            item.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable | Qt.ItemIsUserCheckable)
            item.setCheckState(Qt.Unchecked)
            self.table.setItem(row, 0, item)
            self.table.setItem(row, 1, QTableWidgetItem(node.name()))
        self.table.blockSignals(False)
        self.validate()

    def choices(self):
        return [(self.table.item(i, 0).data(Qt.UserRole), self.table.item(i, 1).text().strip())
                for i in range(self.table.rowCount()) if self.table.item(i, 0).checkState() == Qt.Checked]

    def validate(self):
        names = [name.casefold() for _, name in self.choices()]
        used = {n.casefold() for n in self.project.mapThemeCollection().mapThemes()}
        valid = bool(names and "" not in names and len(set(names)) == len(names) and not used.intersection(names))
        if not self.base.count():
            message = "Save a basemap theme in the QGIS Layers panel, then reopen Theme Builder."
        elif not self.table.rowCount():
            message = "Add a map layer outside this basemap theme, or choose another base."
        elif names and not valid:
            message = "Use a different, unused name for each new theme."
        else:
            message = f"{len(names)} themes selected."
        self.status.setText(message)
        self.create.setEnabled(valid)

    def submit(self):
        try:
            build_themes(self.project, self.base.currentText(), self.choices())
        except ValueError as error:
            QMessageBox.warning(self, self.windowTitle(), str(error))
            return
        self.accept()
