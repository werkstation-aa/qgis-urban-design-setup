"""Create sibling map layers styled by individual source fields."""

from qgis.PyQt.QtCore import Qt
from qgis.PyQt.QtGui import QColor
from qgis.PyQt.QtWidgets import (
    QApplication, QDialog, QDialogButtonBox, QFormLayout, QHeaderView,
    QLabel, QLineEdit, QMessageBox, QTableWidget, QTableWidgetItem, QVBoxLayout,
)
from qgis.core import (
    QgsCategorizedSymbolRenderer, QgsGradientColorRamp,
    QgsProject, QgsRendererCategory, QgsStyle, QgsSymbol,
)
from qgis.gui import QgsColorRampButton


def field_renderer(layer, field, ramp):
    symbol = QgsSymbol.defaultSymbol(layer.geometryType())
    name = field.name()
    values = layer.uniqueValues(layer.fields().indexFromName(name))
    categories = [QgsRendererCategory(value, symbol.clone(), str(value)) for value in values]
    renderer = QgsCategorizedSymbolRenderer(name, categories)
    renderer.sortByValue()
    renderer.updateColorRamp(ramp)
    return renderer


def create_layers(node, group_name, choices):
    source = node.layer()
    if source.isModified():
        raise ValueError("Save or roll back edits to the source layer first.")
    layers = []
    for field, ramp in choices:
        layer = source.clone()
        if not layer or not layer.isValid():
            raise ValueError(f"Could not copy {source.name()}.")
        layer.setName(field.name())
        layer.setRenderer(field_renderer(layer, field, ramp))
        layers.append(layer)

    project = QgsProject.instance()
    parent = node.parent()
    group = parent.insertGroup(parent.children().index(node), group_name)
    try:
        for index, layer in enumerate(layers):
            if not project.addMapLayer(layer, False):
                raise ValueError(f"Could not add {layer.name()} to the project.")
            child = group.addLayer(layer)
            child.setItemVisibilityChecked(index == 0)
            child.setExpanded(False)
    except Exception:
        ids = [layer.id() for layer in layers if project.mapLayer(layer.id())]
        parent.removeChildNode(group)
        project.removeMapLayers(ids)
        raise


class FieldLayersDialog(QDialog):
    def __init__(self, node, parent=None):
        super().__init__(parent)
        self.node = node
        source = node.layer()
        self.setWindowTitle("Create Layers from Fields")
        self.resize(510, 390)
        layout = QVBoxLayout(self)
        form = QFormLayout()
        form.addRow("Source layer", QLabel(source.name()))
        self.group_name = QLineEdit(f"{source.name()} - fields")
        form.addRow("Group name", self.group_name)
        layout.addLayout(form)
        self.fields = list(source.fields())
        self.table = QTableWidget(len(self.fields), 2)
        self.table.setHorizontalHeaderLabels(["Field", "Colour ramp"])
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.table.verticalHeader().hide()
        self.table.setAccessibleName("Fields and colour ramps")
        layout.addWidget(self.table)
        style = QgsStyle.defaultStyle()
        for row, field in enumerate(self.fields):
            item = QTableWidgetItem(field.name())
            item.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable | Qt.ItemIsUserCheckable)
            item.setCheckState(Qt.Unchecked)
            self.table.setItem(row, 0, item)
            button = QgsColorRampButton()
            button.setAccessibleName(f"Colour ramp for {field.name()}")
            ramp = style.colorRamp("Viridis" if field.isNumeric() else "Spectral")
            button.setColorRamp(ramp or QgsGradientColorRamp(QColor("#deebf7"), QColor("#08519c")))
            self.table.setCellWidget(row, 1, button)
        if not self.fields:
            layout.addWidget(QLabel("This layer has no fields."))
        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        self.create = buttons.button(QDialogButtonBox.Ok)
        self.create.setText("Create layers")
        buttons.accepted.connect(self.generate)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
        self.table.itemChanged.connect(self.update_button)
        self.group_name.textChanged.connect(self.update_button)
        self.update_button()

    def selected_rows(self):
        return [row for row in range(len(self.fields))
                if self.table.item(row, 0).checkState() == Qt.Checked]

    def update_button(self):
        self.create.setEnabled(bool(self.group_name.text().strip() and self.selected_rows()))

    def generate(self):
        choices = [(self.fields[row], self.table.cellWidget(row, 1).colorRamp())
                   for row in self.selected_rows()]
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            create_layers(self.node, self.group_name.text().strip(), choices)
        except Exception as error:
            message = str(error)
        else:
            self.accept()
            return
        finally:
            QApplication.restoreOverrideCursor()
        QMessageBox.warning(self, self.windowTitle(), message)
