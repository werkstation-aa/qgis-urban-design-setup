"""Copy layers of the open project into a group of another project, copying their
data files into the target project's folder (each dataset once, however many layers use it)."""

import os
import shutil

from qgis.PyQt.QtCore import Qt
from qgis.PyQt.QtWidgets import (
    QCheckBox, QComboBox, QDialog, QDialogButtonBox, QFileDialog, QFormLayout, QHBoxLayout,
    QLabel, QLineEdit, QListWidget, QListWidgetItem, QMessageBox, QPushButton, QVBoxLayout,
)
from qgis.core import (
    QgsLayerTreeGroup, QgsMapLayerStyle, QgsProject, QgsProviderRegistry, QgsRasterLayer, QgsVectorLayer,
)

from .project_folders import DATASETS

GROUP_FOLDER = {group: folder for folder, groups in reversed(DATASETS.items()) for group in groups}


def file_path(layer):
    """Local file or folder dataset behind an OGR / GDAL layer, else None (services, databases, memory)."""
    if layer.providerType() not in ("ogr", "gdal"):
        return None
    path = QgsProviderRegistry.instance().decodeUri(layer.providerType(), layer.source()).get("path")
    if not isinstance(path, str) or not os.path.isabs(path) or path.lower().startswith(("/vsi", "//vsi")):
        return None
    return os.path.normpath(path)


def inside(path, folder):
    try:
        return bool(folder) and os.path.commonpath(
            [os.path.normcase(path), os.path.normcase(os.path.normpath(folder))]) == os.path.normcase(
            os.path.normpath(folder))
    except ValueError:  # different drives
        return False


def r1_root(project):
    """R1 project root: saved by Project Setup, or the parent of a project kept in '01 QGIS Project'."""
    root = project.readEntry("UrbanDesignSetup", "r1Root", "")[0]
    if root and os.path.isdir(root):
        return root
    folder = os.path.dirname(os.path.abspath(project.fileName())) if project.fileName() else ""
    return os.path.dirname(folder) if os.path.basename(folder) == "01 QGIS Project" else ""


def mirror_path(path, src_home, dst_home, src_root="", dst_root="", group_path=""):
    """R1 target: the same place under 02 Datasets, else the R1 folder named in the source path or matching the
    layer group. Other targets: the same path relative to the project folder, or its root."""
    if dst_root:
        datasets = os.path.join(dst_root, "02 Datasets")
        src_datasets = os.path.join(src_root, "02 Datasets") if src_root else ""
        if inside(path, src_datasets):
            return os.path.join(datasets, os.path.relpath(path, src_datasets))
        folder = next((f for f in os.path.normpath(path).split(os.sep)[:-1] if f in DATASETS), None) or next(
            (GROUP_FOLDER[g.strip()] for g in reversed(group_path.split("/")) if g.strip() in GROUP_FOLDER), "")
        return os.path.join(datasets, folder, os.path.basename(path))
    rel = os.path.relpath(path, src_home) if inside(path, src_home) else os.path.basename(path)
    return os.path.join(dst_home, rel)


def dataset_files(path):
    """Every file of the dataset: .shp with .dbf/.shx/.prj, .tif with .aux.xml/.ovr, a GeoPackage with its WAL."""
    from osgeo import gdal
    ds = gdal.OpenEx(path)
    files = (ds.GetFileList() if ds else None) or [path]
    ds = None
    files += [path + "-wal"] if os.path.exists(path + "-wal") else []
    folder = os.path.dirname(path)
    # shortcut: files outside the dataset folder (VRT sources) are not copied; copy them by hand if used
    return [f for f in dict.fromkeys(os.path.normpath(f) for f in files)
            if os.path.isfile(f) and not os.path.relpath(f, folder).startswith("..")]


def copy_dataset(path, dest):
    """Never overwrites data already in the target; returns False when it was kept."""
    if os.path.exists(dest):
        return False
    if os.path.isdir(path):  # FileGDB and other folder datasets
        shutil.copytree(path, dest)
        return True
    for f in dataset_files(path):
        out = os.path.join(os.path.dirname(dest), os.path.relpath(f, os.path.dirname(path)))
        os.makedirs(os.path.dirname(out), exist_ok=True)
        shutil.copy2(f, out)
    return True


def group_paths(root, prefix=""):
    out = []
    for child in root.children():
        if isinstance(child, QgsLayerTreeGroup):
            name = prefix + child.name()
            out.append(name)
            out += group_paths(child, name + "/")
    return out


def find_or_make_group(root, path):
    node = root
    for name in [p.strip() for p in path.split("/") if p.strip()]:
        node = next((c for c in node.children() if isinstance(c, QgsLayerTreeGroup) and c.name() == name),
                    None) or node.addGroup(name)
    return node


def is_open_project(path):
    current = QgsProject.instance().fileName()
    return bool(current) and os.path.normcase(os.path.abspath(current)) == os.path.normcase(os.path.abspath(path))


def mirror(layers, source, target_file, group_path, with_style, log):
    """Push into target_file and save it, or pull into the open project when target_file is None
    (left unsaved). Returns the number of datasets copied."""
    if target_file and is_open_project(target_file):
        raise ValueError("The target is the open project. Use Pull, or choose another project.")
    for layer in layers:
        if isinstance(layer, QgsVectorLayer) and layer.isEditable() and layer.isModified():
            raise ValueError(f"Save or discard the edits of {layer.name()} first.")
        if layer.providerType() == "memory":
            raise ValueError(f"{layer.name()} is a temporary layer with no file. Save it to a file first.")
    if target_file:
        target = QgsProject()
        if not target.read(target_file):
            raise ValueError(f"Could not read {target_file}: {target.error()}")
    else:
        target = QgsProject.instance()
        if not target.fileName():
            raise ValueError("Save the open project first, so the copied data has a project folder.")
    dst_home = os.path.dirname(os.path.abspath(target.fileName()))
    src_home, src_root, dst_root = source.homePath(), r1_root(source), r1_root(target)
    group = find_or_make_group(target.layerTreeRoot(), group_path)
    registry = QgsProviderRegistry.instance()
    copied = {}  # one copy per dataset, shared by all its layers
    for layer in layers:
        path, uri = file_path(layer), layer.source()
        if path:
            key = os.path.normcase(path)
            if key not in copied:
                dest = mirror_path(path, src_home, dst_home, src_root, dst_root, group_path)
                os.makedirs(os.path.dirname(dest), exist_ok=True)
                log(("Copied " if copy_dataset(path, dest) else "Kept existing ") + dest)
                copied[key] = dest
            parts = registry.decodeUri(layer.providerType(), uri)
            parts["path"] = copied[key]
            uri = registry.encodeUri(layer.providerType(), parts)
        else:
            log(f"Linked {layer.name()} to its original source (no local file to copy)")
        cls = QgsVectorLayer if isinstance(layer, QgsVectorLayer) else QgsRasterLayer
        new = cls(uri, layer.name(), layer.providerType())
        if not new.isValid():
            raise ValueError(f"Could not open the copied data of {layer.name()}.")
        new.setCrs(layer.crs())
        if with_style:
            style = QgsMapLayerStyle()
            style.readFromLayer(layer)
            style.writeToLayer(new)
        target.addMapLayer(new, False)
        group.addLayer(new)
    if target_file:
        shutil.copy2(target_file, target_file + ".bak")
        if not target.write():
            raise ValueError(f"Could not save {target_file}: {target.error()}")
    return len(copied)


class MirrorData(QDialog):
    def __init__(self, iface, parent):
        super().__init__(parent)
        self.setWindowTitle("Mirror Data")
        self.resize(640, 480)
        self.iface = iface
        self.source = None  # pull: the other project, kept alive while its layers are listed
        layout = QVBoxLayout(self)
        form = QFormLayout()
        layout.addLayout(form)
        self.direction = QComboBox()
        self.direction.addItems(["Push: copy layers of this project into another project",
                                 "Pull: copy layers of another project into this one"])
        self.direction.setToolTip("Use Pull when the target project is the one open in this QGIS window.")
        form.addRow("Direction", self.direction)
        self.target = QLineEdit()
        self.target.setReadOnly(True)
        browse = QPushButton("Browse…")
        row = QHBoxLayout()
        row.addWidget(self.target)
        row.addWidget(browse)
        self.project_label = QLabel()
        form.addRow(self.project_label, row)
        self.layers = QListWidget()
        form.addRow("Layers to copy", self.layers)
        self.group = QComboBox()
        self.group.setEditable(True)
        self.group.setToolTip("Pick a group or type a new one; use / for subgroups, e.g. Base/Roads.")
        form.addRow("Layer group", self.group)
        self.style = QCheckBox("Bring the symbology (style, labels) of each layer")
        self.style.setChecked(True)
        form.addRow("", self.style)
        self.status = QLabel()
        self.status.setWordWrap(True)
        layout.addWidget(self.status)
        self.log = QLabel()
        self.log.setWordWrap(True)
        self.log.setTextInteractionFlags(Qt.TextSelectableByMouse)
        layout.addWidget(self.log)
        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        self.apply = buttons.button(QDialogButtonBox.Ok)
        self.apply.setText("Mirror")
        layout.addWidget(buttons)
        self.direction.currentIndexChanged.connect(self.set_direction)
        browse.clicked.connect(self.choose)
        self.layers.itemChanged.connect(self.preview)
        self.group.editTextChanged.connect(self.preview)
        buttons.accepted.connect(self.submit)
        buttons.rejected.connect(self.reject)
        self.set_direction()

    def pull(self):
        return self.direction.currentIndex() == 1

    def fill_layers(self, project, ticked):
        self.layers.clear()
        self.rows = [n.layer() for n in project.layerTreeRoot().findLayers()
                     if isinstance(n.layer(), (QgsVectorLayer, QgsRasterLayer))]
        for layer in self.rows:
            path = file_path(layer)
            item = QListWidgetItem(f"{layer.name()}  ({os.path.basename(path)})" if path else layer.name())
            item.setCheckState(Qt.Checked if layer.id() in ticked else Qt.Unchecked)
            self.layers.addItem(item)

    def set_direction(self):
        self.rows = []  # before the source project goes: its layers die with it
        self.layers.clear()
        self.source = None
        self.dst_root = ""
        self.target.clear()
        self.group.clear()
        self.project_label.setText("Source project" if self.pull() else "Target project")
        if self.pull():
            self.group.addItems(group_paths(QgsProject.instance().layerTreeRoot()))
        else:
            self.fill_layers(QgsProject.instance(), {l.id() for l in self.iface.layerTreeView().selectedLayers()})
        self.preview()

    def selected(self):
        return [l for i, l in enumerate(self.rows) if self.layers.item(i).checkState() == Qt.Checked]

    def choose(self):
        path, _ = QFileDialog.getOpenFileName(self, self.project_label.text(), "", "QGIS projects (*.qgz *.qgs)")
        if not path:
            return
        if is_open_project(path):
            QMessageBox.warning(self, "Mirror Data", "That is the project open in this window. Choose another one.")
            return
        project = QgsProject()
        if not project.read(path):
            QMessageBox.warning(self, "Mirror Data", f"Could not read {path}: {project.error()}")
            return
        self.target.setText(path)
        if self.pull():
            self.fill_layers(project, set())
            self.source = project
        else:
            self.dst_root = r1_root(project)
            self.group.clear()
            self.group.addItems(group_paths(project.layerTreeRoot()))
        self.preview()

    def preview(self):
        layers = self.selected()
        datasets = {os.path.normcase(p) for p in map(file_path, layers) if p}
        target = self.target.text()
        home = os.path.dirname(QgsProject.instance().fileName()) if self.pull() else os.path.dirname(target)
        if not target:
            text = f"Choose the {self.project_label.text().lower()}."
        elif self.pull() and not home:
            text = "Save the open project first, so the copied data has a project folder."
        else:
            root = r1_root(QgsProject.instance()) if self.pull() else self.dst_root
            where = (f"the matching R1 folder under {os.path.join(root, '02 Datasets')}" if root else
                     f"{home}, keeping its folder path relative to the project folder")
            text = (f"{len(layers)} layer{'s' * (len(layers) != 1)}, {len(datasets)} "
                    f"dataset{'s' * (len(datasets) != 1)} to copy into {where}.")
        self.status.setText(text)
        self.apply.setEnabled(bool(layers and target and self.group.currentText().strip()))

    def submit(self):
        lines = []
        try:
            n = mirror(self.selected(), self.source if self.pull() else QgsProject.instance(), None if self.pull() else self.target.text(),
                       self.group.currentText(), self.style.isChecked(), lines.append)
        except Exception as error:
            self.log.setText("\n".join(lines))
            QMessageBox.warning(self, "Mirror Data", str(error))
            return
        QMessageBox.information(self, "Mirror Data", f"{len(self.selected())} layer{'s' * (len(self.selected()) != 1)} added to "
                                f"{self.group.currentText()}, {n} dataset{'s' * (n != 1)} mirrored."
                                + (" Save the project to keep them." if self.pull() else "")
                                + "\n\n" + "\n".join(lines))
        self.accept()
