"""Add datasets found in a folder, and not yet in the project, to their R1 layer groups."""

from qgis.PyQt.QtCore import Qt
from qgis.PyQt.QtWidgets import (
    QApplication, QComboBox, QDialog, QDialogButtonBox, QFileDialog, QHBoxLayout, QLabel, QLineEdit,
    QMessageBox, QPushButton, QTableWidget, QTableWidgetItem, QVBoxLayout,
)
from qgis.core import QgsProject

from . import project_folders as folders


class DirectorySync(QDialog):
    def __init__(self, parent):
        super().__init__(parent)
        self.setWindowTitle("Directory Sync")
        self.resize(760, 480)
        project = QgsProject.instance()
        layout = QVBoxLayout(self)
        row = QHBoxLayout()
        row.addWidget(QLabel("Directory"))
        self.folder = QLineEdit(project.readEntry("UrbanDesignSetup", "r1Root", "")[0] or project.homePath())
        self.folder.setAccessibleName("Directory to scan")
        row.addWidget(self.folder, 1)
        browse = QPushButton("Browse…")
        row.addWidget(browse)
        scan = QPushButton("Scan")
        row.addWidget(scan)
        layout.addLayout(row)
        self.table = QTableWidget(0, 3)
        self.table.setHorizontalHeaderLabels(["Add", "Layer group", "Source"])
        self.table.horizontalHeader().setStretchLastSection(True)
        layout.addWidget(self.table)
        self.status = QLabel("Scan to list the datasets that are not in the project yet.")
        self.status.setWordWrap(True)
        layout.addWidget(self.status)
        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        self.apply = buttons.button(QDialogButtonBox.Ok)
        self.apply.setText("Add layers")
        self.apply.setEnabled(False)
        layout.addWidget(buttons)
        browse.clicked.connect(self.choose)
        scan.clicked.connect(self.scan)
        self.folder.textChanged.connect(lambda: (self.table.setRowCount(0), self.apply.setEnabled(False)))
        buttons.accepted.connect(self.submit)
        buttons.rejected.connect(self.reject)

    def choose(self):
        path = QFileDialog.getExistingDirectory(self, "Directory to scan", self.folder.text())
        if path:
            self.folder.setText(path)

    def scan(self):
        self.table.setRowCount(0)
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            found = list(dict.fromkeys(folders.scan(self.folder.text().strip())))
            rows = folders.not_loaded(QgsProject.instance(), found)
        except Exception as error:
            self.status.setText(str(error))
            return
        finally:
            QApplication.restoreOverrideCursor()
        for name, uri, provider, group in rows:
            i = self.table.rowCount()
            self.table.insertRow(i)
            item = QTableWidgetItem(name)
            item.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable | Qt.ItemIsUserCheckable)
            item.setData(Qt.UserRole, (name, uri, provider))
            item.setCheckState(Qt.Checked if group else Qt.Unchecked)
            self.table.setItem(i, 0, item)
            combo = QComboBox()
            combo.addItem("Choose group")
            combo.setAccessibleName("Layer group for " + name)
            combo.addItems([g for g in folders.GROUPS if g != folders.DIVIDER])
            if group:
                combo.setCurrentText(group)
            self.table.setCellWidget(i, 1, combo)
            source = QTableWidgetItem(uri)
            source.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
            source.setToolTip(uri)
            self.table.setItem(i, 2, source)
        self.table.resizeColumnToContents(0)
        self.table.setColumnWidth(1, 190)
        self.status.setText(f"{len(found)} datasets found, {len(rows)} not in the project yet. "
                            "Ticked rows have a group from their R1 folder; pick a group for the others.")
        self.apply.setEnabled(bool(rows))

    def choices(self):
        rows = []
        for i in range(self.table.rowCount()):
            item = self.table.item(i, 0)
            if item.checkState() == Qt.Checked:
                group = self.table.cellWidget(i, 1)
                if not group.currentIndex():
                    raise ValueError("Choose a group for " + item.text())
                rows.append((*item.data(Qt.UserRole), group.currentText()))
        return rows

    def submit(self):
        try:
            rows = self.choices()
            if not rows:
                raise ValueError("Tick at least one dataset.")
            report = folders.sync(QgsProject.instance(), rows)
        except Exception as error:
            QMessageBox.warning(self, "Directory Sync", str(error))
            return
        QMessageBox.information(self, "Directory Sync", f"{report['added']} layers added to their groups.")
        self.accept()
