"""List every dataset the project uses in an Excel sheet: type, location, data source and category."""

import datetime
import json
import os
import re
import xml.etree.ElementTree as ET
from collections import Counter
from urllib.parse import urlsplit

from qgis.PyQt.QtCore import QUrl, QUrlQuery
from qgis.PyQt.QtGui import QDesktopServices
from qgis.PyQt.QtNetwork import QNetworkRequest
from qgis.PyQt.QtWidgets import (
    QApplication, QDialog, QDialogButtonBox, QFileDialog, QHBoxLayout, QLabel, QLineEdit, QMessageBox,
    QPushButton, QVBoxLayout,
)
from qgis.core import (
    QgsBlockingNetworkRequest, QgsFeatureRequest, QgsNetworkAccessManager, QgsProject, QgsProviderRegistry,
    QgsVectorLayer,
)

from .data_manager import display_location
from .mirror_data import file_path

SERVICES = {"arcgisfeatureserver": "ArcGIS Feature Service", "arcgismapserver": "ArcGIS Map Service",
            "wfs": "WFS", "wms": "WMS / WMTS"}
SOURCE_FIELD = re.compile(r"sumber|source|src|instansi|provider|penyedia|publisher|pemilik|owner", re.I)
OFFICIAL = re.compile(r"\.go\.id\b|kementerian|badan|bappeda|bappenas|bpbd|dinas|pemerintah|pemkab|pemkot|pemprov|\bbig\b|\bbps\b|"
                      r"\batr\b|\bbpn\b|\bpupr\b|\bklhk\b|\bbnpb\b|ministry|agency|government|openstreetmap|\bosm\b|"
                      r"esri|google|copernicus|usgs|\bnasa\b|bing|mapbox|carto", re.I)
STUDY = re.compile(r"analys|analis|survey|survei|design|desain|hasil|kajian|study|studi|konsultan|consultant", re.I)
STUDY_FOLDERS = ("09 Analysis", "10 Design", "11 Survey", "05 Exports")
HEADERS = ["Dataset", "File type", "Location", "Data source", "Source found in", "Category", "Category basis",
           "Used by layers", "Note"]
FILL = "Fill data source"


def fetch(url, params, authcfg=""):
    """Bytes of a GET, or raise ValueError with the server's error."""
    qurl = QUrl(url)
    query = QUrlQuery(qurl)
    for key, value in params.items():
        query.addQueryItem(key, value)
    qurl.setQuery(query)
    request = QgsBlockingNetworkRequest()
    if authcfg:
        request.setAuthCfg(authcfg)
    if request.get(QNetworkRequest(qurl)) != QgsBlockingNetworkRequest.NoError:
        raise ValueError(request.errorMessage())
    return bytes(request.reply().content())


def arcgis_source(url, authcfg):
    """Copyright text of the layer, else of its service, else the service document's company or author."""
    info = json.loads(fetch(url, {"f": "json"}, authcfg) or b"{}")
    if "error" in info:
        raise ValueError(info["error"].get("message", "service error"))
    name = info.get("name") or info.get("mapName") or ""
    text = (info.get("copyrightText") or "").strip()
    root = re.sub(r"/\d+/?$", "", url)
    if not text and root != url:
        service = json.loads(fetch(root, {"f": "json"}, authcfg) or b"{}")
        doc = service.get("documentInfo") or {}
        text = (service.get("copyrightText") or doc.get("Company") or doc.get("Author") or "").strip()
    return name, text


def ogc_source(url, service, authcfg):
    """ContactOrganization (WMS) or ProviderName (WFS / OWS) from GetCapabilities."""
    root = ET.fromstring(fetch(url, {"SERVICE": service, "REQUEST": "GetCapabilities"}, authcfg))
    for element in root.iter():
        if element.tag.rsplit("}", 1)[-1] in ("ContactOrganization", "ProviderName") and (element.text or "").strip():
            return element.text.strip()
    return ""


def sidecar_source(path):
    """Publisher in an ESRI / ISO / FGDC metadata file next to the dataset."""
    for xml in (path + ".xml", os.path.splitext(path)[0] + ".xml"):
        if os.path.isfile(xml):
            try:
                tree = ET.parse(xml)
            except ET.ParseError:
                continue
            for element in tree.iter():
                tag = element.tag.rsplit("}", 1)[-1]
                if tag in ("rpOrgName", "organisationName", "origin", "publish", "idCredit"):
                    text = "".join(element.itertext()).strip()
                    if text:
                        return text, os.path.basename(xml)
    return "", ""


def attribute_source(layer):
    """Most common value of a source-like field; returns (value, 'field NAME', note)."""
    for field in layer.fields():
        if not SOURCE_FIELD.search(field.name()):
            continue
        request = QgsFeatureRequest().setFlags(QgsFeatureRequest.NoGeometry).setSubsetOfAttributes(
            [field.name()], layer.fields()).setLimit(5000)
        values = Counter(str(f[field.name()]).strip() for f in layer.getFeatures(request)
                         if f[field.name()] not in (None, "") and str(f[field.name()]).strip().upper() != "NULL")
        if values:
            value, _ = values.most_common(1)[0]
            others = len(values) - 1
            note = f"{others} other value{'s' * (others != 1)} in {field.name()}" if others else ""
            return value, f"field {field.name()}", note
    return "", "", ""


def local_source(layer, path):
    meta = layer.metadata()
    orgs = [c.organization for c in meta.contacts() if c.organization]
    if orgs or meta.rights():
        return (orgs or meta.rights())[0], "QGIS layer metadata", ""
    text, where = sidecar_source(path)
    if text:
        return text, where, ""
    if isinstance(layer, QgsVectorLayer):
        return attribute_source(layer)
    return "", "", ""


def categorize(kind, location, source):
    # the folder wins: a result built on official data is still a result
    folder = next((f for f in STUDY_FOLDERS if f"{os.sep}{f}{os.sep}" in os.path.normpath(location)), None)
    if folder:
        return "Study / analysis result", f"R1 folder {folder}"
    if OFFICIAL.search(source):
        return "Official / open data", f"data source names a public provider ({OFFICIAL.search(source).group(0)})"
    if kind == "temporary":
        return "Study / analysis result", "temporary layer"
    if STUDY.search(source):
        return "Study / analysis result", f"data source reads as a study ({STUDY.search(source).group(0)})"
    if kind == "service" and OFFICIAL.search(urlsplit(location).netloc):
        return "Official / open data", f"service host {urlsplit(location).netloc}"
    return "Review", "no rule matched"


def audit(project, log=print):
    """One row per dataset, in layer-tree order."""
    registry = QgsProviderRegistry.instance()
    rows, servers = {}, {}
    for node in project.layerTreeRoot().findLayers():
        layer = node.layer()
        if layer is None:
            continue
        provider = layer.providerType()
        parts = registry.decodeUri(provider, layer.source())
        path = file_path(layer)
        if path:
            key = ("file", os.path.normcase(path))
        elif provider in SERVICES and isinstance(parts.get("url"), str):
            key = ("service", parts["url"], parts.get("layer") or parts.get("layers") or parts.get("typename") or "")
        else:
            key = ("other", layer.publicSource())
        if key in rows:
            rows[key]["Used by layers"].append(layer.name())
            continue
        row = dict.fromkeys(HEADERS, "")
        row["Used by layers"] = [layer.name()]
        row["Dataset"] = layer.name()
        kind = key[0]
        if path:
            row["Dataset"] = os.path.basename(path)
            if parts.get("layerName"):
                row["Dataset"] += " | " + parts["layerName"]
            row["File type"] = (os.path.splitext(path)[1].lstrip(".").upper() or "Folder") + (
                " vector" if isinstance(layer, QgsVectorLayer) else " raster")
            row["Location"] = path
            row["Data source"], row["Source found in"], row["Note"] = local_source(layer, path)
        elif kind == "service":
            url = parts["url"]
            row["Location"] = display_location("service", url)
            xyz = provider == "wms" and parts.get("type") == "xyz"
            row["File type"] = "XYZ tiles" if xyz else SERVICES[provider]
            service = "WFS" if provider == "wfs" else "WMS"
            where = ("tile URL host" if xyz else "ArcGIS REST service info" if provider.startswith("arcgis")
                     else f"{service} GetCapabilities")
            if url not in servers:  # each server is asked once, failures included
                try:
                    if xyz:
                        servers[url] = ("", urlsplit(url).netloc, "")
                    elif provider.startswith("arcgis"):
                        servers[url] = (*arcgis_source(url, parts.get("authcfg", "")), "")
                    else:
                        servers[url] = ("", ogc_source(url, service, parts.get("authcfg", "")), "")
                except Exception as error:  # offline or refused: the audit still lists the service
                    servers[url] = ("", "", f"Server did not answer: {error}")
                    log(f"{row['Location']}: {error}")
            name, text, row["Note"] = servers[url]
            row["Dataset"] = name or layer.name()
            row["Data source"], row["Source found in"] = text, where if text else ""
        else:
            kind = "temporary" if provider == "memory" else "other"
            row["File type"] = "Temporary layer" if kind == "temporary" else provider
            row["Location"] = "" if kind == "temporary" else layer.publicSource()
        if not row["Data source"]:
            row["Note"] = "; ".join(n for n in (FILL, row["Note"]) if n)
        row["Category"], row["Category basis"] = categorize(kind, row["Location"], row["Data source"])
        rows[key] = row
    return list(rows.values())


def write_xlsx(rows, path):
    import xlsxwriter
    wb = xlsxwriter.Workbook(path, {"strings_to_urls": False})
    ws = wb.add_worksheet("Inventory")
    head = wb.add_format({"bold": True, "bg_color": "#DCEAA7", "border": 1, "text_wrap": True, "valign": "top"})
    cell = wb.add_format({"valign": "top", "text_wrap": True})
    todo = wb.add_format({"valign": "top", "text_wrap": True, "bg_color": "#FFF2B3"})
    widths = [32, 16, 48, 34, 22, 22, 34, 32, 30]
    for col, (title, width) in enumerate(zip(HEADERS, widths)):
        ws.write(0, col, title, head)
        ws.set_column(col, col, width)
    for r, row in enumerate(rows, 1):
        for col, title in enumerate(HEADERS):
            value = row[title]
            value = ", ".join(value) if isinstance(value, list) else value
            flagged = (title == "Data source" and not value) or (title == "Category" and value == "Review")
            ws.write_string(r, col, value, todo if flagged else cell)
    ws.freeze_panes(1, 1)
    ws.autofilter(0, 0, max(len(rows), 1), len(HEADERS) - 1)
    wb.close()


def default_path(project):
    root = project.readEntry("UrbanDesignSetup", "r1Root", "")[0]
    folder = os.path.join(root, "05 Exports") if root and os.path.isdir(os.path.join(root, "05 Exports")) \
        else project.homePath()
    name = f"Data Inventory Audit {datetime.date.today():%Y-%m-%d}.xlsx"
    return os.path.join(folder, name) if folder else ""


class DataAudit(QDialog):
    def __init__(self, parent):
        super().__init__(parent)
        self.setWindowTitle("Data Inventory Audit")
        self.resize(620, 200)
        layout = QVBoxLayout(self)
        layout.addWidget(QLabel("List every dataset this project uses, with its type, location, data source and "
                                "category, in an Excel sheet. Online services are asked for their publisher."))
        row = QHBoxLayout()
        row.addWidget(QLabel("Excel file"))
        self.path = QLineEdit(default_path(QgsProject.instance()))
        self.path.setAccessibleName("Excel file")
        row.addWidget(self.path, 1)
        browse = QPushButton("Browse…")
        row.addWidget(browse)
        layout.addLayout(row)
        self.status = QLabel()
        self.status.setWordWrap(True)
        layout.addWidget(self.status)
        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.button(QDialogButtonBox.Ok).setText("Run audit")
        layout.addWidget(buttons)
        browse.clicked.connect(self.choose)
        buttons.accepted.connect(self.submit)
        buttons.rejected.connect(self.reject)

    def choose(self):
        path, _ = QFileDialog.getSaveFileName(self, "Excel file", self.path.text(), "Excel workbook (*.xlsx)")
        if path:
            self.path.setText(path if path.lower().endswith(".xlsx") else path + ".xlsx")

    def submit(self):
        path = self.path.text().strip()
        if not path or not os.path.isdir(os.path.dirname(path)):
            QMessageBox.warning(self, "Data Inventory Audit", "Choose an Excel file in an existing folder.")
            return
        self.status.setText("Reading the layers and asking online services for their publisher…")
        QApplication.processEvents()
        timeout = QgsNetworkAccessManager.timeout()
        QgsNetworkAccessManager.setTimeout(15000)  # a dead server should not stall the audit for a minute
        try:
            rows = audit(QgsProject.instance(), log=lambda line: None)
            write_xlsx(rows, path)
        except Exception as error:
            locked = isinstance(error, PermissionError) or "Permission" in str(error)
            QMessageBox.warning(self, "Data Inventory Audit", f"Close {os.path.basename(path)} in Excel and run again."
                                if locked else str(error))
            return
        finally:
            QgsNetworkAccessManager.setTimeout(timeout)
            self.status.clear()
        missing = sum(1 for r in rows if not r["Data source"])
        review = sum(1 for r in rows if r["Category"] == "Review")
        QMessageBox.information(self, "Data Inventory Audit",
                                f"{len(rows)} datasets listed. {missing} need a data source and {review} need a "
                                "category; they are highlighted yellow.")
        QDesktopServices.openUrl(QUrl.fromLocalFile(path))
        self.accept()
