"""Write metric area or length fields on the active layer."""

from qgis.PyQt.QtCore import QVariant
from qgis.PyQt.QtWidgets import QMessageBox
from qgis.core import (
    NULL, QgsDistanceArea, QgsField, QgsFields, QgsProject, QgsUnitTypes,
    QgsVectorLayer, QgsWkbTypes,
)


def update_fields(layer, names):
    project = QgsProject.instance()
    measure = QgsDistanceArea()
    measure.setSourceCrs(layer.crs(), project.transformContext())
    measure.setEllipsoid(project.ellipsoid())
    area = layer.geometryType() == QgsWkbTypes.PolygonGeometry
    divisor = 10000 if area else 1000
    started = not layer.isEditable()
    for name in names:
        index = layer.fields().indexFromName(name)
        if index >= 0 and (layer.fields()[index].type() != QVariant.Double or
                           layer.fields().fieldOrigin(index) not in (QgsFields.OriginProvider, QgsFields.OriginEdit)):
            raise ValueError(f"{name} must be an editable decimal field.")
    if started and not layer.startEditing():
        raise ValueError("This layer cannot be edited.")
    layer.beginEditCommand("Calculate area or length fields")
    try:
        indices = []
        for name in names:
            index = layer.fields().indexFromName(name)
            if index < 0:
                if not layer.addAttribute(QgsField(name, QVariant.Double, len=20, prec=2)):
                    raise ValueError(f"Could not add {name}.")
                index = layer.fields().indexFromName(name)
            indices.append(index)
        count = 0
        for feature in layer.getFeatures():
            geom = feature.geometry()
            if geom.isEmpty():
                values = (NULL, NULL)
            else:
                if area:
                    value = measure.convertAreaMeasurement(measure.measureArea(geom), QgsUnitTypes.AreaSquareMeters)
                else:
                    value = measure.convertLengthMeasurement(measure.measureLength(geom), QgsUnitTypes.DistanceMeters)
                values = (round(value, 2), round(value / divisor, 2))
            if not layer.changeAttributeValues(feature.id(), dict(zip(indices, values)), skipDefaultValues=True):
                raise ValueError(f"Could not update feature {feature.id()}.")
            count += 1
    except Exception:
        layer.destroyEditCommand()
        if started:
            layer.rollBack()
        raise
    layer.endEditCommand()
    if started and not layer.commitChanges():
        raise ValueError("Save failed. Review the open edits.\n" + "\n".join(layer.commitErrors()))
    return count


def run(iface):
    title = "Generate Field for Area or Length"
    layer = iface.activeLayer()
    fields = {
        QgsWkbTypes.LineGeometry: ("Length_m", "Length_km"),
        QgsWkbTypes.PolygonGeometry: ("Area_sqm", "Area_Ha"),
    }
    names = fields.get(layer.geometryType()) if isinstance(layer, QgsVectorLayer) else None
    if not names or not layer.crs().isValid():
        QMessageBox.information(iface.mainWindow(), title, "Select a line or polygon layer with a defined CRS.")
        return
    editing = layer.isEditable()
    save_note = "Values will stay in your open edit session." if editing else "Values will be saved to the layer."
    prompt = f"Calculate {names[0]} and {names[1]} for every feature in {layer.name()}?\n\n{save_note}"
    if QMessageBox.question(iface.mainWindow(), title, prompt, QMessageBox.Yes | QMessageBox.Cancel,
                            QMessageBox.Cancel) != QMessageBox.Yes:
        return
    count = update_fields(layer, names)
    status = "pending save" if editing else "saved"
    iface.messageBar().pushSuccess(title, f"{count:,} features updated ({status}).")
