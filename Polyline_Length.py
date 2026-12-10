
from qgis.core import (
    QgsField,
    QgsExpression,
    QgsExpressionContext,
    QgsExpressionContextUtils,
    QgsWkbTypes,
    QgsProject,
    QgsUnitTypes,
    QgsVectorLayer,
    NULL
)
from qgis.PyQt.QtCore import QVariant

layer = iface.activeLayer()

# Validate active layer
if not isinstance(layer, QgsVectorLayer):
    raise Exception("Please select a vector layer.")

if layer.geometryType() != QgsWkbTypes.LineGeometry:
    raise Exception("Please select a polyline layer.")

# Field configuration
fields = [
    ("Length_m", "$length"),
    ("Length_km", "$length / 1000")
]

# Temporarily set project distance units to metres
project = QgsProject.instance()
previous_unit = project.distanceUnits()
project.setDistanceUnits(QgsUnitTypes.DistanceMeters)

# Track existing editing session
was_editing = layer.isEditable()

try:
    if not was_editing:
        if not layer.startEditing():
            raise Exception("Unable to start editing layer.")

    layer.beginEditCommand("Create or Update Length Fields")

    try:
        # Create missing fields
        for field_name, formula in fields:

            field_index = layer.fields().lookupField(field_name)

            if field_index == -1:

                success = layer.addAttribute(
                    QgsField(
                        field_name,
                        QVariant.Double,
                        len=10,
                        prec=2
                    )
                )

                if not success:
                    raise Exception(
                        f"Unable to create {field_name}"
                    )

                layer.updateFields()
                print(f"CREATED: {field_name}")

            else:
                print(f"EXISTING: {field_name}")

        # Prepare expression context
        context = QgsExpressionContext()
        context.appendScopes(
            QgsExpressionContextUtils.globalProjectLayerScopes(layer)
        )

        # Calculate or update length values
        for field_name, formula in fields:

            field_index = layer.fields().lookupField(field_name)

            expression = QgsExpression(formula)

            if not expression.prepare(context):
                raise Exception(expression.evalErrorString())

            count = 0

            for feature in layer.getFeatures():

                context.setFeature(feature)
                value = expression.evaluate(context)

                if expression.hasEvalError():
                    raise Exception(expression.evalErrorString())

                if value is None or value == NULL:
                    value = NULL
                else:
                    value = round(float(value), 2)

                success = layer.changeAttributeValue(
                    feature.id(),
                    field_index,
                    value
                )

                if not success:
                    raise Exception(
                        f"Failed to update feature {feature.id()}"
                    )

                count += 1

            print(f"UPDATED: {field_name} | {count} features")

        layer.endEditCommand()

    except Exception:
        layer.destroyEditCommand()

        if not was_editing:
            layer.rollBack()

        raise

    # Save only if script started the editing session
    if not was_editing:
        if layer.commitChanges():
            print("SUCCESS: All length fields saved.")
        else:
            print("ERROR:", layer.commitErrors())
    else:
        print("SUCCESS: Fields updated. Save existing edits manually.")

    layer.triggerRepaint()
    iface.mapCanvas().refresh()

finally:
    # Restore original project measurement units
    project.setDistanceUnits(previous_unit)
