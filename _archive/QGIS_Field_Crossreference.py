"""Run in QGIS Python Console. Cross-reference categorical fields using a user-approved mapping."""
from qgis.core import QgsProject, QgsVectorLayer, QgsField, QgsVariantUtils
from qgis.PyQt.QtCore import Qt
from qgis.PyQt.QtWidgets import (QDialog, QVBoxLayout, QFormLayout, QComboBox,
    QLineEdit, QTableWidget, QTableWidgetItem, QDialogButtonBox, QLabel,
    QMessageBox, QCheckBox, QHeaderView)
from qgis.utils import iface
from collections import Counter


def isnull(v):
    return QgsVariantUtils.isNull(v)


def key(v):
    return str(v).strip().casefold() if not isnull(v) else None


def crossreference():
    layers = [l for l in QgsProject.instance().mapLayers().values()
              if isinstance(l, QgsVectorLayer) and l.isValid()]
    if len(layers) < 2:
        raise RuntimeError('Load both source and target vector layers first.')
    d = QDialog(iface.mainWindow())
    d.setWindowTitle('Field cross-reference — setup')
    layout = QVBoxLayout(d)
    form = QFormLayout(); layout.addLayout(form)
    src, tgt, sf, tf = [QComboBox() for _ in range(4)]
    out = QLineEdit('NAMSZN')
    selected = QCheckBox('Update selected target features only')
    overwrite = QCheckBox('Allow updating an existing output field')
    for l in layers:
        for c in (src, tgt): c.addItem(l.name(), l.id())
    def refresh(c, f, preferred):
        l = QgsProject.instance().mapLayer(c.currentData())
        f.clear(); f.addItems(l.fields().names())
        i = f.findText(preferred)
        if i >= 0: f.setCurrentIndex(i)
    src.currentIndexChanged.connect(lambda _: refresh(src, sf, 'NAMSZN'))
    tgt.currentIndexChanged.connect(lambda _: refresh(tgt, tf, 'Layer'))
    for i,l in enumerate(layers):
        if 'NAMSZN' in l.fields().names(): src.setCurrentIndex(i); break
    for i,l in enumerate(layers):
        if 'Layer' in l.fields().names(): tgt.setCurrentIndex(i); break
    refresh(src,sf,'NAMSZN'); refresh(tgt,tf,'Layer')
    sf.currentTextChanged.connect(out.setText)
    out.setText(sf.currentText())
    for label,w in [('Source layer',src),('Source field to append',sf),('Target layer',tgt),('Target category field',tf),('Output field name',out)]: form.addRow(label,w)
    layout.addWidget(selected); layout.addWidget(overwrite)
    buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
    buttons.accepted.connect(d.accept); buttons.rejected.connect(d.reject); layout.addWidget(buttons)
    if not d.exec(): return
    source = QgsProject.instance().mapLayer(src.currentData()); target = QgsProject.instance().mapLayer(tgt.currentData())
    sfield,tfield,name = sf.currentText(),tf.currentText(),out.text().strip()
    if source.id()==target.id() or not name or name==tfield:
        raise RuntimeError('Use different layers and a non-empty output name different from the target category field.')
    old = target.fields().indexFromName(name)
    if old>=0 and not overwrite.isChecked(): raise RuntimeError('Output field exists. Enable updating it or choose another name.')
    sourcefield = source.fields().field(sfield)
    if old>=0 and target.fields().at(old).type()!=sourcefield.type(): raise RuntimeError('Existing output field type differs from source field type.')
    values = sorted([v for v in source.uniqueValues(source.fields().indexFromName(sfield)) if not isnull(v)],key=lambda v:str(v).casefold())
    features = list(target.getSelectedFeatures() if selected.isChecked() else target.getFeatures())
    if not features: raise RuntimeError('No target features to update.')
    counts = Counter(key(f[tfield]) for f in features)
    labels = {key(f[tfield]): str(f[tfield]) for f in features}
    m = QDialog(iface.mainWindow()); m.setWindowTitle('Cross-reference categories'); m.resize(850,560)
    ml=QVBoxLayout(m); ml.addWidget(QLabel('Choose a source value for each target category. Unmapped features are left unchanged (NULL for a new field).'))
    table=QTableWidget(len(counts),3); table.setHorizontalHeaderLabels([tfield,'Feature count',sfield+' — source value'])
    table.horizontalHeader().setSectionResizeMode(0,QHeaderView.Stretch); table.horizontalHeader().setSectionResizeMode(2,QHeaderView.Stretch)
    controls={}
    for r,k in enumerate(sorted(counts,key=lambda x: x or '')):
        for j,txt in enumerate([labels[k] if k is not None else '(NULL)',str(counts[k])]):
            item=QTableWidgetItem(txt); item.setFlags(item.flags() & ~Qt.ItemIsEditable); table.setItem(r,j,item)
        c=QComboBox(); c.addItem('— Unmapped —',-1)
        for i,v in enumerate(values): c.addItem(str(v),i)
        matches=[i for i,v in enumerate(values) if key(v)==k]
        if len(matches)==1: c.setCurrentIndex(matches[0]+1)
        table.setCellWidget(r,2,c); controls[k]=c
    ml.addWidget(table)
    b=QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel); b.accepted.connect(m.accept); b.rejected.connect(m.reject); ml.addWidget(b)
    if not m.exec(): return
    mapping={k:values[c.currentData()] for k,c in controls.items() if c.currentData()!=-1}
    matched=sum(counts[k] for k in mapping)
    if not matched: QMessageBox.information(m,'Cross-reference','No categories mapped. Nothing changed.'); return
    if QMessageBox.question(iface.mainWindow(),'Apply mapping',f'Update {matched} of {len(features)} features? Unmapped features remain unchanged.',QMessageBox.Yes|QMessageBox.No)!=QMessageBox.Yes: return
    started=not target.isEditable()
    if started and not target.startEditing(): raise RuntimeError('Target layer cannot be edited.')
    target.beginEditCommand('Cross-reference field')
    try:
        if old<0:
            newfield=QgsField(sourcefield); newfield.setName(name)
            if not target.addAttribute(newfield): raise RuntimeError('Unable to add output field.')
            target.updateFields()
        idx=target.fields().indexFromName(name)
        if idx<0: raise RuntimeError('Output field not found after creation.')
        for f in features:
            k=key(f[tfield])
            if k in mapping and not target.changeAttributeValue(f.id(),idx,mapping[k]): raise RuntimeError(f'Failed updating feature {f.id()}')
        target.endEditCommand()
    except Exception:
        target.destroyEditCommand()
        if started: target.rollBack()
        raise
    target.triggerRepaint()
    QMessageBox.information(iface.mainWindow(),'Cross-reference complete',f'Updated {matched} features; {len(features)-matched} unmapped. Changes are in the edit buffer. Review and save edits manually, or undo.')

crossreference()
