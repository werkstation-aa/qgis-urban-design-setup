"""Join mapped categories into the target layer or a new temporary layer."""
from collections import defaultdict, Counter
from qgis.core import (QgsProject, QgsVectorLayer, QgsField, QgsFields, QgsFeature,
                       QgsMemoryProviderUtils, QgsVectorDataProvider, NULL)
from qgis.PyQt.QtCore import Qt
from qgis.PyQt.QtWidgets import (QDialog, QVBoxLayout, QHBoxLayout, QFormLayout,
    QComboBox, QLineEdit, QTableWidget, QTableWidgetItem, QDialogButtonBox,
    QLabel, QMessageBox, QCheckBox, QHeaderView, QListWidget, QListWidgetItem,
    QPushButton)
from qgis.utils import iface


def null(v):
    return v is None or v == NULL


def token(v):
    return None if null(v) else (type(v).__name__, str(v))


def norm(v):
    return '' if null(v) else str(v).strip().casefold()


def label(v):
    return '(NULL)' if null(v) else str(v)


def dialog(title, width=800, height=550):
    d = QDialog(iface.mainWindow()); d.setWindowTitle(title); d.resize(width,height)
    return d, QVBoxLayout(d)


def buttons(d, layout, title='Next'):
    b = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
    b.button(QDialogButtonBox.Ok).setText(title)
    b.accepted.connect(d.accept); b.rejected.connect(d.reject); layout.addWidget(b)


def append_attributes(target, fields, targets, key_field, mapping, records):
    started = not target.isEditable()
    if started and not target.startEditing():
        raise RuntimeError("Could not edit the target. Choose a temporary output layer.")
    target.beginEditCommand("Append cross-reference attributes")
    try:
        indices = []
        for field in fields:
            if not target.addAttribute(field):
                raise RuntimeError(f"Could not add field {field.name()}.")
            index = target.fields().indexFromName(field.name())
            if index < 0:
                raise RuntimeError(f"Target did not accept the field name {field.name()}.")
            indices.append(index)
        for feature in targets:
            key = token(feature[key_field])
            if key not in mapping:
                continue
            values, = records[mapping[key]]
            if not target.changeAttributeValues(feature.id(), dict(zip(indices, values)),
                                                skipDefaultValues=True):
                raise RuntimeError(f"Could not update target feature {feature.id()}.")
    except Exception:
        target.destroyEditCommand()
        if started:
            target.rollBack()
        raise
    target.endEditCommand()
    target.triggerRepaint()


def run(target_layer=None):
    project = QgsProject.instance()
    layers = [l for l in project.mapLayers().values() if isinstance(l,QgsVectorLayer) and l.isValid()]
    if len(layers)<2: raise RuntimeError('Load at least two vector layers.')
    d, layout = dialog('Join attributes by cross-reference | 1 of 3',650,340)
    form=QFormLayout(); layout.addLayout(form)
    tgt,tf,src,sf=[QComboBox() for _ in range(4)]
    for l in layers:
        for c in (tgt,src): c.addItem(l.name(),l.id())
    def refresh(c,f,preferred):
        f.clear(); f.addItems(project.mapLayer(c.currentData()).fields().names())
        i=f.findText(preferred)
        if i>=0: f.setCurrentIndex(i)
    tgt.currentIndexChanged.connect(lambda _:refresh(tgt,tf,'Layer'))
    src.currentIndexChanged.connect(lambda _:refresh(src,sf,'NAMSZN'))
    preferred = tgt.findData(target_layer.id()) if target_layer is not None else -1
    tgt.setCurrentIndex(preferred if preferred >= 0 else next((i for i,l in enumerate(layers) if 'Layer' in l.fields().names()),0))
    src.setCurrentIndex(next((i for i,l in enumerate(layers) if 'NAMSZN' in l.fields().names() and l.id()!=tgt.currentData()),next(i for i,l in enumerate(layers) if l.id()!=tgt.currentData())))
    refresh(tgt,tf,'Layer'); refresh(src,sf,'NAMSZN')
    for title,w in [('Input / target layer',tgt),('Target key field',tf),('Join / source layer',src),('Source key field',sf)]: form.addRow(title,w)
    selected=QCheckBox('Selected target features only'); layout.addWidget(selected)
    layout.addWidget(QLabel('Keys may have completely different names and category values.'))
    buttons(d,layout)
    if not d.exec(): return
    target,source=project.mapLayer(tgt.currentData()),project.mapLayer(src.currentData())
    if target.id()==source.id() or not tf.currentText() or not sf.currentText(): raise RuntimeError('Choose different layers and valid key fields.')
    tkey,skey=tf.currentText(),sf.currentText()
    targets=list(target.getSelectedFeatures() if selected.isChecked() else target.getFeatures())
    if not targets: raise RuntimeError('No target features.')
    groups=defaultdict(list); source_values={}; target_values={}; counts=Counter()
    for f in source.getFeatures():
        v=f[skey]; k=token(v)
        if k is not None: groups[k].append(f); source_values[k]=v
    for f in targets:
        v=f[tkey]; k=token(v); target_values[k]=v; counts[k]+=1
    keys=sorted(groups,key=lambda k:label(source_values[k]).casefold())
    tkeys=sorted(counts,key=lambda k:label(target_values[k]).casefold())
    m,ml=dialog('Join attributes by cross-reference | 2 of 3',950,600)
    ml.addWidget(QLabel('Map each target category to a source category. Multiple target categories may use the same source category.'))
    table=QTableWidget(len(tkeys),4); table.setHorizontalHeaderLabels([tkey,'Target count',skey,'Source count'])
    for col in (0,2): table.horizontalHeader().setSectionResizeMode(col,QHeaderView.Stretch)
    controls={}; stats=QLabel()
    def update(*args):
        n=0
        for r,k in enumerate(tkeys):
            idx=controls[k].currentIndex()-1
            table.item(r,3).setText(str(len(groups[keys[idx]])) if idx>=0 else '0')
            if idx>=0: n+=counts[k]
        stats.setText(f'Mapped target features: {n:,} / {len(targets):,}')
    def auto():
        lookup=defaultdict(list)
        for i,k in enumerate(keys): lookup[norm(source_values[k])].append(i)
        for k,c in controls.items():
            matches=lookup[norm(target_values[k])] if k is not None else []
            if len(matches)==1: c.setCurrentIndex(matches[0]+1)
    for r,k in enumerate(tkeys):
        for j,v in [(0,label(target_values[k])),(1,str(counts[k])),(3,'0')]:
            item=QTableWidgetItem(v); item.setFlags(item.flags() & ~Qt.ItemIsEditable); table.setItem(r,j,item)
        c=QComboBox(); c.addItem('— No match —'); c.addItems([label(source_values[x]) for x in keys]); table.setCellWidget(r,2,c); controls[k]=c
    for c in controls.values(): c.currentIndexChanged.connect(update)
    ml.addWidget(table); row=QHBoxLayout(); ml.addLayout(row)
    a=QPushButton('Auto-match equal values'); a.clicked.connect(auto); row.addWidget(a)
    clear=QPushButton('Clear mapping'); clear.clicked.connect(lambda:[c.setCurrentIndex(0) for c in controls.values()]); row.addWidget(clear); row.addStretch(); row.addWidget(stats)
    auto(); update(); buttons(m,ml)
    if not m.exec(): return
    mapping={k:keys[c.currentIndex()-1] for k,c in controls.items() if c.currentIndex()>0}
    if not mapping: raise RuntimeError('No categories mapped.')
    p,pl=dialog('Join attributes by cross-reference | 3 of 3',750,650)
    pl.addWidget(QLabel('Select source attributes to transfer (the source key is optional).'))
    fields=QListWidget(); pl.addWidget(fields)
    for f in source.fields():
        item=QListWidgetItem(f.name()); item.setFlags(item.flags()|Qt.ItemIsUserCheckable); item.setCheckState(Qt.Checked if f.name()==skey else Qt.Unchecked); fields.addItem(item)
    row=QHBoxLayout(); pl.addLayout(row)
    def check_all(state):
        for i in range(fields.count()): fields.item(i).setCheckState(state)
    for title,state in [('Select all',Qt.Checked),('Clear all',Qt.Unchecked)]:
        b=QPushButton(title); b.clicked.connect(lambda _,s=state:check_all(s)); row.addWidget(b)
    form=QFormLayout(); pl.addLayout(form)
    prefix=QLineEdit(''); name=QLineEdit(target.name()+'_Crossref')
    output_mode = QComboBox()
    output_mode.addItems(["Append attributes to target layer", "Create new temporary layer"])
    form.addRow("Output", output_mode)
    method=QComboBox(); method.addItems(['One-to-one: reject conflicting source values','One-to-one: first source feature (lowest ID)','One-to-many: all source features'])
    form.addRow('Joined field prefix',prefix); form.addRow('Duplicate source key handling',method); form.addRow('Output layer name',name)
    discard=QCheckBox('Discard unmatched target features'); pl.addWidget(discard)
    hint = QLabel()
    hint.setWordWrap(True)
    pl.addWidget(hint)
    caps = target.dataProvider().capabilities()
    required = QgsVectorDataProvider.AddAttributes | QgsVectorDataProvider.ChangeAttributeValues
    writable = not target.readOnly() and (caps & required) == required
    output_mode.model().item(0).setEnabled(writable)
    if not writable:
        output_mode.setCurrentIndex(1)

    def show_output_options():
        temporary = output_mode.currentIndex() == 1
        name.setEnabled(temporary)
        discard.setEnabled(temporary)
        method.model().item(2).setEnabled(temporary)
        if not temporary and method.currentIndex() == 2:
            method.setCurrentIndex(0)
        if not writable:
            hint.setText("The target cannot accept new fields. The join will create a temporary layer.")
        elif temporary:
            hint.setText("One-to-many joins and dropping unmatched features are available in this output.")
        else:
            hint.setText("Adds columns to the target. Unmatched features stay in place. Save layer edits to keep the join.")

    output_mode.currentIndexChanged.connect(show_output_options)
    show_output_options()
    pl.addWidget(QLabel('Default: identical source records collapse; conflicting selected attributes stop the join.'))
    buttons(p,pl,'Run join')
    if not p.exec(): return
    chosen=[fields.item(i).text() for i in range(fields.count()) if fields.item(i).checkState()==Qt.Checked]
    if not chosen: raise RuntimeError('Select at least one source attribute.')
    # Determine duplicate handling using the selected attributes, not geometry.
    records={}; conflicts=[]
    for k in set(mapping.values()):
        fs=sorted(groups[k],key=lambda f:f.id()); unique={}
        for f in fs:
            vals=[None if null(f[n]) else f[n] for n in chosen]
            unique.setdefault(tuple(token(v) for v in vals),vals)
        if method.currentIndex()==0 and len(unique)>1: conflicts.append(f'{label(source_values[k])}: {len(unique)} distinct records')
        records[k]=list(unique.values())[:1] if method.currentIndex()==0 else ([[None if null(f[n]) else f[n] for n in chosen] for f in fs] if method.currentIndex()==2 else [[None if null(fs[0][n]) else fs[0][n] for n in chosen]])
    if conflicts: raise RuntimeError('Conflicting source records. Select fewer attributes or explicitly choose another duplicate handling mode.\n'+'\n'.join(conflicts[:30]))
    outfields=QgsFields(target.fields()); used={n.casefold() for n in outfields.names()}
    append = output_mode.currentIndex() == 0
    short_names = append and target.storageType() == "ESRI Shapefile"
    joined_fields = []
    for n in chosen:
        base = prefix.text() + n
        suffix = ''
        i = 2
        while True:
            stem = base.encode('utf-8')[:10-len(suffix)].decode('utf-8', 'ignore') if short_names else base
            new = stem + suffix
            if new.casefold() not in used:
                break
            suffix = f'_{i}'
            i += 1
        source_field = source.fields().field(n)
        f = QgsField(new, source_field.type(), source_field.typeName(), source_field.length(),
                     source_field.precision(), subType=source_field.subType())
        joined_fields.append(f)
        outfields.append(f)
        used.add(new.casefold())
    matched=sum(counts[k] for k in mapping)
    if append:
        names = ", ".join(field.name() for field in joined_fields)
        prompt = (f"Add {names} to {target.name()}?\n\n"
                  f"{matched:,} matching features will receive values. "
                  "Review the join before saving your layer edits.")
        if QMessageBox.question(iface.mainWindow(), 'Confirm join', prompt,
                                QMessageBox.Yes | QMessageBox.No, QMessageBox.No) != QMessageBox.Yes:
            return
        append_attributes(target, joined_fields, targets, tkey, mapping, records)
        QMessageBox.information(iface.mainWindow(), 'Join complete',
                                f"Updated {matched:,} features in {target.name()}. Save layer edits to keep the join.")
        return
    total=sum(counts[k]*len(records[v]) for k,v in mapping.items())+(0 if discard.isChecked() else len(targets)-matched)
    if QMessageBox.question(iface.mainWindow(),'Confirm join',f'Matched target features: {matched:,}\nUnmatched: {len(targets)-matched:,}\nOutput features: {total:,}\nCreate new temporary layer?',QMessageBox.Yes|QMessageBox.No)!=QMessageBox.Yes: return
    output=QgsMemoryProviderUtils.createMemoryLayer(name.text().strip() or 'Cross-reference join',outfields,target.wkbType(),target.crs())
    if not output or not output.isValid(): raise RuntimeError('Cannot create output layer.')
    provider=output.dataProvider(); batch=[]
    def flush():
        if batch:
            ok,_=provider.addFeatures(batch)
            if not ok: raise RuntimeError('Failed writing output features.')
            batch.clear()
    for f in targets:
        k=token(f[tkey]); rows=records[mapping[k]] if k in mapping else ([] if discard.isChecked() else [[None]*len(chosen)])
        for vals in rows:
            new=QgsFeature(output.fields()); new.setGeometry(f.geometry()); new.setAttributes(f.attributes()+vals); batch.append(new)
            if len(batch)>=1000: flush()
    flush(); output.updateExtents()
    if output.featureCount()!=total: raise RuntimeError('Output count verification failed.')
    project.addMapLayer(output)
    QMessageBox.information(iface.mainWindow(),'Join complete',f'{matched:,} matched target features; {len(targets)-matched:,} unmatched.\n{total:,} output features.\nOriginal layers unchanged. Export the temporary output to save permanently.')

if __name__ in ('__main__', '__console__'):
    try:
        run()
    except Exception as exc:
        QMessageBox.critical(iface.mainWindow(),'Cross-reference join',str(exc))
