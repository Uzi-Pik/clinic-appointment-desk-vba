"""Convert the common CSV form layout into an xlflow MSForms specification."""
from pathlib import Path
import csv
import json
import sys

root = Path(__file__).resolve().parents[1]
classes = {'Label':'Label', 'Text':'TextBox','Button':'CommandButton','Combo':'ComboBox','List':'ListBox'}
controls=[]

def rgb(value):
    return {'kind':'rgb','value':'#'+value}

for row in csv.DictReader((root / 'src/form-layout.csv').open(newline='')):
    klass=classes[row['Type']]
    role=row['Role']
    control={'id':row['Name'].lower(),'name':row['Name'],'type':klass,'progId':'Forms.'+klass+'.1',
             'font':{'name':'Calibri','size':11}, 'foreColor':rgb('251F21')}
    for prop in ('Left','Top','Width','Height'):
        control[prop.lower()]=int(row[prop])
    if row['Text']:
        control['caption']=row['Text']
    if row['Tab']:
        control['tabIndex']=int(row['Tab'])
    if klass=='ListBox':
        control['font']['size']=10
    if role in ('title','heading','metadata','band','secondary'):
        control['font']['size']={'title':22,'heading':15,'metadata':10,'band':10,'secondary':10}[role]
    if role in ('title','heading','accent','band','primary'):
        control['font']['bold']=True
    if role in ('accent','band'):
        control['foreColor']=rgb('24645A')
    if role=='metadata':
        control['foreColor']=rgb('585254')
    if role in ('band','primary','secondary'):
        control['backColor']=rgb({'band':'E8F2EE','primary':'24645A','secondary':'F4EFEC'}[role])
    if role=='primary':
        control['foreColor']=rgb('FFFFFF')
    controls.append(control)
json.dump({'schemaVersion':1,'kind':'xlflow.userform','basis':'designer','coordinateSystem':'points',
           'form':{'name':'frmDesk','caption':'Clinic appointment desk','width':784,'height':547,'backColor':rgb('FFFFFF')},
           'controls':controls},sys.stdout,indent=2)
