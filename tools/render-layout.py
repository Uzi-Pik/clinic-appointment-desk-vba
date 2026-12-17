"""Render a design diagram from the native control positions (not an Excel capture)."""
from pathlib import Path
import csv
from PIL import Image, ImageDraw, ImageFont
from openpyxl import load_workbook

root=Path(__file__).resolve().parents[1]
scale=1.65
pad=27
I='#251F21'; M='#585254'; T='#24645A'; B='#E8F2EE'; S='#F4EFEC'; L='#D6D1D3'; W='#FFFFFF'
img=Image.new('RGB',(int((784+pad*2)*scale), int((550+pad*2+30)*scale)),S)
d=ImageDraw.Draw(img)
font_dir=Path('/usr/share/fonts/truetype/liberation2')
def xy(x,y):return (int((x+pad)*scale),int((y+pad+30)*scale))
def font(size,bold=False):return ImageFont.truetype(str(font_dir / ('LiberationSans-Bold.ttf' if bold else 'LiberationSans-Regular.ttf')),int(size*scale))
def put(x,y,t,size=10,color=I,bold=False):d.text(xy(x,y),t,fill=color,font=font(size,bold),anchor='lt')
def box(x,y,w,h,color,outline=None):d.rectangle([xy(x,y),xy(x+w,y+h)],fill=color,outline=outline,width=1)
box(0,0,784,550,W)
put(0,-23,'USERFORM LAYOUT  /  DESIGN DIAGRAM, NOT AN EXCEL SCREENSHOT',11,M,True)
start = load_workbook(root/'Clinic-Desk-Preview.xlsx',read_only=True)
rows=[r for r in start['Appointments'].iter_rows(min_row=2,values_only=True) if r[5].strftime('%Y-%m-%d')=='2026-09-07']
rows.sort(key=lambda a:a[6]); pats=dict(start['Patients'].iter_rows(min_row=2,values_only=True));start.close()
clock=lambda m:f'{m//60:02d}:{m%60:02d}'
lines=[(clock(r[6])+'-'+clock(r[7]),pats[r[1]],r[2],r[3],r[4],r[8]) for r in rows]
vals={'txtDay':'2026-09-07','cboFilter':'All providers','txtSearch':'','txtVisitDay':'2026-09-07','txtTime':'10:30','cboPatient':'Demo Patient 22',
      'cboProvider':'Dr. Taylor (demo)','cboRoom':'Consult 1','cboVisit':'Follow-up','cboStatus':'',
      'lblDayTitle':'Monday, 7 Sep 2026  |  9 shown','lblStatus':'3 matches. Desk priority first, then oldest request.'}
list_values={'lstSchedule':(lines,[68,116,45,38,43,61]),
             'lstSlots':([],[]),
             'lstWait':([('W002','Demo Patient 20','NEW','3','11:00'),('W004','Demo Patient 22','FU','3','10:50'),('W001','Demo Patient 19','FU','2','10:50')],[33,72,31,35,37])}
for row in csv.DictReader((root/'src/form-layout.csv').open()):
    x,y,w,h=(int(row[k]) for k in ('Left','Top','Width','Height')); n=row['Name']; role=row['Role']; kind=row['Type']; text=vals.get(n,row['Text'])
    if kind=='Label':
        if role=='band':box(x,y,w,h,B)
        color=T if role in ('band','accent') else M if role=='metadata' else I
        put(x+2,y+3,text,{'title':22,'heading':15,'metadata':9,'band':10,'accent':10}.get(role,10),color,role!='metadata')
    elif kind in ('Text','Combo'):
        box(x,y,w,h,W,L)
        put(x+5,y+5,text,10)
        if kind=='Combo':put(x+w-13,y+5,'v',9,M)
    elif kind=='Button':
        color=T if role=='primary' else S
        box(x,y,w,h,color,None if role=='primary' else L)
        bf=font(10,True);xx=xy(x+w/2,y+1)[0]; yy=xy(x,y+h/2)[1]
        d.text((xx,yy),text,fill=W if role=='primary' else I,anchor='mm',font=bf)
    elif kind=='List':
        box(x,y,w,h,W,L)
        content,widths=list_values[n]
        for i,line in enumerate(content):
            if (n=='lstWait' and i==1):box(x+1,y+2+i*17,w-2,16,B)
            for j,cell in enumerate(line): put(x+3+sum(widths[:j]),y+5+i*17,cell,9 if n=='lstWait' else 10, M if cell=='Cancelled' else I)
img.save(root/'docs/desk-layout.png',optimize=True)
