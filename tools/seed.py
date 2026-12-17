"""Build the macro-free seed workbook. Requires openpyxl 3.1+."""
from datetime import date, timedelta
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter

ROOT=Path(__file__).resolve().parents[1]
D=date(2026,9,7)
INK='251F21'; GRAY='585254'; TEAL='24645A'; PALE='E8F2EE'; SAND='F4EFEC'; WHITE='FFFFFF'; RED='9C3F49'; LINE='EAE9EA'
providers=[('DR01','Dr. Taylor (demo)'),('DR02','Dr. Morgan (demo)')]
rooms=[('R1','Consult 1','Consult'),('R2','Consult 2','Consult'),('R3','Procedure','Procedure')]
visits=[('NEW','New visit',30,'Consult'),('FU','Follow-up',20,'Consult'),('PROC','Procedure slot',40,'Procedure')]
patients=[(f'P{i:03d}',f'Demo Patient {i:02d}') for i in range(1,25)]
shifts=[(p,wd,a,b) for p,days in [('DR01',range(1,6)),('DR02',range(1,5))] for wd in days for a,b in [(540,720),(780,1020)]]
blocks=[('B001',D,660,690,'DR01',None,'Team meeting'),('B002',D+timedelta(days=1),570,630,None,'R3','Room unavailable'),('B003',D+timedelta(days=2),540,600,'DR02',None,'Admin time')]
wait=[('W001','P019','FU','DR01',D,D+timedelta(days=4),540,720,2,D-timedelta(days=2)),('W002','P020','NEW','',D,D+timedelta(days=3),540,690,3,D-timedelta(days=2)),('W003','P021','PROC','DR02',D,D+timedelta(days=4),780,960,1,D-timedelta(days=5)),('W004','P022','FU','DR01',D,D+timedelta(days=4),540,720,3,D-timedelta(days=1))]
appointments=[]
for day, p, slots in [
 (0,'DR01',[(540,'NEW','R1','Booked'),(570,'FU','R1','Checked in'),(610,'FU','R1','Booked'),(690,'NEW','R2','Booked'),(810,'PROC','R3','Booked')]),
 (0,'DR02',[(540,'FU','R2','Completed'),(590,'NEW','R2','Cancelled'),(630,'PROC','R3','Booked'),(780,'FU','R2','Booked')]),
 (1,'DR01',[(540,'NEW','R1','Booked'),(605,'NEW','R2','Booked'),(780,'FU','R1','Booked')]),
 (1,'DR02',[(560,'FU','R2','Booked'),(650,'PROC','R3','Booked')]),
 (2,'DR01',[(570,'NEW','R1','Booked'),(900,'FU','R2','Booked')]),
 (2,'DR02',[(600,'NEW','R2','Booked')]),(3,'DR02',[(640,'PROC','R3','Booked')]),
 (4,'DR01',[(545,'FU','R1','Booked')])]:
    for st,k,r,s in slots:
        i=len(appointments)+1
        appointments.append((f'A{i:06d}', f'P{1+(i-1)%18:03d}',p,r,k,D+timedelta(days=day),st,st+next(v[2] for v in visits if v[0]==k),s,1,None))

w=Workbook(); w.properties.creator=''; home=w.active; home.title='Start'; home.sheet_view.showGridLines=False
home.sheet_view.zoomScale=95
for c,width in enumerate([4,22,22,22,22,22,4],1): home.column_dimensions[get_column_letter(c)].width=width

def block(row,c1,c2,text,fill=WHITE,color=INK,size=12,bold=False,height=23):
    home.merge_cells(start_row=row,start_column=c1,end_row=row,end_column=c2)
    x=home.cell(row,c1,text); x.font=Font(name='Calibri',size=size,color=color,bold=bold)
    x.alignment=Alignment(vertical='center',indent=1,wrap_text=True)
    for c in range(c1,c2+1): home.cell(row,c).fill=PatternFill('solid',fgColor=fill)
    home.row_dimensions[row].height=height

block(2,2,6,'OPERATIONS DEMO  /  EXCEL VBA',SAND,GRAY,11,True,25)
block(3,2,6,'Clinic appointment desk',SAND,INK,30,True,49)
block(4,2,6,'Reception schedule, bookings and waitlist',SAND,GRAY,14,False,29)
block(5,2,6,'Fictional patients only. Single-workbook demo; do not use with real patient data.',SAND,RED,11,True,27)
block(7,2,6,'Week of 7 September 2026',WHITE,INK,18,True,32)
for i in range(5):
    c=i+2; col=get_column_letter(c); day=D+timedelta(days=i)
    for row,val,fg,bg,sz in [(8,day,TEAL,PALE,11),(9,f'=COUNTIFS(Appointments!$F:$F,{col}8,Appointments!$I:$I,"Booked")',INK,PALE,24),(10,'Booked',GRAY,PALE,10)]:
        x=home.cell(row,c,val);x.fill=PatternFill('solid',fgColor=bg);x.font=Font(name='Calibri',size=sz,color=fg,bold=row!=10);x.alignment=Alignment(horizontal='center',vertical='center');x.border=Border(right=Side(style='medium',color=WHITE))
    home.cell(8,c).number_format='ddd d mmm'
for q,h in [(8,23),(9,38),(10,21)]:home.row_dimensions[q].height=h
block(12,2,6,'Try the demo',WHITE,INK,18,True,32)
block(13,2,6,'01   Open the sample day',WHITE,TEAL,13,True)
block(14,2,6,'7 September is the starting date. The appointment table is available even without macros.',WHITE,GRAY,12,False,25)
block(15,2,6,'02   Book, move or check in',WHITE,TEAL,13,True)
block(16,2,6,'The Windows UserForm checks the provider, room, patient and shift before it saves.',WHITE,GRAY,12,False,25)
block(17,2,6,'03   Fill an opening',WHITE,TEAL,13,True)
block(18,2,6,'Use the waitlist to find requests that fit the selected provider, room and time.',WHITE,GRAY,12,False,25)
block(20,2,6,'Open the Appointments table  ›',PALE,TEAL,13,True,31)
home['B20'].hyperlink=Hyperlink(ref='B20',location="'Appointments'!A1",display='Open the Appointments table')
home['B20'].font=Font(name='Calibri',size=13,bold=True,color=TEAL,underline='single')
block(22,2,6,'In the .xlsm, run OpenClinicDesk from desktop Excel. The .xlsx is a macro-free preview.',SAND,GRAY,11,False,27)
block(23,2,6,'Use a local copy for the demo. Your changes stay in that copy when you save.',SAND,GRAY,11,False,22)
home.print_area='A1:G24'; home.sheet_properties.pageSetUpPr.fitToPage=True
home.page_setup.orientation='landscape'; home.page_setup.paperSize=home.PAPERSIZE_A4
home.page_setup.fitToWidth=1; home.page_setup.fitToHeight=1
home.print_options.horizontalCentered=True

def table(name, fields, rows, widths, dates=()):
    s=w.create_sheet(name);s.sheet_view.showGridLines=False; s.freeze_panes='A2'
    s.append(fields)
    for r in rows:s.append(r)
    for j, width in enumerate(widths,1):s.column_dimensions[get_column_letter(j)].width=width
    s.row_dimensions[1].height=25
    for j in dates:
        for r in range(2,s.max_row+1):s.cell(r,j).number_format='yyyy-mm-dd'
    if rows:
        t=Table(displayName='tbl'+name,ref=s.dimensions)
        t.tableStyleInfo=TableStyleInfo(name='TableStyleMedium4',showRowStripes=True);s.add_table(t)
    for c in s[1]:c.font=Font(name='Calibri',bold=True,color=WHITE);c.fill=PatternFill('solid',fgColor=TEAL)
    return s

table('Appointments',['ID','Patient','Provider','Room','Visit','Date','Start min','End min','Status','Version','Wait ID'],appointments,[14,12,13,10,11,15,12,12,15,10,13],(6,))
table('Waitlist',['ID','Patient','Visit','Provider','Earliest date','Latest date','Earliest minute','Latest end','Desk priority','Requested'],wait,[12,12,11,12,17,17,17,15,15,17],(5,6,10))
table('Patients',['ID','Display name'],patients,[14,28]);table('Providers',['ID','Display name'],providers,[14,28]);table('Rooms',['ID','Display name','Room type'],rooms,[14,28,16]);table('VisitTypes',['ID','Display name','Duration min','Room type'],visits,[14,28,16,16]);table('Shifts',['Provider','Weekday Mon=1','Start minute','End minute'],shifts,[14,20,16,16]);table('Blocks',['ID','Date','Start minute','End minute','Provider','Room','Reason'],blocks,[12,16,16,16,12,12,23],(2,))
table('Audit',['Timestamp','Appointment','Action','Before','After'],[],[22,15,19,54,54]); w.save(ROOT/'Clinic-Desk-Preview.xlsx')
