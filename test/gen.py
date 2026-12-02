import openpyxl, datetime as dt
from openpyxl.worksheet.datavalidation import DataValidation
wb = openpyxl.Workbook()
pp = wb.active; pp.title = 'Project Plan'
pp['D4'] = 'Status date'; pp['F4'] = dt.date(2026,12,2); pp['F4'].number_format = 'd mmm yyyy'
hdr = ['ID','WBS','Type','Task name','Module','Plan Start','Plan End','Base Start','Base End','Actual Start','Actual End','Plan days','Finish variance']
for i,h in enumerate(hdr): pp.cell(6, i+1, h)
pp.cell(6,23,'Status'); pp.cell(6,24,'% complete'); pp.cell(6,26,'Manual %'); pp.cell(6,27,'Schedule health'); pp.cell(6,21,'Homework ref'); pp.cell(6,22,'Kiewit input status'); pp.cell(6,28,'Open actions'); pp.cell(6,29,'Actions')
rows = [(1,'Phase','Prepare',dt.date(2026,11,2),dt.date(2026,12,11)),(2,'Task','Handover',dt.date(2026,11,2),dt.date(2026,11,3)),(3,'Task','Access',dt.date(2026,11,4),dt.date(2026,12,11)),(4,'Task','SMS ticket',dt.date(2026,11,11),dt.date(2026,11,20)),('E01','Session','Session one',dt.date(2026,11,16),dt.date(2026,11,16)),('E01.1','Deliverable','Part 1',dt.date(2026,11,16),dt.date(2026,11,16)),('E02','Session','Session two',dt.date(2026,12,3),dt.date(2026,12,3)),('E02.1','Deliverable','Part 1 again',dt.date(2026,12,3),dt.date(2026,12,3))]
for k,(i,t,n,s,e) in enumerate(rows):
    r = 7+k; pp.cell(r,1,i); pp.cell(r,3,t); pp.cell(r,4,n); pp.cell(r,6,s); pp.cell(r,7,e); pp.cell(r,12,3)
    for c in (6,7,10,11): pp.cell(r,c).number_format='d mmm yyyy'
    pp.cell(r,13,f'=IF(ISNUMBER(K{r}),K{r}-G{r},"")')
    if t=='Task':
        pp.cell(r,23,f'=IF(X{r}>=0.999,"Completed",IF(OR(J{r}<>"",X{r}>0),"In progress",IF(G{r}<$F$4,"Overdue","Not started")))')
        pp.cell(r,24,f'=IF(K{r}<>"",1,IF(Z{r}<>"",Z{r},IF(J{r}<>"",MIN(0.9,MAX(0.1,NETWORKDAYS(J{r},$F$4)/MAX(1,L{r}))),0)))')
        pp.cell(r,27,f'=IF(W{r}="Completed",IF(AND(ISNUMBER(K{r}),K{r}>G{r}),"Done late","Done"),IF(G{r}<$F$4,"Late",IF(F{r}<=$F$4,"On track","Not due")))')
    elif t=='Session':
        pp.cell(r,23,f'=IF(K{r}<>"","Completed",IF(J{r}<>"","In progress",IF(G{r}<$F$4,"Overdue","Scheduled")))')
        pp.cell(r,24,f'=IF(K{r}<>"",1,IF(J{r}<>"",0.5,0))')
        pp.cell(r,27,f'=IF(W{r}="Completed",IF(K{r}>G{r},"Done late","Done"),IF(G{r}<$F$4,"Late",IF(F{r}<=$F$4,"On track","Not due")))')
        pp.cell(r,28,f"=COUNTIFS('Action Log'!$B$7:$B$40,A{r},'Action Log'!$H$7:$H$40,\"<>Done\")")
        pp.cell(r,29,f"=COUNTIF('Action Log'!$B$7:$B$40,A{r})")
    elif t=='Deliverable':
        pp.cell(r,10,f'=IF(J{r-1}="","",J{r-1})'); pp.cell(r,21,'H01' if r==12 else 'H02')
        pp.cell(r,22,f"=IF(U{r}=\"\",\"None required\",IFERROR(INDEX('Homework Tracker'!$J$7:$J$20,MATCH(U{r},'Homework Tracker'!$A$7:$A$20,0)),\"Not found\"))")
        pp.cell(r,24,f'=IF(Z{r}<>"",Z{r},0.4*(K{r-1}<>"")+0.4*IF(OR(V{r}="Complete",V{r}="Not required"),1,IF(V{r}="In progress",0.5,0))+0.2*(K{r}<>""))')
        pp.cell(r,23,f'=IF(X{r}>=0.999,"Completed",IF(X{r}>0,"In progress","Not started"))')
    else:
        pp.cell(r,10,f'=IF(COUNT(J{r+1}:J{r+3})=0,"",MIN(J{r+1}:J{r+3}))')
        pp.cell(r,11,f'=IF(SUMPRODUCT((C{r+1}:C{r+3}="Task")*(W{r+1}:W{r+3}<>"Completed"))=0,MAX(K{r+1}:K{r+3}),"")')
        pp.cell(r,24,f'=SUMPRODUCT((C{r+1}:C{r+3}="Task")*L{r+1}:L{r+3}*X{r+1}:X{r+3})/SUMPRODUCT((C{r+1}:C{r+3}="Task")*L{r+1}:L{r+3})')
        pp.cell(r,23,f'=IF(X{r}>=0.999,"Completed",IF(X{r}>0,"In progress","Not started"))')
pp['J8']=dt.date(2026,11,2); pp['K8']=dt.date(2026,11,3); pp['J9']=dt.date(2026,11,4); pp['J11']=dt.date(2026,11,16); pp['K11']=dt.date(2026,11,16)
for c in ('J8','K8','J9','J11','K11'): pp[c].number_format='d mmm yyyy'
al = wb.create_sheet('Action Log')
for i,h in enumerate(['Ref','Session','Raised on','Action','Owner','Party','Due date','Status','Closed on','Days overdue','Note']): al.cell(6,i+1,h)
acts=[('AC-1','E01','Do a thing','Kiewit',dt.date(2026,11,20),'Done'),('AC-2','E01','Other thing','GyanSys',dt.date(2026,11,25),'Open'),('AC-3','E01','Third','Both',dt.date(2026,12,9),'In progress'),('AC-4','E02','Fourth & more','Kiewit',None,'Open'),('AC-5','E02','Fifth <ok>','GyanSys',dt.date(2026,12,11),'Cancelled')]
for k,(ref,s,a,p,d,st) in enumerate(acts):
    r=7+k; al.cell(r,1,ref); al.cell(r,2,s); al.cell(r,3,dt.date(2026,11,16)); al.cell(r,4,a); al.cell(r,5,'Owner '+str(k)); al.cell(r,6,p)
    if d: al.cell(r,7,d)
    al.cell(r,8,st); al.cell(r,3).number_format='d mmm yyyy'; al.cell(r,7).number_format='d mmm yyyy'; al.cell(r,9).number_format='d mmm yyyy'
    al.cell(r,10,f"=IF(H{r}=\"Done\",0,IF(G{r}=\"\",0,MAX(0,'Project Plan'!$F$4-G{r})))")
dv = DataValidation(type='list', formula1='"Open,In progress,Done,Cancelled"'); al.add_data_validation(dv); dv.add('H7:H40')
al.auto_filter.ref='A6:K11'
hw = wb.create_sheet('Homework Tracker')
for i,h in enumerate(['Ref','Session','x','y','z','w','v','Input','Owner','Status','Date received','Days overdue']): hw.cell(6,i+1,h)
for k,(ref,st,due) in enumerate([('H01','Complete',dt.date(2026,11,12)),('H02','In progress',dt.date(2026,11,30)),('H03','Open',dt.date(2026,12,8))]):
    r=7+k; hw.cell(r,1,ref); hw.cell(r,9,due); hw.cell(r,9).number_format='d mmm yyyy'; hw.cell(r,10,st)
    hw.cell(r,12,f"=IF(OR(J{r}=\"Complete\",J{r}=\"Not required\"),0,MAX(0,'Project Plan'!$F$4-I{r}))")
ps = wb.create_sheet('Phase Summary')
for i,h in enumerate(['x','Phase','Plan Start','Plan Finish']): ps.cell(6,i+1,h)
ps['B7']='Prepare'; ps['C7']=dt.date(2026,11,2); ps['D7']=dt.date(2026,12,11); ps['B8']='Explore'; ps['C8']=dt.date(2026,11,16); ps['D8']=dt.date(2027,1,8); ps['B9']='Realize'; ps['C9']=dt.date(2027,1,11); ps['D9']=dt.date(2027,2,12)
for c in ('C7','D7','C8','D8','C9','D9'): ps[c].number_format='d mmm yyyy'
ds = wb.create_sheet('Dashboard')
ds['B5']='Status date'; ds['C5']="='Project Plan'!F4"; ds['C5'].number_format='d mmm yyyy'
ds['B6']='Phase end'; ds['C6']="=_xlfn.MAXIFS('Phase Summary'!$D$7:$D$14,'Phase Summary'!$C$7:$C$14,\"<=\"&'Project Plan'!$F$4)"
ds['B7']='First start after'; ds['C7']="=_xlfn.MINIFS('Phase Summary'!$C$7:$C$14,'Phase Summary'!$C$7:$C$14,\">\"&'Project Plan'!$F$4)"
ds['B8']='Health'; ds['C8']="=IF(COUNTIFS('Action Log'!$H$7:$H$40,\"<>Done\",'Action Log'!$H$7:$H$40,\"<>Cancelled\",'Action Log'!$G$7:$G$40,\">\"&C6)>0,\"Amber\",\"Green\")"
ds['B9']='Text'; ds['C9']="=\"Everything by \"&TEXT(C6,\"d mmm\")&\" (\"&COUNTA('Action Log'!A7:A40)&\" actions, avg overdue \"&ROUND(AVERAGE('Action Log'!J7:J11),1)&\")\""
ds['B10']='Kiewit'; ds['C10']="=COUNTIF('Action Log'!$F$7:$F$40,B10)"; ds['D10']="=COUNTIFS('Action Log'!$F$7:$F$40,B10,'Action Log'!$J$7:$J$40,\">0\")"
ds['B11']='Search'; ds['C11']="=SUMPRODUCT(ISNUMBER(SEARCH(\"th\",'Action Log'!D7:D11))*1)"
ds['B12']='Sum'; ds['C12']="=SUM('Action Log'!J7:J40)+SUMPRODUCT(('Action Log'!H7:H11=\"Open\")*('Action Log'!J7:J11>0))"
ds['B13']='Pct'; ds['C13']="=IFERROR(COUNTIF('Action Log'!H7:H40,\"Done\")/COUNTA('Action Log'!A7:A40),0)"
ds['B14']='Link'; ds['C14']='=HYPERLINK("https://example.com","Open idea")'
ds['B15']='Wild'; ds['C15']="=COUNTIF('Action Log'!D7:D40,\"*thing*\")&\"/\"&COUNTIF('Action Log'!G7:G40,\"\")&\"/\"&COUNTIF('Action Log'!G7:G40,\"<>\")"
wb.save('synthetic_src.xlsx')
