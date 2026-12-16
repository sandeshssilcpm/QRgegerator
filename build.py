import sys, copy, datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, Protection
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.table import Table, TableStyleInfo, TableFormula
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.formatting.rule import CellIsRule, FormulaRule, ColorScaleRule, DataBarRule
from openpyxl.drawing.image import Image as XLImage
from openpyxl.chart import BarChart, DoughnutChart, PieChart, LineChart, Reference, Series
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import DataPoint
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.text import RichText
from openpyxl.drawing.text import Paragraph, ParagraphProperties, CharacterProperties
from data import *

# ---------- palette ----------
GREEN="00814F"; DGREEN="005C38"; LGREEN="E3F2EA"; BLUE="1F5C99"; DBLUE="123C69"; LBLUE="E8F1FA"; MBLUE="BDD7EE"
WHITE="FFFFFF"; GREY="5F6B7A"; LGREY="F4F6F9"; LINE="C5D0DC"; AMBER="F2B400"; RED="C0392B"
def fill(c): return PatternFill("solid", start_color=c, end_color=c)
thin=Side(style="thin", color=LINE); BOX=Border(left=thin,right=thin,top=thin,bottom=thin)
def F(size=10,bold=False,color="1B2A3A",italic=False): return Font(name="Arial",size=size,bold=bold,color=color,italic=italic)
CENTER=Alignment(horizontal="center",vertical="center",wrap_text=True)
LEFT=Alignment(horizontal="left",vertical="center",wrap_text=True)
UNLOCK=Protection(locked=False)
PW="GWT@2026"

# ---------- structured-ref helpers ----------
T="tblBookings"
def R(c): return f"{T}[[#This Row],[{c}]]"
def C(c): return f"{T}[{c}]"
def OVL(S,E):
    """array expr: calendar days of each booking row that fall inside [S,E] (0 if none)"""
    o=f"(({C('Return Date')}+{E}-ABS({C('Return Date')}-{E}))/2-({C('Departure Date')}+{S}+ABS({C('Departure Date')}-{S}))/2+1)"
    return f"(({o}+ABS({o}))/2)"

CALC = [  # (name, width, numfmt, formula)
 ("Route",26,"@",f'=IF(OR({R("From")}="",{R("To")}=""),"",{R("From")}&" → "&{R("To")}&IF({R("Via")}<>""," (via "&{R("Via")}&")",""))'),
 ("Travel Days",8,"0",f'=IF(AND({R("Departure Date")}<>"",{R("Return Date")}<>"",{R("Return Date")}>={R("Departure Date")}),{R("Return Date")}-{R("Departure Date")}+1,0)'),
 ("Drivers Assigned",9,"0",f'=({R("Driver 1")}<>"")+({R("Driver 2")}<>"")'),
 ("FY",11,"@",f'=IF({R("Departure Date")}="","","FY "&(YEAR({R("Departure Date")})-(MONTH({R("Departure Date")})<pFYStart))&"/"&RIGHT(YEAR({R("Departure Date")})-(MONTH({R("Departure Date")})<pFYStart)+1,2))'),
 ("Dep Month",10,"mmm-yy",f'=IF({R("Departure Date")}="","",DATE(YEAR({R("Departure Date")}),MONTH({R("Departure Date")}),1))'),
 ("Dep Mon No",8,"0",f'=IF({R("Departure Date")}="",0,MONTH({R("Departure Date")}))'),
 ("Counts",8,"@",f'=IFERROR(INDEX(tblStatus[Counts as Travel],MATCH({R("Booking Status")},tblStatus[Status],0)),"No")'),
 ("Driver Days",8,"0",f'={R("Travel Days")}*{R("Drivers Assigned")}*({R("Counts")}="Yes")'),
 ("Seq No",7,"0",f'=IFERROR(VALUE(RIGHT({R("Booking Ref")},4)),0)'),
 ("Days In Window",9,"0",f'=IF(AND({R("Counts")}="Yes",{R("Travel Days")}>0),MAX(0,MIN({R("Return Date")},WinEnd)-MAX({R("Departure Date")},WinStart)+1),0)'),
 ("In Window",8,"0",f'=IF(AND({R("Departure Date")}<>"",{R("Departure Date")}>=WinStart,{R("Departure Date")}<=WinEnd),1,0)'),
 ("Flt Main",8,"0",f'=IF(AND(OR(selDept="All",{R("Department")}=selDept),OR(selDrv="All",{R("Driver 1")}=selDrv,{R("Driver 2")}=selDrv),OR(selVeh="All",{R("Assigned Vehicle")}=selVeh)),1,0)'),
 ("Flt Status",8,"0",f'=IF(OR(selStat="All",{R("Booking Status")}=selStat),1,0)'),
]
def clash_drv(d):
    ov=f'{C("Counts")},"Yes",{C("Departure Date")},"<="&{R("Return Date")},{C("Return Date")},">="&{R("Departure Date")}'
    return f'(COUNTIFS({C("Driver 1")},{d},{ov})+COUNTIFS({C("Driver 2")},{d},{ov}))>1'
DCHECK=("Data Check",24,"@",
 f'=IF({R("Booking Status")}="","Missing status",IF(OR({R("Departure Date")}="",{R("Return Date")}=""),"Missing dates",'
 f'IF({R("Return Date")}<{R("Departure Date")},"Return before departure",'
 f'IF(AND({R("Driver 1")}<>"",{R("Driver 1")}={R("Driver 2")}),"Same driver twice",'
 f'IF(AND({R("Counts")}="Yes",{R("Assigned Vehicle")}=""),"Vehicle not assigned",'
 f'IF(AND({R("Counts")}="Yes",LEFT({R("Driver Required")},3)="Yes",{R("Driver 1")}=""),"Driver not assigned",'
 f'IF(AND({R("Counts")}="Yes",COUNTIFS({C("Assigned Vehicle")},{R("Assigned Vehicle")},{C("Counts")},"Yes",{C("Departure Date")},"<="&{R("Return Date")},{C("Return Date")},">="&{R("Departure Date")})>1),"Vehicle clash",'
 f'IF(AND({R("Counts")}="Yes",{R("Driver 1")}<>"",{clash_drv(R("Driver 1"))}),"Driver clash",'
 f'IF(AND({R("Counts")}="Yes",{R("Driver 2")}<>"",{clash_drv(R("Driver 2"))}),"Driver clash",'
 f'IF(AND({R("Booking Status")}="Completed",{R("Approval Status")}<>"Approved"),"Status / approval mismatch","OK"))))))))))')
CALC.append(DCHECK)

IN_W = {"Booking Ref":17,"Submitted On":16,"Requester":30,"Email":32,"Mobile":12,"Department":15,"Purpose Category":26,
 "Purpose Details":38,"Vehicle Type":11,"Departure Date":12,"Departure Time":9,"Return Date":12,"Return Time":9,"From":16,
 "To":18,"Via":14,"Passengers":10,"Passenger Names":22,"Driver Required":20,"Assigned Vehicle":19,"Driver 1":17,"Driver 2":17,
 "Approval Status":11,"Approved By":18,"Approval Date":12,"Booking Status":12,"Remarks":40,"Trip KM":8,"Notified":9}
IN_F = {"Submitted On":"dd-mmm-yy hh:mm","Departure Date":"dd-mmm-yy","Return Date":"dd-mmm-yy","Approval Date":"dd-mmm-yy",
        "Departure Time":"hh:mm","Return Time":"hh:mm","Passengers":"0","Trip KM":"#,##0","Mobile":"@"}
NIN=len(COLS_IN); NCOL=NIN+len(CALC)
HDR=5; FIRST=6

def banner(ws, title, sub, last_col, logo=True, h=46):
    ws.sheet_view.showGridLines=False
    for c in range(1,last_col+1):
        for r in (1,2): ws.cell(r,c).fill=fill(GREEN if r==1 else DBLUE)
    ws.row_dimensions[1].height=h; ws.row_dimensions[2].height=20
    ws.cell(1,3).value=title; ws.cell(1,3).font=F(18,True,WHITE); ws.cell(1,3).alignment=Alignment(vertical="center")
    ws.cell(2,3).value=sub; ws.cell(2,3).font=F(10,False,"DCE8F5",True); ws.cell(2,3).alignment=Alignment(vertical="center")
    if logo:
        im=XLImage("logo.png"); im.width=46; im.height=46; ws.add_image(im,"A1")

def head_cell(c, text, color=DBLUE, size=10, align=CENTER):
    c.value=text; c.font=F(size,True,WHITE); c.fill=fill(color); c.alignment=align; c.border=BOX
def sect(ws, row, c1, c2, text, color=BLUE):
    for c in range(c1,c2+1): ws.cell(row,c).fill=fill(color)
    ws.cell(row,c1).value=text; ws.cell(row,c1).font=F(11,True,WHITE); ws.cell(row,c1).alignment=Alignment(vertical="center")
    ws.row_dimensions[row].height=20
def name(wb, n, ref): wb.defined_names[n]=DefinedName(n, attr_text=ref)

def build(path, sample=True, extra=None, filters=None, fy_default="FY 2026/27"):
    filters = dict(dict(FY=fy_default,Month="All",Dept="All",Drv="All",Veh="All",Stat="All"), **(filters or {}))
    rows = (make_samples() if sample else []) + (extra or [])
    wb=Workbook()
    wsF=wb.active; wsF.title="Booking Form"
    wsR=wb.create_sheet("Booking Records"); wsD=wb.create_sheet("Driver Summary"); wsV=wb.create_sheet("Vehicle Summary")
    wsM=wb.create_sheet("Management Dashboard"); wsS=wb.create_sheet("Setup")
    nD,nV,nDep,nP,nS=len(DRIVERS),len(VEHICLES),len(DEPARTMENTS),len(PURPOSES),len(STATUSES)

    # ====================== SETUP ======================
    ws=wsS; banner(ws,"SETUP & MASTER LISTS","Edit lists here (tables expand automatically). Blue cells = inputs. Do not edit the engine block.",14)
    ws.column_dimensions["A"].width=4
    for col,w in zip("BCDEFGHIJKLMNOPQRSTUVWXYZ",[30,28,26,3,22,16,3,22,12,18,3,12,14,44,3,13,12,12,12,3,10,10,3,12]): ws.column_dimensions[col].width=w
    for col in ("AA","AB","AC","AD","AE","AF","AG","AH"): ws.column_dimensions[col].width=20
    sect(ws,4,2,3,"PARAMETERS")
    for r,(lab,val) in enumerate([("Organisation","GWT Nepal"),("Financial-year start month (1-12)",7),("Booking reference prefix","GWT")],5):
        ws.cell(r,2,lab).font=F(); c=ws.cell(r,3,val); c.font=F(10,True,BLUE); c.fill=fill(LBLUE); c.border=BOX
    name(wb,"pFYStart","Setup!$C$6"); name(wb,"pPrefix","Setup!$C$7")
    sect(ws,9,2,3,"DASHBOARD ENGINE (formulas - do not edit)",GREEN)
    fyrow="MATCH(selFY,tblFY[FY],0)"
    ws["B10"]="Window start"; ws["C10"]=(f'=IF(selFY="All",DATE(2000,1,1),IFERROR(IF(selMonth="All",INDEX(tblFY[Start],{fyrow}),'
        f'EDATE(INDEX(tblFY[Start],{fyrow}),MATCH(selMonth,lstMonths,0)-1)),DATE(2000,1,1)))')
    ws["B11"]="Window end"; ws["C11"]=(f'=IF(selFY="All",DATE(2099,12,31),IFERROR(IF(selMonth="All",INDEX(tblFY[End],{fyrow}),'
        f'EDATE(INDEX(tblFY[Start],{fyrow}),MATCH(selMonth,lstMonths,0))-1),DATE(2099,12,31)))')
    ws["B12"]="Window length (calendar days)"
    ws["C12"]=(f'=IF(selFY="All",IFERROR(MAX(1,MAX({C("Return Date")})-_xlfn.MINIFS({C("Departure Date")},{C("Departure Date")},">0")+1),1),WinEnd-WinStart+1)')
    for r in (10,11): ws.cell(r,3).number_format="dd-mmm-yyyy"
    for r in (10,11,12): ws.cell(r,2).font=F(); ws.cell(r,3).font=F(10,True); ws.cell(r,3).border=BOX
    name(wb,"WinStart","Setup!$C$10"); name(wb,"WinEnd","Setup!$C$11"); name(wb,"WinDays","Setup!$C$12")
    sect(ws,14,2,3,"INTEGRITY CHECKS (live cross-checks)",GREEN)
    chk=[("Driver names in bookings not in master list",f'=SUMPRODUCT(({C("Driver 1")}<>"")*(COUNTIF(tblDrivers[Driver Name],{C("Driver 1")})=0))+SUMPRODUCT(({C("Driver 2")}<>"")*(COUNTIF(tblDrivers[Driver Name],{C("Driver 2")})=0))'),
         ("Vehicles in bookings not in master list",f'=SUMPRODUCT(({C("Assigned Vehicle")}<>"")*(COUNTIF(tblVehicles[Vehicle No],{C("Assigned Vehicle")})=0))'),
         ("Departments in bookings not in master list",f'=SUMPRODUCT(({C("Department")}<>"")*(COUNTIF(tblDepartments[Department],{C("Department")})=0))'),
         ("Booking rows with a Data Check issue",f'=COUNTIF({C("Data Check")},"<>OK")-COUNTBLANK({C("Data Check")})'),
         ("Duplicate booking references",f'=SUMPRODUCT(({C("Booking Ref")}<>"")*(COUNTIF({C("Booking Ref")},{C("Booking Ref")})>1))'),
         ("Master-list rows beyond dashboard capacity",f'=MAX(0,COUNTA(tblDrivers[Driver Name])-{nD})+MAX(0,COUNTA(tblVehicles[Vehicle No])-{nV})+MAX(0,COUNTA(tblDepartments[Department])-{nDep})+MAX(0,COUNTA(tblPurpose[Purpose Category])-{nP})')]
    for r,(lab,f) in enumerate(chk,15):
        ws.cell(r,2,lab).font=F(); c=ws.cell(r,3,f); c.font=F(10,True); c.border=BOX; c.number_format="0"; c.alignment=Alignment(horizontal="left")
    ws.conditional_formatting.add("C15:C20",CellIsRule(operator="greaterThan",formula=["0"],fill=fill("F8D7D4"),font=Font(name="Arial",bold=True,color=RED)))
    ws.conditional_formatting.add("C15:C20",CellIsRule(operator="equal",formula=["0"],fill=fill(LGREEN),font=Font(name="Arial",bold=True,color=DGREEN)))
    ws["B22"]="Legend: blue-shaded cells = inputs; everything else is formula-driven."; ws["B22"].font=F(9,False,GREY,True)
    ws["B23"]="Sample data is loaded in 'Booking Records' - run the 'ClearSampleData' Office Script before go-live."; ws["B23"].font=F(9,False,RED,True)
    # master tables
    def table(ws,name_,col,header,items,style="TableStyleMedium4",formulas=None):
        for j,h in enumerate(header): head_cell(ws.cell(26,col+j),h,GREEN)
        for i,it in enumerate(items):
            for j,v in enumerate(it if isinstance(it,(list,tuple)) else [it]):
                c=ws.cell(27+i,col+j,v); c.font=F(); c.border=BOX
                if formulas is None or j not in formulas: c.fill=fill(LBLUE)
        ref=f"{L(col)}26:{L(col+len(header)-1)}{26+len(items)}"
        t=Table(displayName=name_,ref=ref); t.tableStyleInfo=TableStyleInfo(name=style,showRowStripes=False); ws.add_table(t); return t
    ws["B25"]="MASTER LISTS"; ws["B25"].font=F(11,True,GREEN)
    table(ws,"tblDepartments",2,["Department"],DEPARTMENTS)
    table(ws,"tblPurpose",4,["Purpose Category"],PURPOSES)
    table(ws,"tblDrivers",6,["Driver Name","Driver Type"],DRIVERS)
    table(ws,"tblVehicles",9,["Vehicle No","Vehicle Type","Make Model"],VEHICLES)
    table(ws,"tblStatus",13,["Status","Counts as Travel","Meaning"],STATUSES)
    fyrows=[[y,None,None,None] for y in range(2024,2030)]
    tf=table(ws,"tblFY",17,["FY Start Year","FY","Start","End"],fyrows,formulas={1,2,3})
    for i in range(6):
        r=27+i
        ws.cell(r,18).value=f'="FY "&Q{r}&"/"&RIGHT(Q{r}+1,2)'; ws.cell(r,19).value=f'=DATE(Q{r},pFYStart,1)'; ws.cell(r,20).value=f'=EDATE(S{r},12)-1'
        ws.cell(r,19).number_format=ws.cell(r,20).number_format="dd-mmm-yyyy"
    for c in (18,19,20):
        t=tf; 
    # month list
    head_cell(ws.cell(26,22),"Month",GREEN); head_cell(ws.cell(26,23),"Month No",GREEN)
    for k in range(12):
        r=27+k
        ws.cell(r,22).value=f'=TEXT(DATE(2000,MOD(pFYStart+{k}-1,12)+1,1),"mmm")'; ws.cell(r,23).value=f'=MOD(pFYStart+{k}-1,12)+1'
        for c in (22,23): ws.cell(r,c).font=F(); ws.cell(r,c).border=BOX
    name(wb,"lstMonths","Setup!$V$27:$V$38")
    # small lists
    for j,(h,items) in enumerate([("Approval Status",APPROVAL),("Driver Required",DRVREQ),("Vehicle Type",VEHTYPE)]):
        head_cell(ws.cell(26,32+j),h,GREEN)
        for i,v in enumerate(items):
            c=ws.cell(27+i,32+j,v); c.font=F(); c.border=BOX; c.fill=fill(LBLUE)
    name(wb,"lstApproval",f"Setup!$AF$27:$AF${26+len(APPROVAL)}"); name(wb,"lstDrvReq",f"Setup!$AG$27:$AG${26+len(DRVREQ)}"); name(wb,"lstVehType",f"Setup!$AH$27:$AH${26+len(VEHTYPE)}")
    # filter helper lists ("All" + items)
    for col,h,tbl in [(25,"Filter: FY","tblFY[FY]"),(27,"Filter: Department","tblDepartments[Department]"),(28,"Filter: Driver","tblDrivers[Driver Name]"),(29,"Filter: Vehicle","tblVehicles[Vehicle No]"),(30,"Filter: Status","tblStatus[Status]")]:
        head_cell(ws.cell(26,col),h,BLUE); ws.cell(27,col,"All").font=F()
        cl=L(col)
        for k in range(2,42):
            ws.cell(26+k,col).value=f'=IFERROR(INDEX({tbl},ROWS({cl}$28:{cl}{26+k})),"")'; ws.cell(26+k,col).font=F(9,False,GREY)
        key={25:"FY",27:"Dept",28:"Drv",29:"Veh",30:"Status"}[col]
        name(wb,f"lstFl_{key}",f"Setup!${cl}$27:INDEX(Setup!${cl}$27:${cl}$80,1+COUNTA({tbl}))")
    head_cell(ws.cell(26,26),"Filter: Month",BLUE); ws.cell(27,26,"All").font=F()
    for k in range(12): ws.cell(28+k,26).value=f"=V{27+k}"; ws.cell(28+k,26).font=F(9,False,GREY)
    name(wb,"lstFl_Month","Setup!$Z$27:$Z$39")
    name(wb,"lstDept","tblDepartments[Department]"); name(wb,"lstPurpose","tblPurpose[Purpose Category]"); name(wb,"lstDriver","tblDrivers[Driver Name]")
    name(wb,"lstVeh","tblVehicles[Vehicle No]"); name(wb,"lstStatus","tblStatus[Status]")
    ws.sheet_properties.tabColor="7F8C8D"

    # ====================== BOOKING RECORDS ======================
    ws=wsR; banner(ws,"BOOKING RECORDS - CENTRAL DATABASE","Every submitted booking is appended here and never overwritten. Sheet is protected: records are written by the Office Scripts only.",12)
    ws["C3"]=(f'="Records: "&COUNTA({C("Booking Ref")})&"   |   Counted trips: "&COUNTIF({C("Counts")},"Yes")&"   |   Pending: "&COUNTIF({C("Booking Status")},"Pending")&"   |   Rows with data issues: "&Setup!$C$18')
    ws["C3"].font=F(10,True,DBLUE)
    ws["C4"]="Navy header = entered data · Green header = calculated columns (locked formulas)"; ws["C4"].font=F(9,False,GREY,True)
    allc=COLS_IN+[c[0] for c in CALC]
    for j,h in enumerate(allc,1):
        head_cell(ws.cell(HDR,j),h, DBLUE if j<=NIN else DGREEN, 9)
        ws.column_dimensions[L(j)].width = IN_W.get(h) or next(c[1] for c in CALC if c[0]==h)
    ws.row_dimensions[HDR].height=32
    nrows=max(1,len(rows)); last=HDR+nrows
    for i,r in enumerate(rows):
        rr=FIRST+i
        for j,v in enumerate(row_values(r),1):
            c=ws.cell(rr,j,v if v!="" else None); c.font=F(9)
            if COLS_IN[j-1] in IN_F: c.number_format=IN_F[COLS_IN[j-1]]
        for j,(n,w,nf,f) in enumerate(CALC,NIN+1):
            c=ws.cell(rr,j,f); c.font=F(9); c.number_format=nf
    if not rows:
        for j,(n,w,nf,f) in enumerate(CALC,NIN+1): ws.cell(FIRST,j,f).font=F(9)
    t=Table(displayName=T,ref=f"A{HDR}:{L(NCOL)}{last}")
    t.tableStyleInfo=TableStyleInfo(name="TableStyleLight9",showRowStripes=True)
    t._initialise_columns()
    for col,h in zip(t.tableColumns,allc): col.name=h
    for col,(n,w,nf,f) in zip(t.tableColumns[NIN:],CALC): col.calculatedColumnFormula=TableFormula(attr_text=f[1:])
    ws.add_table(t); ws.freeze_panes=f"D{FIRST}"
    ws.conditional_formatting.add(f"{L(allc.index('Booking Status')+1)}{FIRST}:{L(allc.index('Booking Status')+1)}2000",CellIsRule(operator="equal",formula=['"Completed"'],fill=fill("C6E0B4")))
    sc=f"{L(allc.index('Booking Status')+1)}{FIRST}:{L(allc.index('Booking Status')+1)}2000"
    for s,col in [("Approved",MBLUE),("Pending","FFE699"),("Cancelled","D9D9D9"),("Rejected","F4B6B6")]:
        ws.conditional_formatting.add(sc,CellIsRule(operator="equal",formula=[f'"{s}"'],fill=fill(col)))
    dc=f"{L(allc.index('Data Check')+1)}{FIRST}:{L(allc.index('Data Check')+1)}2000"
    ws.conditional_formatting.add(dc,FormulaRule(formula=[f'AND({L(allc.index("Data Check")+1)}{FIRST}<>"OK",{L(allc.index("Data Check")+1)}{FIRST}<>"")'],fill=fill("F8D7D4"),font=Font(name="Arial",bold=True,color=RED)))
    ws.conditional_formatting.add(dc,CellIsRule(operator="equal",formula=['"OK"'],font=Font(name="Arial",color=DGREEN)))
    ws.sheet_properties.tabColor=BLUE

    # ====================== BOOKING FORM ======================
    ws=wsF; banner(ws,"GWT NEPAL - TRANSPORT BOOKING FORM","Transport Services · Vehicle Demand Book · fill the light-blue cells, then press SUBMIT BOOKING",6)
    for col,w in zip("ABCDEF",[6,27,32,2,27,32]): ws.column_dimensions[col].width=w
    ws["B3"]="Next booking reference"; ws["B3"].font=F(9,False,GREY)
    ws["C3"]=f'=pPrefix&"-"&TEXT(TODAY(),"yyyymm")&"-"&TEXT(MAX({C("Seq No")})+1,"0000")'; ws["C3"].font=F(11,True,GREEN)
    name(wb,"fm_NextRef","'Booking Form'!$C$3")
    btn=[("B5","SUBMIT BOOKING",GREEN),("C5","CLEAR FORM",BLUE),("E5","VIEW BOOKINGS",DBLUE)]
    ws.row_dimensions[5].height=30
    for a,txt,col in btn:
        c=ws[a]; c.value=txt; c.font=F(11,True,WHITE); c.fill=fill(col); c.alignment=CENTER; c.border=Border(left=Side(style="medium",color=WHITE),right=Side(style="medium",color=WHITE),top=Side(style="medium",color=WHITE),bottom=Side(style="medium",color="000000"))
    ws["E5"].hyperlink=Hyperlink(ref="E5",location="'Booking Records'!A5",display="VIEW BOOKINGS")
    ws["E5"].font=F(11,True,WHITE); ws["E5"].alignment=CENTER
    ws["F5"]="Buttons 1-2: Automate ▸ Add button ▸ SubmitBooking / ClearForm"; ws["F5"].font=F(8,False,GREY,True); ws["F5"].alignment=Alignment(wrap_text=True,vertical="center")
    ws["B7"]="Form check"; ws["B7"].font=F(10,True)
    ws.merge_cells("C7:F7"); ws.row_dimensions[7].height=34
    ws["B8"]="Last action"; ws["B8"].font=F(10,True); ws.merge_cells("C8:F8")
    fields=[ # row,label,name,type,col
     (10,"Requester name *","fm_Name","C"),(10,"Department *","fm_Dept","F"),
     (11,"Email *","fm_Email","C"),(11,"Mobile no.","fm_Mobile","F"),
     (14,"Purpose category *","fm_PurposeCat","C"),(14,"Vehicle type required *","fm_VehType","F"),
     (15,"Purpose / details *","fm_Purpose","C"),
     (16,"Departure date *","fm_DepDate","C"),(16,"Departure time *","fm_DepTime","F"),
     (17,"Return date *","fm_RetDate","C"),(17,"Return time *","fm_RetTime","F"),
     (18,"From (departure station) *","fm_From","C"),(18,"To (destination) *","fm_To","F"),
     (19,"Via / route notes","fm_Via","C"),
     (22,"No. of passengers *","fm_Pax","C"),(22,"Driver required *","fm_DriverReq","F"),
     (23,"Passenger names","fm_PaxNames","C"),
     (27,"Assigned vehicle","fm_Veh","C"),(27,"Approval decision","fm_Appr","F"),
     (28,"Driver 1","fm_Driver1","C"),(28,"Approved by","fm_ApprBy","F"),
     (29,"Driver 2 (optional)","fm_Driver2","C"),(29,"Approval date","fm_ApprDate","F"),
     (30,"Booking status","fm_Status","C"),(30,"Trip KM (after trip)","fm_KM","F"),
     (31,"Remarks","fm_Remarks","C"),(33,"Update existing booking: Booking Ref","fm_UpdateRef","C")]
    full={"fm_Purpose","fm_Via","fm_PaxNames","fm_Remarks"}
    for sec,rw in [("A.  REQUESTER DETAILS",9),("B.  TRIP DETAILS",13),("C.  PASSENGERS, VEHICLE & DRIVER REQUIREMENT",21),("D.  APPROVAL, ASSIGNMENT & REMARKS  (Transport Admin)",26)]:
        sect(ws,rw,2,6,sec, GREEN if rw==26 else BLUE)
    for r,lab,nm,col in fields:
        lc = "B" if col=="C" else "E"
        ws[f"{lc}{r}"]=lab; ws[f"{lc}{r}"].font=F(10,True,DBLUE); ws[f"{lc}{r}"].alignment=Alignment(vertical="center",wrap_text=True)
        c=ws[f"{col}{r}"]; c.fill=fill(LGREEN if r>=26 else LBLUE); c.border=BOX; c.protection=UNLOCK; c.font=F(10,False,"000000"); c.alignment=Alignment(vertical="center",wrap_text=True,horizontal="left")
        if nm in full:
            for cc in "DEF": ws[f"{cc}{r}"].border=BOX; ws[f"{cc}{r}"].fill=fill(LGREEN if r>=26 else LBLUE)
            ws.merge_cells(f"C{r}:F{r}")
        name(wb,nm,f"'Booking Form'!${col}${r}")
        ws.row_dimensions[r].height=22
    ws.row_dimensions[15].height=36; ws.row_dimensions[23].height=30; ws.row_dimensions[31].height=36
    for nm in ("fm_DepDate","fm_RetDate","fm_ApprDate"): ws[wb.defined_names[nm].attr_text.split("!")[1].replace("$","")].number_format="dd-mmm-yyyy"
    for nm in ("fm_DepTime","fm_RetTime"): ws[wb.defined_names[nm].attr_text.split("!")[1].replace("$","")].number_format="hh:mm"
    ws["C27"].value=None; ws["F27"]="Pending"; ws["C30"]="Pending"; ws["F27"].value="Pending"
    # calculated
    ws["B24"]="Travel days (incl. both dates)"; ws["B24"].font=F(10,True,DBLUE)
    ws["C24"]='=IF(AND(ISNUMBER(fm_DepDate),ISNUMBER(fm_RetDate),fm_RetDate>=fm_DepDate),fm_RetDate-fm_DepDate+1,"")'
    ws["E24"]="Booking reference (auto)"; ws["E24"].font=F(10,True,DBLUE); ws["F24"]="=fm_NextRef"
    for a in ("C24","F24"): ws[a].font=F(11,True,GREEN); ws[a].fill=fill(LGREY); ws[a].border=BOX; ws[a].alignment=Alignment(horizontal="left",vertical="center")
    ws["C24"].number_format='0" day(s)"'
    ws["B34"]="Admin: enter the Booking Ref above, fill section D, then run the UpdateBooking script. 'LoadBooking' pulls an existing record into this form."; ws["B34"].font=F(9,False,GREY,True)
    ws["B35"]="* required.  Blue = requester inputs · Green = admin inputs · Grey = automatic. Status 'Cancelled' and 'Rejected' bookings never count toward travel totals."; ws["B35"].font=F(9,False,GREY,True)
    miss=('=IF(AND(fm_Name<>"",fm_Dept<>"",fm_Email<>"",fm_PurposeCat<>"",fm_Purpose<>"",fm_VehType<>"",ISNUMBER(fm_DepDate),ISNUMBER(fm_DepTime),ISNUMBER(fm_RetDate),ISNUMBER(fm_RetTime),fm_From<>"",fm_To<>"",ISNUMBER(fm_Pax),fm_DriverReq<>"",ISERROR(FIND("@",fm_Email))=FALSE,IF(AND(ISNUMBER(fm_DepDate),ISNUMBER(fm_RetDate)),fm_RetDate>=fm_DepDate,FALSE)),"✔ Ready to submit",'
        '"✖ Check: "&IF(fm_Name="","name; ","")&IF(fm_Dept="","department; ","")&IF(OR(fm_Email="",ISERROR(FIND("@",fm_Email))),"valid email; ","")&IF(fm_PurposeCat="","purpose category; ","")&IF(fm_Purpose="","purpose details; ","")&IF(fm_VehType="","vehicle type; ","")'
        '&IF(NOT(ISNUMBER(fm_DepDate)),"departure date; ","")&IF(NOT(ISNUMBER(fm_DepTime)),"departure time; ","")&IF(NOT(ISNUMBER(fm_RetDate)),"return date; ","")&IF(NOT(ISNUMBER(fm_RetTime)),"return time; ","")&IF(AND(ISNUMBER(fm_DepDate),ISNUMBER(fm_RetDate),fm_RetDate<fm_DepDate),"return is before departure; ","")'
        '&IF(fm_From="","from; ","")&IF(fm_To="","to; ","")&IF(NOT(ISNUMBER(fm_Pax)),"passengers; ","")&IF(fm_DriverReq="","driver requirement; ",""))')
    ws["C7"]=miss; name(wb,"fm_Check","'Booking Form'!$C$7")
    ws["C7"].font=F(10,True); ws["C7"].alignment=Alignment(wrap_text=True,vertical="center"); ws["C8"].font=F(10,False,GREY,True); ws["C8"].protection=UNLOCK; name(wb,"fm_Msg","'Booking Form'!$C$8")
    ws.conditional_formatting.add("C7",FormulaRule(formula=['LEFT($C$7,1)="✔"'],fill=fill("C6E0B4"),font=Font(name="Arial",bold=True,color=DGREEN)))
    ws.conditional_formatting.add("C7",FormulaRule(formula=['LEFT($C$7,1)<>"✔"'],fill=fill("FFE699"),font=Font(name="Arial",bold=True,color="7F6000")))
    # validations
    def dv(rng,**kw):
        d=DataValidation(allow_blank=True,showErrorMessage=True,**kw); d.error="Please pick a valid entry."; ws.add_data_validation(d); [d.add(x) for x in rng.split()]
    A=lambda n: wb.defined_names[n].attr_text.split("!")[1].replace("$","")
    dv(A("fm_Dept"),type="list",formula1="=lstDept"); dv(A("fm_PurposeCat"),type="list",formula1="=lstPurpose")
    dv(A("fm_VehType"),type="list",formula1="=lstVehType"); dv(A("fm_DriverReq"),type="list",formula1="=lstDrvReq")
    dv(A("fm_Veh"),type="list",formula1="=lstVeh"); dv(A("fm_Driver1"),type="list",formula1="=lstDriver"); dv(A("fm_Driver2"),type="list",formula1="=lstDriver")
    dv(A("fm_Appr"),type="list",formula1="=lstApproval"); dv(A("fm_Status"),type="list",formula1="=lstStatus")
    dv(f'{A("fm_DepDate")} {A("fm_RetDate")} {A("fm_ApprDate")}',type="date",operator="greaterThan",formula1="43831")
    dv(f'{A("fm_DepTime")} {A("fm_RetTime")}',type="time",operator="between",formula1="0",formula2="0.999988")
    dv(A("fm_Pax"),type="whole",operator="between",formula1="1",formula2="60")
    dv(A("fm_KM"),type="whole",operator="between",formula1="0",formula2="20000")
    ws.sheet_properties.tabColor=GREEN

    # ====================== helper for summary sheets ======================
    def summary_sheet(ws, kind):
        isD = kind=="driver"; nrow = nD if isD else nV
        ent = "Driver" if isD else "Vehicle"
        names = "tblDrivers[Driver Name]" if isD else "tblVehicles[Vehicle No]"
        banner(ws,f"{ent.upper()} SUMMARY","Counted statuses only (see Setup ▸ Status: Approved & Completed). Cancelled / Rejected / Pending are excluded from travel totals."+(" Two drivers per booking supported." if isD else ""),16)
        ws.column_dimensions["A"].width=6; ws.column_dimensions["B"].width=24
        for c in range(3,17): ws.column_dimensions[L(c)].width=11.5
        ws.column_dimensions["C"].width=13
        ws["B4"]="Financial year"; ws["B4"].font=F(10,True,DBLUE)
        ws.merge_cells("C4:D4"); c=ws["C4"]; c.value=fy_default; c.fill=fill(LBLUE); c.border=BOX; c.font=F(11,True,BLUE); c.protection=UNLOCK; c.alignment=CENTER
        nm="dsFY" if isD else "vsFY"; name(wb,nm,f"'{ws.title}'!$C$4")
        d=DataValidation(type="list",formula1="=lstFY",allow_blank=False); ws.add_data_validation(d); d.add("C4")
        ws["E4"]="FY start"; ws["F4"]=f'=INDEX(tblFY[Start],MATCH({nm},tblFY[FY],0))'; ws["G4"]="FY end"; ws["H4"]=f'=INDEX(tblFY[End],MATCH({nm},tblFY[FY],0))'
        for a in ("E4","G4"): ws[a].font=F(9,False,GREY); ws[a].alignment=Alignment(horizontal="right")
        for a in ("F4","H4"): ws[a].number_format="dd-mmm-yy"; ws[a].font=F(10,True)
        fS,fE="$F$4","$H$4"
        rowsA=8; rowsB=rowsA+nrow+1+3
        # --- A: overview
        sect(ws,6,2,12,f"A.  {ent.upper()} OVERVIEW  (all-time and selected FY)")
        hdrs=[ent,"Type" if not isD else "Driver Type","All-time trips","All-time days","Avg days / trip","Cancelled / not counted","FY trips","FY travel days"]+(["FY share of days"] if isD else ["FY utilisation %"])+["Last trip"]
        for j,h in enumerate(hdrs): head_cell(ws.cell(7,2+j),h,DBLUE,9)
        ws.row_dimensions[7].height=30
        a0=8; a1=a0+nrow-1; tot=a1+1
        # section positions
        bHead=tot+4; b0=bHead+2; b1=b0+nrow-1; bT=b1+1
        cHead=bT+3; c0=cHead+2; c1=c0+nrow-1; cT=c1+1
        dHead=cT+3; d0=dHead+4; d1=d0+nrow-1; dT=d1+1
        eHead=dT+3; e0=eHead+4; e1=e0+nrow-1; eT=e1+1
        ent_cols = ("Driver 1","Driver 2") if isD else ("Assigned Vehicle",)
        def match_expr(nm_ref):
            return (f'(({C("Driver 1")}={nm_ref})+({C("Driver 2")}={nm_ref}))' if isD else f'({C("Assigned Vehicle")}={nm_ref})')
        def cntifs(nm_ref,extra):
            return "+".join(f'COUNTIFS({C(c)},{nm_ref},{C("Counts")},"Yes"{extra})' for c in ent_cols)
        def sumifs(nm_ref,sumcol,extra=""):
            return "+".join(f'SUMIFS({C(sumcol)},{C(c)},{nm_ref},{C("Counts")},"Yes"{extra})' for c in ent_cols)
        for i in range(nrow):
            r=a0+i; n=f"$B{r}"
            ws.cell(r,2).value=f'=IFERROR(INDEX({names},ROWS(B${a0}:B{r})),"")'
            ws.cell(r,3).value=f'=IFERROR(INDEX({"tblDrivers[Driver Type]" if isD else "tblVehicles[Vehicle Type]"},ROWS(B${a0}:B{r})),"")'
            ws.cell(r,4).value=f'=IF({n}="",0,{cntifs(n,"")})'
            ws.cell(r,5).value=f'=IF({n}="",0,{sumifs(n,"Travel Days")})'
            ws.cell(r,6).value=f'=IF(D{r}=0,0,E{r}/D{r})'
            ws.cell(r,7).value=f'=IF({n}="",0,'+"+".join(f'COUNTIFS({C(c)},{n},{C("Counts")},"No")' for c in ent_cols)+')'
            ws.cell(r,8).value=f'=IF({n}="",0,{cntifs(n,f",{C("Departure Date")},"+chr(34)+">="+chr(34)+f"&{fS},{C("Departure Date")},"+chr(34)+"<="+chr(34)+f"&{fE}")})'
            ws.cell(r,9).value=f'=O{b0+i}'
            ws.cell(r,10).value=(f'=IF(I${tot}=0,0,I{r}/I${tot})' if isD else f'=IF({fE}-{fS}+1=0,0,I{r}/({fE}-{fS}+1))')
            ws.cell(r,11).value=f'=IF({n}="",0,SUMPRODUCT(MAX({match_expr(n)}*({C("Counts")}="Yes")*{C("Return Date")})))'
            for c,nf in zip(range(2,12),["@","@","0","0","0.0","0","0","0","0.0%","dd-mmm-yy;;\"-\""]):
                ws.cell(r,c).number_format=nf; ws.cell(r,c).font=F(); ws.cell(r,c).border=BOX
                if c>3: ws.cell(r,c).alignment=Alignment(horizontal="center")
        ws.cell(tot,2).value="TOTAL"
        for c in (4,5,7,8,9): ws.cell(tot,c).value=f"=SUM({L(c)}{a0}:{L(c)}{a1})"
        ws.cell(tot,6).value=f"=IF(D{tot}=0,0,E{tot}/D{tot})"
        ws.cell(tot,10).value=(f"=SUM(J{a0}:J{a1})" if isD else f'=IF(({fE}-{fS}+1)*{nrow}=0,0,I{tot}/(({fE}-{fS}+1)*{nrow}))')
        for c in range(2,12):
            x=ws.cell(tot,c); x.font=F(10,True,WHITE); x.fill=fill(GREEN); x.border=BOX; x.alignment=Alignment(horizontal="center" if c>2 else "left")
            x.number_format=["@","@","0","0","0.0","0","0","0","0.0%","@"][c-2]
        # --- reconciliation (row 4, right side)
        ws["J4"]="Cross-check"; ws["J4"].font=F(9,True,GREY); ws["J4"].alignment=Alignment(horizontal="right")
        ledgerFY = f'SUMPRODUCT(({C("Counts")}="Yes")*{C("Drivers Assigned") if isD else "1"}*{OVL(fS,fE)})' if isD else f'SUMPRODUCT(({C("Counts")}="Yes")*({C("Assigned Vehicle")}<>"")*{OVL(fS,fE)})'
        ws.merge_cells("K4:P4")
        ledgerAll = f'SUM({C("Driver Days")})' if isD else f'SUMIFS({C("Travel Days")},{C("Counts")},"Yes",{C("Assigned Vehicle")},"<>")'
        ws["K4"]=(f'=IF(AND(ABS(I{tot}-{ledgerFY})<0.5,ABS(E{tot}-{ledgerAll})<0.5),"✔ Reconciled with Booking Records  (FY "&I{tot}&" days · all-time "&E{tot}&" days)",'
                  f'"✖ Mismatch vs Booking Records: FY "&I{tot}&" vs "&ROUND({ledgerFY},0)&" · all-time "&E{tot}&" vs "&ROUND({ledgerAll},0)&" - check names missing from Setup lists")')
        # simpler & exact all-time check handled below in cell Q?
        ws["K4"].font=F(9,True); ws["K4"].alignment=Alignment(vertical="center")
        ws.conditional_formatting.add("K4",FormulaRule(formula=['LEFT($K$4,1)="✔"'],font=Font(name="Arial",bold=True,color=DGREEN),fill=fill(LGREEN)))
        ws.conditional_formatting.add("K4",FormulaRule(formula=['LEFT($K$4,1)<>"✔"'],font=Font(name="Arial",bold=True,color=RED),fill=fill("F8D7D4")))
        # --- B: monthly days
        def month_block(head,title,r0,r1,rT,mode,fmt):
            sect(ws,head,2,15,title)
            hr=head+1
            head_cell(ws.cell(hr,2),ent,DBLUE,9)
            for k in range(12):
                c=ws.cell(hr,3+k)
                c.value=(f"={fS}" if k==0 else f"=EDATE({L(2+k)}{hr},1)") if mode!="link" else f"={L(3+k)}${b0-1}"
                head_cell(c,c.value,DBLUE,9); c.number_format="mmm-yy"
            head_cell(ws.cell(hr,15),"FY total" if mode!="util" else "FY average",DGREEN,9)
            for i in range(nrow):
                r=r0+i; n=f"$B{r}"
                ws.cell(r,2).value=f"=$B{a0+i}"
                for k in range(12):
                    col=L(3+k); S=f"{col}${hr}"; E=f"EOMONTH({col}${hr},0)"
                    if mode=="days":
                        f=f'=IF({n}="",0,SUMPRODUCT({match_expr(n)}*({C("Counts")}="Yes")*{OVL(S,E)}))'
                    elif mode=="trips":
                        f=f'=IF({n}="",0,'+"+".join(f'COUNTIFS({C(c)},{n},{C("Counts")},"Yes",{C("Departure Date")},">="&{S},{C("Departure Date")},"<="&{E})' for c in ent_cols)+')'
                    else: # util
                        f=f'=IF({E}-{S}+1=0,0,{col}{b0+i}/({E}-{S}+1))'
                    ws.cell(r,3+k).value=f
                ws.cell(r,15).value=(f"=SUM(C{r}:N{r})" if mode!="util" else f'=IF(O{b0+i}=0,0,O{b0+i}/({fE}-{fS}+1))')
                for c in range(2,16):
                    x=ws.cell(r,c); x.font=F(); x.border=BOX; x.number_format=fmt if c>2 else "@"
                    if c>2: x.alignment=Alignment(horizontal="center")
                ws.cell(r,15).font=F(10,True)
            ws.cell(rT,2).value="TOTAL" if mode!="util" else "FLEET AVERAGE"
            for k in range(13):
                col=L(3+k)
                if mode!="util": ws.cell(rT,3+k).value=f"=SUM({col}{r0}:{col}{r1})"
                else:
                    if k<12: ws.cell(rT,3+k).value=f'=IF(EOMONTH({col}${hr},0)-{col}${hr}+1=0,0,{col}{bT}/(({"EOMONTH("+col+"$"+str(hr)+",0)"}-{col}${hr}+1)*{nrow}))'
                    else: ws.cell(rT,15).value=f'=IF(({fE}-{fS}+1)*{nrow}=0,0,O{bT}/(({fE}-{fS}+1)*{nrow}))'
            for c in range(2,16):
                x=ws.cell(rT,c); x.font=F(10,True,WHITE); x.fill=fill(GREEN); x.border=BOX; x.number_format=fmt if c>2 else "@"; x.alignment=Alignment(horizontal="center" if c>2 else "left")
            rng=f"C{r0}:N{r1}"
            ws.conditional_formatting.add(rng,ColorScaleRule(start_type="num",start_value=0,start_color="FFFFFF",end_type="max",end_color="63BE7B" if mode!="util" else "5B9BD5"))
        month_block(bHead,f'B.  MONTHLY TRAVEL DAYS - calendar days incl. departure & return, split across months',b0,b1,bT,"days","0;-0;\"-\"")
        month_block(cHead,"C.  MONTHLY TRIPS - counted by departure month",c0,c1,cT,"trips","0;-0;\"-\"")
        # --- annual blocks
        def annual(head,title,r0,r1,rT,what,fmt):
            sect(ws,head,2,10,title)
            head_cell(ws.cell(head+1,2),"Financial year",DBLUE,9); ws.cell(head+2,2,"from").font=F(8,False,GREY,True); ws.cell(head+3,2,"to").font=F(8,False,GREY,True)
            for k in range(6):
                col=L(3+k)
                head_cell(ws.cell(head+1,3+k),f"=INDEX(tblFY[FY],{k+1})",DBLUE,9)
                for rr,key in ((head+2,"Start"),(head+3,"End")):
                    x=ws.cell(rr,3+k,f"=INDEX(tblFY[{key}],{k+1})"); x.number_format="dd-mmm-yy"; x.font=F(8,False,GREY); x.alignment=Alignment(horizontal="center")
            head_cell(ws.cell(head+1,9),"Sum of FYs",DGREEN,9); head_cell(ws.cell(head+1,10),"All-time (ledger)",DGREEN,9)
            for i in range(nrow):
                r=r0+i; n=f"$B{r}"; ws.cell(r,2).value=f"=$B{a0+i}"
                for k in range(6):
                    col=L(3+k); S=f"{col}${head+2}"; E=f"{col}${head+3}"
                    if what=="days": f=f'=IF({n}="",0,SUMPRODUCT({match_expr(n)}*({C("Counts")}="Yes")*{OVL(S,E)}))'
                    elif what=="trips": f=f'=IF({n}="",0,'+"+".join(f'COUNTIFS({C(c)},{n},{C("Counts")},"Yes",{C("Departure Date")},">="&{S},{C("Departure Date")},"<="&{E})' for c in ent_cols)+')'
                    else: f=f'=IF({E}-{S}+1=0,0,{col}{d0+i}/({E}-{S}+1))'
                    ws.cell(r,3+k).value=f
                ws.cell(r,9).value=f"=SUM(C{r}:H{r})" if what!="util" else f'=IF(SUM(C{d0+i}:H{d0+i})=0,0,SUM(C{d0+i}:H{d0+i})/(SUM(C${head+3}:H${head+3})-SUM(C${head+2}:H${head+2})+6))'
                ws.cell(r,10).value={"days":f"=E{a0+i}","trips":f"=D{a0+i}","util":f'=I{r}'}[what]
                for c in range(2,11):
                    x=ws.cell(r,c); x.font=F(); x.border=BOX; x.number_format=fmt if c>2 else "@"
                    if c>2: x.alignment=Alignment(horizontal="center")
            ws.cell(rT,2).value="TOTAL" if what!="util" else "FLEET AVERAGE"
            for k in range(8):
                col=L(3+k)
                if what!="util": ws.cell(rT,3+k).value=f"=SUM({col}{r0}:{col}{r1})"
                else:
                    if k<6: ws.cell(rT,3+k).value=f'=IF(({col}${head+3}-{col}${head+2}+1)*{nrow}=0,0,{col}{dT}/(({col}${head+3}-{col}${head+2}+1)*{nrow}))'
                    else: ws.cell(rT,3+k).value=f"=AVERAGE({L(3+k)}{r0}:{L(3+k)}{r1})"
            for c in range(2,11):
                x=ws.cell(rT,c); x.font=F(10,True,WHITE); x.fill=fill(GREEN); x.border=BOX; x.number_format=fmt if c>2 else "@"; x.alignment=Alignment(horizontal="center" if c>2 else "left")
            ws.conditional_formatting.add(f"C{r0}:H{r1}",ColorScaleRule(start_type="num",start_value=0,start_color="FFFFFF",end_type="max",end_color="63BE7B" if what!="util" else "5B9BD5"))
        annual(dHead,"D.  ANNUAL TRAVEL DAYS by financial year",d0,d1,dT,"days","0;-0;\"-\"")
        annual(eHead,"E.  ANNUAL TRIPS (by departure date) by financial year",e0,e1,eT,"trips","0;-0;\"-\"")
        if not isD:
            fHead=eT+3; f0=fHead+4; f1=f0+nrow-1; fT=f1+1
            annual(fHead,"F.  ANNUAL UTILISATION % (travel days ÷ calendar days in FY)",f0,f1,fT,"util","0.0%")
            ws.cell(fT,10).value=f"=AVERAGE(J{f0}:J{f1})"
        # cross-check annual
        ws["B3"]=f'=IF(ABS(SUM(E{dHead+4}:H{dHead+4}) )>=0,"","")'  # placeholder clear
        ws["B3"]=None
        ws.conditional_formatting.add(f"J{a0}:J{a1}",DataBarRule(start_type="num",start_value=0,end_type="num",end_value=1 if not isD else None,color="63BE7B") if not isD else DataBarRule(start_type="num",start_value=0,end_type="max",color="63BE7B"))
        ws.freeze_panes="C6"
        ws.protection.sheet=True; ws.protection.password=PW; ws.protection.autoFilter=False; ws.protection.formatColumns=False
        ws.sheet_properties.tabColor=GREEN if isD else BLUE
        return dict(a0=a0,tot=tot,b0=b0,bT=bT,c0=c0,d0=d0,e0=e0)
    # lstFY for FY selectors
    name(wb,"lstFY","tblFY[FY]")
    posD=summary_sheet(wsD,"driver"); posV=summary_sheet(wsV,"vehicle")

    # ====================== DASHBOARD ======================
    ws=wsM; banner(ws,"GWT NEPAL - TRANSPORT MANAGEMENT DASHBOARD","Interactive: change any filter below - every KPI and chart recalculates. Data source: Booking Records.",14)
    ws.column_dimensions["A"].width=6; ws.column_dimensions["N"].width=3
    for c in range(2,14): ws.column_dimensions[L(c)].width=12
    ws["B3"]=('="View:  "&selFY&IF(AND(selFY<>"All",selMonth<>"All"),"  ·  "&selMonth,"")&"   |   "&TEXT(IF(selFY="All",MIN(tblBookings[Departure Date]),WinStart),"dd-mmm-yy")&"  to  "&TEXT(IF(selFY="All",MAX(tblBookings[Return Date]),WinEnd),"dd-mmm-yy")&"   |   Dept: "&selDept&"  ·  Driver: "&selDrv&"  ·  Vehicle: "&selVeh&"  ·  Status: "&selStat')
    ws["B3"].font=F(10,True,DBLUE)
    flt=[("B","FINANCIAL YEAR","selFY","lstFl_FY",filters["FY"]),("D","MONTH (of FY)","selMonth","lstFl_Month",filters["Month"]),("F","DEPARTMENT","selDept","lstFl_Dept",filters["Dept"]),
         ("H","DRIVER","selDrv","lstFl_Drv",filters["Drv"]),("J","VEHICLE","selVeh","lstFl_Veh",filters["Veh"]),("L","BOOKING STATUS","selStat","lstFl_Status",filters["Stat"])]
    for col,lab,nm,lst,val in flt:
        c2=L(ord(col)-64+1)
        ws.merge_cells(f"{col}5:{c2}5"); ws.merge_cells(f"{col}6:{c2}6")
        ws[f"{col}5"]=lab; ws[f"{col}5"].font=F(8,True,GREY); ws[f"{col}5"].alignment=Alignment(horizontal="left")
        x=ws[f"{col}6"]; x.value=val; x.font=F(11,True,BLUE); x.fill=fill(LBLUE); x.alignment=CENTER; x.protection=UNLOCK
        for cc in (col,c2): ws[f"{cc}6"].border=Border(left=Side(style="medium",color=BLUE) if cc==col else None,right=Side(style="medium",color=BLUE) if cc==c2 else None,top=Side(style="medium",color=BLUE),bottom=Side(style="medium",color=BLUE))
        name(wb,nm,f"'Management Dashboard'!${col}$6")
        d=DataValidation(type="list",formula1=f"={lst}",allow_blank=False,showErrorMessage=True); ws.add_data_validation(d); d.add(f"{col}6")
    ws.row_dimensions[6].height=26
    ws["B7"]='=IF(AND(selFY="All",selMonth<>"All"),"⚠ Month filter needs a single financial year - it is ignored while FY = All.","Tip: Month works within the chosen FY · Pending/Cancelled/Rejected cards ignore the Status filter · Days are split across months by calendar overlap.")'
    ws["B7"].font=F(8,False,GREY,True)
    # chart data blocks (defined first so KPIs can reference them)
    cd=146
    FM="Flt Main"; FS="Flt Status"; IW="In Window"
    base=f'{C(FM)},1,{C(IW)},1'
    # monthly (rows cd+1 .. cd+12)
    sect(ws,cd-1,2,13,"CHART DATA (live formulas - feeds the charts above; do not edit)",GREY)
    head_cell(ws.cell(cd,2),"Month",DBLUE,9)
    for j in range(nS): head_cell(ws.cell(cd,3+j),f"=INDEX(tblStatus[Status],{j+1})",DBLUE,9)
    head_cell(ws.cell(cd,3+nS),"Total",DBLUE,9)
    for k in range(12):
        r=cd+1+k; ws.cell(r,2).value=f"=INDEX(lstMonths,{k+1})"
        for j in range(nS):
            col=L(3+j)
            ws.cell(r,3+j).value=(f'=IF(OR(selStat="All",selStat={col}${cd}),IF(selFY="All",COUNTIFS({C(FM)},1,{C("Dep Mon No")},INDEX(Setup!$W$27:$W$38,{k+1}),{C("Booking Status")},{col}${cd}),'
                                   f'COUNTIFS({C(FM)},1,{C("Dep Mon No")},INDEX(Setup!$W$27:$W$38,{k+1}),{C("FY")},selFY,{C("Booking Status")},{col}${cd})),0)')
        ws.cell(r,3+nS).value=f"=SUM(C{r}:{L(2+nS)}{r})"
    mon0,mon1=cd+1,cd+12
    # driver block
    dh=cd+15; head_cell(ws.cell(dh,2),"Driver",DBLUE,9); head_cell(ws.cell(dh,3),"Trips",DBLUE,9); head_cell(ws.cell(dh,4),"Travel days",DBLUE,9); head_cell(ws.cell(dh,5),"Completed days",DBLUE,9); head_cell(ws.cell(dh,6),"Approved days",DBLUE,9)
    for i in range(nD):
        r=dh+1+i; n=f"$B{r}"
        ws.cell(r,2).value=f'=IFERROR(INDEX(tblDrivers[Driver Name],{i+1}),"")'
        gate=f'IF(OR({n}="",AND(selDrv<>"All",{n}<>selDrv)),0,'
        ws.cell(r,3).value=f'={gate}COUNTIFS({C(FM)},1,{C(FS)},1,{C(IW)},1,{C("Counts")},"Yes",{C("Driver 1")},{n})+COUNTIFS({C(FM)},1,{C(FS)},1,{C(IW)},1,{C("Counts")},"Yes",{C("Driver 2")},{n}))'
        ws.cell(r,4).value=f'={gate}SUMIFS({C("Days In Window")},{C(FM)},1,{C(FS)},1,{C("Driver 1")},{n})+SUMIFS({C("Days In Window")},{C(FM)},1,{C(FS)},1,{C("Driver 2")},{n}))'
        for cc,stt in ((5,"Completed"),(6,"Approved")):
            ws.cell(r,cc).value=f'={gate}SUMIFS({C("Days In Window")},{C(FM)},1,{C(FS)},1,{C("Booking Status")},"{stt}",{C("Driver 1")},{n})+SUMIFS({C("Days In Window")},{C(FM)},1,{C(FS)},1,{C("Booking Status")},"{stt}",{C("Driver 2")},{n}))'
    drv0,drv1=dh+1,dh+nD
    # vehicle block
    vh=drv1+3; 
    for j,h in enumerate(["Vehicle","Type","Trips","Travel days","Utilisation %","Completed days","Approved days"]): head_cell(ws.cell(vh,2+j),h,DBLUE,9)
    for i in range(nV):
        r=vh+1+i; n=f"$B{r}"
        ws.cell(r,2).value=f'=IFERROR(INDEX(tblVehicles[Vehicle No],{i+1}),"")'; ws.cell(r,3).value=f'=IFERROR(INDEX(tblVehicles[Vehicle Type],{i+1}),"")'
        ws.cell(r,4).value=f'=IF({n}="",0,COUNTIFS({C(FM)},1,{C(FS)},1,{C(IW)},1,{C("Counts")},"Yes",{C("Assigned Vehicle")},{n}))'
        ws.cell(r,5).value=f'=IF({n}="",0,SUMIFS({C("Days In Window")},{C(FM)},1,{C(FS)},1,{C("Assigned Vehicle")},{n}))'
        ws.cell(r,6).value=f'=IF(WinDays>0,E{r}/WinDays,0)'; ws.cell(r,6).number_format="0.0%"
        for cc,stt in ((7,"Completed"),(8,"Approved")):
            ws.cell(r,cc).value=f'=IF({n}="",0,SUMIFS({C("Days In Window")},{C(FM)},1,{C(FS)},1,{C("Booking Status")},"{stt}",{C("Assigned Vehicle")},{n}))'
    veh0,veh1=vh+1,vh+nV
    # department block
    dph=veh1+3; head_cell(ws.cell(dph,2),"Department",DBLUE,9); head_cell(ws.cell(dph,3),"Bookings",DBLUE,9)
    for i in range(nDep):
        r=dph+1+i; ws.cell(r,2).value=f'=IFERROR(INDEX(tblDepartments[Department],{i+1}),"")'
        ws.cell(r,3).value=f'=IF($B{r}="",0,COUNTIFS({C(FM)},1,{C(FS)},1,{C(IW)},1,{C("Department")},$B{r}))'
    dp0,dp1=dph+1,dph+nDep
    puh=dp1+3; head_cell(ws.cell(puh,2),"Purpose",DBLUE,9); head_cell(ws.cell(puh,3),"Bookings",DBLUE,9)
    for i in range(nP):
        r=puh+1+i; ws.cell(r,2).value=f'=IFERROR(INDEX(tblPurpose[Purpose Category],{i+1}),"")'
        ws.cell(r,3).value=f'=IF($B{r}="",0,COUNTIFS({C(FM)},1,{C(FS)},1,{C(IW)},1,{C("Purpose Category")},$B{r}))'
    pu0,pu1=puh+1,puh+nP
    sth=pu1+3; head_cell(ws.cell(sth,2),"Status",DBLUE,9); head_cell(ws.cell(sth,3),"Bookings",DBLUE,9)
    for i in range(nS):
        r=sth+1+i; ws.cell(r,2).value=f'=INDEX(tblStatus[Status],{i+1})'
        ws.cell(r,3).value=f'=COUNTIFS({C(FM)},1,{C(IW)},1,{C("Booking Status")},$B{r})'
    st0,st1=sth+1,sth+nS
    th=st1+4
    for j,h in enumerate(["Month","Driver days","Vehicle days","Start","End"]): head_cell(ws.cell(th,2+j),h,DBLUE,9)
    ws.cell(th-1,2).value="Trend FY:"; 
    ws.cell(th-1,3).value='=IF(selFY="All","FY "&(YEAR(TODAY())-(MONTH(TODAY())<pFYStart))&"/"&RIGHT(YEAR(TODAY())-(MONTH(TODAY())<pFYStart)+1,2),selFY)'
    ws.cell(th-1,4).value=f'=IFERROR(INDEX(tblFY[Start],MATCH(C{th-1},tblFY[FY],0)),DATE(2000,1,1))'; ws.cell(th-1,4).number_format="dd-mmm-yy"
    for k in range(12):
        r=th+1+k
        ws.cell(r,5).value=f'=EDATE($D${th-1},{k})'; ws.cell(r,6).value=f'=EOMONTH(E{r},0)'
        ws.cell(r,5).number_format=ws.cell(r,6).number_format="dd-mmm-yy"
        ws.cell(r,2).value=f'=TEXT(E{r},"mmm-yy")'
        base_=f'{C(FM)}*{C(FS)}*({C("Counts")}="Yes")*{OVL(f"E{r}",f"F{r}")}'
        ws.cell(r,4).value=f'=SUMPRODUCT({base_})'
        fac=f'((selDrv="All")*{C("Drivers Assigned")}+(selDrv<>"All")*(({C("Driver 1")}=selDrv)+({C("Driver 2")}=selDrv)))'
        ws.cell(r,3).value=f'=SUMPRODUCT({base_}*{fac})'
    tr0,tr1=th+1,th+12
    tyh=tr1+3
    for j,h in enumerate(["Vehicle type","Travel days"]): head_cell(ws.cell(tyh,2+j),h,DBLUE,9)
    for i,tp in enumerate(VEHTYPE):
        r=tyh+1+i; ws.cell(r,2).value=f'=INDEX(Setup!$AH$27:$AH$28,{i+1})'
        ws.cell(r,3).value=f'=SUMIF($C${veh0}:$C${veh1},$B{r},$E${veh0}:$E${veh1})'
    ty0,ty1=tyh+1,tyh+len(VEHTYPE)
    for r in range(cd+1,ty1+1):
        for c in range(2,14):
            x=ws.cell(r,c)
            if x.value is not None: x.font=F(9); x.border=BOX
    # KPI cards
    def card(col,row,label,formula,color,sub,fmt="#,##0"):
        c2=L(ord(col)-64+1)
        ws.merge_cells(f"{col}{row}:{c2}{row}"); ws.merge_cells(f"{col}{row+1}:{c2}{row+2}"); ws.merge_cells(f"{col}{row+3}:{c2}{row+3}")
        a=ws[f"{col}{row}"]; a.value=label; a.font=F(8,True,GREY); a.alignment=Alignment(horizontal="left",vertical="center",indent=1)
        v=ws[f"{col}{row+1}"]; v.value=formula; v.font=F(26,True,color); v.alignment=Alignment(horizontal="left",vertical="center",indent=1); v.number_format=fmt
        s=ws[f"{col}{row+3}"]; s.value=sub; s.font=F(8,False,GREY,True); s.alignment=Alignment(horizontal="left",vertical="center",indent=1)
        for rr in range(row,row+4):
            for cc in (col,c2):
                ws[f"{cc}{rr}"].fill=fill(WHITE)
                ws[f"{cc}{rr}"].border=Border(left=Side(style="thin",color=LINE) if cc==col else None,right=Side(style="thin",color=LINE) if cc==c2 else None,
                                              top=Side(style="thick",color=color) if rr==row else None,bottom=Side(style="thin",color=LINE) if rr==row+3 else None)
    k1,k2=9,14
    def cnt(status): return f'=COUNTIFS({C(FM)},1,{C(IW)},1,{C("Booking Status")},"{status}")'
    tot_f=f'=COUNTIFS({C(FM)},1,{C(FS)},1,{C(IW)},1)'
    card("B",k1,"TOTAL BOOKINGS",tot_f,BLUE,"all statuses in current view")
    card("D",k1,"COMPLETED TRIPS",cnt("Completed"),GREEN,'=TEXT(IF(B10=0,0,D10/B10),"0%")&" of bookings"')
    card("F",k1,"APPROVED (UPCOMING)",cnt("Approved"),BLUE,'=TEXT(IF(B10=0,0,F10/B10),"0%")&" of bookings"')
    card("H",k1,"PENDING APPROVAL",cnt("Pending"),AMBER,'=TEXT(IF(B10=0,0,H10/B10),"0%")&" of bookings"')
    card("J",k1,"CANCELLED",cnt("Cancelled"),"7F8C8D",'=TEXT(IF(B10=0,0,J10/B10),"0%")&" of bookings"')
    card("L",k1,"REJECTED",cnt("Rejected"),RED,'=TEXT(IF(B10=0,0,L10/B10),"0%")&" of bookings"')
    card("B",k2,"TOTAL DRIVER TRAVEL DAYS",f"=SUM(D{drv0}:D{drv1})",GREEN,"Σ per driver (2 drivers = 2×)")
    card("D",k2,"VEHICLE TRAVEL DAYS",f"=SUM(E{veh0}:E{veh1})",BLUE,"Σ per vehicle")
    card("F",k2,"AVG DAYS PER TRIP",f'=IFERROR(AVERAGEIFS({C("Travel Days")},{C(FM)},1,{C(FS)},1,{C(IW)},1,{C("Counts")},"Yes"),0)',BLUE,"counted trips only","0.0")
    card("H",k2,"FLEET UTILISATION",f'=IFERROR(D{k2+1}/(WinDays*IF(selVeh="All",COUNTA(tblVehicles[Vehicle No]),1)),0)',GREEN,"vehicle days ÷ available days","0.0%")
    card("J",k2,"ACTIVE DRIVERS",f'=COUNTIF(C{drv0}:C{drv1},">0")',GREEN,'="of "&COUNTA(tblDrivers[Driver Name])&" in master list"')
    card("L",k2,"DATA ISSUES TO FIX",f'=COUNTIFS({C(FM)},1,{C(FS)},1,{C(IW)},1,{C("Data Check")},"<>OK")',RED,"clashes / missing assignments")
    for r in (k1+1,k1+2,k2+1,k2+2): ws.row_dimensions[r].height=18
    ws.conditional_formatting.add("L15",CellIsRule(operator="equal",formula=["0"],font=Font(name="Arial",size=26,bold=True,color=GREEN)))
    # charts
    def style_chart(ch,title,w=13.9,h=9.6):
        ch.title=title; ch.width=w; ch.height=h; ch.roundedCorners=False
        cp=CharacterProperties(sz=1100,b=True,solidFill=DBLUE)
        ch.title.tx.rich.p[0].pPr=ParagraphProperties(defRPr=cp)
        for run in ch.title.tx.rich.p[0].r: run.rPr=cp
        small=RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=CharacterProperties(sz=800)),endParaRPr=CharacterProperties(sz=800))])
        if hasattr(ch,"x_axis"):
            ch.x_axis.txPr=small; ch.y_axis.txPr=small; ch.x_axis.tickLblSkip=1
        if ch.legend is not None: ch.legend.txPr=small
        if ch.legend is not None: ch.legend.overlay=False; ch.legend.position="b"
        if ch.title is not None: ch.title.overlay=False
        return ch
    def axes(ch,xt=None,yt=None,fmt=None):
        ch.x_axis.delete=False; ch.y_axis.delete=False
        if xt: ch.x_axis.title=xt; ch.x_axis.title.overlay=False
        if yt: ch.y_axis.title=yt; ch.y_axis.title.overlay=False
        if fmt: ch.y_axis.number_format=fmt; ch.y_axis.majorGridlines.spPr=GraphicalProperties(ln=None)
    sect(ws,19,2,13,"BOOKING TRENDS & DEPARTMENT USAGE")
    ch=BarChart(); ch.type="col"; ch.grouping="stacked"; ch.overlap=100
    ch.add_data(Reference(ws,min_col=3,max_col=2+nS,min_row=cd,max_row=mon1),titles_from_data=True); ch.set_categories(Reference(ws,min_col=2,min_row=mon0,max_row=mon1))
    scol={"Pending":"F2B400","Approved":BLUE,"Completed":GREEN,"Cancelled":"95A5A6","Rejected":RED}
    for s,(nm_,_,_) in zip(ch.series,STATUSES): s.graphicalProperties.solidFill=scol[nm_]; s.graphicalProperties.line.solidFill=scol[nm_]
    style_chart(ch,"Monthly transport bookings (by departure month)"); axes(ch,None,"Bookings"); ws.add_chart(ch,"B20")
    ch=BarChart(); ch.type="bar"; ch.add_data(Reference(ws,min_col=3,min_row=dph,max_row=dp1),titles_from_data=True); ch.set_categories(Reference(ws,min_col=2,min_row=dp0,max_row=dp1))
    ch.series[0].graphicalProperties.solidFill=BLUE; ch.legend=None; ch.x_axis.scaling.orientation="maxMin"
    ch.dataLabels=DataLabelList(); ch.dataLabels.showVal=True; ch.dataLabels.showSerName=False; ch.dataLabels.showCatName=False; ch.dataLabels.showLegendKey=False
    style_chart(ch,"Department-wise transport usage (bookings)"); axes(ch,None,"Bookings"); ws.add_chart(ch,"H20")
    sect(ws,40,2,13,"DRIVERS & VEHICLES",GREEN)
    ch=BarChart(); ch.type="col"; ch.add_data(Reference(ws,min_col=3,max_col=4,min_row=dh,max_row=drv1),titles_from_data=True); ch.set_categories(Reference(ws,min_col=2,min_row=drv0,max_row=drv1))
    ch.series[0].graphicalProperties.solidFill=BLUE; ch.series[1].graphicalProperties.solidFill=GREEN
    style_chart(ch,"Driver-wise trips and travel days"); axes(ch,None,"Trips / days"); ws.add_chart(ch,"B41")
    ch=BarChart(); ch.type="bar"; ch.add_data(Reference(ws,min_col=6,min_row=vh,max_row=veh1),titles_from_data=True); ch.set_categories(Reference(ws,min_col=2,min_row=veh0,max_row=veh1))
    ch.series[0].graphicalProperties.solidFill=GREEN; ch.legend=None; ch.x_axis.scaling.orientation="maxMin"
    ch.dataLabels=DataLabelList(); ch.dataLabels.showVal=True; ch.dataLabels.showSerName=False; ch.dataLabels.showCatName=False; ch.dataLabels.showLegendKey=False; ch.dataLabels.numFmt="0%"
    style_chart(ch,"Vehicle utilisation (travel days ÷ calendar days)"); axes(ch,None,None,"0%"); ws.add_chart(ch,"H41")
    sect(ws,61,2,13,"TRAVEL PURPOSE & STATUS MIX")
    pal=[BLUE,GREEN,"2E86C1","27AE60","5DADE2","58D68D","85C1E9","82E0AA","AED6F1","A9DFBF"]
    ch=DoughnutChart(); ch.holeSize=55; ch.add_data(Reference(ws,min_col=3,min_row=puh,max_row=pu1),titles_from_data=True); ch.set_categories(Reference(ws,min_col=2,min_row=pu0,max_row=pu1))
    for i in range(nP):
        p=DataPoint(idx=i); p.graphicalProperties.solidFill=pal[i%len(pal)]; ch.series[0].dPt.append(p)
    ch.dataLabels=DataLabelList(); ch.dataLabels.showPercent=True; ch.dataLabels.showVal=False; ch.dataLabels.showCatName=False; ch.dataLabels.showSerName=False; ch.dataLabels.showLegendKey=False
    style_chart(ch,"Travel purpose breakdown"); ch.legend.position="r"; ws.add_chart(ch,"B62")
    ch=DoughnutChart(); ch.holeSize=55; ch.add_data(Reference(ws,min_col=3,min_row=sth,max_row=st1),titles_from_data=True); ch.set_categories(Reference(ws,min_col=2,min_row=st0,max_row=st1))
    for i,(nm_,_,_) in enumerate(STATUSES):
        p=DataPoint(idx=i); p.graphicalProperties.solidFill=scol[nm_]; ch.series[0].dPt.append(p)
    ch.dataLabels=DataLabelList(); ch.dataLabels.showVal=True; ch.dataLabels.showPercent=False; ch.dataLabels.showCatName=False; ch.dataLabels.showSerName=False; ch.dataLabels.showLegendKey=False
    style_chart(ch,"Booking status mix (ignores Status filter)"); ch.legend.position="r"; ws.add_chart(ch,"H62")
    sect(ws,82,2,13,"DRIVER & VEHICLE USE - NUMBER OF DAYS",GREEN)
    def pie(title,catcol,valcol,hdr,r0,r1,colors,anchor,legpos="r"):
        ch=PieChart(); ch.add_data(Reference(ws,min_col=valcol,min_row=hdr,max_row=r1),titles_from_data=True); ch.set_categories(Reference(ws,min_col=catcol,min_row=r0,max_row=r1))
        for i in range(r1-r0+1):
            p=DataPoint(idx=i); p.graphicalProperties.solidFill=colors[i%len(colors)]; ch.series[0].dPt.append(p)
        ch.dataLabels=DataLabelList(); ch.dataLabels.showPercent=True; ch.dataLabels.showVal=False; ch.dataLabels.showCatName=False; ch.dataLabels.showSerName=False; ch.dataLabels.showLegendKey=False
        style_chart(ch,title); ch.legend.position=legpos; ws.add_chart(ch,anchor)
    pal16=[BLUE,GREEN,"2E86C1","27AE60","5DADE2","58D68D","85C1E9","82E0AA","154360","145A32","7FB3D5","7DCEA0","AED6F1","A9DFBF","D6EAF8","D5F5E3"]
    pie("Driver use - share of travel days",2,4,dh,drv0,drv1,pal16,"B83")
    pie("Vehicle use - share of travel days",2,5,vh,veh0,veh1,pal16,"H83")
    def stacked(title,hdr,r0,r1,c1,c2,anchor):
        ch=BarChart(); ch.type="bar"; ch.grouping="stacked"; ch.overlap=100
        ch.add_data(Reference(ws,min_col=c1,max_col=c2,min_row=hdr,max_row=r1),titles_from_data=True); ch.set_categories(Reference(ws,min_col=2,min_row=r0,max_row=r1))
        ch.series[0].graphicalProperties.solidFill=GREEN; ch.series[1].graphicalProperties.solidFill=BLUE
        ch.x_axis.scaling.orientation="maxMin"; style_chart(ch,title); axes(ch,None,"Travel days"); ws.add_chart(ch,anchor)
    stacked("Driver use status - days: Completed vs Approved",dh,drv0,drv1,5,6,"B103")
    stacked("Vehicle use status - days: Completed vs Approved",vh,veh0,veh1,7,8,"H103")
    ch=LineChart(); ch.add_data(Reference(ws,min_col=3,max_col=4,min_row=th,max_row=tr1),titles_from_data=True); ch.set_categories(Reference(ws,min_col=2,min_row=tr0,max_row=tr1))
    ch.series[0].graphicalProperties.line.solidFill=GREEN; ch.series[1].graphicalProperties.line.solidFill=BLUE
    for sr in ch.series: sr.graphicalProperties.line.width=28000; sr.marker.symbol="circle"; sr.smooth=False
    style_chart(ch,"Monthly driver-days vs vehicle-days (selected FY; current FY if All)"); axes(ch,None,"Days"); ws.add_chart(ch,"B123")
    pie("Travel days by vehicle type (4 Wheeler vs Bike)",2,3,tyh,ty0,ty1,[BLUE,GREEN],"H123","r")
    ws.freeze_panes="A8"; ws.sheet_properties.tabColor=DBLUE
    ws.print_area="A1:N143"
    ws.protection.sheet=True; ws.protection.password=PW; ws.protection.autoFilter=False
    for sh in (wsF,wsR): sh.protection.sheet=True; sh.protection.password=PW; sh.protection.autoFilter=False; sh.protection.formatColumns=False; sh.protection.formatRows=False
    wsF.protection.formatColumns=True
    # final font pass
    for sh in wb.worksheets:
        for row in sh.iter_rows():
            for c in row:
                if c.value is not None and c.font.name!="Arial":
                    f=copy.copy(c.font); c.font=Font(name="Arial",size=f.size if f.size and f.size!=11 else 10,bold=f.bold,italic=f.italic,color=f.color)
    for sh,orient in ((wsF,"portrait"),(wsR,"landscape"),(wsD,"landscape"),(wsV,"landscape"),(wsM,"portrait"),(wsS,"landscape")):
        sh.page_setup.orientation=orient; sh.page_setup.paperSize=9; sh.page_setup.fitToWidth=1; sh.page_setup.fitToHeight=0
        sh.sheet_properties.pageSetUpPr=PageSetupProperties(fitToPage=True)
    wsF.print_area="A1:F36"
    wb.active=0
    wb.save(path)
    return dict(rows=rows, pos=dict(trend=(tr0,tr1),vtype=(ty0,ty1),drv=(drv0,drv1),veh=(veh0,veh1),dep=(dp0,dp1),pur=(pu0,pu1),sta=(st0,st1),mon=(mon0,mon1),D=posD,V=posV,nrows=nrows))

if __name__=="__main__":
    info=build(sys.argv[1] if len(sys.argv)>1 else "out.xlsx")
    print(info["pos"])
