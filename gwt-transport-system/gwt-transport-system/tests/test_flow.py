import copy
from datetime import date, time, datetime
import build as B, test as T
from data import *
f=dict(FY="FY 2026/27",Month="All",Dept="All",Drv="All",Veh="All",Stat="All")
new=dict(ref="GWT-202612-9999",sub=datetime(2026,12,11,9,30),name="Test Requester (WATER)",email="test.requester@example.org",mobile="9800099999",
 dept="WATER",cat="Field Visit",det="Workflow test - Syangja field visit",typ="4 Wheeler",dep=date(2027,1,12),deptm=time(7,0),ret=date(2027,1,14),rettm=time(17,0),
 frm="Pokhara",to="Syangja",via="",pax=3,paxn="3 staff",drvreq=DRVREQ[0],veh="",d1="",d2="",appr="Pending",apby="",apdt="",status="Pending",rem="",km="",notified="No")
stages=[("0 baseline (sample data only)",None),
 ("1 SUBMIT  -> Pending, unassigned",dict(new)),
 ("2 APPROVE -> vehicle + 2 drivers",dict(new,veh="60-0-573 (HI-LUX)",d1="Govinda Ramtel",d2="Riu Bahadur Magar",appr="Approved",apby="Transport Coordinator",apdt=date(2026,12,12),status="Approved")),
 ("3 COMPLETE -> trip done, 215 km",dict(new,veh="60-0-573 (HI-LUX)",d1="Govinda Ramtel",d2="Riu Bahadur Magar",appr="Approved",apby="Transport Coordinator",apdt=date(2026,12,12),status="Completed",km=215)),
 ("4 CANCEL  -> excluded from totals",dict(new,veh="60-0-573 (HI-LUX)",d1="Govinda Ramtel",d2="Riu Bahadur Magar",appr="Approved",apby="Transport Coordinator",apdt=date(2026,12,12),status="Cancelled",rem="Cancelled - test"))]
prev=None; ok=True
for nm,row in stages:
    p="/home/claude/gwt/flow.xlsx"; info=B.build(p,filters=f,fy_default="FY 2026/27",extra=[row] if row else None); T.recalc(p)
    e=T.expected(info["rows"],f,"FY 2026/27"); a=T.actual(p,info["pos"]); bad=T.compare(e,a)+T.compare_sum(e,a)
    cur=(a["total"],a["Pending"],a["Approved"],a["Completed"],a["Cancelled"],a["drvdays"],a["vehdays"])
    d="" if prev is None else "  delta="+str(tuple(c-p_ for c,p_ in zip(cur,prev)))
    print(("PASS" if not bad else "FAIL"),nm,"| (total,pend,appr,compl,canc,drvdays,vehdays)=",cur,d, "| Jan-27 bookings:",a["mon"][6]); 
    if bad: ok=False; print(bad[:5])
    prev=cur
print("WORKFLOW OK" if ok else "WORKFLOW FAILED")
