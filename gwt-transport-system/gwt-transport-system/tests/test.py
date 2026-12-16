import sys, subprocess, json, copy, datetime as dt
from datetime import date, timedelta
import pandas as pd
from openpyxl import load_workbook
from data import *
import build as B

COUNT={s for s,c,_ in STATUSES if c=="Yes"}
FYS={y:(date(y,7,1),date(y+1,6,30)) for y in range(2024,2030)}
def fylab(d): y=d.year-(1 if d.month<7 else 0); return f"FY {y}/{str(y+1)[2:]}"
def ov(a,b,s,e): return max(0,(min(b,e)-max(a,s)).days+1)
MONTHS=["Jul","Aug","Sep","Oct","Nov","Dec","Jan","Feb","Mar","Apr","May","Jun"]

def expected(rows, f, sumfy):
    df=pd.DataFrame(rows); df["counts"]=df.status.isin(COUNT)
    if f["FY"]=="All": ws_,we_=date(2000,1,1),date(2099,12,31); wdays=(df.ret.max()-df.dep.min()).days+1
    else:
        y=int(f["FY"][3:7]); s,e=FYS[y]
        if f["Month"]!="All":
            k=MONTHS.index(f["Month"]); m=(7+k-1)%12+1; yy=y if m>=7 else y+1
            s=date(yy,m,1); e=(date(yy+(m==12),(m%12)+1,1)-timedelta(days=1))
        ws_,we_=s,e; wdays=(e-s).days+1
    ex={}
    flt=[(f["Dept"]=="All" or r.dept==f["Dept"]) and (f["Drv"]=="All" or f["Drv"] in (r.d1,r.d2)) and (f["Veh"]=="All" or r.veh==f["Veh"]) for r in df.itertuples()]
    fst=[(f["Stat"]=="All" or r.status==f["Stat"]) for r in df.itertuples()]
    inw=[ws_<=r.dep<=we_ for r in df.itertuples()]
    df["flt"],df["fst"],df["inw"]=flt,fst,inw
    df["diw"]=[ov(r.dep,r.ret,ws_,we_) if r.counts else 0 for r in df.itertuples()]
    v=df[df.flt&df.inw]
    ex["total"]=int((v.fst).sum())
    for s in ["Completed","Approved","Pending","Cancelled","Rejected"]: ex[s]=int((v.status==s).sum())
    drv={}
    for d,_ in DRIVERS:
        if f["Drv"]!="All" and d!=f["Drv"]: drv[d]=(0,0); continue
        t=df[df.flt&df.fst&((df.d1==d)|(df.d2==d))]
        drv[d]=(int(((t.inw)&(t.counts)).sum()), int(t.diw.sum()))
    ex["drv"]=drv; ex["drvdays"]=sum(x[1] for x in drv.values())
    vh={}
    for vn,_,_ in VEHICLES:
        t=df[df.flt&df.fst&(df.veh==vn)]
        vh[vn]=(int(((t.inw)&(t.counts)).sum()), int(t.diw.sum()))
    ex["veh"]=vh; ex["vehdays"]=sum(x[1] for x in vh.values())
    c=v[v.fst&v.counts]
    ex["avg"]=float(c.apply(lambda r:(r.ret-r.dep).days+1,axis=1).mean()) if len(c) else 0
    ex["fleet"]=ex["vehdays"]/(wdays*(len(VEHICLES) if f["Veh"]=="All" else 1))
    ex["active"]=sum(1 for x in drv.values() if x[0]>0)
    ex["dept"]={d:int(((v.fst)&(v.dept==d)).sum()) for d in DEPARTMENTS}
    ex["pur"]={p:int(((v.fst)&(v.cat==p)).sum()) for p in PURPOSES}
    ex["stat"]={s:int((v.status==s).sum()) for s,_,_ in STATUSES}
    # monthly stacked
    mon=[]
    for k in range(12):
        m=(7+k-1)%12+1
        t=df[df.flt&(df.dep.map(lambda d:d.month)==m)]
        if f["FY"]!="All": t=t[t.dep.map(fylab)==f["FY"]]
        mon.append([int(((t.status==s)&(f["Stat"] in ("All",s))).sum()) for s,_,_ in STATUSES])
    ex["mon"]=mon
    # data issues (independent logic)
    def issue(r):
        if r.ret<r.dep: return True
        if r.d1 and r.d1==r.d2: return True
        if r.counts and not r.veh: return True
        if r.counts and r.drvreq.startswith("Yes") and not r.d1: return True
        if r.counts:
            o=df[df.counts&(df.dep<=r.ret)&(df.ret>=r.dep)]
            if r.veh and (o.veh==r.veh).sum()>1: return True
            for d in (r.d1,r.d2):
                if d and (((o.d1==d).sum()+(o.d2==d).sum())>1): return True
        if r.status=="Completed" and r.appr!="Approved": return True
        return False
    df["issue"]=[issue(r) for r in df.itertuples()]
    ex["issues"]=int((df.issue&df.flt&df.fst&df.inw).sum()); ex["issues_all"]=int(df.issue.sum())
    # summaries (sumfy)
    y=int(sumfy[3:7]); fs,fe=FYS[y]
    def mdays(who,key):
        out=[]
        for k in range(12):
            m=(7+k-1)%12+1; yy=y if m>=7 else y+1
            s=date(yy,m,1); e=date(yy+(m==12),(m%12)+1,1)-timedelta(days=1)
            t=df[df.counts&who(df,key)]
            out.append((int(sum(ov(r.dep,r.ret,s,e) for r in t.itertuples())), int(((t.dep>=s)&(t.dep<=e)).sum())))
        return out
    whoD=lambda d,k:(d.d1==k)|(d.d2==k); whoV=lambda d,k:(d.veh==k)
    ex["sumD"]={n:mdays(whoD,n) for n,_ in DRIVERS}; ex["sumV"]={n:mdays(whoV,n) for n,_,_ in VEHICLES}
    ex["allD"]={n:(int(df[df.counts&whoD(df,n)].shape[0]),int(sum((r.ret-r.dep).days+1 for r in df[df.counts&whoD(df,n)].itertuples()))) for n,_ in DRIVERS}
    ex["allV"]={n:(int(df[df.counts&whoV(df,n)].shape[0]),int(sum((r.ret-r.dep).days+1 for r in df[df.counts&whoV(df,n)].itertuples()))) for n,_,_ in VEHICLES}
    ann={}
    for who,items,tag in ((whoD,[n for n,_ in DRIVERS],"D"),(whoV,[n for n,_,_ in VEHICLES],"V")):
        for n in items:
            t=df[df.counts&who(df,n)]
            ann[(tag,n)]=[int(sum(ov(r.dep,r.ret,*FYS[yy]) for r in t.itertuples())) for yy in range(2024,2030)]
    ex["ann"]=ann
    return ex

def recalc(path):
    r=subprocess.run(["python3","/mnt/skills/public/xlsx/scripts/recalc.py",path,"280"],capture_output=True,text=True)
    j=json.loads(r.stdout); assert j["status"]=="success" and j["total_errors"]==0, j
    return j

def actual(path,pos):
    wb=load_workbook(path,data_only=True); d=wb["Management Dashboard"]; a={}
    a["total"]=d["B10"].value; a["Completed"]=d["D10"].value; a["Approved"]=d["F10"].value; a["Pending"]=d["H10"].value
    a["Cancelled"]=d["J10"].value; a["Rejected"]=d["L10"].value; a["drvdays"]=d["B15"].value; a["vehdays"]=d["D15"].value
    a["avg"]=d["F15"].value; a["fleet"]=d["H15"].value; a["active"]=d["J15"].value; a["issues"]=d["L15"].value
    d0,d1=pos["drv"]; a["drv"]={d[f"B{r}"].value:(d[f"C{r}"].value,d[f"D{r}"].value) for r in range(d0,d1+1)}
    v0,v1=pos["veh"]; a["veh"]={d[f"B{r}"].value:(d[f"D{r}"].value,d[f"E{r}"].value) for r in range(v0,v1+1)}
    p0,p1=pos["dep"]; a["dept"]={d[f"B{r}"].value:d[f"C{r}"].value for r in range(p0,p1+1)}
    p0,p1=pos["pur"]; a["pur"]={d[f"B{r}"].value:d[f"C{r}"].value for r in range(p0,p1+1)}
    p0,p1=pos["sta"]; a["stat"]={d[f"B{r}"].value:d[f"C{r}"].value for r in range(p0,p1+1)}
    m0,m1=pos["mon"]; a["mon"]=[[d.cell(r,c).value for c in range(3,8)] for r in range(m0,m1+1)]
    # summaries
    sd=wb["Driver Summary"]; sv=wb["Vehicle Summary"]; P=pos["D"]; Q=pos["V"]
    a["sumD"]={}; a["sumV"]={}; a["allD"]={}; a["allV"]={}; a["ann"]={}
    for i,(n,_) in enumerate(DRIVERS):
        a["sumD"][n]=[(sd.cell(P["b0"]+i,3+k).value, sd.cell(P["c0"]+i,3+k).value) for k in range(12)]
        a["allD"][n]=(sd.cell(P["a0"]+i,4).value, sd.cell(P["a0"]+i,5).value)
        a["ann"][("D",n)]=[sd.cell(P["d0"]+i,3+k).value for k in range(6)]
    for i,(n,_,_) in enumerate(VEHICLES):
        a["sumV"][n]=[(sv.cell(Q["b0"]+i,3+k).value, sv.cell(Q["c0"]+i,3+k).value) for k in range(12)]
        a["allV"][n]=(sv.cell(Q["a0"]+i,4).value, sv.cell(Q["a0"]+i,5).value)
        a["ann"][("V",n)]=[sv.cell(Q["d0"]+i,3+k).value for k in range(6)]
    a["recD"]=sd["K4"].value; a["recV"]=sv["K4"].value
    a["setup"]=[wb["Setup"][f"C{r}"].value for r in range(15,21)]
    return a

def close(x,y,t=1e-6): return abs((x or 0)-(y or 0))<=t
def compare(e,a):
    bad=[]
    for k in ["total","Completed","Approved","Pending","Cancelled","Rejected","drvdays","vehdays","active","issues"]:
        if not close(e[k],a[k]): bad.append((k,e[k],a[k]))
    if not close(e["avg"],a["avg"],1e-6): bad.append(("avg",e["avg"],a["avg"]))
    if not close(e["fleet"],a["fleet"],1e-9): bad.append(("fleet",e["fleet"],a["fleet"]))
    for k in ["drv","veh","dept","pur","stat"]:
        for n,v in e[k].items():
            if tuple(a[k][n] if isinstance(a[k][n],tuple) else (a[k][n],))!=tuple(v if isinstance(v,tuple) else (v,)): bad.append((k,n,v,a[k][n]))
    if e["mon"]!=a["mon"]: bad.append(("mon",e["mon"],a["mon"]))
    return bad
def compare_sum(e,a):
    bad=[]
    for n,v in e["sumD"].items():
        if v!=a["sumD"][n]: bad.append(("sumD",n,v,a["sumD"][n]))
    for n,v in e["sumV"].items():
        if v!=a["sumV"][n]: bad.append(("sumV",n,v,a["sumV"][n]))
    for n,v in e["allD"].items():
        if v!=a["allD"][n]: bad.append(("allD",n,v,a["allD"][n]))
    for n,v in e["allV"].items():
        if v!=a["allV"][n]: bad.append(("allV",n,v,a["allV"][n]))
    for k,v in e["ann"].items():
        if v!=a["ann"][k]: bad.append(("ann",k,v,a["ann"][k]))
    return bad

if __name__=="__main__":
    base=dict(FY="FY 2026/27",Month="All",Dept="All",Drv="All",Veh="All",Stat="All")
    scen=[("S0 default FY26/27",{}),("S1 FY=All",dict(FY="All")),("S2 FY26/27 Dec",dict(Month="Dec")),("S3 FY25/26 (boundary trips)",dict(FY="FY 2025/26")),
          ("S4 Dept=WATER",dict(Dept="WATER")),("S5 Driver=Ranjit Thapa",dict(Drv="Ranjit Thapa")),("S6 Vehicle=60-0-418 (LC)",dict(Veh="60-0-418 (LC)")),
          ("S7 Status=Completed",dict(Stat="Completed")),("S8 combo Jul/WATER/Completed",dict(Month="Jul",Dept="WATER",Stat="Completed")),("S9 FY=All + Month=Oct (ignored)",dict(FY="All",Month="Oct")),
          ("S10 Driver=Jan Singh Tamang, Dec",dict(Drv="Jan Singh Tamang",Month="Dec")),("S11 Vehicle bike 60-0-64",dict(Veh="60-0-64 (BIKE)",FY="All"))]
    allok=True
    for name,ov_ in scen:
        f=dict(base,**ov_); sumfy="FY 2026/27" if f["FY"]=="All" else f["FY"]
        p=f"/home/claude/gwt/sc.xlsx"; info=B.build(p,filters=f,fy_default=sumfy); recalc(p)
        e=expected(info["rows"],f,sumfy); a=actual(p,info["pos"])
        bad=compare(e,a)+compare_sum(e,a)
        print(("PASS" if not bad else "FAIL"),name,"| total",a["total"],"compl",a["Completed"],"pend",a["Pending"],"canc",a["Cancelled"],"drvdays",a["drvdays"],"vehdays",a["vehdays"],"issues",a["issues"])
        if bad: allok=False; print("   ",bad[:6])
    print("ALL PASS" if allok else "SOME FAILED")
    print("Reconciliation D:",a["recD"]); print("Reconciliation V:",a["recV"]); print("Setup checks:",a["setup"])
