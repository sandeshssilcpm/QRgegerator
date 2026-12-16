"""Master lists + deterministic sample data for the GWT Nepal Transport workbook."""
import random, datetime as dt
from datetime import date, time, datetime, timedelta

TODAY = date(2026, 12, 11)

DEPARTMENTS = ["HQ","WATER","SCHOOL","MEDICAL CAMP","DRR","SAFEGUARDING","RH KASKI","AWC KASKI",
 "AWC BAGLUNG","AWC LAMJUNG","AWC SYANGJA","AWC TANAHUN","AWC GORKHA","AWC BAGMATI","AWC DHARAN",
 "AWC BUTWAL","AWC CHITWAN","AWC GULMI","Others"]
PURPOSES = ["Field Visit","Project Deployment / Drop","Training / Workshop","Monitoring & Supervision",
 "Equipment & Material Delivery","Medical Camp Support","Recovery / Pick-up","Maintenance / Repair",
 "Admin & Official Errand","Other"]
DRIVERS = [("Buddha Shrestha","Office Driver"),("Govinda Ramtel","Office Driver"),("Ranjit Thapa","Office Driver"),
 ("Jan Singh Tamang","Office Driver"),("Riu Bahadur Magar","Office Driver"),("HQ Dvr","Pool Driver"),
 ("AWC Kaski Dvr","Pool Driver"),("AWC Bagmati Dvr","Pool Driver"),("AWC Dharan Dvr","Pool Driver"),
 ("AWC Butwal Dvr","Pool Driver")]
VEH4 = [("60-0-187 (HI-LUX)","Hi-Lux"),("60-0-561 (HI-LUX)","Hi-Lux"),("60-0-573 (HI-LUX)","Hi-Lux"),
        ("60-0-162 (LC)","Land Cruiser"),("60-0-418 (LC)","Land Cruiser"),("60-0-589 (LR TRUCK)","Land Rover Truck")]
VEHB = [(f"60-0-{n} (BIKE)","Motorbike") for n in (64,94,170,253,272,273,286,293,423,425)]
VEHICLES = [(v,"4 Wheeler",m) for v,m in VEH4] + [(v,"Bike",m) for v,m in VEHB]
STATUSES = [("Pending","No","Submitted, awaiting approval / assignment"),
            ("Approved","Yes","Approved with vehicle & driver assigned"),
            ("Completed","Yes","Trip finished"),
            ("Cancelled","No","Cancelled after approval - excluded from travel totals"),
            ("Rejected","No","Request rejected - excluded from travel totals")]
APPROVAL = ["Pending","Approved","Rejected"]
DRVREQ = ["Yes - Office driver","No - Self drive / rider"]
VEHTYPE = ["4 Wheeler","Bike"]

COLS_IN = ["Booking Ref","Submitted On","Requester","Email","Mobile","Department","Purpose Category",
 "Purpose Details","Vehicle Type","Departure Date","Departure Time","Return Date","Return Time","From","To",
 "Via","Passengers","Passenger Names","Driver Required","Assigned Vehicle","Driver 1","Driver 2",
 "Approval Status","Approved By","Approval Date","Booking Status","Remarks","Trip KM","Notified"]

LONG = ["Manang","Dolpa","Siraha","Bhojpur","Taplejung","Kathmandu","Chitwan","Rukum East","Solukhumbu"]
MED  = ["Myagdi","Gulmi","Lamjung","Baglung","Syangja","Gorkha","Palpa","Tanahun","Parbat","Kusma"]
LOCAL= ["Kaski local area","Madi, Kaski","Kayare, Kaski","Lekhnath","Ghandruk"]
ROLES = ["Project Manager","Project Supervisor","Site Coordinator","Programme Officer","Field Officer",
         "Admin Coordinator","Camp Lead","Safeguarding Officer"]
DEPT_W = {"WATER":30,"SCHOOL":10,"MEDICAL CAMP":8,"HQ":8,"AWC KASKI":10,"RH KASKI":6,"SAFEGUARDING":5,"DRR":3,
 "AWC BAGLUNG":4,"AWC LAMJUNG":2,"AWC SYANGJA":2,"AWC TANAHUN":2,"AWC GORKHA":2,"AWC BAGMATI":1,"AWC DHARAN":2,
 "AWC BUTWAL":2,"AWC CHITWAN":2,"AWC GULMI":2,"Others":1}
DEPT_P = {"WATER":["Project Deployment / Drop","Monitoring & Supervision","Training / Workshop","Equipment & Material Delivery","Field Visit"],
 "SCHOOL":["Field Visit","Project Deployment / Drop","Monitoring & Supervision"],
 "MEDICAL CAMP":["Medical Camp Support","Equipment & Material Delivery"],
 "HQ":["Admin & Official Errand","Recovery / Pick-up","Field Visit","Maintenance / Repair"],
 "SAFEGUARDING":["Field Visit","Training / Workshop"],"DRR":["Field Visit","Training / Workshop"],
 "RH KASKI":["Admin & Official Errand","Recovery / Pick-up"]}

def _free(busy, key, d0, d1):
    return all(not (d0 <= e and d1 >= s) for s, e in busy.get(key, []))

def make_samples(seed=2026):
    rng = random.Random(seed)
    depts = list(DEPT_W); w = [DEPT_W[d] for d in depts]
    busyV, busyD = {}, {}
    rows = []
    def reserve(v, drs, d0, d1):
        busyV.setdefault(v, []).append((d0, d1))
        for d in drs: busyD.setdefault(d, []).append((d0, d1))
    # --- deliberately seeded data-quality cases (to prove the Data Check column) ---
    seeded = [
      dict(dept="WATER", v="60-0-187 (HI-LUX)", d=["Buddha Shrestha"], a=date(2026,12,15), b=date(2026,12,16), note="SEED: vehicle clash (A)"),
      dict(dept="SCHOOL", v="60-0-187 (HI-LUX)", d=["Ranjit Thapa"], a=date(2026,12,16), b=date(2026,12,17), note="SEED: vehicle clash (B)"),
      dict(dept="WATER", v="60-0-162 (LC)", d=["Jan Singh Tamang"], a=date(2026,12,20), b=date(2026,12,21), note="SEED: driver clash (A)"),
      dict(dept="HQ", v="60-0-418 (LC)", d=["Jan Singh Tamang"], a=date(2026,12,21), b=date(2026,12,22), note="SEED: driver clash (B)"),
      dict(dept="AWC KASKI", v="60-0-573 (HI-LUX)", d=[], a=date(2026,12,28), b=date(2026,12,29), note="SEED: driver not assigned"),
    ]
    trips = []
    for s in seeded:
        trips.append(dict(dept=s["dept"], typ="4 Wheeler", a=s["a"], b=s["b"], veh=s["v"], drv=s["d"], status="Approved", seed=s["note"], cls="MED"))
    # --- generated trips ---
    start, end = date(2026,6,12), date(2027,1,31)
    n4, nb = 100, 18
    for i in range(n4 + nb):
        typ = "4 Wheeler" if i < n4 else "Bike"
        dept = rng.choices(depts, w)[0]
        cls = rng.choices(["LOCAL","MED","LONG"], [4,5,2.2] if typ=="4 Wheeler" else [3,3,3])[0]
        dur = {"LOCAL":1,"MED":rng.choice([1,2,2,3,4]),"LONG":rng.choice([4,5,6,7,9,12])}[cls]
        if typ=="Bike": dur = {"LOCAL":rng.choice([1,2]),"MED":rng.choice([2,3,5]),"LONG":rng.choice([8,10,14,16])}[cls]
        a = start + timedelta(days=rng.randint(0, (end-start).days))
        trips.append(dict(dept=dept, typ=typ, a=a, b=a+timedelta(days=dur-1), cls=cls, seed=""))
    trips.sort(key=lambda t: (t["a"], t["dept"]))
    main_drv = [d for d,_ in DRIVERS[:5]]; pool = [d for d,_ in DRIVERS[5:]]
    veh4 = [v for v,_ in VEH4[:5]]; vehb = [v for v,_ in VEHB]
    for s in [t for t in trips if t["seed"]]:
        reserve(s["veh"], s["drv"], s["a"], s["b"])
    for t in trips:
        a, b = t["a"], t["b"]
        past = b < TODAY
        if t["seed"]:
            continue
        if past:
            t["status"] = rng.choices(["Completed","Cancelled","Rejected"],[88,7,5])[0]
        elif a <= TODAY:
            t["status"] = "Approved"
        else:
            t["status"] = rng.choices(["Approved","Pending"],[58,42])[0]
        if t["status"] in ("Completed","Cancelled","Approved"):
            pool_v = veh4 if t["typ"]=="4 Wheeler" else vehb
            cand = [v for v in pool_v if _free(busyV, v, a, b)]
            if t["typ"]=="4 Wheeler" and rng.random()<0.03 and _free(busyV,"60-0-589 (LR TRUCK)",a,b): cand=["60-0-589 (LR TRUCK)"]
            if not cand:
                t["status"] = "Rejected" if past else "Pending"
                t["noveh"] = True
                continue
            v = rng.choice(cand)
            drs = []
            if t["typ"]=="4 Wheeler":
                need = 2 if (b-a).days+1 >= 6 and rng.random()<0.3 else 1
                dc = [d for d in main_drv if _free(busyD,d,a,b)]
                if rng.random()<0.1: dc += [d for d in pool if _free(busyD,d,a,b)]
                if len(dc) < need:
                    t["status"] = "Rejected" if past else "Pending"; t["noveh"]=True; continue
                drs = rng.sample(dc, need)
            t["veh"], t["drv"] = v, drs
            reserve(v, drs, a, b)
    # --- build ledger rows ---
    out = []
    for i, t in enumerate(trips):
        a, b = t["a"], t["b"]
        sub_d = min(a - timedelta(days=rng.randint(2,12)), TODAY - timedelta(days=rng.randint(0,5)))
        sub = datetime.combine(sub_d, time(rng.randint(8,16), rng.choice([0,10,20,30,40,50])))
        t["sub"] = sub
        t["i"] = i
    trips.sort(key=lambda t: t["sub"])
    for k, t in enumerate(trips, 1):
        a, b, sub = t["a"], t["b"], t["sub"]
        dest = rng.choice(t_dest := {"LONG":LONG,"MED":MED,"LOCAL":LOCAL}[t["cls"]])
        origin = "AWC Kaski" if t["dept"].startswith("AWC") or t["dept"]=="RH KASKI" else "Pokhara"
        cats = DEPT_P.get(t["dept"], PURPOSES[:6]); cat = rng.choice(cats)
        role = rng.choice(ROLES)
        slug = t["dept"].lower().replace(" ","")
        st = t["status"]
        drs = t.get("drv", [])
        veh = t.get("veh", "")
        npax = rng.randint(1,6) if t["typ"]=="4 Wheeler" else 1
        km = ""
        rem = t["seed"]
        if st=="Completed": km = {"LOCAL":rng.randint(15,90),"MED":rng.randint(120,520),"LONG":rng.randint(600,1800)}[t["cls"]]*(1 if t["typ"]=="4 Wheeler" else 1)
        if st=="Cancelled": rem = rng.choice(["Cancelled - road blocked by landslide","Cancelled - programme postponed","Cancelled - requester illness"])
        if st=="Rejected": rem = "Rejected - no vehicle / driver available for these dates" if t.get("noveh") else "Rejected - duplicate request"; veh=""; drs=[]
        if st=="Pending": veh=""; drs=[]; 
        if st=="Pending" and t.get("noveh"): rem = "Held - waiting for vehicle availability"
        appr = "Pending" if st=="Pending" else ("Rejected" if st=="Rejected" else "Approved")
        apby = "" if st=="Pending" else ("Admin Manager" if st=="Rejected" else "Transport Coordinator")
        apdt = "" if st=="Pending" else (sub + timedelta(days=1)).date()
        recent = (TODAY - sub.date()).days <= 3
        out.append(dict(
            ref=f"GWT-{sub:%Y%m}-{k:04d}", sub=sub, name=f"{role} ({t['dept']})", email=f"{role.lower().replace(' ','.')}.{slug}@example.org",
            mobile=f"98000{k:05d}", dept=t["dept"], cat=cat, det=f"{cat} - {dest}", typ=t["typ"],
            dep=a, deptm=time(rng.randint(6,10), rng.choice([0,30])), ret=b, rettm=time(rng.randint(15,19), rng.choice([0,30])),
            frm=origin, to=dest, via="", pax=npax, paxn=f"{npax} staff" if npax>1 else "1 staff",
            drvreq=DRVREQ[0] if t["typ"]=="4 Wheeler" else DRVREQ[1], veh=veh,
            d1=drs[0] if len(drs)>0 else "", d2=drs[1] if len(drs)>1 else "",
            appr=appr, apby=apby, apdt=apdt, status=st, rem=rem, km=km,
            notified="No" if (st=="Pending" and recent) else "Yes"))
    return out

def row_values(r):
    return [r["ref"], r["sub"], r["name"], r["email"], r["mobile"], r["dept"], r["cat"], r["det"], r["typ"],
            r["dep"], r["deptm"], r["ret"], r["rettm"], r["frm"], r["to"], r["via"], r["pax"], r["paxn"], r["drvreq"],
            r["veh"], r["d1"], r["d2"], r["appr"], r["apby"], r["apdt"], r["status"], r["rem"], r["km"], r["notified"]]

if __name__ == "__main__":
    s = make_samples()
    import collections
    print(len(s), collections.Counter(x["status"] for x in s), collections.Counter(x["typ"] for x in s))
    print(min(x["dep"] for x in s), max(x["ret"] for x in s))
