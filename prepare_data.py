import argparse, json
import pandas as pd
from collections import defaultdict

def clean(v):
    if pd.isna(v): return ""
    if isinstance(v, float) and v.is_integer(): return str(int(v))
    return str(v).strip()

p=argparse.ArgumentParser()
p.add_argument("--locations",default="Locations.xlsx")
p.add_argument("--testing",default="Testing_Lists.xlsx")
p.add_argument("--output",default="data.json")
a=p.parse_args()
loc=pd.read_excel(a.locations).fillna("")
test=pd.read_excel(a.testing).fillna("")
lookup=defaultdict(list)
for _,r in loc.iterrows():
    code=clean(r["Facility Code"])
    lookup[code.split(" - ")[-1].strip().upper()].append(r)
eq=defaultdict(list); unmatched=[]
for _,r in test.iterrows():
    facility=clean(r["FACILITY"]).upper()
    rec={k:clean(r.get(src,"")) for k,src in [
        ("parent","PARENT"),("facility","FACILITY"),("unit","UNIT"),
        ("department","DEPARTMENT"),("modality","MODALITY"),("type","TYPE"),
        ("frequency","FREQUENCY"),("monthDue","Month_Due")]}
    if len(lookup.get(facility,[]))==1: eq[facility].append(rec)
    else: unmatched.append(rec)
sites=[]
for i,(_,r) in enumerate(loc.iterrows(),1):
    code=clean(r["Facility Code"]); match=code.split(" - ")[-1].strip().upper()
    addr=", ".join(x for x in [clean(r.get("Address 1","")),clean(r.get("Address 2","")),
        clean(r.get("City","")),clean(r.get("State","")),clean(r.get("ZIP",""))] if x)
    records=eq.get(match,[])
    sites.append({"id":f"site-{i}","facilityCode":code,"matchCode":match,
        "facilityName":clean(r.get("Facility Name","")),"address1":clean(r.get("Address 1","")),
        "address2":clean(r.get("Address 2","")),"city":clean(r.get("City","")),
        "state":clean(r.get("State","")),"zip":clean(r.get("ZIP","")),
        "fullAddress":addr,"equipment":records,"equipmentCount":len(records)})
out={"generatedFrom":[a.locations,a.testing],"siteCount":len(sites),
     "equipmentRecordCount":len(test),"matchedEquipmentRecords":sum(len(s["equipment"]) for s in sites),
     "unmatchedEquipmentRecords":len(unmatched),"sites":sites,"unmatchedEquipment":unmatched}
with open(a.output,"w",encoding="utf-8") as f: json.dump(out,f,ensure_ascii=False,indent=2)
print(f"Wrote {a.output}: {len(sites)} facilities, {out['matchedEquipmentRecords']} matched equipment records, {len(unmatched)} unmatched.")
