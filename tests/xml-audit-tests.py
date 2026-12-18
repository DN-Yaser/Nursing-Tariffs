#!/usr/bin/env python3
"""Audit the three real sample XML exports from B621-151D.zip without writing patient rows."""
import sys, zipfile, xml.etree.ElementTree as ET, collections, re
PATH=sys.argv[1] if len(sys.argv)>1 else "B621-151D.zip"
NS={"s":"urn:schemas-microsoft-com:office:spreadsheet"}
def n(s):
    s=str(s or "").translate(str.maketrans("يىك۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩","ییک01234567890123456789"))
    return re.sub(r"\s+"," ",s.replace("\u200c"," ")).strip().lower()
def h(s): return re.sub(r"[\s/\\:._،,؛;\-()]","",n(s))
def care(s):
    m=re.match(r"^(?:گروه\s*مراقبتی|بیمار\s*سطح)\s*([0-9]+)$",n(s))
    return int(m.group(1)) if m and 1<=int(m.group(1))<=6 else None
def parse(name,raw):
    root=ET.fromstring(raw)
    if root.tag.endswith("Workbook"):
        rows=[]
        for row in root.findall(".//s:Row",NS):
            vals=[]
            for cell in row.findall("s:Cell",NS):
                data=cell.find("s:Data",NS); vals.append("".join(data.itertext()).strip() if data is not None else "")
            rows.append(vals)
    else:
        rows=[["".join(c.itertext()).strip() for c in r] for r in list(root)]
    heads=[h(x) for x in rows[0]]
    def find(*p): return next((i for i,x in enumerate(heads) if any(k in x for k in p)),None)
    m={"patient":find("نامبیمار","نامیبمار"),"department":find("بخش"),"title":find("عنوانعملکرد","شرحعملکرد"),"personnel":find("پرسنل","نامپرسنل"),"quantity":find("مقداردقیقه","تعداددقیقه","مقدار","تعداد"),"group":find("گروهعملکرد"),"shift":find("شیفت")}
    if m["quantity"] is None: m.update(patient=0,department=2,title=3,personnel=5,quantity=6,group=7 if len(rows[0])>=8 else None,shift=8 if len(rows[0])>=9 else None)
    data=[r for r in rows[1:] if any(str(x).strip() for x in r)]
    get=lambda r,k: str(r[m[k]]).strip() if m[k] is not None and m[k]<len(r) else ""
    stats=collections.Counter(); care_counts=collections.Counter(); labels=collections.Counter(); shifts=collections.Counter()
    for r in data:
        group=get(r,"group") or get(r,"title")
        if not get(r,"personnel"): stats["missingPersonnel"]+=1
        if not get(r,"quantity"): stats["missingQuantity"]+=1
        if not group: stats["missingGroup"]+=1
        if group:
            labels[group]+=1
            if care(group): care_counts[care(group)]+=1
        if m["shift"] is not None and get(r,"shift"): shifts[get(r,"shift")]+=1
    stats["validRowsWithGroupAndAmount"]=len(data)-stats["missingGroup"]-stats["missingQuantity"]
    stats["rowsWithShift"]=sum(shifts.values())
    stats["rowsDefaultedToMorning"]=len(data)-stats["rowsWithShift"]
    return {"file":name,"root":root.tag,"rowsIncludingHeader":len(rows),"dataRows":len(data),**dict(stats),"careGroups":dict(care_counts),"distinctLabels":len(labels),"shiftValues":dict(shifts)}
with zipfile.ZipFile(PATH) as z:
    reports=[parse(name,z.read(name)) for name in ["1 (1).xml","01.XML","1405.06.XML"]]
for r in reports: print(r)
