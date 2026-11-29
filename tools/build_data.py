"""Convert the two store-tab CSV exports into data.js (stores -> aisles -> items)."""
import csv, json, os
HERE = os.path.dirname(os.path.abspath(__file__))
NAMED = {"produce","deli","hba","seafood","back wall","butcher","other","rear","seasonal"}
def is_header(c):
    c = c.strip()
    return c.startswith("#") or c.lower() in NAMED
def parse(path):
    rows = list(csv.reader(open(path, encoding="utf-8")))
    width = max(len(r) for r in rows)
    aisles = []
    for col in range(width):
        cur = None
        for r in rows:
            c = r[col].strip() if col < len(r) else ""
            if not c: continue
            if is_header(c):
                cur = {"name": c, "items": []}
                aisles.append(cur)
            elif cur is not None:
                cur["items"].append(c)
    return [a for a in aisles if a["items"] or True]
stores = [("hannaford","Hannaford","hannaford.csv"),("shaws","Shaw's","shaws.csv")]
out = [{"id":i,"name":n,"aisles":parse(os.path.join(HERE,f))} for i,n,f in stores]
open(os.path.join(HERE,"..","data.js"),"w").write("window.STORES = "+json.dumps(out,indent=1)+";\n")
for s in out: print(s["name"], [(a["name"],len(a["items"])) for a in s["aisles"]])
