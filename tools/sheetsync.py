"""years.json/labels.json <-> two CSV tabs.

The sheet governs the editable prose. Everything it does not carry (arch rows,
props beyond the vehicle, anything added later) is preserved from the existing
JSON on the way back in, so a sync can never silently destroy it.
"""
import csv, io, json, collections

Y_COLS = ["year","label","caption","physical","digital","cultural",
          "full_entry","sources","sky","ground","night",
          "vehicle","vehicle_colour","billboard_1","billboard_2"]
O_COLS = ["key","title","period","body","sources","reference","animation_note"]

# Object cards are split across tabs for editing. The tab a row sits in is
# stored at index 6, so moving a row between tabs is how you recategorise it.
O_TABS = ["Rigs", "Equipment"]
RIG_KEYS = {"trailerRig","tenWide","vwSplit","teardrop","econoline","vwBay","conv70",
            "truckCamper","conv80","van90","vanUser","boxVan","classC","vanagon",
            "sprinter","sprinter4x4","transit","sprinterBlue","sprinterHi","rivervan"}

def category_of(key, entry=None):
    if entry is not None and len(entry) > 6 and entry[6]: return entry[6]
    return "Rigs" if key in RIG_KEYS else "Equipment"


def srcs_out(s):  return "\n".join(f"{a} :: {b}" if b else a for a,b in s)
def srcs_in(t):
    out=[]
    for line in (t or "").splitlines():
        line=line.strip()
        if not line: continue
        if " :: " in line:
            a,b=line.split(" :: ",1); out.append([a.strip(), b.strip() or None])
        else: out.append([line, None])
    return out

def lines_in(t):  return [l.strip() for l in (t or "").splitlines() if l.strip()]
def paras_in(t):
    blocks=[b.strip() for b in (t or "").replace("\r\n","\n").split("\n\n")]
    return [" ".join(b.split()) for b in blocks if b.strip()]

def years_to_csv(years):
    buf=io.StringIO(); w=csv.writer(buf); w.writerow(Y_COLS)
    for e in years:
        veh=col=""
        for p in e.get("props",[]):
            if p[0] not in ("bb","wells"):
                veh=p[0]; col=p[2] if len(p)>2 else ""
                break
        w.writerow([
            e["year"], e.get("label",""), e.get("cap",""),
            "\n".join(e.get("phys",[])), "\n".join(e.get("digi",[])),
            "\n".join(e.get("cult",[])),
            "\n\n".join(e.get("long",[])), srcs_out(e.get("src",[])),
            ", ".join(e.get("sky",[])), e.get("gnd",""),
            "TRUE" if e.get("night") else "",
            veh, col] + (list(e.get("bb",["",""]))+["",""])[:2] + [
        ])
    return buf.getvalue()

def labels_to_csv(labels):
    buf=io.StringIO(); w=csv.writer(buf); w.writerow(O_COLS)
    for k,v in labels.items():
        w.writerow([k, v[0], v[1], v[2], srcs_out(v[3]),
                    v[4] if len(v)>4 else "", v[5] if len(v)>5 else ""])
    return buf.getvalue()

def csv_to_years(text, existing):
    by_year={e["year"]: e for e in existing}
    out=[]
    for row in csv.DictReader(io.StringIO(text)):
        if not (row.get("year") or "").strip(): continue
        yr=int(row["year"].strip())
        e=collections.OrderedDict(by_year.get(yr, {"year":yr}))   # preserve arch etc.
        e["year"]=yr
        e["label"]=row.get("label","").strip()
        sky=[s.strip() for s in (row.get("sky") or "").split(",") if s.strip()]
        if len(sky)==3: e["sky"]=sky
        if (row.get("ground") or "").strip(): e["gnd"]=row["ground"].strip()
        if (row.get("night") or "").strip().upper()=="TRUE": e["night"]=True
        else: e.pop("night", None)
        e["cap"]=row.get("caption","").strip()
        e["phys"]=lines_in(row.get("physical"))
        e["digi"]=lines_in(row.get("digital"))
        e["cult"]=lines_in(row.get("cultural"))
        bb=[(row.get("billboard_1") or "").strip(), (row.get("billboard_2") or "").strip()]
        if any(bb): e["bb"]=bb
        veh=(row.get("vehicle") or "").strip()
        if veh:
            keep=[p for p in e.get("props",[]) if p[0] in ("bb","wells")]
            col=(row.get("vehicle_colour") or "").strip()
            e["props"]=([[veh,-112]+([col] if col else [])])+keep
        e["long"]=paras_in(row.get("full_entry"))
        e["src"]=srcs_in(row.get("sources"))
        out.append(e)
    return out

def _trim(v):
    while len(v) > 4 and not v[-1]: v.pop()
    return v

def csv_to_labels(text, existing):
    out=collections.OrderedDict(existing)
    for row in csv.DictReader(io.StringIO(text)):
        k=(row.get("key") or "").strip()
        if not k: continue
        out[k]=_trim([row.get("title","").strip(), row.get("period","").strip(),
                row.get("body","").strip(), srcs_in(row.get("sources")),
                row.get("reference","").strip(), row.get("animation_note","").strip()])
    return out

if __name__=="__main__":
    import sys
    years=json.load(open("years.json"))
    labels=json.load(open("labels.json"), object_pairs_hook=collections.OrderedDict)
    open("sheet_years.csv","w").write(years_to_csv(years))
    open("sheet_objects.csv","w").write(labels_to_csv(labels))
    print("years rows :", len(years))
    print("object rows:", len(labels))

# ── xlsx round trip ───────────────────────────────────────────────────────
def _rows(path, tab, cols):
    from openpyxl import load_workbook
    ws=load_workbook(path, data_only=True)[tab]
    out=[]
    for r in ws.iter_rows(min_row=2, values_only=True):
        if r is None or all(v in (None,"") for v in r): continue
        out.append({c:("" if r[i] is None else str(r[i])) for i,c in enumerate(cols) if i<len(r)})
    return out

def xlsx_to_years(path, existing):
    by_year={e["year"]: e for e in existing}
    out=[]
    for row in _rows(path, "Years", Y_COLS):
        if not row.get("year","").strip(): continue
        yr=int(float(row["year"]))
        e=collections.OrderedDict(by_year.get(yr, {"year":yr}))   # keeps arch and anything else
        e["year"]=yr
        e["label"]=row.get("label","").strip()
        sky=[s.strip() for s in row.get("sky","").split(",") if s.strip()]
        if len(sky)==3: e["sky"]=sky
        if row.get("ground","").strip(): e["gnd"]=row["ground"].strip()
        if row.get("night","").strip().upper()=="TRUE": e["night"]=True
        else: e.pop("night", None)
        e["cap"]=row.get("caption","").strip()
        e["phys"]=lines_in(row.get("physical"))
        e["digi"]=lines_in(row.get("digital"))
        e["cult"]=lines_in(row.get("cultural"))
        bb=[(row.get("billboard_1") or "").strip(), (row.get("billboard_2") or "").strip()]
        if any(bb): e["bb"]=bb
        veh=row.get("vehicle","").strip()
        if veh:
            keep=[p for p in e.get("props",[]) if p[0] in ("bb","wells")]
            col=row.get("vehicle_colour","").strip()
            e["props"]=[[veh,-112]+([col] if col else [])]+keep
        e["long"]=paras_in(row.get("full_entry"))
        e["src"]=srcs_in(row.get("sources"))
        out.append(e)
    return out

def xlsx_to_labels(path, existing):
    from openpyxl import load_workbook
    out=collections.OrderedDict(existing)
    names=load_workbook(path, read_only=True).sheetnames
    for tab in O_TABS:
        if tab not in names: continue
        for row in _rows(path, tab, O_COLS):
            k=row.get("key","").strip()
            if not k: continue
            e=[row.get("title","").strip(), row.get("period","").strip(),
               row.get("body","").strip(), srcs_in(row.get("sources")),
               row.get("reference","").strip(), row.get("animation_note","").strip(),
               tab]                            # the tab it was found in wins
            # Only keep the tail that carries something. A category the default
            # classification already produces is noise in the published file.
            if e[6] == ("Rigs" if k in RIG_KEYS else "Equipment"): e.pop()
            while len(e) > 4 and not e[-1]: e.pop()
            out[k]=e
    return out
