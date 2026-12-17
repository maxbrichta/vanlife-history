"""Apply an edited workbook to the site data.

    python3 sync_from_workbook.py <workbook.xlsx> [--delete-missing]

Rewrites years.json and labels.json, sorted newest year first.
Anything the workbook does not carry (archive rows, extra props) is read from
the existing JSON and kept.

A year present in years.json but absent from the sheet is KEPT by default and
reported, so a stray row deletion cannot quietly drop a stop. Pass
--delete-missing when you actually mean to remove it.
"""
import sys, os, json, collections
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import sheetsync as S

args = [a for a in sys.argv[1:] if not a.startswith("--")]
path = args[0] if args else "van-life-timeline-source.xlsx"
allow_delete = "--delete-missing" in sys.argv

years  = json.load(open("years.json"))
labels = json.load(open("labels.json"), object_pairs_hook=collections.OrderedDict)

y2 = S.xlsx_to_years(path, years)
l2 = S.xlsx_to_labels(path, labels)

before   = {e["year"]: e for e in years}
in_sheet = {e["year"] for e in y2}
missing  = [y for y in before if y not in in_sheet]

if missing and not allow_delete:
    y2 += [before[y] for y in missing]          # put them back

y2.sort(key=lambda e: -e["year"])               # the scroll is strictly chronological

added   = sorted(y for y in in_sheet if y not in before)
changed = sorted(e["year"] for e in y2 if e["year"] in before and e != before[e["year"]])
lch     = [k for k in l2 if labels.get(k) != l2[k]]

json.dump(y2, open("years.json","w"), indent=1, ensure_ascii=False)
json.dump(l2, open("labels.json","w"), indent=1, ensure_ascii=False)

print(f"years   {len(y2)}   added {added or '-'}   edited {changed or '-'}")
if missing:
    print(("  REMOVED " if allow_delete else "  kept (absent from the sheet, not deleted): ")
          + str(sorted(missing)))
print(f"objects {len(l2)}   edited {lch or '-'}")
print("order  ", " ".join(str(e["year"]) for e in y2[:6]), "...")
