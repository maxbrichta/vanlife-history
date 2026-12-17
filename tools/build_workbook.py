import os, sys; sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import json, collections
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
import sheetsync as S

years=json.load(open("years.json"))
labels=json.load(open("labels.json"), object_pairs_hook=collections.OrderedDict)

ARIAL=Font(name="Arial", size=10)
HEAD=Font(name="Arial", size=10, bold=True, color="FFFFFF")
HFILL=PatternFill("solid", fgColor="3B4A60")
KEYFILL=PatternFill("solid", fgColor="EDE9DD")
WRAP=Alignment(wrap_text=True, vertical="top")
TOP=Alignment(vertical="top")

wb=Workbook(); wb.remove(wb.active)

# ── readme ────────────────────────────────────────────────────────────────
rm=wb.create_sheet("How this works")
rows=[
 ("Van life timeline — editable source", ""),
 ("", ""),
 ("Edit the Years and Objects tabs, send the file back, and the site is rebuilt from it.", ""),
 ("", ""),
 ("CONVENTIONS", ""),
 ("Bullet lists", "One bullet per line inside the cell. Alt+Enter (Windows) or Ctrl+Option+Enter (Mac) makes a new line."),
 ("Full entry", "Paragraphs separated by one blank line inside the cell."),
 ("Sources", "One per line, written as:  Label :: https://url"),
 ("", "A source with no URL is fine — just write the label and leave off the  ::  part."),
 ("Empty columns", "Leave a cell blank and that section shows a placeholder on the card. 1993 has no Physical or Digital on purpose."),
 ("", ""),
 ("ADDING AND DELETING", ""),
 ("Editing text", "Just type. Every text column on an existing row is yours to change."),
 ("Adding a year", "Type a new row anywhere, including the bottom. Rows are sorted newest first on sync, so it lands in"),
 ("", "the right place on the scroll by itself. Fill in at least year, label, caption and vehicle."),
 ("Deleting a year", "Deleting the row here does NOT remove the stop from the site. It is reported and kept, so a stray"),
 ("", "deletion cannot quietly drop a stop from the archive. Ask for it and it gets removed deliberately."),
 ("", ""),
 ("COLUMNS THAT NEED CARE", ""),
 ("year", "The key. Changing it creates a new stop rather than editing one. Deleting a row does NOT delete the year from the site."),
 ("vehicle", "Must be one of the sprite names listed below, spelled exactly."),
 ("vehicle_colour", "Hex, e.g. #9a6f5e. The sprite derives its highlight and shadow from this."),
 ("sky", "Three hex values, comma separated: top band, middle band, horizon band."),
 ("night", "TRUE or blank."),
 ("billboard_1/2", "The two lines of the roadside billboard. Roughly 7 characters each — longer gets clipped."),
 ("", ""),
 ("VEHICLE SPRITE NAMES", ""),
 ("", "trailerRig, tenWide, vwSplit, teardrop, econoline, vwBay, conv70, truckCamper,"),
 ("", "conv80, van90, classC, vanagon, sprinter, sprinter4x4, transit, promaster,"),
 ("", "sprinterHi, boxVan, sprinterBlue, vanUser"),
 ("", ""),
 ("WHAT THIS FILE DOES NOT CARRY", ""),
 ("Archive rows", "The 'IN THE ARCHIVE' blog and forum lists, with their Wayback capture counts, live in years.json only."),
 ("", "They are preserved untouched when this workbook is synced back in."),
 ("Extra props", "A year with a second roadside object beyond its vehicle keeps it. Only the vehicle column is round-tripped."),
 ("", ""),
 ("reference", "Paste a link, or name an image you attached in chat, for an object you want drawn or animated."),
 ("", "What actually reaches me: an image attached in the chat is best, because I can look at it. A web"),
 ("", "page gives me its text, not its pictures. Video, YouTube included, I cannot watch — describe it instead."),
 ("animation_note", "What the motion should do, in your words: 'smoke drifts left', 'blinks every few seconds'."),
 ("", ""),
 ("Rigs / Equipment", "The hover cards on roadside objects, split in two. 'key' matches a sprite name. Rows for"),
 ("", "objects not currently placed are kept on purpose — re-adding the object restores its card."),
 ("", "Move a row between the two tabs to recategorise it; the tab it sits in is what sticks."),
 ("", "Equipment also holds signage, media and figures (the headstone, the hashtag, Bob Wells),"),
 ("", "which are not hardware. Ask and they can be split into a third tab."),
]
for r,(a,b) in enumerate(rows,1):
    rm.cell(r,1,a).font = HEAD if (a.isupper() and a) else ARIAL
    if a and a.isupper(): rm.cell(r,1).font=Font(name="Arial",size=10,bold=True)
    if r==1: rm.cell(r,1).font=Font(name="Arial",size=13,bold=True)
    rm.cell(r,2,b).font=ARIAL; rm.cell(r,2).alignment=TOP
rm.column_dimensions["A"].width=22; rm.column_dimensions["B"].width=104

def sheet(name, cols, widths, wrapcols, data):
    ws=wb.create_sheet(name)
    for i,c in enumerate(cols,1):
        cell=ws.cell(1,i,c); cell.font=HEAD; cell.fill=HFILL
        cell.alignment=Alignment(vertical="center")
        ws.column_dimensions[get_column_letter(i)].width=widths[i-1]
    for r,row in enumerate(data,2):
        for i,v in enumerate(row,1):
            cell=ws.cell(r,i,v); cell.font=ARIAL
            cell.alignment=WRAP if cols[i-1] in wrapcols else TOP
            if i==1: cell.fill=KEYFILL
    ws.freeze_panes="B2"
    ws.row_dimensions[1].height=20
    return ws

# ── years ─────────────────────────────────────────────────────────────────
ydata=[]
for e in years:
    veh=col=""
    for p in e.get("props",[]):
        if p[0] not in ("bb","wells"):
            veh=p[0]; col=p[2] if len(p)>2 else ""; break
    ydata.append([e["year"], e.get("label",""), e.get("cap",""),
      "\n".join(e.get("phys",[])), "\n".join(e.get("digi",[])), "\n".join(e.get("cult",[])),
      "\n\n".join(e.get("long",[])), S.srcs_out(e.get("src",[])),
      ", ".join(e.get("sky",[])), e.get("gnd",""), "TRUE" if e.get("night") else "",
      veh, col] + (list(e.get("bb",["",""]))+["",""])[:2])
sheet("Years", S.Y_COLS, [7,20,42,38,38,38,78,46,24,11,8,14,15,13,13],
      {"caption","physical","digital","cultural","full_entry","sources"}, ydata)

# ── objects ───────────────────────────────────────────────────────────────
def orow(k,v):
    return [k, v[0], v[1], v[2], S.srcs_out(v[3]),
            v[4] if len(v)>4 else "", v[5] if len(v)>5 else ""]

for tab in S.O_TABS:
    rows=[orow(k,v) for k,v in labels.items() if S.category_of(k,v)==tab]
    sheet(tab, S.O_COLS, [18,30,12,68,38,44,42],
          {"title","body","sources","reference","animation_note"}, rows)
    print(f"  {tab}: {len(rows)} rows")

wb.save("van-life-timeline-source.xlsx")
print("years tab:", len(ydata), "rows")
