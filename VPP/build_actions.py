"""Builds one tidy table of VPP actions from the 2025 and 2026 tracking workbooks.

One row per action per category (several utilities on one filing are joined with '; '): a filing tagged with two categories counts as two
actions, matching how the 2025 Numbers tab counts them.
Usage: python3 -I build_actions.py <2025.xlsx> <2026.xlsx> <out.json>
"""
import json, re, sys
import openpyxl

F2025, F2026, OUT = sys.argv[1], sys.argv[2], sys.argv[3]

STATES = ["Alabama","Alaska","Arizona","Arkansas","California","Colorado","Connecticut","Delaware",
  "District of Columbia","Florida","Georgia","Hawaii","Idaho","Illinois","Indiana","Iowa","Kansas",
  "Kentucky","Louisiana","Maine","Maryland","Massachusetts","Michigan","Minnesota","Mississippi",
  "Missouri","Montana","Nebraska","Nevada","New Hampshire","New Jersey","New Mexico","New York",
  "North Carolina","North Dakota","Ohio","Oklahoma","Oregon","Pennsylvania","Rhode Island",
  "South Carolina","South Dakota","Tennessee","Texas","Utah","Vermont","Virginia","Washington",
  "West Virginia","Wisconsin","Wyoming","Puerto Rico"]
ABBR = {"DC":"District of Columbia","MA":"Massachusetts","NJ":"New Jersey","NY":"New York","Ny":"New York",
        "N":"New York","NC":"North Carolina","PA":"Pennsylvania","WA":"Washington","WV":"West Virginia"}

def split_state(label):
    label = label.strip()
    for s in sorted(STATES, key=len, reverse=True):
        if label.lower().startswith(s.lower() + " ") or label.lower() == s.lower():
            return s, label[len(s):].strip()
    first, _, rest = label.partition(" ")
    if first in ABBR:
        return ABBR[first], rest.strip()
    raise ValueError(f"No state in {label!r}")

# ---- categories -------------------------------------------------------------
CANON = {
  "utility dr program": "Utility DR Program",
  "utility demand response program": "Utility DR Program",
  "utility storage program": "Utility Storage / Multi-Tech Program",
  "utility storage or multi-technology program": "Utility Storage / Multi-Tech Program",
  "utility managed charging program": "Utility Managed Charging Program",
  "utility managed charging": "Utility Managed Charging Program",
  "state storage program": "State Storage / Multi-Tech Program",
  "state storage or multi-technology program": "State Storage / Multi-Tech Program",
  "state managed charging program": "State Managed Charging Program",
  "state dr program": "State DR Program",
  "state rules": "State Rules", "utility rules": "Utility Rules",
  "wholesale market participation": "Wholesale Market Participation",
  "wholesale market": "Wholesale Market Participation",
  "wholesale markets": "Wholesale Market Participation",
  "investigation": "Investigation",
  "planning & procurement": "Planning & Procurement", "procurement": "Planning & Procurement",
  "planning": "Planning & Procurement",
  "state target": "State Target", "target": "State Target", "utility target": "Utility Target",
}

def categories(raw):
    """'Utility DR Program, Storage Program' -> both Utility categories (prefix carries forward)."""
    out, prefix = [], None
    if not raw:
        return out
    for part in re.split(r",", str(raw)):
        p = re.sub(r"\s+", " ", part.strip().lower())
        if not p:
            continue
        if p == "state/utility dr program":
            out += ["State DR Program", "Utility DR Program"]; continue
        m = re.match(r"(state|utility) ", p)
        if m:
            prefix = m.group(1)
        elif prefix and p.split(" ")[0] in ("dr", "storage", "managed"):
            p = prefix + " " + p
        if p not in CANON:
            raise ValueError(f"Unknown category {raw!r} -> {p!r}")
        out.append(CANON[p])
    return list(dict.fromkeys(out))

def family(cat):
    if cat.startswith("Utility") and "Program" in cat: return "Utility programs"
    if cat.startswith("State") and "Program" in cat: return "State programs"
    if cat in ("State Rules", "Utility Rules", "State Target", "Utility Target"): return "Rules & targets"
    if cat == "Wholesale Market Participation": return "Wholesale markets"
    return "Investigation & planning"

STATUS = {"E":"Enacted","ENACTED":"Enacted","I":"Introduced","INTRODUCED":"Introduced","D":"Dead","DEAD":"Dead",
          "V":"Vetoed","VETOED":"Vetoed","P1":"Passed one chamber","P2":"Passed both chambers",
          "ADOPTED":"Adopted","INTRODUCED/DEAD":"Dead","INTRODUCED/SUBSTITUTED":"Introduced (substituted)"}
def status(raw):
    if not raw: return ""
    s = str(raw).strip()
    return STATUS.get(s.upper(), s[:1].upper() + s[1:])

# ---- identifier tokens used to match the same filing across sheets and years --------
def tokens(ident):
    ident = re.sub(r"(?i)\b(docket|case|city council|no\.?)\b", " ", ident)
    out = set()
    for piece in re.split(r"[/,]| and ", ident):
        t = re.sub(r"[\s.\-]", "", piece).upper()
        t = re.sub(r"^(HOUSE|H)B", "HB", t); t = re.sub(r"^(SENATE|S)B", "SB", t)
        if t: out.add(t)
    return out

# ---- utilities named as filers in 2025 descriptions ------------------------
UTIL = [("Tucson Electric Power","Tucson Electric Power"),
  ("APS","Arizona Public Service"),("Arizona Public Service","Arizona Public Service"),
  ("Xcel","Xcel Energy"),("Delmarva","Delmarva Power"),("Georgia Power","Georgia Power"),
  ("Idaho Power","Idaho Power"),("Commonwealth Edison","ComEd"),("ComEd","ComEd"),("Ameren","Ameren"),
  ("Indiana Michigan Power","Indiana Michigan Power"),("Evergy","Evergy"),
  ("Entergy New Orleans","Entergy New Orleans"),("Entergy Louisiana","Entergy Louisiana"),
  ("Liberty Utilities","Liberty Utilities"),("Nevada Power","Nevada Power (NV Energy)"),
  ("Sierra Pacific","Sierra Pacific Power (NV Energy)"),("Rockland Electric","Rockland Electric"),
  ("Duke Energy Carolinas","Duke Energy Carolinas"),("Duke Energy Ohio","Duke Energy Ohio"),
  ("Duke Energy filed","Duke Energy"),("PacifiCorp","PacifiCorp"),("Portland General Electric","Portland General Electric"),
  ("PPL Electric","PPL Electric Utilities"),("Rhode Island Energy","Rhode Island Energy"),
  ("Green Mountain Power","Green Mountain Power"),("Dominion","Dominion Energy Virginia"),
  ("Appalachian Power","Appalachian Power"),("Puget Sound Energy","Puget Sound Energy"),
  ("Madison Gas","Madison Gas & Electric"),("Rocky Mountain Power","Rocky Mountain Power"),
  ("Eversource","Eversource"),("PE filed","Potomac Edison"),("United Illuminating","United Illuminating"),
  ("Efficiency Maine","Efficiency Maine Trust"),("HECO","Hawaiian Electric")]
NOT_UTILITY_SPECIFIC = "Statewide / not utility-specific"
NOT_TAGGED = "Utility not yet tagged"

def utilities_from(text, highlight):
    hl = {"BGE":"BGE","PHI":"PHI (Pepco, Delmarva)","PE":"Potomac Edison","APS":"Arizona Public Service"}
    if highlight:
        m = re.fullmatch(r"\s*(BGE|PHI|PE)\s*", highlight)
        if m: return [hl[m.group(1)]]
    head = (text or "")[:260]
    found = []
    for needle, name in UTIL:
        if needle in head and name not in found:
            found.append(name)
    if "Tucson Electric Power" in found and "Xcel Energy" in found: found.remove("Xcel Energy")
    return found

def link_text(url):
    return url if url and re.match(r"https?://", url) else ""

rows = []

# ---- 2025 --------------------------------------------------------------------
wb = openpyxl.load_workbook(F2025)
ws = wb["2025 Actions"]
recs = []
for r in range(2, ws.max_row + 1):
    st, typ, lr, stat, src, hl, desc = (ws.cell(r, c).value for c in range(1, 8))
    url = ws.cell(r, 5).hyperlink.target if ws.cell(r, 5).hyperlink else ""
    if not any([st, typ, lr, stat, src, hl, desc]):
        continue
    if not st and recs:   # merged-cell continuation: a companion bill or docket
        recs[-1]["sources"].append({"label": str(src).strip(), "url": link_text(url)})
        continue
    if not src and not desc:   # placeholder rows ("forthcoming", blank)
        continue
    recs.append({"state": "District of Columbia" if st == "DC" else st.strip(), "type": typ, "track": lr,
                 "status": status(stat), "sources": [{"label": str(src).strip(), "url": link_text(url)}],
                 "highlight": (hl or "").strip(), "desc": (desc or "").strip(), "row": r})
# Fill blanks the sheet leaves for rows whose type is given elsewhere.
for rec in recs:
    if not rec["type"]:
        if rec["state"] == "Colorado": rec["type"], rec["track"] = "Utility Storage or Multi-Technology Program", "Regulatory"
        if rec["state"] == "Nevada": rec["type"] = "Utility DR Program, Storage Program"
links_by_token = {}
info_2025 = {}
for i, rec in enumerate(recs):
    utils = utilities_from(rec["desc"], rec["highlight"])
    if rec["row"] == 79: utils = []   # NY statewide IOU directive; Con Edison only named as background
    for s in rec["sources"]:
        for t in tokens(s["label"]):
            if s["url"]: links_by_token.setdefault((rec["state"], t), s["url"])
            info_2025.setdefault((rec["state"], t), {"utilities": utils, "desc": rec["desc"]})
    for cat in categories(rec["type"]):
        if True:
            u = "; ".join(utils) or NOT_UTILITY_SPECIFIC
            rows.append({"action_id": f"2025-{rec['row']}", "year": 2025, "periods": "2025",
              "state": rec["state"], "track": rec["track"], "category": cat, "family": family(cat),
              "status": rec["status"], "utility": u,
              "source": " / ".join(s["label"] for s in rec["sources"]),
              "url": next((s["url"] for s in rec["sources"] if s["url"]), ""),
              "url2": (rec["sources"][1]["url"] if len(rec["sources"]) > 1 else ""),
              "highlight": rec["highlight"], "description": rec["desc"], "description_note": ""})

# ---- 2026 --------------------------------------------------------------------
wb = openpyxl.load_workbook(F2026)
ALIASES = {("Texas", ""): "ADER", ("District of Columbia", "thing"): "RFP",
           ("Indiana", "46390"): "46391", ("Hawaii", "Docket 2026-0084"): "2026-0084",
           ("Massachusetts", "HB 2270"): "SB 2270"}
TRACKS = [("Regulatory", 1, 2, None), ("Legislative", 4, 5, 6), ("Other", 8, 9, None)]

def read_sheet(name):
    ws = wb[name]; items = []
    for track, cl, cc, cs in TRACKS:
        for r in range(2, ws.max_row + 1):
            label = ws.cell(r, cl).value
            if not label or not str(label).strip(): continue
            state, ident = split_state(str(label))
            ident = ALIASES.get((state, ident), ident)
            catraw = ws.cell(r, cc).value
            if catraw and str(catraw).startswith("http"):
                catraw = None
            items.append({"track": track, "state": state, "ident": ident, "label": f"{state} {ident}".strip(),
                          "cats": categories(catraw), "status": status(ws.cell(r, cs).value) if cs else "",
                          "toks": tokens(ident) or {ident.upper()}})
    return items

total = read_sheet("2026 Total")
quarters = {q: read_sheet(f"{q} 2026") for q in ("Q1", "Q2", "Q3")}

def overlap(a, b):
    return bool(a & b) or any(x.startswith(y) or y.startswith(x) for x in a for y in b if min(len(x), len(y)) >= 10)

def find(item, pool):
    """Same state and a shared identifier; same track preferred (the Total tab files some items under Other)."""
    cands = [x for x in pool if x["state"] == item["state"] and overlap(x["toks"], item["toks"])]
    cands.sort(key=lambda x: (x["ident"] != item["ident"], x["track"] != item["track"]))
    return (cands or [None])[0]

master = list(total)
for q, pool in quarters.items():   # anything in a quarter but missing from the Total tab
    for it in pool:
        if not find(it, master) and it["cats"]:
            master.append(dict(it))

DC_URL = "https://dcpsc.org/Clean-Energy/Innovations/PowerPath-DC/Virtual-Power-Plant.aspx"
for n, it in enumerate(master):
    inq = {q: find(it, pool) for q, pool in quarters.items()}
    cats = it["cats"] or next((x["cats"] for x in inq.values() if x and x["cats"]), [])
    stat = it["status"] or next((x["status"] for x in reversed(list(inq.values())) if x and x["status"]), "")
    periods = [q for q, x in inq.items() if x]
    url = next((links_by_token[(it["state"], t)] for t in it["toks"] if (it["state"], t) in links_by_token), "")
    if it["state"] == "District of Columbia": url = url or DC_URL
    prior = next((info_2025[(it["state"], t)] for t in it["toks"] if (it["state"], t) in info_2025), None)
    utils = list(prior["utilities"]) if prior else []
    if "ComEd" in it["ident"]: utils = ["ComEd"]
    if "Ameren" in it["ident"]: utils = ["Ameren"]
    if it["track"] != "Regulatory": utils = []
    for cat in (cats or ["Uncategorized"]):
        if True:
            u = "; ".join(utils) or (NOT_TAGGED if it["track"] == "Regulatory" else NOT_UTILITY_SPECIFIC)
            rows.append({"action_id": f"2026-{n}", "year": 2026, "periods": " ".join(["2026"] + periods),
              "state": it["state"], "track": it["track"], "category": cat,
              "family": family(cat) if cat != "Uncategorized" else "Uncategorized",
              "status": stat, "utility": u, "source": it["ident"] or it["label"], "url": url, "url2": "",
              "highlight": "", "description": "",
              "description_note": (prior["desc"] if prior else "")})

# Quarter highlights listed beside the Q2 and Q3 tabs.
highlights = []
for q in ("Q2", "Q3"):
    ws = wb[f"{q} 2026"]
    for r in range(2, ws.max_row + 1):
        v = ws.cell(r, 10).value
        if not v or not str(v).strip(): continue
        if str(v).strip().lower().startswith("some additional options"): break
        highlights.append({"quarter": q, "order": len([h for h in highlights if h["quarter"] == q]) + 1,
                           "text": str(v).strip()})

code = open(__file__, encoding="utf8").read()
json.dump({"rows": rows, "meta": [
    {"label": "build_actions.py", "value": code, "type": "code", "lang": "python"},
    {"label": "Inputs", "value": "2025_VPP_Actions.xlsx (2025 Actions tab); 2026_VPP_Actions.xlsx (Q1, Q2, Q3 and 2026 Total tabs)"}]},
    open(OUT, "w"), ensure_ascii=False)
json.dump({"rows": highlights, "meta": [
    {"label": "build_actions.py", "value": code, "type": "code", "lang": "python"},
    {"label": "Input", "value": "2026_VPP_Actions.xlsx, 'Potential Top Actions to Highlight' column on the Q2 and Q3 tabs"}]},
    open(OUT.replace(".json", "_highlights.json"), "w"), ensure_ascii=False)
print(len(rows), "rows;", len(highlights), "highlights")
