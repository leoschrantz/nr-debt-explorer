"""Builds downloads/North Reading Debt Schedule Calculator.xlsx (version from build/data.json).

Inputs:  build/data.json          assumptions, projects, existing debt (shared with the web explorer)
         build/xlsx_content.json  notes, citations, existing-debt detail, peer reference data
         scenarios.json           the committee's named scenarios (also read by the website)
Usage:   python3 build/build_workbook.py [output.xlsx]      (or run everything with: python3 build/make.py)
After building, build/recalc.py stores calculated values in the file (needs LibreOffice).

Design rules: keep the Town's baseline look (Arial, blue-on-yellow inputs); simple visible formulas only
(IF / ROUND / SUMIF / SUMPRODUCT / PMT / MAX / MIN); show the math.
NOTE: never start a note with "=" (Excel reads it as a formula) - start with "Equals".
"""
import json, math, os, sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule
from openpyxl.chart import BarChart, LineChart, Reference

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
DATA = json.load(open(os.path.join(HERE, "data.json"), encoding="utf-8"))
CONTENT = json.load(open(os.path.join(HERE, "xlsx_content.json"), encoding="utf-8"))
SCENARIOS = json.load(open(os.path.join(ROOT, "scenarios.json"), encoding="utf-8"))["scenarios"]
VER, ASOF = DATA["version"], DATA["asof"]
YEARS = DATA["existing"]["years"]
NY = len(YEARS)
R0, RN = 7, 7 + NY - 1            # year rows on the grid sheets
NSLOT, PR0 = 30, 6                # project slots; first project row
PRN = PR0 + NSLOT - 1

# ---------- styles ----------
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
F = lambda **k: Font(name="Arial", size=k.pop("size", 10), **k)
FILL = lambda rgb: PatternFill("solid", fgColor=rgb)
MONEY = '\\$#,##0;"($"#,##0\\);\\-'
PCT2, PCT1, INT, RATE = "0.00%", "0.0%", "0", '\\$0.00'
WRAP_TOP = Alignment(horizontal="left", vertical="top", wrap_text=True)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

def put(ws, ref, value, kind="plain", fmt=None, bold=None):
    c = ws[ref]
    c.value = value
    if kind == "title":   c.font = F(size=12, bold=True)
    elif kind == "note":  c.font = F(size=9, italic=True, color="555555")
    elif kind == "notew": c.font = F(size=9, italic=True, color="555555"); c.alignment = WRAP_TOP
    elif kind == "bold":  c.font = F(bold=True)
    elif kind == "sec":   c.font = F(bold=True); c.fill = FILL("DDEBF7"); c.border = BOX
    elif kind == "hdr":   c.font = F(bold=True, color="FFFFFF"); c.fill = FILL("1F4E79"); c.alignment = CENTER; c.border = BOX
    elif kind == "grp":   c.font = F(bold=True); c.fill = FILL("DDEBF7"); c.alignment = CENTER; c.border = BOX
    elif kind == "grp2":  c.font = F(bold=True); c.fill = FILL("FCE4D6"); c.alignment = CENTER; c.border = BOX
    elif kind == "grp3":  c.font = F(bold=True); c.fill = FILL("EDEDED"); c.alignment = CENTER; c.border = BOX
    elif kind == "input": c.font = F(color="0000FF"); c.fill = FILL("FFFF99"); c.border = BOX
    elif kind == "calc":  c.font = F(); c.border = BOX
    elif kind == "calcb": c.font = F(bold=True); c.border = BOX
    elif kind == "pull":  c.font = F(color="008000"); c.border = BOX
    elif kind == "wrap":  c.font = F(); c.alignment = WRAP_TOP
    elif kind == "wrapb": c.font = F(bold=True); c.alignment = WRAP_TOP
    elif kind == "cellw": c.font = F(); c.alignment = WRAP_TOP; c.border = BOX
    else:                 c.font = F()
    if bold is not None:
        c.font = Font(name="Arial", size=c.font.size, bold=bold, italic=c.font.italic, color=c.font.color)
    if fmt: c.number_format = fmt
    return c

def row_h(text, width, size=10):
    cpl = max(10, width * (1.3 if size < 10 else 1.15))
    lines = sum(max(1, math.ceil(len(par) / cpl)) for par in str(text).split("\n"))
    return 15 if lines <= 1 else round(1.45 + 11.2 * lines + 1.2, 2)

def note2(sheet, text, width=175):
    """Sheet note under the title, split over rows 3-4 (at a sentence end near the middle) so it does not run far off the page."""
    if len(text) <= width:
        put(sheet, "A3", text, "note"); return
    mid = len(text) // 2
    ends = [k + 1 for k in range(len(text) - 1) if text[k] in ".;" and text[k + 1] == " "]
    cut = min(ends, key=lambda k: abs(k - mid)) if ends else text.rfind(" ", 0, mid)
    put(sheet, "A3", text[:cut].strip(), "note"); put(sheet, "A4", text[cut:].strip(), "note")

def setup(ws, widths, landscape=True):
    ws.sheet_view.showGridLines = False
    for col, w in widths.items(): ws.column_dimensions[col].width = w
    if landscape:
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

def r0(x):
    return math.floor(x + 0.5)

def summarize(on_numbers, A=None):
    """Headline figures for a scenario = the listed project numbers switched On, everything else Off, default settings.
    Same math as the Project Debt Calc tab and the web explorer (verify.py checks all three agree)."""
    A = A or DATA["assumptions"]; ex = DATA["existing"]
    newE, newW = [0] * NY, [0] * NY
    borrowed = interest = 0
    for k, p in enumerate(DATA["projects"]):
        if (k + 1) not in on_numbers: continue
        yrs = max(0, p["start"] - 1 - p["basis"])
        esc = r0(p["land"] * (1 + A["landEsc"]) ** yrs) + r0(p["bldg"] * (1 + A["bldgEsc"]) ** yrs)
        b = max(0, r0(esc * (1 - (p.get("grants") or 0))) - (p.get("cash") or 0) - (p.get("landSale") or 0))
        borrowed += b
        term = int(p["term"]); defer = min(max(0, int(p.get("defer") or 0)), term - 1); n = term - defer; rate = p["rate"]
        if b <= 0 or term < 1 or p["start"] < YEARS[0]: continue
        pay = (r0(b * rate / (1 - (1 + rate) ** -n)) if rate > 0 else r0(b / n)) if p["structure"] == "LPay" else 0
        bal = b
        for t in range(term):
            i = p["start"] + t - YEARS[0]; it = r0(bal * rate)
            pr = 0 if t < defer else (bal if t == term - 1 else (pay - it if p["structure"] == "LPay" else r0(b / n)))
            interest += it
            if i < NY: (newE if p["funding"] == "Excluded" else newW)[i] += pr + it
            bal -= pr
    add = [r0(newE[i] / A["av"] * A["avgHome"]) for i in range(NY)]
    tot = [ex["exempt"][i] + ex["ladder"][i] + ex["burroughs"][i] + ex["voke"][i] + ex["nonexempt"][i] + newE[i] + newW[i] for i in range(NY)]
    ia, it_ = add.index(max(add)), tot.index(max(tot))
    return {"borrowed": borrowed, "interest": interest, "peakAdd": add[ia], "peakY": YEARS[ia], "peakTotal": tot[it_], "peakTotalY": YEARS[it_]}

def build(out_path, overrides=None, assume=None):
    """overrides: {project_index: {field: value}} and assume: {key: value} are used only for testing."""
    A = dict(DATA["assumptions"]); A.update(assume or {})
    projs = [dict(p) for p in DATA["projects"]]
    for i, o in (overrides or {}).items(): projs[int(i)].update(o)
    wb = Workbook()

    # =====================================================================================
    # ASSUMPTIONS  (built first so other sheets can reference its rows by name)
    # =====================================================================================
    wa = wb.active; wa.title = "Assumptions"
    setup(wa, {"A": 56, "B": 16, "C": 3, "D": 110})
    put(wa, "A1", "TOWN of NORTH READING", "title")
    put(wa, "A2", "ASSUMPTIONS — change the blue cells on yellow as new information arrives", "title")
    put(wa, "A3", f"Version {VER} · data as of {ASOF} · every number is cited on the Sources tab", "note")
    AR = {}
    st = {"r": 5}
    def sec(title):
        r = st["r"]
        for col in "ABCD": put(wa, f"{col}{r}", title if col == "A" else None, "sec")
        st["r"] += 1
    def line(key, label, value, note, kind="input", fmt=MONEY):
        r = st["r"]; AR[key] = r
        put(wa, f"A{r}", label)
        put(wa, f"B{r}", value, kind, fmt)
        put(wa, f"D{r}", note, "note")
        st["r"] += 1
    def text(t):
        r = st["r"]
        wa.merge_cells(f"A{r}:D{r}")
        put(wa, f"A{r}", t, "notew")
        wa.row_dimensions[r].height = row_h(t, 175, 9)
        st["r"] += 1
    def gap(): st["r"] += 1
    ref = lambda key: f"Assumptions!$B${AR[key]}"
    loc = lambda key: f"B{AR[key]}"

    sec("TAX BASE (used for tax-rate impact math)")
    line("av", "Total Assessed Value — all property", A["av"],
         "FY2025 certified (DLS Databank, pulled 8/1/2026); tax rate $13.06. KEEP IN STEP with the average home value below — both must come from the same fiscal year. Update both when the FY2027 values are certified.")
    line("home", "Average Single-Family Home Assessed Value", A["avgHome"],
         "FY2025 (DLS): 4,317 single-family parcels; average bill $11,166. The Town’s Oct 2026 Question 10 notice used $883,502 at FY2026 rates — do not mix that with the FY2025 total value above.")
    line("levy", "Total Tax Levy (reference)", A["levy"],
         "FY2025 (DLS). Reference only. FY2025 excess levy capacity was just $35,870 (0.06%) — the operating budget is at the levy limit.")
    line("netrev", "Net Revenue — Town policy definition", A["netRev"],
         "FY2025. Town policy §5.10A: taxes + state aid + local receipts − debt exclusions − SBAB. Used for the Town’s adopted debt and reserve tests below. [S37]")
    gap()
    sec("ESCALATION — the cost of delay (Sources S20–S22)")
    line("besc", "Construction cost escalation, %/yr", A["bldgEsc"],
         "Base 5.0%. ENR/Turner indices ran 4–5%/yr in 2024–25; 30-yr average ≈4.7%; MA public projects recently 8–10%. Sensitivity: 4% low / 8% high.", fmt=PCT2)
    line("lesc", "Land value escalation, %/yr", A["landEsc"],
         "Base 3.5% = Middlesex County FHFA appreciation 2025; 5-yr county average ≈7%. Sensitivity: 2% low / 6% high.", fmt=PCT2)
    line("infl", "General inflation (context only), %/yr", 0.03,
         "CPI-U +3.5%, core +2.6% (June 2026). Not used in formulas — shown to distinguish from construction escalation.", fmt=PCT2)
    gap()
    sec("INTEREST-RATE GUIDANCE (planning assumptions; last reviewed August 2026)")
    r = st["r"]; put(wa, f"A{r}", "Bond Term", "bold"); put(wa, f"B{r}", "Suggested Rate", "bold"); put(wa, f"D{r}", "Why", "bold"); st["r"] += 1
    for key, lab, val, note in [
        ("r10", "10 years", 0.035, "AAA curve ~3.3% at 10 yrs (7/31/2026) + small Aa1 spread."),
        ("r15", "15 years", 0.039, "Interpolated between the published 10- and 20-year points. The Town’s own Oct 2026 Question 10 impact figures are consistent with about 3.9% over 15 years."),
        ("r20", "20 years", 0.0425, "AAA ~4.15% at 20 yrs + Aa1 spread. Comp: Hanover MA (Aa2) 20-yr TIC 3.13%, Feb 2026 — before the spring rate rises, so 4.25% has cushion."),
        ("r25", "25 years", 0.045, "Interpolated between 20- and 30-year points."),
        ("r30", "30 years", 0.0475, "AAA ~4.5% at 30 yrs + Aa1 spread."),
        ("ban", "Short-term note (BAN), 1 year", 0.0325, "Temporary construction financing. Hanover’s Feb 2026 BAN cost 3.08%.")]:
        line(key, lab, val, note, fmt=PCT2)
    text("These are the menu for setting each project’s rate on Projects. Delay guidance: hold rates flat and stress-test ±0.50% / ±1.00% by retyping the project rate. Rates were not refreshed for version 5.0 — ask the Town’s financial advisor for a current scale before a public presentation.")
    gap()
    sec("FIXED vs. VARIABLE, HOW LONG THE TOWN CAN BORROW, AND BACK-LOADING")
    text("MA towns issue essentially all long-term debt as FIXED-RATE general-obligation serial bonds — the rate is locked at sale. Variable-rate debt is effectively unused by towns.")
    text("Legal maximum terms (MGL c.44 §7 + DLS useful-life schedules): land 30 yrs · municipal buildings 30 yrs · major remodeling 30 yrs · fire apparatus 20 yrs · road/sidewalk surface work ~15 yrs · turf/short-life assets ≈10 yrs. Practice: 20–25 yrs for buildings; 30 stretches affordability.")
    text("Typical structure: LEVEL PRINCIPAL. LEVEL PAYMENT is the accepted alternative when budget smoothing matters more than total interest — and it is the slowest repayment shape the law allows (c.44 §19).")
    text("Back-loading: a bond issue may start with about 1–2 interest-only years (first principal is due by the end of the next complete fiscal year). Longer deferral needs short-term notes (BANs, up to 10 years, with principal paydowns from year 3). Refinancing cannot stretch a loan past its original legal term. The Projects tab has a “Principal Deferral (yrs)” column to test this. [S36]")
    gap()
    sec("DEBT POLICY BENCHMARKS")
    line("b5", "Comfortable: total debt service below (% of GF revenues)", 0.05, "Common MA target band 5–8% of general fund revenues (DLS-reviewed town policies).", fmt=PCT1)
    line("b8", "Caution zone: between 5% and", 0.08, "Upper end of the common target band.", fmt=PCT1)
    line("b10", "Policy ceiling: at or above", 0.10, "Widely used ceiling: 10% of revenues. Rating agencies also like ≥65% of principal retired in 10 yrs.", fmt=PCT1)
    line("capPct", "TOWN POLICY: within-levy debt service cap, % of Net Revenue", 0.025,
         "Adopted policy §5.10A (FinCom 11/8/2023): non-exempt (within-levy) debt service should not exceed 2.5% of Net Revenue. Checked every year on Scenario Impact. [S37]", fmt=PCT2)
    line("capAmt", "Within-levy debt service cap in dollars", f"=ROUND({loc('capPct')}*{loc('netrev')},0)",
         "Equals cap % × Net Revenue. FY2027 existing within-levy debt service is about $1.49M, so room for NEW within-levy debt is only about $400,000 a year near-term.", kind="calcb")
    gap()
    sec("CASH & RESERVES — paying cash instead of borrowing (Town policy floors; Sources S28–S31, S37, S38)")
    line("fc", "Certified Free Cash (as of 7/1/2024)", A["freeCash"],
         "ACTUAL — DLS Databank (pulled 8/1/2026). The Town’s 9/10/2026 reserve table showed free cash as PENDING certification, and Oct 2026 Town Meeting spent some of it. UPDATE with the newest certified figure.")
    line("fcPct", "Free cash to keep, % of budget", A["fcFloorPct"], "Town policy §5.10: maintain free cash of at least 5% of the budget; use it only for one-time purposes.", fmt=PCT1)
    line("gf", "General fund revenues / total budget", A["gfRev"],
         "FY2025 actual (DLS): levy $64.85M + state aid $10.22M + local receipts $6.39M + other $11.52M (excl. enterprise & CPA).")
    line("fcFloor", "Free cash to keep, in dollars", f"=ROUND({loc('fcPct')}*{loc('gf')},0)", "Equals % to keep × budget.", kind="calc")
    line("fcAvail", "Free cash available for projects", f"=MAX(0,{loc('fc')}-{loc('fcFloor')})", "Equals free cash − amount to keep (never below $0).", kind="calcb")
    line("st", "Stabilization Fund balance (9/10/2026)", A["stab"],
         "Town reserve table as of September 10, 2026 (Oct 2026 Town Meeting warrant). Spending needs a 2/3 Town Meeting vote. [S38]")
    line("stPct", "Stabilization to keep, % of Net Revenue", A["stabFloorPct"], "Town policy §5.10: minimum target of 10% of Net Revenue.", fmt=PCT1)
    line("stFloor", "Stabilization to keep, in dollars", f"=ROUND({loc('stPct')}*{loc('netrev')},0)", "Equals % to keep × Net Revenue.", kind="calc")
    line("stAbove", "Stabilization above the amount to keep", f"=MAX(0,{loc('st')}-{loc('stFloor')})",
         "Equals balance − amount to keep (never below $0). The fund is currently BELOW its own policy target, so nothing is available.", kind="calc")
    line("stThird", "One-third annual withdrawal limit", f"=ROUND({loc('st')}/3,0)", "Town policy: no more than one third of the balance may be withdrawn in a fiscal year.", kind="calc")
    line("stAvail", "Stabilization available for projects", f"=MIN({loc('stAbove')},{loc('stThird')})", "The smaller of the two lines above.", kind="calcb")
    line("ci", "Capital Improvement Stabilization Fund (CISF) balance (9/10/2026)", A["cisf"],
         "Town reserve table as of September 10, 2026. Majority Town Meeting vote to spend on capital; its purposes include supplementing debt service in peak years. [S38]")
    line("ciPct", "CISF to keep, % of Net Revenue", A["cisfFloorPct"],
         "Town policy §5.10: the CISF band is 1–2% of Net Revenue; 1% is the low end. The fund is far above the band — the most natural cash source for projects.", fmt=PCT1)
    line("ciFloor", "CISF to keep, in dollars", f"=ROUND({loc('ciPct')}*{loc('netrev')},0)", "Equals % to keep × Net Revenue.", kind="calc")
    line("ciAvail", "CISF available for projects", f"=MAX(0,{loc('ci')}-{loc('ciFloor')})", "Equals balance − amount to keep (never below $0).", kind="calcb")
    line("cashAvail", "CASH AVAILABLE WITHIN POLICY", f"={loc('fcAvail')}+{loc('stAvail')}+{loc('ciAvail')}",
         "Equals free cash available + Stabilization available + CISF available.", kind="calcb")
    line("cashApplied", "Cash applied across projects turned ON",
         f'=SUMPRODUCT((Projects!$B${PR0}:$B${PRN}="On")*Projects!$N${PR0}:$N${PRN})', 'Pulled from the Projects tab "Cash Applied" column.', kind="pull")
    line("cashLeft", "CASH LEFT WITHIN POLICY", f"={loc('cashAvail')}-{loc('cashApplied')}",
         "NEGATIVE (red) = the scenario spends more cash than the Town’s reserve policies leave available — scale back, or change a floor knowingly.", kind="calcb")
    line("earn", "Investment earnings rate on town cash, %/yr", A["earnRate"],
         "MMDT Cash Portfolio yielded 3.87% on 7/31/2026; 3.5% is a fair multi-year average. Range: 2.5% low / 4.25% high. Money that is spent stops earning this.", fmt=PCT2)
    text("Not counted as available (restricted purposes, 9/10/2026 balances): Participating Funding Arrangement Stabilization $2,447,837 · Water Infrastructure Stabilization $3,372,138 · Special Education Reserve $611,808 · Solid Waste Stabilization $166,160 · Opioid Stabilization $207,386 · Ambulance Reserve $996,719 · OPEB Trust $6,286,137.")
    gap()
    sec("SALE OF TOWN-OWNED LAND FUND (Sources S32, S33, S38)")
    line("landFund", "Sale of Town Owned Land fund balance (9/10/2026)", A["landFund"],
         "Town reserve table as of September 10, 2026. By law (MGL c.44 §63) this money may only pay for capital purposes or debt. Confirm with the Town Accountant whether any of it is already committed.")
    line("landApplied", "Land-sale fund applied across projects turned ON",
         f'=SUMPRODUCT((Projects!$B${PR0}:$B${PRN}="On")*Projects!$O${PR0}:$O${PRN})', 'Pulled from the Projects tab "Land-Sale Fund Applied" column.', kind="pull")
    line("landLeft", "LAND-SALE FUND LEFT", f"={loc('landFund')}-{loc('landApplied')}", "NEGATIVE (red) = the scenario uses more than the fund holds.", kind="calcb")
    text("Future sales could add to this fund (Oct 2026 Town Meeting authorized selling 3A Colonial Hill Drive and 9 Patley Road). Researched range for further sales: $1–3M conservative; $5–12M only if a sizable non-protected developable parcel is identified. Conservation, park and water land is protected by Article 97. Process: surplus declaration → Town Meeting 2/3 vote → Ch. 30B §16 appraisal and advertised bid; allow 12–24 months.")
    gap()
    sec("DEBT-CLIFF CAPACITY — level-impact sequencing (Sources S34)")
    line("capBase", "Level-impact baseline: excluded debt service ($/yr)", A["capBase"],
         "Default = FY2028 peak of existing + approved excluded debt service. Corroborated: the FY2025 DE-1 (actual excluded debt added to the levy) was $5,697,641 per DLS. Any year at or below this line = no increase vs. the current peak.")
    line("capTerm", "Capacity planning term (yrs)", A["capTerm"], 'Used only to translate capacity into "supportable borrowing."', fmt=INT)
    line("capRate", "Capacity planning rate", A["capRate"], "Used only for the same translation (level principal assumed).", fmt=PCT2)
    line("capPerM", "First-year debt service per $1M borrowed", f"=ROUND(1000000/{loc('capTerm')}+1000000*{loc('capRate')},0)",
         "Equals $1M ÷ term + $1M × rate. Supportable borrowing = remaining capacity ÷ this, × $1M.", kind="calcb")
    red = Font(name="Arial", size=10, bold=True, color="C00000")
    for key in ("cashLeft", "landLeft"):
        wa.conditional_formatting.add(loc(key), CellIsRule(operator="lessThan", formula=["0"], font=red))

    # =====================================================================================
    # READ ME
    # =====================================================================================
    wr = wb.create_sheet("READ ME", 0)
    setup(wr, {"A": 4, "B": 130}, landscape=False)
    put(wr, "A1", "TOWN of NORTH READING", "title")
    put(wr, "A2", "DEBT SCHEDULE CALCULATOR — HOW TO USE THIS WORKBOOK", "title")
    put(wr, "A3", f"Version {VER} · {ASOF}", "note")
    V41 = CONTENT["readme_v41"]
    readme = [
        ("h", "WHAT THIS WORKBOOK DOES"), ("p", V41["B5"]), ("", ""),
        ("h", f"WHAT CHANGED IN VERSIONS 5.0 AND {VER} ({ASOF})"),
        ("p", "•  Version 5.1: new \"Committee Scenarios\" tab lists the committee’s named scenarios, which rows to switch On for each, and their headline results. The workbook now opens on the Baseline: no projects switched On."),
        ("p", "•  Cash is now checked source by source against the Town’s own reserve policies (free cash, Stabilization, CISF), using the Town’s reserve balances as of 9/10/2026. The Sale of Town Owned Land fund ($16.8M) is now a funding source of its own."),
        ("p", "•  Tax on the average home is now computed from the exact (unrounded) tax rate, the same way the Town’s own estimate sheet does it. Earlier versions multiplied the rate after rounding it to the cent, which could be off by a few dollars a year."),
        ("p", "•  New row 27: the $3.5M modular-classroom replacement voted at the October 2026 Town Meeting (Question 10). Fire, Town Hall and school notes updated for 2026 decisions."),
        ("p", "•  The town-to-town comparison was removed from the charts and from the scenario math. The peer figures are kept as a plain reference table on the last tab."),
        ("p", "•  Carried forward from versions 4.3–4.4: the “Principal Deferral (yrs)” column and the Town’s adopted 2.5%-of-Net-Revenue cap on within-levy debt service."), ("", ""),
        ("h", "THE SIX STEPS"),
        ("p", V41["B8"]),
        ("p", V41["B9"] + " 2026 status: the Town will not acquire 97 Main St (June 2026); the October 2026 Town Meeting funded more planning for a new station on Main Street and for renovating Park Street — treat every fire row as a placeholder until the building committee reports."),
        ("p", V41["B10"]),
        ("p", "4.  \"Grants / other funding %\" reduces the amount borrowed (MSBA for schools, MBLC for the library, TIP/state for trails and roads). You can ALSO apply town cash (\"Cash Applied\") or the land-sale fund (\"Land-Sale Fund Applied\") to any project — both reduce the amount borrowed dollar-for-dollar. See the cash section below."),
        ("p", V41["B12"]), ("p", V41["B13"]), ("", ""),
        ("h", "HOW DELAY CHANGES COSTS (the escalation math)"), ("p", V41["B16"]), ("p", V41["B17"]), ("", ""),
        ("h", "PAYING CASH OR USING THE LAND-SALE FUND INSTEAD OF BORROWING"),
        ("p", "CASH: enter a dollar amount in \"Cash Applied\" on a project’s row. Borrowing drops by that amount — but the Town loses the investment income that cash was earning (≈3.5%/yr assumption). Scenario Impact shows that annual loss in the \"Foregone Investment Earnings\" column — it hits the OPERATING budget every year once the cash is spent. The honest economics: borrowing at ~4.25–4.75% vs. cash earning ~3.5% is a thin spread — paying cash saves a little interest and issuance cost, at the price of reserves and flexibility."),
        ("p", "HOW MUCH CASH IS AVAILABLE: the Assumptions tab shows the math line by line. For each source it takes the balance and subtracts the amount the Town’s adopted policy says to keep: free cash (keep 5% of budget), Stabilization (keep 10% of Net Revenue; no more than one third drawn in a year; 2/3 vote), and the Capital Improvement Stabilization Fund (keep 1% of Net Revenue; majority vote). \"Cash left within policy\" turns red if the projects switched On use more than that. Today the CISF is the main source: it sits far above its 1–2% policy band."),
        ("p", "LAND-SALE FUND: the Town holds a Sale of Town Owned Land fund of $16,768,980 (as of 9/10/2026). By law (MGL c.44 §63) it can only pay for capital projects or debt — never the operating budget. Enter an amount in \"Land-Sale Fund Applied\" on a project’s row; the Assumptions tab shows how much is left. Like cash, money taken from the fund stops earning interest. Confirm with the Town Accountant how much of the fund is uncommitted before relying on it."), ("", ""),
        ("h", "PRINCIPAL DEFERRAL (interest-only years)"),
        ("p", "\"Principal Deferral (yrs)\" on the Projects tab makes the first years of a loan interest-only, which lowers early payments while older debt is still being paid. Massachusetts law allows roughly 1–2 such years per bond issue. More than 2 is only possible by staying in short-term notes, which require principal paydowns from year 3 — treat longer deferrals as illustrations to discuss with the Town’s financial advisor. Deferral always increases total interest."), ("", ""),
        ("h", "TOWN POLICY CHECKS"),
        ("p", "Scenario Impact checks every year against (1) the Town’s adopted cap: within-levy debt service no more than 2.5% of Net Revenue (turns red when exceeded), and (2) the common benchmark of total debt service at 5–8% of general fund revenues with a 10% ceiling."), ("", ""),
        ("h", "ADDING A NEW PROJECT"), ("p", V41["B25"]), ("", ""),
        ("h", "REPAYMENT STRUCTURES (level debt vs. pay down early)"), ("p", V41["B28"]), ("", ""),
        ("h", "THE WEB EXPLORER AND SHARING SCENARIOS"),
        ("p", "\"North Reading Debt Scenario Explorer\" is the same math in a point-and-click page (a hosted web page and a matching single HTML file). Members can switch projects on and off, pin one scenario and compare another against it, load the committee’s named scenarios with one click, and pass a scenario to each other as a link or a short code that starts with NR5-. The explorer and this workbook are built from the same data file and are checked against each other to the dollar. This workbook remains the system of record."), ("", ""),
        ("h", "COLOR LEGEND"), ("p", V41["B31"]), ("", ""),
        ("h", "KEY CAVEATS"),
        ("p", V41["B34"]),
        ("p", V41["B35"] + " The Town’s Facilities Master Plan Report (2025) should replace many of them — see Sources S39."),
        ("p", V41["B36"]),
        ("p", "•  Keep fiscal years matched: total assessed value and average home value must come from the same year. The existing-debt tab reflects the FY2027 schedules as provided in June 2026; a margin note on the Town’s exempt schedule shows a higher “2027 Budget” figure ($5,390,695 vs. the schedule’s $4,971,101), which includes short-term note interest and paydowns not in the schedule — confirm with the Town Accountant."),
        ("p", "•  The year grid ends at FY2060. A loan that would run past FY2060 (for example 30 years starting FY2033) shows its payments only through FY2060."),
    ]
    r = 5
    for kind, t in readme:
        if kind == "h": put(wr, f"B{r}", t, "wrapb")
        elif kind == "p":
            put(wr, f"B{r}", t, "wrap"); wr.row_dimensions[r].height = row_h(t, 130)
        r += 1

    # =====================================================================================
    # PROJECTS
    # =====================================================================================
    wp = wb.create_sheet("Projects")
    setup(wp, {"A": 4, "B": 8, "C": 34, "D": 40, "E": 9, "F": 13, "G": 13, "H": 13, "I": 9, "J": 13, "K": 13, "L": 13, "M": 10, "N": 13,
               "O": 13, "P": 13, "Q": 12, "R": 9, "S": 7, "T": 9, "U": 15, "V": 10, "W": 13, "X": 13, "Y": 13, "Z": 120})
    put(wp, "A1", "TOWN of NORTH READING", "title")
    put(wp, "A2", "POTENTIAL PROJECTS — the what-if list (researched baselines; see Sources tab for citations)", "title")
    note2(wp, "Blue-on-yellow cells are yours to change. Turn a row On to include it. Options of the same project are alternatives — turn on only one. Costs auto-escalate from the Cost Basis Year to the year before debt starts.")
    heads = ["#", "Include?", "Project", "Location / Option", "Cost Basis Year", "Land Cost (basis-yr $)", "Building Cost (basis-yr $)", "Total (basis-yr $)",
             "Years Escalated", "Escalated Land", "Escalated Building", "Escalated Total", "Grants / Other Funding %", "Cash Applied ($)",
             "Land-Sale Fund Applied ($)", "Amount Borrowed", "Funding", "Debt Start FY", "Term (yrs)", "Interest Rate", "Structure",
             "Principal Deferral (yrs)", "Annual Payment (if Level Payment)", "First-Year Debt Service", "Total Interest Over Life", "Notes / Source ref"]
    for i, h in enumerate(heads): put(wp, f"{CL(i+1)}5", h, "hdr")
    wp.row_dimensions[5].height = 43.5
    notes = list(CONTENT["project_notes"])
    notes[1] = "Town scenario list (Projects & Scenarios.xlsx). West-side substation on the Flush property; alternative to rows 1 and 3. To test delay, change Debt Start FY (for example 2028 to 2029) and watch the cost grow. To pay part in cash, enter an amount under Cash Applied. [S1]"
    notes[7] += " UPDATE 12/2026: the Town will not acquire 97 Main St (June 2026); Oct 2026 Town Meeting funded continued planning for a new station on Main Street; test fits exist for 86 Main St. [S40]"
    notes[9] += " UPDATE 12/2026: Oct 2026 Town Meeting (Art. 13) also funds study of renovating Park St as a headquarters or sub-station. [S40]"
    notes[11] += " UPDATE 12/2026: Oct 2026 Town Meeting (Art. 14) added Town Hall, 235 North St, to facilities planning; a senior/intergenerational center may use part of the site. [S38]"
    notes[16] += " NOTE 12/2026: the modular-replacement piece is now a separate $3.5M Town-funded project (row 27) — if both are On, reduce this scope. [S38]"
    notes[26] = ("Oct 5, 2026 Town Meeting (Art. 12) appropriated $3,500,000 to remove and replace the modular classrooms at the Hood and Little schools, to be borrowed only if the debt exclusion passed "
                 "(Nov 3, 2026 ballot Question 10 — CONFIRM THE RESULT with the Town Clerk before turning On). Cost Basis Year 2027 so no escalation is added to the voted amount. "
                 "15 years at 3.9%, level payment, reproduces the Town’s published impact of about $0.06 per $1,000 (Town: $52.96 on an $883,502 home at FY2026 values). [S38]")
    FUND = {"Excluded": "Excluded", "WithinLevy": "Within Levy"}
    STRUCT = {"LP": "Level Principal", "LPay": "Level Payment"}
    for k in range(NSLOT):
        r = PR0 + k
        p = projs[k] if k < len(projs) else None
        put(wp, f"A{r}", k + 1)
        put(wp, f"B{r}", ("On" if p["on"] else "Off") if p else "Off", "input")
        put(wp, f"C{r}", p["name"] if p else None, "input")
        put(wp, f"D{r}", p["option"] if p else None, "input")
        put(wp, f"E{r}", p["basis"] if p else None, "input", INT)
        put(wp, f"F{r}", p["land"] if p else None, "input", MONEY)
        put(wp, f"G{r}", p["bldg"] if p else None, "input", MONEY)
        put(wp, f"H{r}", f'=IF(AND(F{r}="",G{r}=""),"",N(F{r})+N(G{r}))', "calc", MONEY)
        put(wp, f"I{r}", f'=IF(OR(E{r}="",R{r}=""),"",MAX(0,R{r}-1-E{r}))', "calc", "#,##0")
        put(wp, f"J{r}", f'=IF($I{r}="","",ROUND(N(F{r})*(1+{ref("lesc")})^$I{r},0))', "calc", MONEY)
        put(wp, f"K{r}", f'=IF($I{r}="","",ROUND(N(G{r})*(1+{ref("besc")})^$I{r},0))', "calc", MONEY)
        put(wp, f"L{r}", f'=IF($I{r}="","",J{r}+K{r})', "calc", MONEY)
        put(wp, f"M{r}", (p.get("grants") or 0) if p else None, "input", PCT1)
        put(wp, f"N{r}", (p.get("cash") or None) if p else None, "input", MONEY)
        put(wp, f"O{r}", (p.get("landSale") or None) if p else None, "input", MONEY)
        put(wp, f"P{r}", f'=IF(L{r}="","",MAX(0,ROUND(L{r}*(1-N(M{r})),0)-N(N{r})-N(O{r})))', "calcb", MONEY)
        put(wp, f"Q{r}", FUND[p["funding"]] if p else "Excluded", "input")
        put(wp, f"R{r}", p["start"] if p else None, "input", INT)
        put(wp, f"S{r}", p["term"] if p else 25, "input", INT)
        put(wp, f"T{r}", p["rate"] if p else 0.045, "input", PCT2)
        put(wp, f"U{r}", STRUCT[p["structure"]] if p else "Level Principal", "input")
        put(wp, f"V{r}", (p.get("defer") or None) if p else None, "input", INT)
        put(wp, f"W{r}", f'=IF(OR(P{r}="",P{r}=0),"",IF(U{r}="Level Payment",ROUND(-PMT(T{r},S{r}-N(V{r}),P{r}),0),"n/a"))', "calc", MONEY)
        put(wp, f"X{r}", f'=IF(OR(P{r}="",P{r}=0),"",IF(N(V{r})>0,ROUND(P{r}*T{r},0),IF(U{r}="Level Payment",W{r},ROUND(P{r}/S{r},0)+ROUND(P{r}*T{r},0))))', "calc", MONEY)
        put(wp, f"Y{r}", f'=IF(OR(P{r}="",P{r}=0),"",IF(U{r}="Level Payment",W{r}*(S{r}-N(V{r}))-P{r}+ROUND(P{r}*T{r},0)*N(V{r}),ROUND(P{r}*T{r}*N(V{r})+P{r}*T{r}*(S{r}-N(V{r})+1)/2,0)))', "calc", MONEY)
        note = notes[k] if k < len(notes) else None
        c = put(wp, f"Z{r}", note or None, "input"); c.alignment = WRAP_TOP
        wp.row_dimensions[r].height = min(row_h(note or "", 120), 60)
    foot = [
        "Escalation math: Years Escalated = (Debt Start FY − 1) − Cost Basis Year; land grows at the land rate, building at the construction rate (Assumptions tab).",
        "Amount Borrowed = Escalated Total × (1 − Grants %) − Cash Applied − Land-Sale Fund Applied (floored at $0).",
        "Cash Applied: reduces borrowing but costs the Town its investment earnings every year (see Scenario Impact \"Foregone Investment Earnings\" and the Assumptions cash check).",
        "Land-Sale Fund Applied: draws on the Sale of Town Owned Land fund; MGL c.44 §63 allows it for capital or debt only. The Assumptions tab shows how much of the fund is left.",
        "Funding: \"Excluded\" = Prop 2½ debt-exclusion vote passes; debt service is added to the levy. \"Within Levy\" = must fit inside the budget (Town cap: 2.5% of Net Revenue).",
        "Debt Start FY = first fiscal year a bond payment appears (construction year typically carried on BANs; permanent debt starts the following FY).",
        "Principal Deferral (yrs) = interest-only years at the start. Leave blank for none. About 1–2 years is what one bond issue allows (MGL c.44 §19).",
        "Total Interest Over Life is a closed-form figure; it matches the year-by-year schedule on Project Debt Calc within a few dollars of rounding.",
        "Legal max terms: land & buildings 30 yrs; fire apparatus 20 yrs; road surface ~15 yrs; short-life assets ~10 yrs. See Assumptions.",
        "Preloaded baselines are researched planning placeholders — every number is cited on the Sources tab ([S#] = Sources row). Replace with Town studies as they arrive.",
    ]
    for i, t in enumerate(foot): put(wp, f"B{PRN + 2 + i}", t, "note")
    for sq, f1 in [(f"B{PR0}:B{PRN}", '"On,Off"'), (f"Q{PR0}:Q{PRN}", '"Excluded,Within Levy"'), (f"U{PR0}:U{PRN}", '"Level Principal,Level Payment"')]:
        dv = DataValidation(type="list", formula1=f1, allow_blank=False); dv.add(sq); wp.add_data_validation(dv)
    wp.freeze_panes = "E6"

    # =====================================================================================
    # COMMITTEE SCENARIOS
    # =====================================================================================
    wk = wb.create_sheet("Committee Scenarios")
    setup(wk, {"A": 4, "B": 40, "C": 16, "D": 70, "E": 15, "F": 15, "G": 8, "H": 15, "I": 16, "J": 8})
    put(wk, "A1", "TOWN of NORTH READING", "title")
    put(wk, "A2", "COMMITTEE SCENARIOS — the named options the committee is comparing", "title")
    note2(wk, "To see a scenario live: on the Projects tab set Include? to On for the rows listed here and Off for every other row, then read Scenario Impact and Charts. The results below are a fixed snapshot, not formulas: they were computed when this file was built, with the default assumptions and each project’s default timing, term and rate. They match the Committee scenarios table in the web explorer.")
    for i, h in enumerate(["#", "Scenario", "Rows to switch On (Projects tab #)", "What is in it", "New Borrowing", "Peak Added Tax on Avg Home (per yr)", "Peak FY",
                           "Total Interest on New Debt", "Peak Total Tax-Levy Debt Svc", "Peak FY"]): put(wk, f"{CL(i+1)}5", h, "hdr")
    wk.row_dimensions[5].height = 43.5
    for i, sc in enumerate(SCENARIOS):
        r = 6 + i
        nums = sc.get("projects")
        put(wk, f"A{r}", i + 1, "cellw")
        put(wk, f"B{r}", sc["name"], "cellw", bold=True)
        if nums is None:
            put(wk, f"C{r}", "custom settings", "cellw"); desc = sc.get("note", "") + " This scenario changes settings beyond On/Off; load it in the web explorer to see it."
            put(wk, f"D{r}", desc, "cellw")
            for col in "EFGHIJ": put(wk, f"{col}{r}", None, "calc")
        else:
            put(wk, f"C{r}", ", ".join(str(n) for n in nums) if nums else "none", "cellw")
            names = "; ".join(f"#{n} {DATA['projects'][n-1]['name']} ({DATA['projects'][n-1]['option']})" for n in nums)
            desc = sc.get("note", "") + ((" Rows: " + names + ".") if names else "")
            put(wk, f"D{r}", desc, "cellw")
            m = summarize(set(nums), A)
            put(wk, f"E{r}", m["borrowed"], "calc", MONEY); put(wk, f"F{r}", m["peakAdd"], "calc", MONEY)
            put(wk, f"G{r}", m["peakY"] if m["peakAdd"] else None, "calc", INT)
            put(wk, f"H{r}", m["interest"], "calc", MONEY); put(wk, f"I{r}", m["peakTotal"], "calc", MONEY); put(wk, f"J{r}", m["peakTotalY"], "calc", INT)
        wk.row_dimensions[r].height = max(row_h(desc, 70), 27)
    rr = 6 + len(SCENARIOS) + 1
    for t in ["New Borrowing = escalated cost × (1 − grants %) − cash − land-sale fund, summed over the rows switched On.",
              "Peak Added Tax on Avg Home = the highest year of (new excluded debt service ÷ total assessed value × average home value).",
              "Total Interest on New Debt comes from the year-by-year schedule over each loan’s full life.",
              "Peak Total Tax-Levy Debt Svc = the highest year of existing + new debt service, excluded and within-levy together.",
              "To add or change a scenario, tell Claude (or edit scenarios.json in the project repository) — both tools are rebuilt from that one list."]:
        put(wk, f"B{rr}", t, "note"); rr += 1
    wk.freeze_panes = "C6"

    # =====================================================================================
    # EXISTING DEBT
    # =====================================================================================
    we = wb.create_sheet("Existing Debt")
    setup(we, {"A": 9, **{c: 13 for c in "BCDEFGIJKMN"}, "H": 14, "L": 15})
    put(we, "A1", "TOWN of NORTH READING", "title")
    put(we, "A2", "EXISTING DEBT SERVICE — CONSOLIDATED", "title")
    note2(we, "Transcribed from the Town’s FY2027 debt schedule files (June 2026) — do not edit. Ladder Truck / Burroughs Bridge / Voke are approved projects not yet in those schedules; estimates from the Town’s \"Estimated Debt and Tax Rate Impact\" sheet.")
    for rng, t, kind in [("B5:D5", "EXEMPT (DEBT-EXCLUDED) — FY2027 Exempt Schedule (incl. Chestnut Bridge & new MS/HS)", "grp"),
                         ("E5:G5", "APPROVED, NOT YET IN SCHEDULES (ESTIMATES)", "grp2"), ("H5:H5", "TOTAL EXCLUDED", "grp"),
                         ("I5:K5", "NON-EXEMPT (WITHIN LEVY) — FY2027 Non-Exempt Schedule", "grp"), ("L5:L5", "TOTAL TAX LEVY", "grp"),
                         ("M5:N5", "ENTERPRISES (user fees — reference only)", "grp3")]:
        a, b = rng.split(":")
        for col in range(we[a].column, we[b].column + 1): put(we, f"{CL(col)}5", None, kind)
        put(we, a, t, kind)
        if a != b: we.merge_cells(rng)
    we.row_dimensions[5].height = 35.05; we.row_dimensions[6].height = 39.75
    eh = ["FISCAL YEAR", "Principal", "Interest", "Total Debt Svc", "Ladder Truck (est.)", "Burroughs Bridge (est.)", "Voke Renovation (est.)",
          "Total Excluded Debt Svc", "Principal", "Interest", "Total Debt Svc", "TOTAL TAX-LEVY DEBT SVC", "Water Debt Svc", "Hillview Debt Svc"]
    for i, h in enumerate(eh): put(we, f"{CL(i+1)}6", h, "hdr")
    for i, row in enumerate(CONTENT["existing"]):
        r = R0 + i
        assert row["A"] == YEARS[i]
        put(we, f"A{r}", row["A"], "calc")
        for col in "BCEFGIJMN": put(we, f"{col}{r}", row[col], "calc", MONEY)
        put(we, f"D{r}", f"=B{r}+C{r}", "calc", MONEY)
        put(we, f"H{r}", f"=D{r}+E{r}+F{r}+G{r}", "calcb", MONEY)
        put(we, f"K{r}", f"=I{r}+J{r}", "calc", MONEY)
        put(we, f"L{r}", f"=H{r}+K{r}", "calcb", MONEY)
    put(we, f"A{RN+1}", "TOTALS", "calcb")
    for col in "BCDEFGHIJKLMN": put(we, f"{col}{RN+1}", f"=SUM({col}{R0}:{col}{RN})", "calcb", MONEY)
    we.freeze_panes = "B7"

    # =====================================================================================
    # PROJECT DEBT CALC
    # =====================================================================================
    wc = wb.create_sheet("Project Debt Calc")
    setup(wc, {"A": 9})
    put(wc, "A1", "TOWN of NORTH READING", "title")
    put(wc, "A2", "PROJECT DEBT CALCULATOR — the math, shown year by year", "title")
    note2(wc, "For each project turned On: Interest = beginning balance × rate. Level Principal: principal = amount ÷ repayment years. Level Payment: constant total payment (Projects col W); principal = payment − interest. Interest-only years (Principal Deferral) pay no principal. Final year pays off the balance exactly.")
    put(wc, "A5", "Funding →", "note"); put(wc, "A6", "FISCAL YEAR", "bold")
    wc.row_dimensions[4].height = 23.85; wc.row_dimensions[6].height = 46.25
    for i, y in enumerate(YEARS): put(wc, f"A{R0+i}", y, "calc")
    last_slot_col = 1 + 4 * NSLOT
    for k in range(NSLOT):
        pr = PR0 + k
        cb, cp, ci, cd = (CL(2 + 4*k + j) for j in range(4))
        for col in (cb, cp, ci, cd):
            wc.column_dimensions[col].width = 12
            put(wc, f"{col}4", None, "grp")
        put(wc, f"{cb}4", f'=IF(Projects!C{pr}="","(empty slot #{k+1})",Projects!C{pr}&" — "&Projects!D{pr})', "grp")
        wc.merge_cells(f"{cb}4:{cd}4")
        c = put(wc, f"{cd}5", f'=IF(Projects!B{pr}="On",Projects!Q{pr},"Off")', "note"); c.alignment = CENTER; c.border = BOX
        for col, h in zip((cb, cp, ci, cd), ("Balance (start of yr)", "Principal", "Interest", "Debt Service")): put(wc, f"{col}6", h, "hdr")
        P = lambda col: f"Projects!${col}${pr}"
        for i in range(NY):
            r = R0 + i
            if i == 0:
                bal = f'=IF({P("B")}<>"On",0,IF($A{r}={P("R")},N({P("P")}),0))'
            else:
                bal = (f'=IF({P("B")}<>"On",0,IF($A{r}={P("R")},N({P("P")}),IF(OR($A{r}<{P("R")},$A{r}>={P("R")}+{P("S")}),0,{cb}{r-1}-{cp}{r-1})))')
            put(wc, f"{cb}{r}", bal, "calc", MONEY)
            put(wc, f"{cp}{r}", (f'=IF({cb}{r}=0,0,IF($A{r}<{P("R")}+N({P("V")}),0,IF($A{r}={P("R")}+{P("S")}-1,{cb}{r},'
                                 f'IF({P("U")}="Level Payment",{P("W")}-{ci}{r},ROUND(N({P("P")})/({P("S")}-N({P("V")})),0)))))'), "calc", MONEY)
            put(wc, f"{ci}{r}", f'=ROUND({cb}{r}*{P("T")},0)', "calc", MONEY)
            put(wc, f"{cd}{r}", f"={cp}{r}+{ci}{r}", "calc", MONEY)
    c1, cN = CL(2), CL(last_slot_col)
    cEX, cWL, cTOT = CL(last_slot_col + 2), CL(last_slot_col + 3), CL(last_slot_col + 4)
    for col, h in ((cEX, "NEW DEBT SVC — EXCLUDED (sum)"), (cWL, "NEW DEBT SVC — WITHIN LEVY (sum)"), (cTOT, "NEW DEBT SVC — TOTAL")):
        wc.column_dimensions[col].width = 14; put(wc, f"{col}6", h, "grp2")
    for i in range(NY):
        r = R0 + i
        put(wc, f"{cEX}{r}", f'=SUMIF(${c1}$5:${cN}$5,"Excluded",${c1}{r}:${cN}{r})', "calcb", MONEY)
        put(wc, f"{cWL}{r}", f'=SUMIF(${c1}$5:${cN}$5,"Within Levy",${c1}{r}:${cN}{r})', "calcb", MONEY)
        put(wc, f"{cTOT}{r}", f"={cEX}{r}+{cWL}{r}", "calcb", MONEY)
    wc.freeze_panes = "B7"

    # =====================================================================================
    # SCENARIO IMPACT
    # =====================================================================================
    ws = wb.create_sheet("Scenario Impact")
    setup(ws, {"A": 9, **{CL(i): 13 for i in range(2, 20)}, "N": 15, "O": 14, "R": 16, "S": 16})
    put(ws, "A1", "TOWN of NORTH READING", "title")
    put(ws, "A2", "SCENARIO IMPACT — what the selected projects do to debt service and taxes", "title")
    note2(ws, "Green cells pull from other tabs; nothing here is typed by hand. Tax math: rate impact per $1,000 = excluded debt service ÷ (total assessed value ÷ 1,000), shown rounded to the cent; tax on the average home = excluded debt service ÷ total assessed value × average home value (uses the exact rate, not the rounded one). Assessed values held constant. Cash and land-sale money is assumed spent in the construction year (debt start − 1); foregone earnings = money spent to date × earnings rate.")
    for rng, t, kind in [("B5:D5", "EXCLUDED DEBT (raises the tax rate)", "grp"), ("E5:G5", "WITHIN-LEVY DEBT (inside the budget)", "grp"), ("H5:H5", "ALL TAX-LEVY", "grp"),
                         ("I5:J5", "TAX IMPACT OF ALL EXCLUDED DEBT", "grp2"), ("K5:L5", "TAX IMPACT OF NEW PROJECTS ONLY", "grp2"), ("M5:M5", "BENCHMARK CHECK", "grp3"),
                         ("N5:O5", "CASH FUNDING IMPACT (operating budget)", "grp3"), ("P5:R5", "DEBT-CLIFF CAPACITY (sequencing)", "grp"), ("S5:S5", "TOWN POLICY CHECK", "grp2")]:
        a, b = rng.split(":")
        for col in range(ws[a].column, ws[b].column + 1): put(ws, f"{CL(col)}5", None, kind)
        put(ws, a, t, kind)
        if a != b: ws.merge_cells(rng)
    ws.row_dimensions[5].height = 35.05; ws.row_dimensions[6].height = 58
    sh = ["FISCAL YEAR", "Existing Excluded Debt Svc", "New Projects — Excluded", "Total Excluded Debt Svc", "Existing Within-Levy Debt Svc", "New Projects — Within Levy",
          "Total Within-Levy Debt Svc", "TOTAL TAX-LEVY DEBT SVC", "Tax Rate Impact per $1,000", "Tax on Avg Single-Family Home", "Added Tax Rate per $1,000", "Added Tax on Avg Home",
          "Debt Svc as % of GF Revenues", "Town Cash & Land-Sale Fund Spent To Date", "Foregone Investment Earnings (per yr)", "Level-Impact Baseline",
          "Remaining Capacity vs Baseline", "Supportable New Borrowing (debt starting this FY)", "Within-Levy Debt Svc as % of Net Revenue (cap 2.5%)"]
    for i, h in enumerate(sh): put(ws, f"{CL(i+1)}6", h, "hdr")
    PB, PN, PO, PRr = (f"Projects!${c}${PR0}:${c}${PRN}" for c in "BNOR")
    for i, y in enumerate(YEARS):
        r = R0 + i
        put(ws, f"A{r}", y, "calc")
        put(ws, f"B{r}", f"='Existing Debt'!H{r}", "pull", MONEY)
        put(ws, f"C{r}", f"='Project Debt Calc'!{cEX}{r}", "pull", MONEY)
        put(ws, f"D{r}", f"=B{r}+C{r}", "calcb", MONEY)
        put(ws, f"E{r}", f"='Existing Debt'!K{r}", "pull", MONEY)
        put(ws, f"F{r}", f"='Project Debt Calc'!{cWL}{r}", "pull", MONEY)
        put(ws, f"G{r}", f"=E{r}+F{r}", "calcb", MONEY)
        put(ws, f"H{r}", f"=D{r}+G{r}", "calcb", MONEY)
        put(ws, f"I{r}", f"=ROUND(D{r}/({ref('av')}/1000),2)", "calc", RATE)
        put(ws, f"J{r}", f"=ROUND(D{r}/{ref('av')}*{ref('home')},0)", "calc", MONEY)
        put(ws, f"K{r}", f"=ROUND(C{r}/({ref('av')}/1000),2)", "calc", RATE)
        put(ws, f"L{r}", f"=ROUND(C{r}/{ref('av')}*{ref('home')},0)", "calcb", MONEY)
        put(ws, f"M{r}", f"=H{r}/{ref('gf')}", "calc", PCT2)
        put(ws, f"N{r}", f'=SUMPRODUCT(({PB}="On")*({PRr}-1<=$A{r})*({PN}+{PO}))', "calc", MONEY)
        put(ws, f"O{r}", f"=ROUND(N{r}*{ref('earn')},0)", "calcb", MONEY)
        put(ws, f"P{r}", f"={ref('capBase')}", "pull", MONEY)
        put(ws, f"Q{r}", f"=MAX(0,P{r}-D{r})", "calc", MONEY)
        put(ws, f"R{r}", f"=ROUND(Q{r}/(1/{ref('capTerm')}+{ref('capRate')}),0)", "calcb", MONEY)
        put(ws, f"S{r}", f"=G{r}/{ref('netrev')}", "calc", PCT2)
    ws.conditional_formatting.add(f"S{R0}:S{RN}", CellIsRule(operator="greaterThan", formula=[ref("capPct")], font=red))
    ws.conditional_formatting.add(f"M{R0}:M{RN}", CellIsRule(operator="greaterThanOrEqual", formula=[ref("b10")], font=red))
    ws.freeze_panes = "B7"

    # =====================================================================================
    # CHARTS
    # =====================================================================================
    wch = wb.create_sheet("Charts")
    wch.sheet_view.showGridLines = False
    put(wch, "A1", "TOWN of NORTH READING", "title")
    put(wch, "A2", "CHARTS — update automatically with the scenario", "title")
    cats = Reference(ws, min_col=1, min_row=R0, max_row=RN)
    def series(chart, cols):
        for col in cols:
            chart.add_data(Reference(ws, min_col=col, min_row=6, max_row=RN), titles_from_data=True)
        chart.set_categories(cats)
    def frame(chart, title, ytitle, anchor, fmt='\\$#,##0'):
        chart.title = title; chart.y_axis.title = ytitle; chart.x_axis.title = "Fiscal year"
        chart.y_axis.number_format = fmt
        chart.height = 8.5; chart.width = 24; chart.legend.position = "b"
        chart.x_axis.delete = False; chart.y_axis.delete = False
        chart.x_axis.tickLblSkip = 2
        wch.add_chart(chart, anchor)
    c1_ = BarChart(); c1_.type = "col"; c1_.grouping = "stacked"; c1_.overlap = 100
    series(c1_, [2, 5, 3, 6])
    for s, rgb in zip(c1_.series, ["2A78D6", "EB6834", "1BAF7A", "EDA100"]): s.graphicalProperties.solidFill = rgb; s.graphicalProperties.line.solidFill = rgb
    frame(c1_, "Annual tax-levy debt service — existing and new", "Debt service", "A4")
    c2_ = LineChart(); series(c2_, [12])
    c2_.series[0].graphicalProperties.line.solidFill = "2A78D6"; c2_.series[0].smooth = False
    frame(c2_, "Added annual tax on the average single-family home — new projects only", "Dollars per year", "A23")
    c3_ = LineChart(); series(c3_, [4, 16])
    c3_.series[0].graphicalProperties.line.solidFill = "2A78D6"; c3_.series[0].smooth = False
    c3_.series[1].graphicalProperties.line.solidFill = "8A897F"; c3_.series[1].graphicalProperties.line.dashStyle = "dash"; c3_.series[1].smooth = False
    frame(c3_, "The debt cliff — total excluded debt service vs. the level-impact baseline", "Debt service", "A42")
    c4_ = BarChart(); c4_.type = "col"; series(c4_, [18])
    c4_.series[0].graphicalProperties.solidFill = "1BAF7A"
    frame(c4_, "Sequencing — supportable new borrowing if debt starts in each year", "Borrowing", "A61")

    # =====================================================================================
    # SOURCES
    # =====================================================================================
    wsr = wb.create_sheet("Sources")
    setup(wsr, {"A": 6, "B": 34, "C": 30, "D": 14, "E": 120})
    put(wsr, "A1", "TOWN of NORTH READING", "title")
    put(wsr, "A2", "SOURCES & CONFIDENCE — where every preloaded number came from", "title")
    note2(wsr, "Researched July–Aug 2026; rows S38–S40 added December 2026. [S#] tags on the Projects tab point to rows here. Confidence: HIGH = Town’s own documents; MEDIUM = strong comparables; LOW = placeholder pending a Town study.")
    for i, h in enumerate(["ID", "Item", "Assumption used", "Confidence", "Basis & sources (URLs)"]): put(wsr, f"{CL(i+1)}5", h, "hdr")
    src = sorted([list(x) for x in CONTENT["sources"] if x[0]], key=lambda x: int(x[0][1:]))
    for x in src:
        if x[0] == "S28":
            x[1] = "Free cash $7,604,096 (7/1/2024) and FY2024 stabilization totals"
            x[4] += " VERSION 5.0: the calculator now uses the Town’s 9/10/2026 fund-by-fund balances (S38) for Stabilization and CISF; the DLS combined FY2024 figure is kept only on the Peer Data tab."
        if x[0] == "S30":
            x[1] = "Reserve floors (version 5.0: the Town’s own policy)"
            x[2] = "Keep free cash ≥5% of budget; Stabilization ≥10% of Net Revenue; CISF ≥1% of Net Revenue"
            x[4] = "Town §5.10 financial policies (S37) replace the earlier generic 10%-of-revenues floor. Context that still applies: " + x[4].replace(" NR’s own reserve policy not public.", "")
        if x[0] == "S32":
            x[4] += " VERSION 5.0 CORRECTION: the Town still holds a Sale of Town Owned Land fund of $16,768,980 as of 9/10/2026 (S38) — the proceeds have not all been spent."
    src += [
        ["S36", "Back-loading / restructuring law (principal deferral)", "About 1–2 interest-only years per bond issue; longer only through BANs with paydowns", "HIGH (statute)",
         "MGL c.44 §19 (level debt service is the slowest legal repayment shape; first principal due by the end of the next complete fiscal year), §17 (BANs up to 10 years, principal paydowns from year 3), §21A (refunding cannot extend beyond the original legal term and must pass a present-value test), §7–§8 (terms): malegislature.gov. Advance refundings ended federally in 2017; the 2015 MS/HS bonds may be at their 10-year call — a current refunding for savings is worth raising with the Town’s financial advisor."],
        ["S37", "Town financial policies (§5.10)", "Within-levy debt service ≤2.5% of Net Revenue; Stabilization ≥10% of Net Revenue and ≤1/3 withdrawn per year; CISF 1–2% of Net Revenue; free cash ≥5% of budget", "HIGH (Town policy)",
         "Town of North Reading “Fiscal Policy Updates — §5.10 Policies,” approved by the Finance Committee 11/8/2023 (PDF provided for this project, Aug 2026). Net Revenue = taxes + state aid + local receipts − debt exclusions − SBAB. Also: stabilization contribution goal $400–500k/yr; pay-as-you-go preferred; capital item = $25,000+ with a 5+ year life."],
        ["S38", "Reserve balances as of 9/10/2026; October 2026 Town Meeting", "Stabilization $5,980,931; CISF $6,481,969; Sale of Town Owned Land $16,768,980; modular classrooms $3,500,000 (Art. 12)", "HIGH (Town warrant)",
         "Town of North Reading October 2026 Annual Town Meeting Warrant (northreadingma.gov/DocumentCenter/View/7752), reserve table “As of September 10, 2026” (free cash shown as pending). Art. 4: $250,000 free cash to CISF. Art. 12: modular classrooms at Hood and Little. Art. 13: fire station planning $330,317.65. Art. 14: Town Hall added to facilities planning. Art. 16–17: sale of 3A Colonial Hill Drive and 9 Patley Road. Ballot Question 10 notice with the Town’s tax-impact figures: northreadingma.gov/m/newsflash/home/detail/148 (posted 10/14/2026). The result of the 11/3/2026 vote was not confirmed when this version was built — see the Town Clerk’s official results."],
        ["S39", "Facilities Master Plan Report (2025)", "NOT YET LOADED — the Town’s own project list and rough budgets should replace the placeholders on the Projects tab", "HIGH (Town doc) once loaded",
         "Facilities Master Plan Committee page: northreadingma.gov/257/Facilities-Master-Plan-Committee; report: northreadingma.gov/DocumentCenter/View/3604. Committee established 11/19/2018; disbanded by the Select Board 5/4/2026. The PDF could not be downloaded automatically — save it into the project folder to load its numbers."],
        ["S40", "Fire station status, 2026", "97 Main St not acquired; planning continues for Main Street and Park Street", "MEDIUM (headline + warrant)",
         "Local Headline News, “Town will not acquire 97 Main St. property” (June 4, 2026; article behind a paywall). October 2026 warrant Art. 13 ($200,000 free cash + $130,317.65 re-appropriated): continued planning for a new fire station on Main Street and renovation of Park Street as a headquarters or sub-station. Building project documents: northreadingfire.org/building-project (86 Main St test fits 4/24/2026; 97 Main St options 3/6/2026)."],
    ]
    for i, x in enumerate(src):
        r = 6 + i
        put(wsr, f"A{r}", x[0], "cellw", bold=True)
        for j in range(1, 5): put(wsr, f"{CL(j+1)}{r}", x[j], "cellw")
        wsr.row_dimensions[r].height = max(row_h(x[4], 120), row_h(x[2], 30), row_h(x[1], 34), 27)
    wsr.freeze_panes = "A6"

    # =====================================================================================
    # PEER DATA (reference only)
    # =====================================================================================
    wpe = wb.create_sheet("Peer Data (reference)")
    setup(wpe, {"A": 14, "B": 9, "C": 14, "D": 16, "E": 13, "F": 9, "G": 13, "H": 9, "I": 10, "J": 13, "K": 10, "L": 14, "M": 10, "N": 12, "O": 13, "P": 56})
    put(wpe, "A1", "TOWN of NORTH READING", "title")
    put(wpe, "A2", "PEER DATA — reference only", "title")
    note2(wpe, "Kept for reference at the committee’s request. Nothing on this tab feeds any calculation or chart. Data: DLS Gateway, pulled 8/1/2026 (reserves and debt FY2024; budgets and tax bills FY2025) — see Sources S35. Towns differ in how they book reserves and debt, so compare with care.")
    ph = ["Community", "Population", "Total Budget FY25 ($)", "Bond Rating(s)", "Free Cash 7/1/24 ($)", "Free Cash % of Budget", "Stabilization Funds FY24 ($)", "Stab. % of Budget",
          "Total Reserves % of Budget", "GF Debt Service FY24 ($)", "Debt Svc % of GF Spending", "Outstanding Debt FY24 ($)", "Debt per Capita", "Avg Single-Family Tax Bill FY25",
          "Excluded Debt on FY25 Levy (DE-1)", "Notes / basis"]
    for i, h in enumerate(ph): put(wpe, f"{CL(i+1)}5", h, "hdr")
    wpe.row_dimensions[5].height = 45.75
    for i, row in enumerate(CONTENT["peers"]):
        r = 6 + i
        put(wpe, f"A{r}", row["A"], "calcb")
        put(wpe, f"B{r}", row["B"], "calc", "#,##0"); put(wpe, f"C{r}", row["C"], "calc", MONEY)
        c = put(wpe, f"D{r}", row["D"], "calc"); c.alignment = WRAP_TOP
        put(wpe, f"E{r}", row["E"], "calc", MONEY); put(wpe, f"F{r}", f'=IF(OR(E{r}="",C{r}=""),"",E{r}/C{r})', "calc", PCT2)
        put(wpe, f"G{r}", row["G"], "calc", MONEY); put(wpe, f"H{r}", f'=IF(OR(G{r}="",C{r}=""),"",G{r}/C{r})', "calc", PCT2)
        put(wpe, f"I{r}", f'=IF(OR(E{r}="",G{r}="",C{r}=""),"",(E{r}+G{r})/C{r})', "calc", PCT2)
        put(wpe, f"J{r}", row["J"], "calc", MONEY); put(wpe, f"K{r}", row["K"], "calc", PCT2)
        put(wpe, f"L{r}", row["L"], "calc", MONEY); put(wpe, f"M{r}", f'=IF(OR(L{r}="",B{r}=""),"",ROUND(L{r}/B{r},0))', "calc", MONEY)
        put(wpe, f"N{r}", row["N"], "calc", MONEY); put(wpe, f"O{r}", row["O"], "calc", MONEY)
        c = put(wpe, f"P{r}", row["P"], "calc"); c.alignment = WRAP_TOP
        wpe.row_dimensions[r].height = 33.75
    for i, t in enumerate(CONTENT["peer_notes"]):
        r = 15 + i
        wpe.merge_cells(f"A{r}:L{r}"); put(wpe, f"A{r}", t, "notew"); wpe.row_dimensions[r].height = row_h(t, 150, 9)
    wpe.freeze_panes = "B6"

    wb._sheets = [wb[n] for n in ["READ ME", "Assumptions", "Projects", "Committee Scenarios", "Existing Debt", "Project Debt Calc", "Scenario Impact", "Charts", "Sources", "Peer Data (reference)"]]
    wb.active = 0
    wb.properties.title = f"North Reading Debt Schedule Calculator v{VER}"
    wb.calculation.fullCalcOnLoad = True      # Excel recalculates everything when the file is opened
    wb.save(out_path)
    return {"assump_rows": AR, "agg_cols": (cEX, cWL, cTOT)}

if __name__ == "__main__":
    out = sys.argv[1] if len(sys.argv) > 1 else os.path.join(ROOT, "downloads", "North Reading Debt Schedule Calculator.xlsx")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    info = build(out)
    print("built", out, info["agg_cols"])
