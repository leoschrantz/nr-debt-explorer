"""Checks that the Excel workbook and the web explorer agree, year by year:
  - the default (Baseline), a stress scenario, and every committee scenario in scenarios.json
  - the fixed results on the Committee Scenarios tab against both
Usage: python3 build/verify.py     Needs LibreOffice (recalculation) and Playwright with Chromium/Chrome (to run the page).
Run build_html.py and build_workbook.py first (make.py does all of it in order)."""
import asyncio, json, os, subprocess, sys
import openpyxl
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import build_workbook as bw
ROOT = os.path.dirname(HERE)
RECALC = os.environ.get("RECALC", os.path.join(HERE, "recalc.py"))     # set RECALC to another recalculation script if you have one
PAGE = "file://" + os.path.join(ROOT, "downloads", "North Reading Debt Scenario Explorer.html")
TMP = os.path.join(HERE, "out", "_verify"); os.makedirs(TMP, exist_ok=True)
STRESS = {1: {"on": True, "defer": 2, "cash": 2000000, "landSale": 1500000}, 7: {"on": True, "structure": "LPay", "defer": 1, "landSale": 5000000},
          8: {"on": True}, 14: {"on": True}, 17: {"on": True}, 19: {"on": True}, 21: {"on": True, "cash": 300000}, 26: {"on": True}}
ASSUME = {"earnRate": 0.04, "bldgEsc": 0.06}

async def launch(pw):
    """Playwright's own Chromium if it is installed, otherwise the machine's Chrome."""
    try:
        return await pw.chromium.launch()
    except Exception:
        for exe in ("/usr/bin/google-chrome", "/usr/bin/chromium", "/usr/bin/chromium-browser"):
            if os.path.exists(exe): return await pw.chromium.launch(executable_path=exe)
        raise

def excel(name, overrides, assume):
    path = os.path.join(TMP, name)
    info = bw.build(path, overrides, assume)
    out = subprocess.run([sys.executable, RECALC, path, "120"], capture_output=True, text=True).stdout
    res = json.loads(out); assert res["total_errors"] == 0, res
    wb = openpyxl.load_workbook(path, data_only=True)
    si, pj, wa = wb["Scenario Impact"], wb["Projects"], wb["Assumptions"]
    rows = []
    for r in range(bw.R0, bw.RN + 1):
        v = lambda c: si[f"{c}{r}"].value
        rows.append(dict(y=v("A"), exExcl=v("B"), newExcl=v("C"), exWL=v("E"), newWL=v("F"), total=v("H"), taxRate=v("I"), home=v("J"),
                         addRate=v("K"), addHome=v("L"), pctRev=v("M"), cash=v("N"), foregone=v("O"), capacity=v("Q"), supportable=v("R"), wlPct=v("S")))
    AR = info["assump_rows"]
    a = {k: wa[f"B{AR[k]}"].value for k in ("cashAvail", "cashLeft", "landLeft", "fcAvail", "stAvail", "ciAvail", "capAmt")}
    borrowed = [pj[f"P{bw.PR0+k}"].value for k in range(bw.NSLOT)]
    totint = [pj[f"Y{bw.PR0+k}"].value for k in range(bw.NSLOT)]
    return rows, a, borrowed, totint, res["total_formulas"]

async def page_rows(overrides, assume):
    from playwright.async_api import async_playwright
    async with async_playwright() as pw:
        b = await launch(pw); pg = await b.new_page()
        await pg.goto(PAGE); await pg.wait_for_timeout(300)
        res = await pg.evaluate("""([ov, as]) => { reset(); Object.assign(A, as); for (const i in ov) Object.assign(PROJS[i], ov[i]); update();
            const S = LAST_S; return {rows: S.rows, cp: S.cashPos, borrowed: S.per.map(x => x.c.borrowed), totI: S.per.map(x => x.am.totI), on: PROJS.map(p => p.on)}; }""",
            [{str(k): v for k, v in overrides.items()}, assume])
        await b.close(); return res

def compare(tag, overrides, assume):
    rows, a, borrowed, totint, nf = excel(tag + ".xlsx", overrides, assume)
    web = asyncio.run(page_rows(overrides, assume))
    worst = {}
    for xr, wr in zip(rows, web["rows"]):
        assert xr["y"] == wr["y"]
        for k in xr:
            if k == "y": continue
            d = abs((xr[k] or 0) - wr[k]); tol = 1e-9 if k in ("pctRev", "wlPct") else (0.0051 if k in ("taxRate", "addRate") else 1.0)
            # existing-debt cents: Excel keeps cents, the page uses whole dollars
            worst[k] = max(worst.get(k, 0), d)
            assert d <= max(tol, 1e-6 * abs(wr[k])) or (k in ("pctRev", "wlPct") and d < 2e-8), (tag, xr["y"], k, xr[k], wr[k])
    cp = web["cp"]
    assert a["cashAvail"] == cp["avail"] and a["cashLeft"] == cp["headroom"] and a["landLeft"] == cp["landLeft"], (a, cp)
    for k, (xb, wbv) in enumerate(zip(borrowed, web["borrowed"])):
        assert (xb or 0) == wbv, ("borrowed", k, xb, wbv)
    intd = max(abs((totint[k] or 0) - web["totI"][k]) for k in range(len(web["totI"])) if web["on"][k]) if any(web["on"]) else 0
    assert intd <= 60, ("total interest", [(k, totint[k], web["totI"][k]) for k in range(len(web["totI"])) if web["on"][k]])
    print(f"{tag}: {nf} formulas, 0 errors; Excel = web page on all {len(rows)} years. Largest differences: "
          + ", ".join(f"{k} {v:.4g}" for k, v in worst.items() if v) + f"; closed-form total interest vs schedule: up to ${intd:,.0f}")
    return rows, a

rows, a = compare("default (baseline)", {}, {})
compare("stress", STRESS, ASSUME)

# committee scenarios: Excel variant = web page on every year, and the static summary (python) = the page's own table
async def page_committee():
    from playwright.async_api import async_playwright
    async with async_playwright() as pw:
        b = await launch(pw); pg = await b.new_page()
        await pg.goto(PAGE); await pg.wait_for_timeout(300)
        res = await pg.evaluate("() => COMMITTEE.map(c => ({name: c.name, borrowed: c.borrowed, interest: c.interest, peakAdd: c.peakAdd, peakY: c.peakY, peakTotal: c.peakTotal, peakTotalY: c.peakTotalY}))")
        await b.close(); return res
web_c = asyncio.run(page_committee())
assert len(web_c) == len(bw.SCENARIOS), (len(web_c), len(bw.SCENARIOS))
for sc, wc in zip(bw.SCENARIOS, web_c):
    if "projects" not in sc: continue
    nums = set(sc["projects"])
    m = bw.summarize(nums)
    for k in m: assert abs(m[k] - wc[k]) < 0.01, ("committee summary", sc["name"], k, m[k], wc[k])
    xrows, _ = compare("committee: " + sc["name"], {k: {"on": (k + 1) in nums} for k in range(len(bw.DATA["projects"]))}, {})
    assert abs(max(r["addHome"] for r in xrows) - m["peakAdd"]) < 0.01 and abs(max(r["total"] for r in xrows) - m["peakTotal"]) < 0.01, sc["name"]
    print("   summary:", sc["name"], "|", {k: (round(v) if isinstance(v, float) else v) for k, v in m.items()})
print("baseline: FY2028", {k: rows[2][k] for k in ("newExcl", "home", "addHome", "taxRate")}, "| FY2038", {k: rows[12][k] for k in ("capacity", "supportable")}, "|", a)
