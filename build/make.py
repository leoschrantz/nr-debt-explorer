"""One command to rebuild and check everything:   python3 build/make.py

  1. build_html.py      -> index.html (live site) and downloads/...Explorer.html (offline copy)
  2. build_workbook.py  -> downloads/...Calculator.xlsx
  3. recalc.py          -> stores calculated values in the workbook; must report 0 errors
  4. verify.py          -> Excel and the web page must agree on every year, for every committee scenario

Options:  --no-verify   skip step 4 (faster; use only for text-only changes)
Steps 3-4 need LibreOffice, and step 4 needs Playwright. If they are missing, run:  bash build/setup.sh
"""
import json, os, subprocess, sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
XLSX = os.path.join(ROOT, "downloads", "North Reading Debt Schedule Calculator.xlsx")
RECALC = os.environ.get("RECALC", os.path.join(HERE, "recalc.py"))

def run(script, *args):
    print(f"\n== {os.path.basename(script)} ==", flush=True)
    r = subprocess.run([sys.executable, script, *args], cwd=ROOT)
    if r.returncode: raise SystemExit(f"STOPPED: {os.path.basename(script)} failed. Nothing should be committed until this is fixed.")

run(os.path.join(HERE, "build_html.py"))
run(os.path.join(HERE, "build_workbook.py"))

print("\n== recalculate the workbook ==", flush=True)
out = subprocess.run([sys.executable, RECALC, XLSX, "180"], capture_output=True, text=True, cwd=ROOT).stdout.strip()
try: res = json.loads(out)
except Exception: res = {"status": "error", "error": out[:300] or "no output"}
print(json.dumps(res))
if res.get("status") == "error":
    print("\nWARNING: the workbook was built but NOT recalculated or verified (" + str(res.get("error")) + ").\n"
          "It still works when opened in Excel, but do not publish numbers from this build until make.py passes. Try: bash build/setup.sh")
    raise SystemExit(2)
if res.get("total_errors"): raise SystemExit("STOPPED: the workbook has formula errors (see above).")

if "--no-verify" in sys.argv:
    print("\nSkipped verify.py (--no-verify).")
else:
    run(os.path.join(HERE, "verify.py"))
print("\nALL GOOD: index.html, downloads/ and the workbook are rebuilt" + ("" if "--no-verify" in sys.argv else " and verified") + ".")
