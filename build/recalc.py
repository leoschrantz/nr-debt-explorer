"""Stores calculated values in an .xlsx workbook and reports formula errors.

openpyxl writes formulas without their results. LibreOffice opens a copy, calculates every formula and saves it;
this script then checks every cell for Excel errors and replaces the original with the calculated copy.

Usage:  python3 build/recalc.py "downloads/North Reading Debt Schedule Calculator.xlsx"
Prints one line of JSON: {"status": "success", "total_errors": 0, "total_formulas": N, "error_summary": {}}
Needs LibreOffice ("soffice"). If it is missing, see build/setup.sh.
"""
import json, os, shutil, subprocess, sys, tempfile

ERRORS = ("#VALUE!", "#REF!", "#DIV/0!", "#NAME?", "#N/A", "#NUM!", "#NULL!")

def find_soffice():
    for name in ("soffice", "libreoffice", "localc"):
        exe = shutil.which(name)
        if exe: return exe
    for exe in ("/usr/bin/soffice", "/usr/lib/libreoffice/program/soffice", "/opt/libreoffice/program/soffice",
                "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        if os.path.exists(exe): return exe
    return None

def recalc(path, timeout=180):
    import openpyxl
    exe = find_soffice()
    if not exe:
        return {"status": "error", "error": "LibreOffice (soffice) was not found. Install it (see build/setup.sh) and run again."}
    path = os.path.abspath(path)
    with tempfile.TemporaryDirectory() as tmp:
        outdir = os.path.join(tmp, "out")
        cmd = [exe, "-env:UserInstallation=file://" + os.path.join(tmp, "profile"), "--headless", "--norestore",
               "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", outdir, path]
        try:
            run = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)
        except subprocess.TimeoutExpired:
            return {"status": "error", "error": f"LibreOffice did not finish within {timeout} seconds."}
        out = os.path.join(outdir, os.path.basename(path))
        if not os.path.exists(out):
            return {"status": "error", "error": "LibreOffice did not produce a file: " + (run.stderr or run.stdout or "").strip()[:300]}
        formulas = openpyxl.load_workbook(out)
        values = openpyxl.load_workbook(out, data_only=True)
        total, found = 0, {}
        for ws in formulas:
            vs = values[ws.title]
            for row in ws.iter_rows():
                for c in row:
                    if isinstance(c.value, str) and c.value.startswith("="):
                        total += 1
                        v = vs[c.coordinate].value
                        if isinstance(v, str) and v in ERRORS:
                            found.setdefault(v, []).append(f"{ws.title}!{c.coordinate}")
        shutil.copyfile(out, path)
    n = sum(len(v) for v in found.values())
    return {"status": "success" if n == 0 else "errors_found", "total_errors": n, "total_formulas": total,
            "error_summary": {k: {"count": len(v), "locations": v[:20]} for k, v in found.items()}}

if __name__ == "__main__":
    if len(sys.argv) < 2:
        raise SystemExit("usage: python3 build/recalc.py workbook.xlsx [timeout_seconds]")
    print(json.dumps(recalc(sys.argv[1], int(sys.argv[2]) if len(sys.argv) > 2 else 180)))
