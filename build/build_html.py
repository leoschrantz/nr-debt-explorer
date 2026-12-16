"""Builds the North Reading Debt Scenario Explorer from build/src + build/data.json + scenarios.json.

Writes:
  index.html                                             the live website (GitHub Pages); has "Copy link" and reads scenarios.json when it loads
  downloads/North Reading Debt Scenario Explorer.html    standalone copy that works offline ("Save as a file" re-embeds itself)
  build/out/nr-debt-explorer-hosted.html                 page fragment for the Claude-hosted copy (scratch; not committed)

Usage:  python3 build/build_html.py        (or run everything with: python3 build/make.py)
Never edit index.html by hand: change build/src or build/data.json and rebuild.
"""
import base64, json, os, re

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)                 # repository root: index.html and scenarios.json live here
SRC = os.path.join(HERE, "src")
OUT = os.path.join(HERE, "out")              # scratch output (not committed)
DL = os.path.join(ROOT, "downloads")
os.makedirs(OUT, exist_ok=True); os.makedirs(DL, exist_ok=True)

def read(name):
    with open(os.path.join(SRC, name), encoding="utf-8") as f:
        return f.read()

data = json.load(open(os.path.join(HERE, "data.json"), encoding="utf-8"))
# committee scenarios: baked into every version; the website also re-reads scenarios.json when it loads
scen_path = os.path.join(ROOT, "scenarios.json")
data["committee"] = json.load(open(scen_path, encoding="utf-8"))["scenarios"]
css, body, js = read("style.css"), read("body.html"), read("app.js")
body = body.replace("__VER__", data["version"]).replace("__ASOF__", data["asof"])
data_js = "const DATA = " + json.dumps(data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/") + ";\n"

TITLE = "North Reading Debt Scenario Explorer"
FONT = '<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Public+Sans:wght@400;600;700&display=swap">'
SEARCH = ("Interactive what-if tool for the Town of North Reading, Massachusetts. Switch potential capital projects on or off, "
          "change timing, term, rate and funding, and see the effect on annual debt service, the tax rate and the average "
          "single-family tax bill from FY2026 to FY2060. Charts, tiles and a year-by-year table; a debt schedule calculator "
          "and municipal bond scenario planner.")

def script(mode):
    code = js
    if mode == "hosted":   # a hosted page cannot hand the viewer a file, so the "Save as a file" code is left out
        code = re.sub(r"/\*FILE-ONLY\*/.*?/\*END-FILE-ONLY\*/\n", "", code, flags=re.S)
        assert "download" not in code and "TPLB64)" not in code
    return "<script>\n" + data_js + code.replace("__MODE__", mode) + "</script>\n"

# ---- standalone file (tokens __STATE__ / __TPLB64__ stay in the template, filled below) ----
file_tpl = ("<!DOCTYPE html>\n<html lang=\"en\">\n<head>\n<meta charset=\"utf-8\">\n"
            "<meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">\n"
            f"<title>{TITLE}</title>\n{FONT}\n<style>\n{css}</style>\n</head>\n<body>\n{body}{script('file')}</body>\n</html>\n")
assert file_tpl.count("__STATE__") == 1 and file_tpl.count("__TPLB64__") == 1, "token count"
b64 = base64.b64encode(file_tpl.encode("utf-8")).decode("ascii")
final = file_tpl.replace("__STATE__", "null").replace("__TPLB64__", b64)
with open(os.path.join(DL, TITLE + ".html"), "w", encoding="utf-8") as f:
    f.write(final)

# ---- website version for GitHub Pages: same page, plus "Copy link"; its "Save as a file" hands out the standalone file ----
web = ("<!DOCTYPE html>\n<html lang=\"en\">\n<head>\n<meta charset=\"utf-8\">\n"
       "<meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">\n"
       "<meta name=\"robots\" content=\"noindex\">\n"      # keeps a working draft out of search engines; delete this line to allow indexing
       f"<title>{TITLE}</title>\n{FONT}\n<style>\n{css}</style>\n</head>\n<body>\n{body}{script('web')}</body>\n</html>\n")
web = web.replace("__STATE__", "null").replace("__TPLB64__", b64)
with open(os.path.join(ROOT, "index.html"), "w", encoding="utf-8") as f:      # the live site (GitHub Pages serves the repository root)
    f.write(web)

# ---- hosted fragment (no doctype/html/head/body: the host wraps it) ----
hosted = (f"<title>{TITLE}</title>\n<meta name=\"claude:search\" content=\"{SEARCH}\">\n"
          "<meta name=\"claude:viewport-fit-sides\" content=\"cover\">\n"
          f"{FONT}\n<style>\n{css}</style>\n{body}{script('hosted')}")
hosted = hosted.replace("__STATE__", "null").replace("__TPLB64__", "")
with open(os.path.join(OUT, "nr-debt-explorer-hosted.html"), "w", encoding="utf-8") as f:
    f.write(hosted)

# crude check for stray non-ASCII lookalikes in CSS color values
for m in re.finditer(r"#[0-9A-Za-z]*[^\x00-\x7F][0-9A-Za-z]*", css):
    raise SystemExit("non-ASCII character in a CSS color: " + m.group(0))
print("built", len(final), "bytes (file),", len(hosted), "bytes (hosted),", len(web), "bytes (website)")
