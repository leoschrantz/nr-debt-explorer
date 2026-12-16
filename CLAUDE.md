# Working instructions for Claude

This repository holds two tools for the Town of North Reading, MA and everything needed to rebuild them:

- a **web page** (`index.html`, served by GitHub Pages) and
- an **Excel workbook** (`downloads/North Reading Debt Schedule Calculator.xlsx`), which is the system of record.

Both are generated from the same data, and a check proves they agree. Start every session by reading `docs/STATUS.md`.

## Who this is for, and the owner's ground rules

- The readers are the **Finance Committee and, potentially, the general public**. Keep everything simple.
- **Stick to the general format of the Town's baseline Excel sheets** (Arial, blue-on-yellow input cells, one row per fiscal year).
- **Avoid complex formulas and show the math.** Workbook formulas are limited to IF, ROUND, SUMIF, SUMPRODUCT, PMT, MAX, MIN and IFERROR. If a result needs more than that, break it into visible steps.
- **Organize scenarios cleanly** and show their effect on the figures the committee cares about: annual debt service, tax rate, the average single-family tax bill, and the Town's policy limits.
- The owner (Leo) is **not a software developer**. Explain what you did in plain language, with the numbers before and after. He reviews by reading your summary after the change is live.
- **Never invent a number.** Every preloaded figure needs a source on the workbook's Sources tab. If something is unknown or unverified, say so and leave it flagged.

## This repository and the site are public

- Do not commit personal information, email addresses, credentials, or private correspondence.
- Do not add Town source documents (debt schedule files, policy PDFs) without Leo's explicit approval. The numbers taken from them are already in `build/`.
- Keep the "planning aid, placeholders, not an official Town publication" wording on the page and in the README.
- **No pull requests.** This is a small solo project: once `make.py` ends with ALL GOOD, commit and merge straight to `main` (merging updates the live site). Do not open a pull request unless Leo asks for one. Never force-push. Never rewrite history.

## Layout

```
index.html              generated website (GitHub Pages serves the repository root)
scenarios.json          committee scenarios; the website re-reads it on every load
downloads/              generated Excel workbook and offline copy of the page
build/data.json         assumptions, the project list, existing debt by year  <- most changes start here
build/xlsx_content.json workbook text: project notes, Sources rows S1-S35, existing-debt detail, peer table
build/src/              the page: body.html (layout), style.css, app.js (all the math and behavior)
build/build_html.py     writes index.html, the offline copy, and build/out/ (Claude-hosted fragment, not committed)
build/build_workbook.py writes the workbook (layout, formulas, README text, Sources rows S36+)
build/recalc.py         LibreOffice calculates the workbook; reports formula errors
build/verify.py         proves Excel = web page, year by year, for the default, a stress case and every committee scenario
build/make.py           runs all of the above in order
build/setup.sh          installs what the build needs
docs/                   STATUS.md (start here) and facts-and-assumptions.md
```

## How to make a change

1. If `python3 build/make.py` complains about missing tools, run `bash build/setup.sh` once.
2. Edit the source, never the generated files:
   - numbers, defaults, projects: `build/data.json`
   - committee scenarios: `scenarios.json`
   - workbook notes and citations: `build/xlsx_content.json` (S1-S35) or the `src +=` list in `build/build_workbook.py` (S36 and later)
   - page layout or behavior: `build/src/`
   - workbook layout or formulas: `build/build_workbook.py`
3. Run `python3 build/make.py`. It must end with **ALL GOOD**. Do not commit a build that stops earlier.
4. If any number a reader sees changed, bump `"version"` in `build/data.json` (and `"asof"`), and add a line to the workbook's "WHAT CHANGED" list in `build_workbook.py`.
5. Update `docs/STATUS.md`.
6. Commit the sources **and** the regenerated `index.html` and `downloads/` files together. In the commit message and in your summary to Leo, say in plain language what changed, which numbers moved and by how much, and what `make.py` reported.

## Things that are easy to break

- **Shared links and codes.** A link stores only what differs from the defaults, by project position. So: never reorder or delete entries in `data.json` `projects` (add new ones at the end, at most 30). If you change a default that old links relied on, bump the version and add a compatibility line in `applyDiff` in `app.js`, the way version 5.0 is handled there.
- **Math lives in three places** and they must stay identical: `scenario()` / `amortize()` in `app.js`, the formulas in `build_workbook.py`, and `summarize()` in `build_workbook.py` (used for the fixed results on the Committee Scenarios tab). `verify.py` fails if they differ.
- **Rounding.** Excel ROUND and JavaScript `Math.round` round halves up; Python's `round` does not. Use `r0()` in `build_workbook.py`.
- **Workbook notes must never start with "="** (Excel treats them as formulas). Start with "Equals".
- **SUMPRODUCT over cells that contain ""** returns #VALUE!. Wrap with `IFERROR(range+0,0)` or keep such columns as true blanks.
- **Tax on the average home** uses the unrounded rate: debt service / total assessed value x average home value. Do not multiply the rounded rate.
- **Assessed value and average home value** must come from the same fiscal year.
- **`scenarios.json`**: `"projects"` are the 1-based project numbers (the # on the Projects tab). Use `"code": "NR5-..."` instead for a scenario that changes more than on/off. At most 12 are shown. The site reads the file live, but the workbook's Committee Scenarios tab and the offline copy only change when you rebuild, so always rebuild after editing it.
- **The year grid** is FY2026-FY2060 (35 rows) and there are 30 project slots. Loans running past FY2060 are cut off on the grid; total interest still covers the full life.
- **The workbook is saved by LibreOffice** during the build. The first time a build from a new environment is published, ask Leo to open it in Excel and confirm the Charts tab and the yellow input cells look right. If a recalculation tool that keeps the original file structure is available, point the `RECALC` environment variable at it.
- **Page colors** are defined once as tokens at the top of `style.css`, with dark-mode values in two places that must match. Chart text takes its color from those tokens.

## What "done" means

`python3 build/make.py` ends with ALL GOOD, which means: the workbook has 0 formula errors, and Excel equals the web page on all 35 years for the default, the stress case and every committee scenario. Say plainly if you could not run part of it, and never describe a build as verified when verify.py did not run.

There is also a Claude-hosted copy of the page (a claude.ai artifact) from before the GitHub site existed. It is secondary. Update it only if Leo asks and supplies its link; the fragment to publish is `build/out/nr-debt-explorer-hosted.html`.
