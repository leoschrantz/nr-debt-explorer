# Where the project stands

_Last updated: December 15, 2026 — version 5.1_

## What exists and works

- **Website** with three committee scenarios, per-project switches, charts, a year-by-year table, "Pin to compare", and scenario sharing by link or code.
- **Excel workbook** (system of record): Assumptions, Projects (30 slots, 27 preloaded), Committee Scenarios, Existing Debt, Project Debt Calc, Scenario Impact, Charts, Sources (S1-S40), and a peer reference table.
- **One build** (`python3 build/make.py`) regenerates both and proves they agree. Last run: 5,465 formulas, 0 errors, Excel = web page on all 35 years for the default, a stress case and all three committee scenarios.

## Committee scenarios (default timing, term and rate; no cash applied)

| Scenario | Projects on | New borrowing | Peak added tax, average home | Total interest |
|---|---|---|---|---|
| Baseline | none | none | none | none |
| Fire station - new and renovate existing | #3 Salt Barn full station, #8 new headquarters on Main St | $53,620,000 | $754/yr (FY2029) | $36,782,457 |
| Fire stations + Senior Center at IRP | #3, #8, #7 Senior Center at IRP / Wheeler Barn | $66,850,000 | $947/yr (FY2029) | $44,522,007 |

The owner confirmed the rows for scenarios 2 and 3. Both tools open on the Baseline.

## Decisions the owner has made

- Keep it simple, show the math, follow the Town's sheet formats. Readers are the Finance Committee and the public.
- No town-to-town comparison in charts or scenario math (too noisy, hard to normalize). The peer data stays as a reference tab only.
- No operating-cost column for the fire projects (the firefighters are already hired; the need is space).
- Sharing is by link or code; a shared list of committee scenarios lives in `scenarios.json`. No database for now.

## Next steps, most valuable first

1. **Load the Town's Facilities Master Plan Report (2025).** It has the Town's own project list and rough budgets, which should replace the placeholders. Link: https://northreadingma.gov/DocumentCenter/View/3604 (from the Facilities Master Plan Committee page). The Town site blocks automated downloads, so the owner needs to supply the PDF. Do not add the PDF to this public repository without his approval; load its numbers into `build/data.json` and cite it as Sources S39.
2. **Refresh inputs that are out of date or unconfirmed** (see open questions below).
3. Ask the committee for any further named scenarios and add them to `scenarios.json`.
4. After the first build published from a new environment, have the owner open the workbook in Excel and confirm the Charts tab looks right.

## Open questions for the Town

1. Result of the November 3, 2026 ballot Question 10 (the $3.5M modular classrooms debt exclusion). Project #27 is preloaded but switched off until confirmed.
2. Latest certified free cash. The tools still use the 7/1/2024 figure ($7,604,096); the Town's September 2026 reserve table showed it as pending.
3. FY2027 total assessed value and average single-family value. Update both together. Today both are FY2025 ($4,965,180,329 and $855,002); the Town's Question 10 notice used an average home of $883,502 at FY2026 rates.
4. The exempt debt schedule's margin note shows a "2027 Budget" of $5,390,695 against a schedule total of $4,971,101. Which is right for FY2027?
5. How much of the $16,768,980 Sale of Town Owned Land fund is uncommitted.
6. Current borrowing rates. The rate guidance was last reviewed in August 2026.
7. Whether the 2015 MS/HS bonds can be refinanced for savings at their call date (a question for the Town's financial advisor).

## Ideas parked for later

Assessed-value growth toggle; exclusion smoothing and using the Capital Improvement Stabilization Fund to supplement peak-year debt service; capital exclusion as a no-debt option; Community Preservation Act; a one-page public FAQ; a "save for everyone" database if many people need to save scenarios.

## Recent history

- **5.1 (Dec 2026):** committee scenarios in both tools; both open on the Baseline; project numbers shown on the page; download links on the website.
- **5.0 (Dec 2026):** peer comparison removed from visuals; cash rebuilt on the Town's reserve policies fund by fund; land-sale fund added as its own source; average-home tax computed from the unrounded rate; modular classrooms project added; scenario codes, link sharing, pin-to-compare; workbook rebuilt from a clean generator.
- **4.x (Aug 2026):** principal deferral; the Town's adopted financial policies; debt-cliff capacity and sequencing; actual figures from the state's municipal databank.
