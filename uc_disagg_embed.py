#!/usr/bin/env python3
"""
uc_disagg_embed.py
==================

Scrapes the UC Information Center "Disaggregated data" -> "Undergrad Admissions"
view using Tableau's official Embedding API v3 (driven through headless
Chromium / Playwright). Writes one Excel sheet per campus with
#Applicants / #Admitted / #Enrolled by broad race/ethnicity for 2017-2025.

Why this approach: UC's Tableau is a JS thin client and ignores URL filter
params, so we embed the viz with the Embedding API, enumerate its real
filters/parameters, set Campus + Year programmatically, and pull clean rows
with getSummaryDataAsync (which returns the *displayed* values - no
value/alias ambiguity). UC's workbook allows summary-data export.

SETUP
    pip install playwright openpyxl
    playwright install chromium

STEP 1 - discovery (run this, paste the output):
    python uc_disagg_embed.py --probe
  Prints the dashboard's worksheets, the filters on 'Ug broad apps' (with their
  real field names + current values), the workbook parameters, and a sample of
  getSummaryDataAsync. That tells us the exact Campus + Year control names.

STEP 2 - once CONFIG is confirmed:
    python uc_disagg_embed.py                      # all campuses x years
    python uc_disagg_embed.py --campus Berkeley --headed
"""

import argparse
import json
import os
import sys
import tempfile
import time
from collections import defaultdict

VIZ_SRC = "https://visualizedata.ucop.edu/t/Public/views/Disaggregateddata/UndergradAdmissions"
API_JS = "https://visualizedata.ucop.edu/javascripts/api/tableau.embedding.3.latest.min.js"

# ---- control names (CONFIRM via --probe, then set) -------------------
# The Campus *parameter* is what correctly filters this view (verified against
# the site). The worksheet also has a CAMPUS filter, but it's unnecessary and is
# left off by default. If a particular campus ever fails to match via the
# parameter, set CAMPUS_FILTER_FIELD = "CAMPUS" to additionally apply the filter.
CAMPUS_FILTER_FIELD = None
CAMPUS_PARAM   = "Campus"           # parameter that selects the campus
YEAR_FIELD     = "T_ACAD_YR"        # worksheet filter that selects the year
LEVEL_PARAM    = "Applicant level"  # parameter for freshman vs transfer
LEVEL_VALUE    = "Freshman"         # set None to leave at the dashboard default
# Optional explicit campus-name overrides if fuzzy matching picks wrong, e.g.
# {"Los Angeles": "UCLA"}. Usually unnecessary.
CAMPUS_ALIASES = {}

CAMPUSES = ["Berkeley", "Davis", "Irvine", "Los Angeles", "Merced",
            "Riverside", "San Diego", "Santa Barbara", "Santa Cruz"]
YEARS = [2017, 2018, 2019, 2020, 2021, 2022, 2023, 2024, 2025]

ETHNICITY_ORDER = [
    "African American and Black", "Hispanic/Latinx", "American Indian/Alaska Native",
    "Native Hawaiian and Pacific Islander", "Asian",
    "Southwest Asian/North African", "White",
]
METRIC_LABELS = ["#Applicants", "#Admitted", "#Enrolled"]

DATA_WORKSHEET  = "Ug broad apps"
ETH_COL_HINT    = "ethnicity"      # summary-data column containing this
METRIC_COL_HINT = "measure names"  # gives the metric (applicants/admits/enrollees)
VALUE_COL_HINT  = "measure values" # the count

YEAR_BANDS = {"SAT/ACT required": [2017, 2018, 2019, 2020],
              "SAT/ACT banned":   [2021, 2022, 2023, 2024, 2025]}
BAND_FILLS = {"SAT/ACT required": "FFF9CB", "SAT/ACT banned": "C9DFB8"}


# =====================================================================
# Browser / Embedding API plumbing
# =====================================================================

_HTML = """<!doctype html><html><head><meta charset="utf-8">
<script type="module" src="%s"></script>
<style>html,body{margin:0;padding:0}</style></head>
<body>
<tableau-viz id="viz" src="%s" width="1500" height="950" toolbar="hidden"></tableau-viz>
<script>
  window.__ready = false; window.__err = null;
  (async () => {
    try {
      await customElements.whenDefined('tableau-viz');
      const v = document.getElementById('viz');
      v.addEventListener('firstinteractive', () => { window.__ready = true; });
    } catch (e) { window.__err = String(e); }
  })();
</script>
</body></html>"""


def _page(headed):
    from playwright.sync_api import sync_playwright
    pw = sync_playwright().start()
    browser = pw.chromium.launch(headless=not headed)
    ctx = browser.new_context(viewport={"width": 1520, "height": 1000})
    page = ctx.new_page()
    page.on("console", lambda m: m.type in ("error", "warning") and
            print(f"  [browser {m.type}] {m.text}"))
    return pw, browser, page


def _load_viz(page, timeout_ms=90000):
    html = _HTML % (API_JS, VIZ_SRC)
    fd, path = tempfile.mkstemp(suffix=".html")
    with os.fdopen(fd, "w") as f:
        f.write(html)
    page.goto("file://" + path, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_function(
        "() => { try { const v=document.getElementById('viz');"
        " return !!(window.__ready && v && v.workbook && v.workbook.activeSheet); }"
        " catch(e){ return false; } }", timeout=timeout_ms)
    return path


# JS run inside the page. Returns a plain object.
_DISCOVER_JS = r"""
async (target) => {
  const v = document.getElementById('viz');
  const wb = v.workbook;
  const sheet = wb.activeSheet;
  const out = { activeSheet: sheet.name, sheetType: sheet.sheetType };
  const wss = (sheet.worksheets) || [];
  out.worksheets = wss.map(w => w.name);
  try {
    const ps = await wb.getParametersAsync();
    out.parameters = ps.map(p => ({
      name: p.name,
      current: p.currentValue ? p.currentValue.formattedValue : null,
      type: p.allowableValuesType
    }));
  } catch (e) { out.parametersError = String(e); }
  const ws = wss.find(w => w.name.toLowerCase().includes(target)) || wss[0];
  out.target = ws ? ws.name : null;
  if (ws) {
    try {
      const fs = await ws.getFiltersAsync();
      out.filters = fs.map(f => ({
        field: f.fieldName, type: f.filterType,
        applied: (f.appliedValues || []).map(x => x.formattedValue).slice(0, 15),
        isAll: f.isAllSelected
      }));
    } catch (e) { out.filtersError = String(e); }
    try {
      const dt = await ws.getSummaryDataAsync({ maxRows: 60, ignoreSelection: true });
      out.columns = dt.columns.map(c => c.fieldName);
      out.sample = dt.data.slice(0, 30).map(r => r.map(c => c.formattedValue));
    } catch (e) { out.summaryError = String(e); }
  }
  return out;
}
"""

_EXTRACT_JS = r"""
async (args) => {
  const { target, campusFilterField, campusParam, campusValue,
          levelParam, levelValue, yearField, yearValue } = args;
  const v = document.getElementById('viz');
  const wb = v.workbook;
  const sheet = wb.activeSheet;
  const wss = (sheet.worksheets) || [];
  const ws = wss.find(w => w.name.toLowerCase().includes(target)) || wss[0];
  const log = {};

  async function setParamFuzzy(name, want) {
    if (!name || want == null) return null;
    const ps = await wb.getParametersAsync();
    const p = ps.find(x => x.name === name);
    if (!p) return { ok: false, reason: 'param not found' };
    // In Embedding API v3, allowableValues is an object: { type, allowableValues: [...] }
    let vals = [];
    const av = p.allowableValues;
    if (Array.isArray(av)) vals = av;
    else if (av && Array.isArray(av.allowableValues)) vals = av.allowableValues;
    if (!vals.length) return { ok: false, reason: 'no allowable values', avType: av && av.type };
    const w = String(want).toLowerCase();
    let pick = vals.find(x => (x.formattedValue || '').toLowerCase() === w);
    if (!pick) pick = vals.find(x => (x.formattedValue || '').toLowerCase().includes(w)
                                  || w.includes((x.formattedValue || '').toLowerCase()));
    if (!pick) return { ok: false, reason: 'no match', options: vals.map(x => x.formattedValue) };
    await wb.changeParameterValueAsync(name, pick.value);
    return { ok: true, picked: pick.formattedValue };
  }

  if (levelParam)  log.level  = await setParamFuzzy(levelParam, levelValue);
  if (campusParam) log.campusParam = await setParamFuzzy(campusParam, campusValue);
  if (campusFilterField) {
    try {
      await ws.applyFilterAsync(campusFilterField, [String(campusValue)], 'replace');
      log.campus = { ok: true, applied: String(campusValue) };
    } catch (e) { log.campus = { ok: false, err: String(e) }; }
  }
  if (yearField) {
    try { await ws.applyFilterAsync(yearField, [String(yearValue)], 'replace'); log.year = { ok: true }; }
    catch (e) { log.year = { ok: false, err: String(e) }; }
  }
  await new Promise(r => setTimeout(r, 900));  // let parameter actions settle
  const dt = await ws.getSummaryDataAsync({ maxRows: 0, ignoreSelection: true });
  return {
    columns: dt.columns.map(c => c.fieldName),
    rows: dt.data.map(r => r.map(c => c.formattedValue)),
    log
  };
}
"""


# =====================================================================
# Reshape summary rows -> data[metric][ethnicity]=count
# =====================================================================

def _idx(columns, hint):
    hint = hint.lower()
    for i, c in enumerate(columns):
        if hint in c.lower():
            return i
    return None


def _classify(text):
    t = str(text).lower()
    if "enrol" in t:
        return "#Enrolled"
    if "admit" in t:
        return "#Admitted"
    if "app" in t:
        return "#Applicants"
    return None


def reshape(columns, rows):
    ei = _idx(columns, ETH_COL_HINT)
    mi = _idx(columns, METRIC_COL_HINT)
    vi = _idx(columns, VALUE_COL_HINT)
    if None in (ei, mi, vi):
        raise RuntimeError(f"columns not located eth={ei} metric={mi} value={vi} in {columns}")
    res = defaultdict(dict)
    for r in rows:
        metric = _classify(r[mi])
        if not metric:
            continue
        try:
            val = int(round(float(str(r[vi]).replace(",", ""))))
        except (ValueError, TypeError):
            continue
        res[metric][str(r[ei]).strip()] = val
    return res


# =====================================================================
# Excel
# =====================================================================

def _ordered(found):
    found = list(dict.fromkeys(found))
    out, used = [], set()
    for pref in ETHNICITY_ORDER:
        for f in found:
            if f in used:
                continue
            if pref.lower() in f.lower() or f.lower() in pref.lower():
                out.append(f); used.add(f); break
    out.extend(f for f in found if f not in used)
    return out


def write_excel(data_by_campus, out_path):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    wb = Workbook(); wb.remove(wb.active)
    hdr = Font(name="Arial", bold=True, size=11)
    band = Font(name="Arial", bold=True, size=12, color="C00000")
    lab = Font(name="Arial", bold=True, size=11)
    base = Font(name="Arial", size=10)
    right = Alignment(horizontal="right"); center = Alignment(horizontal="center")
    thin = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    yband = {y: n for n, ys in YEAR_BANDS.items() for y in ys}
    for campus_label, data in data_by_campus.items():
        ws = wb.create_sheet(title=campus_label[:31]); c0 = 2
        ws.column_dimensions["A"].width = 32
        for i, _ in enumerate(YEARS):
            ws.column_dimensions[get_column_letter(c0 + i)].width = 9
        seen = []
        for m in METRIC_LABELS:
            seen.extend(data.get(m, {}).keys())
        eths = _ordered(seen)
        for name, ys in (YEAR_BANDS or {}).items():
            cs = [c0 + YEARS.index(y) for y in ys if y in YEARS]
            if not cs:
                continue
            a, b = min(cs), max(cs)
            ws.merge_cells(start_row=1, start_column=a, end_row=1, end_column=b)
            cc = ws.cell(row=1, column=a, value=name); cc.font = band; cc.alignment = center
            fill = PatternFill("solid", fgColor=BAND_FILLS.get(name, "FFFFFF"))
            for x in range(a, b + 1):
                ws.cell(row=1, column=x).fill = fill
        row = 2
        for i, y in enumerate(YEARS):
            cell = ws.cell(row=row, column=c0 + i, value=y)
            cell.font = hdr; cell.alignment = right; cell.number_format = "0"
            if y in yband:
                cell.fill = PatternFill("solid", fgColor=BAND_FILLS[yband[y]])
        row += 1
        for metric in METRIC_LABELS:
            block = data.get(metric, {})
            ws.cell(row=row, column=1, value=metric).font = lab; row += 1
            for e in eths:
                ws.cell(row=row, column=1, value=e).font = base
                ymap = block.get(e, {})
                for i, y in enumerate(YEARS):
                    cell = ws.cell(row=row, column=c0 + i, value=ymap.get(y))
                    cell.font = base; cell.alignment = right
                    cell.number_format = "#,##0"; cell.border = border
                    if y in yband:
                        cell.fill = PatternFill("solid", fgColor=BAND_FILLS[yband[y]])
                row += 1
            row += 1
        ws.freeze_panes = "B3"
    wb.save(out_path)
    print(f"\nWrote {out_path}  ({len(data_by_campus)} sheet(s)).")


# =====================================================================
# Commands
# =====================================================================

def probe(headed=False):
    try:
        from playwright.sync_api import sync_playwright  # noqa
    except ImportError:
        sys.exit("Missing Playwright.\n  pip install playwright\n  playwright install chromium")
    pw, browser, page = _page(headed)
    try:
        print("Embedding viz and waiting for it to become interactive ...")
        _load_viz(page)
        out = page.evaluate(_DISCOVER_JS, DATA_WORKSHEET.lower())
    finally:
        browser.close(); pw.stop()
    print("\nactiveSheet:", out.get("activeSheet"), "| type:", out.get("sheetType"))
    print("worksheets:", out.get("worksheets"))
    print("\nPARAMETERS:")
    for p in out.get("parameters", []):
        print(f"  - {p['name']!r}  current={p.get('current')!r}  type={p.get('type')}")
    if out.get("parametersError"):
        print("  error:", out["parametersError"])
    print(f"\nFILTERS on {out.get('target')!r}:")
    for f in out.get("filters", []):
        print(f"  - field={f['field']!r}  type={f['type']}  isAll={f.get('isAll')}  applied(sample)={f.get('applied')}")
    if out.get("filtersError"):
        print("  error:", out["filtersError"])
    print("\nSUMMARY DATA sample:")
    if out.get("summaryError"):
        print("  error:", out["summaryError"])
    else:
        print("  columns:", out.get("columns"))
        for r in (out.get("sample") or [])[:25]:
            print("   ", r)
    print("\nNext: from PARAMETERS/FILTERS above, tell me the Campus + Year control\n"
          "names (and whether each is a filter or a parameter). I'll set CONFIG\n"
          "and the full run will work.")


def extract_one(page, campus, year):
    args = {"target": DATA_WORKSHEET.lower(),
            "campusFilterField": CAMPUS_FILTER_FIELD,
            "campusParam": CAMPUS_PARAM, "campusValue": CAMPUS_ALIASES.get(campus, campus),
            "levelParam": LEVEL_PARAM, "levelValue": LEVEL_VALUE,
            "yearField": YEAR_FIELD, "yearValue": year}
    res = page.evaluate(_EXTRACT_JS, args)
    return reshape(res["columns"], res["rows"]), res.get("log", {})


def verify(campus, year, headed=False):
    pw, browser, page = _page(headed)
    try:
        _load_viz(page)
        slc, log = extract_one(page, campus, year)
    finally:
        browser.close(); pw.stop()
    print(f"\ncontrol log: {json.dumps(log)}")
    print(f"\n=== {campus} {year} (Applicant level={LEVEL_VALUE}) ===")
    print(f"{'ethnicity':38}{'#Applicants':>12}{'#Admitted':>12}{'#Enrolled':>12}")
    eths = _ordered([e for m in METRIC_LABELS for e in slc.get(m, {})])
    for e in eths:
        row = [slc.get(m, {}).get(e) for m in METRIC_LABELS]
        print(f"{e:38}" + "".join(f"{(v if v is not None else '-'):>12,}" if isinstance(v, int)
                                   else f"{'-':>12}" for v in row))
    print("\nCompare these to the live dashboard (set Campus, Applicant level=Freshman, "
          "Year on the site). If they match, run the full scrape.")


def run(campuses, out_path, headed=False):
    pw, browser, page = _page(headed)
    results = {}
    try:
        _load_viz(page)
        for campus in campuses:
            cdata = defaultdict(lambda: defaultdict(dict))
            for y in YEARS:
                try:
                    slc, log = extract_one(page, campus, y)
                    cl = log.get("campusParam") or {}
                    if cl and not cl.get("ok"):
                        print(f"  {campus} {y}: campus not matched ({cl.get('reason')}); "
                              f"options={cl.get('options')}")
                    for metric, ethmap in slc.items():
                        for eth, cnt in ethmap.items():
                            cdata[metric][eth][y] = cnt
                    print(f"  {campus} {y}: ok (campus->{cl.get('picked')})")
                except Exception as e:
                    print(f"  {campus} {y}: FAILED ({e})")
                time.sleep(0.4)
            if cdata:
                results[campus] = cdata
    finally:
        browser.close(); pw.stop()
    if not results:
        sys.exit("Nothing scraped - run --probe and share output.")
    write_excel(results, out_path)


def main():
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--probe", action="store_true")
    ap.add_argument("--verify", nargs=2, metavar=("CAMPUS", "YEAR"),
                    help="Set one campus+year, print the numbers to compare to the site.")
    ap.add_argument("--campus")
    ap.add_argument("--headed", action="store_true")
    ap.add_argument("--out", default="uc_disaggregated_admissions.xlsx")
    args = ap.parse_args()
    if args.probe:
        probe(headed=args.headed); return
    if args.verify:
        verify(args.verify[0], int(args.verify[1]), headed=args.headed); return
    campuses = [args.campus] if args.campus else CAMPUSES
    if args.campus and args.campus not in CAMPUSES:
        sys.exit(f"Unknown campus {args.campus!r}. Choices: {CAMPUSES}")
    run(campuses, args.out, headed=args.headed)


if __name__ == "__main__":
    main()
