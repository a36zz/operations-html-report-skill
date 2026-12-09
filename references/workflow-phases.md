# Workflow Phases — Detailed Playbook

> **Author & Owner:** `@a36zz` · Copyright © 2026 `a36zz`. All Rights Reserved.
> The 4 phases are **mandatory and sequential**. Each phase ends with a **Gate**; do not start the next phase until every gate item is ✅.
> Paths below are relative to the skill folder (`operations-html-report/`). Replace `<SKILL>` with its absolute path.

---

## Phase 1 — Excel Ingestion & Department Intelligence

### 1.1 Run the profiler
```bash
pip install pandas openpyxl            # once (add 'xlrd' for legacy .xls)
python <SKILL>/scripts/parse_excel.py "<data.xlsx>" -o profile.json --summary
# options: --sheet "Sheet name"   --max-rows 20000
```
The JSON contains: `meta`, `language` (`lang`, `dir`), `department` (column, mode, values, profile, KPIs), `columns` (type, samples), `roles` (date / status / entity / id / department / metrics / primary_metric / filter_dimensions), `profile` (numeric stats + IQR outliers + histograms, categorical distributions, trend series, top/bottom performers, data quality), `insights_seed` (EN + AR), and `data` (clean rows).

**Fallback (script cannot run):** load with pandas manually and reproduce the same fields: `df = pd.read_excel(path, sheet_name=None)` → choose the sheet with the most non-null cells → drop empty rows/cols → infer types → compute the same statistics. Never skip profiling.

### 1.2 Department Rule (critical)
1. Find the Department column — header keywords (`Department, Dept, Division, Unit, Section, Team, Function, Cost Center, القسم, الإدارة, الوحدة, القطاع`) or values that look like department names.
2. Decide the **mode**:
   - `single-department` → the whole report speaks that department's language.
   - `multi-department` with one ≥ 50 % or a file/sheet name hint → that department's profile, other departments as comparison.
   - `multi-department (cross-functional)` → Operations profile, plus a per-department comparison section.
   - No column → infer from file name / headers (e.g. salary + hire date ⇒ HR).
3. Tailor **KPIs, terminology, insights and executive narrative**:

| Profile | Vocabulary to use | Default KPI set | Narrative focus |
|---|---|---|---|
| Operations / العمليات | throughput, SLA, backlog, utilization, downtime | Output volume · On-time % · SLA % · Backlog · Cost/unit | efficiency, bottlenecks, cost-to-serve |
| HR / People & Culture / الموارد البشرية | headcount, attrition, tenure, absence, payroll | Headcount · Attrition % · Avg tenure · Absence % · Payroll · Diversity mix | retention risk, workforce cost, performance |
| Finance / المالية | variance, budget, actual, margin, opex, receivables | Revenue/Spend · Budget variance · Margin % · Opex by cost center · Overdue | variance, leakage, cash risk |
| Sales / المبيعات | pipeline, win rate, quota, deal size, territory | Revenue · Win rate % · Avg deal · Quota attainment · Pipeline by stage | growth, rep/region performance |
| Logistics / اللوجستية | OTD, lead time, freight, fleet, stock-out | Shipments · On-time delivery % · Lead time · Cost/shipment · Stock-outs | reliability, lead-time, inventory risk |
| IT, Customer Service | MTTR, tickets, CSAT, first response | see `DEPARTMENT_PROFILES` in the script | service quality |

Only use a KPI when the columns to compute it actually exist. If a classic KPI is impossible (e.g. attrition without a termination column), say so in the narrative and propose the missing field instead of inventing numbers.

### 1.3 Deep profiling checklist
- Totals, averages, medians and spread of every metric; flag CV > 0.5 as "high variability".
- Trend: granularity, direction, % change first→last, peak & low periods.
- Distributions of every filter dimension (top values + share).
- Top / bottom performers (entity × primary metric) and concentration (top 20 % share).
- Anomalies: IQR outliers (list the rows), duplicate rows, missing values, negative values where impossible, future dates.

### 1.4 Write the Analysis Brief (in your reply / scratch notes)
5–8 executive bullets in the department's vocabulary, each with a number and a "so-what". Write them in **both EN and AR** — they become `REPORT_CONFIG.narrative`.

**Gate 1:** ✅ profile.json exists · ✅ department column + mode + profile decided · ✅ language/direction decided · ✅ KPI list mapped to real columns · ✅ bilingual brief written.

---

## Phase 2 — UI/UX Architecture & Apple-Style Layout Planning

1. Open `references/design-system.md` and follow it exactly (palette, Tahoma font stack, 20–24px radius, hairlines, motion, RTL rules).
2. Produce a short **layout plan** before coding:
   ```
   Row 1  [Alerts strip — only if rules breach]                                 span-12
   Row 2  [Filter bar: <dims…> · date range · search · Reset]                  span-12
   Row 3  [KPI 1][KPI 2][KPI 3][KPI 4]                                          span-3 ×4
   Row 4  [3D bar: <X dim> × <Y dim> × <primary metric>] span-8 | [Donut <status>] span-4
   Row 5  [Trend <date> · <primary metric>]               span-8 | [Insights + narrative] span-4
   Row 6  [By <department>]                               span-6 | [3D scatter m1×m2×m3] span-6
   Row 7  [Top / bottom <entity>]                                               span-12
   Row 8  [Data table]                                                          span-12
   Tabs:  Dashboard · Refresh / تحديث البيانات · Memory & Rules / الذاكرة والشروط
   ```
   Drop a card (don't show empty ones) when its role is missing (no date ⇒ no trend; < 2 metrics ⇒ no scatter; no entity ⇒ no performers).
3. Decide `lang`/`dir` (from `profile.json → language`, or the user's prompt language if it differs — the prompt wins). Both languages are always available via the AR/EN toggle.
4. List all UI strings needing translation (the template already ships an EN/AR dictionary — extend it for custom KPI labels).

**Gate 2:** ✅ layout plan written · ✅ every card mapped to real columns · ✅ direction decided · ✅ department terminology applied to titles/labels.

---

## Phase 3 — Interactive Build, 3D Charts & Live Refresh System

### 3.1 Scaffold (recommended path)
```bash
python <SKILL>/scripts/parse_excel.py "<data.xlsx>" --build-report report.html --summary
```
This assembles the template below + the CSS foundation from `design-system.md`, embeds the cleaned data as JSON (`<script type="application/json" id="payload">`), and writes a default `REPORT_CONFIG` derived from the profile. **Then customize** inside `report.html`:
- `REPORT_CONFIG.title / subtitle` → department-specific (e.g. "People & Culture Executive Dashboard" / "لوحة الموارد البشرية التنفيذية").
- `REPORT_CONFIG.kpis` → the department KPI set from Phase 1 (declarative `agg` or a custom `compute(rows, H)` function).
- `REPORT_CONFIG.narrative.en / .ar` → your Phase 1 brief (replace the seed text).
- `REPORT_CONFIG.costLike` → metrics where "lower is better" (deltas turn green when they fall).
- Add/remove cards following the Phase 2 plan (keep the IDs used by the engine, or remove the matching render call).

If the script cannot run, copy the template manually, paste the CSS foundation where `/*__CSS_FOUNDATION__*/` is, and replace `__PAYLOAD_JSON__`, `__CONFIG_JSON__`, `__LANG__`, `__DIR__`, `__TITLE__` (escape `</` as `<\/` inside JSON).

### 3.2 Engine contract (what the template guarantees)
| Feature | Implementation |
|---|---|
| Single file | Only CDN `<script>`s: ECharts 5.5.1, ECharts-GL 2.0.9, SheetJS 0.20.3 (`xlsx.full.min.js`). Everything else inline. |
| 3D charts | `bar3D` (dimension X × dimension Y × primary metric) + `scatter3D` (3 metrics, colored by department), auto-rotate, hover tooltips, drag to rotate, scroll to zoom. Auto-fallback to 2D heatmap/scatter if WebGL is unavailable. |
| 2D charts | Status donut, trend (bars + smooth area line), by-department bars, top/bottom performers, SVG sparklines in KPI cards. |
| Cross-filtering | One `state.filters` object → `applyFilters()` → `renderAll()` re-renders **KPIs + every chart + table + insights + alerts**. Click sources: chips, donut slices, department bars, 3D bars (sets both dims), performer bars, trend periods (date filter), date inputs, search. "Reset Filters" restores pinned filters (or none). |
| Refresh / تحديث البيانات | Drag-and-drop or browse `.xlsx/.xls/.csv` → SheetJS parse (largest sheet) → header aliases from memory → reuse or re-infer roles → normalize numbers/dates → recompute everything. Modes: Replace / Append. Optional "remember last upload" (localStorage, ≤ 4 MB) with a revert-to-embedded banner. |
| Memory & Rules / الذاكرة والشروط | localStorage key `opsReport:<reportId>:v1` storing `prefs`, `pinnedFilters`, `rules` (row-level or aggregate thresholds with severity), `aliases`, `notes`. Auto-applied on every open and every refresh. Export / import `user_rules.json`. |
| i18n | `I18N.en / I18N.ar` dictionary, AR/EN toggle switches `lang` + `dir`, mirrors charts, persisted in prefs. |
| Test hooks | `window.__REPORT_READY__ = true` after first render; `window.__REPORT__` exposes `state`, `snapshot()`, `toggleFilter()`, `resetFilters()`, `loadRows()`, `saveMemory()`. |

### 3.3 `user_rules.json` schema
```json
{
  "schema": "operations-html-report/user_rules@1",
  "prefs": { "lang": "ar", "autoRotate": true, "pageSize": 25, "compact": true, "currency": "SAR", "hiddenColumns": [], "rememberUpload": false },
  "pinnedFilters": { "dims": { "Department": ["Operations"] }, "dateFrom": null, "dateTo": null },
  "rules": [
    { "id": "r1", "label": "Cost per record above 20K", "field": "Cost (SAR)", "agg": "row", "op": ">", "value": 20000, "severity": "critical", "enabled": true },
    { "id": "r2", "label": "Average SLA below 85%", "field": "SLA %", "agg": "avg", "op": "<", "value": 85, "severity": "warning", "enabled": true }
  ],
  "aliases": { "Dept": "Department", "الإدارة": "Department" },
  "notes": "Board prefers SAR in millions. Exclude test rows."
}
```
`agg`: `row` (flags each row → table highlight + alert count) · `sum` · `avg` · `count` · `min` · `max` (evaluated on the filtered rows). `op`: `> >= < <= == !=`.

### 3.4 Report template (canonical — used by `--build-report`)

<!-- BEGIN:report-template -->
```html
<!DOCTYPE html>
<html lang="__LANG__" dir="__DIR__">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="generator" content="operations-html-report skill by a36zz">
<meta name="author" content="a36zz">
<meta name="copyright" content="Copyright © 2026 a36zz. All Rights Reserved.">
<title>__TITLE__</title>
<script src="https://cdn.jsdelivr.net/npm/echarts@5.5.1/dist/echarts.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/echarts-gl@2.0.9/dist/echarts-gl.min.js"></script>
<script src="https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js"></script>
<style>
/*__CSS_FOUNDATION__*/
/* ---------- Report components ---------- */
.topbar{position:sticky;top:0;z-index:50;border-bottom:1px solid var(--hairline)}
.topbar-inner{display:flex;flex-wrap:wrap;align-items:center;justify-content:space-between;gap:12px 20px;padding-block:12px}
.brand{display:flex;align-items:center;gap:12px;min-width:0;flex:1 1 280px}
.logo{width:40px;height:40px;flex:0 0 40px;border-radius:12px;background:var(--navy);color:#fff;display:grid;place-items:center;font-weight:700}
.brand h1{font-size:clamp(1.05rem,1.8vw,1.4rem);font-weight:700;line-height:1.35}
.tabs{display:flex;flex-wrap:wrap;gap:4px;padding:4px;background:var(--muted);border-radius:var(--radius-pill)}
.tab{border:0;background:transparent;padding:6px 14px;border-radius:var(--radius-pill);cursor:pointer;color:var(--slate-600);font-weight:700;font-size:.82rem;line-height:1.4;transition:all .3s var(--ease)}
.tab.active{background:#fff;color:var(--navy);box-shadow:var(--shadow-1)}
.actions{display:flex;flex-wrap:wrap;gap:8px}
.view{padding-block:var(--gap)}
.banner{border-radius:var(--radius-sm);padding:10px 16px;margin-block-end:var(--gap);display:flex;flex-wrap:wrap;gap:8px 16px;align-items:center;justify-content:space-between}
.banner.crit{background:var(--crimson-50);color:#991B1B;border:1px solid #FECACA}
.banner.info{background:var(--blue-50);color:#1E3A8A;border:1px solid #BFDBFE}
.filter-groups{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,260px),1fr));gap:12px 20px}
.fgroup{min-width:0}
.fgroup-title{font-size:var(--fs-cap);color:var(--slate-600);font-weight:700;margin-block-end:6px}
.chips{display:flex;flex-wrap:wrap;gap:6px}
.filter-row{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,180px),1fr));gap:10px;margin-block-start:14px;align-items:end}
.filter-row label{display:block;font-size:var(--fs-cap);color:var(--slate-600);margin-block-end:4px}
.active-filters{display:flex;flex-wrap:wrap;gap:6px;margin-block-start:12px;align-items:center}
.pill{display:inline-flex;align-items:center;gap:6px;padding:3px 10px;border-radius:var(--radius-pill);background:var(--blue-50);color:var(--blue);font-size:.78rem;border:0;cursor:pointer;max-width:100%;text-align:start}
.kpi{border-radius:var(--radius);display:flex;flex-direction:column;gap:6px}
.kpi.breach{border-inline-start:3px solid var(--crimson)}
.kpi-label{font-size:var(--fs-cap);color:var(--slate-600);font-weight:700;line-height:1.4}
.kpi-value{font-size:var(--fs-kpi);font-weight:700;line-height:1.25;color:var(--navy)}
.kpi-foot{display:flex;flex-wrap:wrap;align-items:center;justify-content:space-between;gap:6px}
.delta{display:inline-flex;align-items:center;gap:4px;font-size:.76rem;font-weight:700;padding:2px 8px;border-radius:var(--radius-pill);background:var(--muted);color:var(--slate-600)}
.delta.good{background:var(--emerald-50);color:var(--emerald)}.delta.bad{background:var(--crimson-50);color:var(--crimson)}
.spark{width:100%;height:36px;display:block}
.chart{width:100%;height:320px}.chart.tall{height:420px}
@media (max-width:767px){.chart{height:280px}.chart.tall{height:340px}}
.insights{list-style:none;margin:0;padding:0;display:flex;flex-direction:column;gap:10px}
.insights li{display:flex;gap:10px;align-items:flex-start;line-height:1.5}
.dot{width:8px;height:8px;border-radius:50%;flex:0 0 8px;margin-block-start:7px;background:var(--blue)}
.dot.warning{background:var(--amber)}.dot.critical{background:var(--crimson)}.dot.positive{background:var(--emerald)}
.subhead{font-size:var(--fs-cap);font-weight:700;color:var(--slate-600);margin-block:4px 8px}
.narrative{display:flex;flex-direction:column;gap:8px;margin-block-end:14px;padding-block-end:14px;border-block-end:1px solid var(--hairline)}
.alerts{display:flex;flex-wrap:wrap;gap:8px}
.alert{display:inline-flex;flex-wrap:wrap;gap:6px;align-items:center;padding:6px 12px;border-radius:var(--radius-sm);font-size:.82rem;max-width:100%}
.alert.critical{background:var(--crimson-50);color:#991B1B}.alert.warning{background:var(--amber-50);color:#92400E}.alert.info{background:var(--blue-50);color:#1E3A8A}
.table-tools{display:flex;flex-wrap:wrap;gap:8px;align-items:center}
.table-wrap{overflow-x:auto;border:1px solid var(--hairline);border-radius:var(--radius-sm);-webkit-overflow-scrolling:touch}
table{width:100%;border-collapse:collapse;font-size:.85rem;line-height:1.5}
th,td{padding:9px 12px;border-block-end:1px solid var(--hairline);text-align:start;vertical-align:top;min-width:105px;max-width:260px;overflow-wrap:break-word;word-break:normal}
th{position:sticky;top:0;background:#F8FAFC;font-weight:700;color:var(--slate);cursor:pointer;white-space:normal;user-select:none}
td.n{text-align:end;white-space:nowrap}
tbody tr:nth-child(even){background:#FAFBFD}
tbody tr:hover{background:var(--blue-50)}
tr.flag{background:var(--crimson-50)!important;box-shadow:inset 3px 0 0 var(--crimson)}
[dir="rtl"] tr.flag{box-shadow:inset -3px 0 0 var(--crimson)}
.pager{display:flex;flex-wrap:wrap;gap:8px;align-items:center;justify-content:space-between;margin-block-start:12px}
.drop{border:2px dashed var(--hairline);border-radius:var(--radius-lg);padding:clamp(24px,5vw,56px) 16px;text-align:center;cursor:pointer;transition:all .3s var(--ease);display:flex;flex-direction:column;gap:10px;align-items:center}
.drop.over{border-color:var(--blue);background:var(--blue-50)}
.drop-icon{width:56px;height:56px;border-radius:16px;background:var(--blue-50);color:var(--blue);display:grid;place-items:center;font-size:1.6rem}
.kv{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1.4fr);gap:8px 12px;font-size:.85rem}
.kv dt{color:var(--slate-600)}.kv dd{margin:0;font-weight:700}
.form-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,150px),1fr));gap:10px;align-items:end}
.form-grid label{display:block;font-size:var(--fs-cap);color:var(--slate-600);margin-block-end:4px}
.rule-list{display:flex;flex-direction:column;gap:8px;margin-block-start:14px}
.rule{display:flex;flex-wrap:wrap;gap:8px 12px;align-items:center;justify-content:space-between;padding:10px 12px;border:1px solid var(--hairline);border-radius:var(--radius-sm)}
.check{display:flex;gap:8px;align-items:center;font-size:.85rem;margin-block:8px}
.seg{display:inline-flex;gap:4px;padding:4px;background:var(--muted);border-radius:var(--radius-pill)}
.seg button{border:0;background:transparent;padding:4px 12px;border-radius:var(--radius-pill);cursor:pointer;font-size:.8rem}
.seg button.active{background:#fff;box-shadow:var(--shadow-1);font-weight:700}
.toast{position:fixed;inset-block-end:24px;inset-inline-start:50%;transform:translate(-50%,20px);opacity:0;pointer-events:none;background:var(--navy);color:#fff;padding:10px 18px;border-radius:var(--radius-pill);font-size:.85rem;max-width:min(92vw,520px);text-align:center;transition:all .4s var(--ease);z-index:100}
[dir="rtl"] .toast{transform:translate(50%,20px)}
.toast.show{opacity:1;transform:translate(-50%,0)}[dir="rtl"] .toast.show{transform:translate(50%,0)}
.foot{color:var(--slate-400);font-size:var(--fs-cap);text-align:center;padding-block:8px 24px}
</style>
</head>
<body>
<header class="topbar glass">
  <div class="wrap topbar-inner">
    <div class="brand"><div class="logo">◆</div><div style="min-width:0"><h1 id="title"></h1><p class="hint" id="subtitle"></p></div></div>
    <nav class="tabs" role="tablist">
      <button class="tab active" role="tab" data-tab="dashboard" data-i18n="dashboard"></button>
      <button class="tab" role="tab" data-tab="refresh" data-i18n="refresh"></button>
      <button class="tab" role="tab" data-tab="memory" data-i18n="memory"></button>
    </nav>
    <div class="actions">
      <button class="btn ghost" id="langBtn" type="button"></button>
      <button class="btn" id="resetBtn" type="button" data-i18n="reset"></button>
    </div>
  </div>
</header>

<main class="wrap">
  <div id="errorBanner" class="banner crit" hidden></div>
  <div id="uploadBanner" class="banner info" hidden><span id="uploadBannerText"></span><button class="btn ghost" id="revertBtn" type="button" data-i18n="revert"></button></div>

  <!-- ================= DASHBOARD ================= -->
  <section id="view-dashboard" class="view">
    <div class="bento" id="bento">
      <div class="card span-12 reveal" id="alertsCard" hidden><div class="card-head"><h2 class="card-title" data-i18n="alertsTitle"></h2></div><div class="alerts" id="alerts"></div></div>

      <div class="card span-12 reveal" style="--i:1">
        <div class="card-head"><h2 class="card-title" data-i18n="filters"></h2><span class="hint" id="filterCount"></span></div>
        <div class="filter-groups" id="filterGroups"></div>
        <div class="filter-row">
          <div id="dateFromWrap"><label for="dateFrom" data-i18n="from"></label><input class="input" type="date" id="dateFrom"></div>
          <div id="dateToWrap"><label for="dateTo" data-i18n="to"></label><input class="input" type="date" id="dateTo"></div>
          <div><label for="search" data-i18n="search"></label><input class="input" type="search" id="search"></div>
        </div>
        <div class="active-filters" id="activeFilters"></div>
      </div>

      <div id="kpiRow" style="display:contents"></div>

      <div class="card span-8 reveal" style="--i:6" id="card3dBar"><div class="card-head"><h2 class="card-title" id="t3dBar"></h2><span class="hint" data-i18n="hint3d"></span></div><div class="chart tall" id="c3dBar"></div></div>
      <div class="card span-4 reveal" style="--i:7" id="cardDonut"><div class="card-head"><h2 class="card-title" id="tDonut"></h2></div><div class="chart tall" id="cDonut"></div></div>
      <div class="card span-8 reveal" style="--i:8" id="cardTrend"><div class="card-head"><h2 class="card-title" id="tTrend"></h2><span class="hint" data-i18n="hintTrend"></span></div><div class="chart" id="cTrend"></div></div>
      <div class="card span-4 reveal" style="--i:9" id="cardInsights"><div class="card-head"><h2 class="card-title" data-i18n="insights"></h2></div>
        <div class="narrative" id="narrativeWrap"><div class="subhead" data-i18n="execSummary"></div><ul class="insights" id="narrative"></ul></div>
        <div class="subhead" data-i18n="liveInsights"></div><ul class="insights" id="insights"></ul></div>
      <div class="card span-6 reveal" style="--i:10" id="cardDept"><div class="card-head"><h2 class="card-title" id="tDept"></h2></div><div class="chart" id="cDept"></div></div>
      <div class="card span-6 reveal" style="--i:11" id="card3dScatter"><div class="card-head"><h2 class="card-title" id="t3dScatter"></h2><span class="hint" data-i18n="hint3d"></span></div><div class="chart" id="c3dScatter"></div></div>
      <div class="card span-12 reveal" style="--i:12" id="cardPerf"><div class="card-head"><h2 class="card-title" id="tPerf"></h2></div><div class="chart" id="cPerf"></div></div>

      <div class="card span-12 reveal" style="--i:13" id="cardTable">
        <div class="card-head"><h2 class="card-title" data-i18n="table"></h2>
          <div class="table-tools"><span class="hint" id="tableCount"></span><button class="btn ghost" id="csvBtn" type="button" data-i18n="exportCsv"></button></div></div>
        <div class="table-wrap"><table><thead id="thead"></thead><tbody id="tbody"></tbody></table></div>
        <div class="pager"><button class="btn ghost" id="prevBtn" type="button" data-i18n="prev"></button><span class="hint" id="pageInfo"></span><button class="btn ghost" id="nextBtn" type="button" data-i18n="next"></button></div>
      </div>
    </div>
  </section>

  <!-- ================= REFRESH ================= -->
  <section id="view-refresh" class="view" hidden>
    <div class="bento">
      <div class="card span-8">
        <div class="card-head"><h2 class="card-title" data-i18n="refreshTitle"></h2>
          <div class="seg" id="modeSeg"><button type="button" data-mode="replace" class="active" data-i18n="replace"></button><button type="button" data-mode="append" data-i18n="append"></button></div></div>
        <label class="drop" id="drop" for="fileInput">
          <span class="drop-icon">⇪</span>
          <strong data-i18n="dropTitle"></strong>
          <span class="hint" data-i18n="dropHint"></span>
          <span class="btn ghost" data-i18n="browse"></span>
          <input type="file" id="fileInput" accept=".xlsx,.xls,.xlsm,.csv" hidden>
        </label>
        <p class="hint" id="refreshStatus" style="margin-block-start:12px"></p>
      </div>
      <div class="card span-4">
        <div class="card-head"><h2 class="card-title" data-i18n="currentSource"></h2></div>
        <dl class="kv" id="sourceInfo"></dl>
        <label class="check"><input type="checkbox" id="rememberUpload"> <span data-i18n="rememberUpload"></span></label>
      </div>
      <div class="card span-12">
        <div class="card-head"><h2 class="card-title" data-i18n="mapping"></h2><span class="hint" data-i18n="mappingHint"></span></div>
        <dl class="kv" id="roleInfo"></dl>
      </div>
    </div>
  </section>

  <!-- ================= MEMORY & RULES ================= -->
  <section id="view-memory" class="view" hidden>
    <div class="bento">
      <div class="card span-4">
        <div class="card-head"><h2 class="card-title" data-i18n="prefs"></h2></div>
        <label class="check"><input type="checkbox" id="prefRotate"> <span data-i18n="autoRotate"></span></label>
        <label class="check"><input type="checkbox" id="prefCompact"> <span data-i18n="compact"></span></label>
        <div class="form-grid" style="margin-block-start:8px">
          <div><label for="prefPage" data-i18n="pageSize"></label><select class="input" id="prefPage"><option>10</option><option>25</option><option>50</option><option>100</option></select></div>
          <div><label for="prefCurrency" data-i18n="currency"></label><input class="input" id="prefCurrency" maxlength="6"></div>
        </div>
        <div class="subhead" style="margin-block-start:14px" data-i18n="hiddenCols"></div>
        <div class="chips" id="hiddenCols"></div>
      </div>
      <div class="card span-8">
        <div class="card-head"><h2 class="card-title" data-i18n="rules"></h2></div>
        <div class="form-grid">
          <div><label for="ruleLabel" data-i18n="label"></label><input class="input" id="ruleLabel"></div>
          <div><label for="ruleField" data-i18n="field"></label><select class="input" id="ruleField"></select></div>
          <div><label for="ruleAgg" data-i18n="scope"></label><select class="input" id="ruleAgg"></select></div>
          <div><label for="ruleOp" data-i18n="op"></label><select class="input" id="ruleOp"><option>&gt;</option><option>&gt;=</option><option>&lt;</option><option>&lt;=</option><option>==</option><option>!=</option></select></div>
          <div><label for="ruleValue" data-i18n="value"></label><input class="input" id="ruleValue"></div>
          <div><label for="ruleSev" data-i18n="severity"></label><select class="input" id="ruleSev"></select></div>
          <div><button class="btn" id="addRule" type="button" data-i18n="addRule"></button></div>
        </div>
        <div class="rule-list" id="ruleList"></div>
      </div>
      <div class="card span-6">
        <div class="card-head"><h2 class="card-title" data-i18n="pinned"></h2><button class="btn ghost" id="pinBtn" type="button" data-i18n="pinCurrent"></button></div>
        <p class="hint" id="pinnedInfo"></p>
        <div class="subhead" style="margin-block-start:14px" data-i18n="aliases"></div>
        <div class="form-grid"><div><label for="aliasFrom" data-i18n="aliasFrom"></label><input class="input" id="aliasFrom"></div><div><label for="aliasTo" data-i18n="aliasTo"></label><select class="input" id="aliasTo"></select></div><div><button class="btn ghost" id="addAlias" type="button" data-i18n="add"></button></div></div>
        <div class="chips" id="aliasList" style="margin-block-start:10px"></div>
      </div>
      <div class="card span-6">
        <div class="card-head"><h2 class="card-title" data-i18n="notes"></h2></div>
        <textarea class="input" id="notes" rows="5"></textarea>
        <div class="actions" style="margin-block-start:12px">
          <button class="btn" id="exportRules" type="button" data-i18n="exportRules"></button>
          <label class="btn ghost" for="importRules"><span data-i18n="importRules"></span><input type="file" id="importRules" accept=".json" hidden></label>
          <button class="btn danger" id="clearMemory" type="button" data-i18n="clearMemory"></button>
        </div>
        <p class="hint" id="memoryInfo" style="margin-block-start:10px"></p>
      </div>
    </div>
  </section>
  <p class="foot" id="foot"></p>
</main>
<div id="toast" class="toast" role="status" aria-live="polite"></div>

<script type="application/json" id="payload">__PAYLOAD_JSON__</script>
<script>
/* ===== REPORT_CONFIG — customize per department (Phase 3). Functions allowed in kpis[].compute(rows, H). ===== */
const REPORT_CONFIG = __CONFIG_JSON__;
</script>
<script>
(function () {
'use strict';
/* ---------------- i18n ---------------- */
const I18N = {
 en:{dashboard:'Dashboard',refresh:'Refresh Data',memory:'Memory & Rules',reset:'Reset Filters',filters:'Filters',search:'Search',from:'From',to:'To',
  activeNone:'No active filters',active:'active filter(s)',hint3d:'Drag to rotate · scroll to zoom · click to filter',hintTrend:'Click a period to filter',
  insights:'Insights',execSummary:'Executive summary',liveInsights:'Live insights (current filters)',table:'Data table',exportCsv:'Export CSV',prev:'Previous',next:'Next',
  rows:'rows',of:'of',page:'Page',alertsTitle:'Rule alerts',refreshTitle:'Upload new data',replace:'Replace',append:'Append',dropTitle:'Drop a new Excel / CSV file here',
  dropHint:'.xlsx · .xls · .csv — parsed locally in your browser; nothing is uploaded to a server.',browse:'Browse file',currentSource:'Current data source',
  rememberUpload:'Remember last uploaded data on this device',mapping:'Detected column roles',mappingHint:'Roles are re-detected on every upload; add aliases in Memory & Rules for renamed columns.',
  prefs:'Preferences',autoRotate:'Auto-rotate 3D charts',compact:'Compact numbers (12.4K, 1.2M)',pageSize:'Rows per page',currency:'Currency label',hiddenCols:'Hidden table columns (click to toggle)',
  rules:'Business rules & threshold alerts',label:'Label',field:'Field',scope:'Scope',op:'Operator',value:'Value',severity:'Severity',addRule:'Add rule',
  pinned:'Pinned default filters',pinCurrent:'Pin current filters',aliases:'Column aliases (new header → canonical column)',aliasFrom:'Header in new file',aliasTo:'Maps to',add:'Add',
  notes:'Notes & formatting instructions',exportRules:'Export user_rules.json',importRules:'Import rules',clearMemory:'Clear memory',revert:'Revert to embedded data',
  aggRow:'Each row',aggSum:'Total',aggAvg:'Average',aggCount:'Count',aggMin:'Minimum',aggMax:'Maximum',critical:'Critical',warning:'Warning',info:'Info',
  del:'Delete',on:'On',off:'Off',saved:'Saved to memory',uploadOk:'Data refreshed: {n} rows from {f}',uploadErr:'Could not read file: {e}',noRows:'No rows found in the file',
  file:'File',sheet:'Sheet',rowsLoaded:'Rows',columns:'Columns',loadedAt:'Loaded',embedded:'Embedded at generation',fromUpload:'Showing uploaded data “{f}” ({d}).',
  pinnedNone:'No pinned filters — reset clears everything.',memInfo:'Stored in this browser (localStorage) · last saved {d}',never:'never',importOk:'Rules imported',cleared:'Memory cleared',
  noData:'No data for the current filters',records:'Records',total:'Total',average:'Average',other:'Other',breaches:'{n} row(s) breach “{l}”',ruleAgg:'{l}: {v} (rule {op} {t})',
  vsPrev:'vs previous period',bar3d:'3D · {x} × {y} — {m}',scatter3d:'3D · {a} × {b} × {c}',donut:'Distribution by {d}',trend:'{m} over time',dept:'{m} by {d}',perf:'Top & bottom {e} by {m}',
  top:'Top',bottom:'Bottom',webgl:'3D unavailable on this device — showing 2D view',insTotal:'{n} records in view ({p}% of all); total {m} = {v}.',insTopDim:'{d} “{k}” leads with {v} ({p}% of {m}).',
  insTrend:'{m} is trending {dir} ({c} first→last period); peak in {pk}.',insPerf:'Top {e}: {a} ({v}); lowest: {b} ({w}).',insOut:'{n} outlier(s) in {m} above {t}.',insStatus:'{p}% of records are “{k}”.',
  up:'up',down:'down',flat:'flat',language:'العربية',generated:'Generated {d} · source: {f} · operations-html-report by @a36zz',langSwitched:'Language switched',
  aliasAdded:'Alias saved',ruleAdded:'Rule saved',pinnedOk:'Filters pinned',invalidRule:'Choose a field and a numeric value'},
 ar:{dashboard:'لوحة المؤشرات',refresh:'تحديث البيانات',memory:'الذاكرة والشروط',reset:'إعادة ضبط الفلاتر',filters:'الفلاتر',search:'بحث',from:'من',to:'إلى',
  activeNone:'لا توجد فلاتر نشطة',active:'فلتر نشط',hint3d:'اسحب للتدوير · مرّر للتكبير · انقر للفلترة',hintTrend:'انقر على فترة للفلترة',
  insights:'الرؤى',execSummary:'الملخص التنفيذي',liveInsights:'رؤى مباشرة (حسب الفلاتر الحالية)',table:'جدول البيانات',exportCsv:'تصدير CSV',prev:'السابق',next:'التالي',
  rows:'صف',of:'من',page:'صفحة',alertsTitle:'تنبيهات الشروط',refreshTitle:'رفع بيانات جديدة',replace:'استبدال',append:'إضافة',dropTitle:'أفلت ملف Excel / CSV جديد هنا',
  dropHint:'‎.xlsx · .xls · .csv‎ — تتم المعالجة محلياً في متصفحك ولا يُرفع أي شيء إلى خادم.',browse:'اختيار ملف',currentSource:'مصدر البيانات الحالي',
  rememberUpload:'تذكّر آخر بيانات مرفوعة على هذا الجهاز',mapping:'أدوار الأعمدة المكتشفة',mappingHint:'يُعاد اكتشاف الأدوار مع كل رفع؛ أضف أسماء بديلة في الذاكرة والشروط للأعمدة المعاد تسميتها.',
  prefs:'التفضيلات',autoRotate:'تدوير تلقائي للرسوم ثلاثية الأبعاد',compact:'أرقام مختصرة (12.4K, 1.2M)',pageSize:'عدد الصفوف في الصفحة',currency:'رمز العملة',hiddenCols:'أعمدة مخفية في الجدول (انقر للتبديل)',
  rules:'شروط العمل وتنبيهات الحدود',label:'الاسم',field:'الحقل',scope:'النطاق',op:'المعامل',value:'القيمة',severity:'الأهمية',addRule:'إضافة شرط',
  pinned:'الفلاتر الافتراضية المثبتة',pinCurrent:'تثبيت الفلاتر الحالية',aliases:'أسماء بديلة للأعمدة (عنوان جديد ← العمود الأساسي)',aliasFrom:'العنوان في الملف الجديد',aliasTo:'يُطابق',add:'إضافة',
  notes:'ملاحظات وتعليمات التنسيق',exportRules:'تصدير user_rules.json',importRules:'استيراد الشروط',clearMemory:'مسح الذاكرة',revert:'العودة للبيانات الأصلية',
  aggRow:'كل صف',aggSum:'الإجمالي',aggAvg:'المتوسط',aggCount:'العدد',aggMin:'الأدنى',aggMax:'الأعلى',critical:'حرج',warning:'تحذير',info:'معلومة',
  del:'حذف',on:'تشغيل',off:'إيقاف',saved:'تم الحفظ في الذاكرة',uploadOk:'تم تحديث البيانات: {n} صف من {f}',uploadErr:'تعذّرت قراءة الملف: {e}',noRows:'لا توجد صفوف في الملف',
  file:'الملف',sheet:'الورقة',rowsLoaded:'الصفوف',columns:'الأعمدة',loadedAt:'وقت التحميل',embedded:'مضمّنة عند الإنشاء',fromUpload:'يتم عرض البيانات المرفوعة «{f}» ({d}).',
  pinnedNone:'لا توجد فلاتر مثبتة — إعادة الضبط تمسح كل الفلاتر.',memInfo:'محفوظة في هذا المتصفح (localStorage) · آخر حفظ {d}',never:'لم يتم',importOk:'تم استيراد الشروط',cleared:'تم مسح الذاكرة',
  noData:'لا توجد بيانات للفلاتر الحالية',records:'السجلات',total:'الإجمالي',average:'المتوسط',other:'أخرى',breaches:'{n} صف يخالف «{l}»',ruleAgg:'{l}: {v} (الشرط {op} {t})',
  vsPrev:'مقارنة بالفترة السابقة',bar3d:'ثلاثي الأبعاد · {x} × {y} — {m}',scatter3d:'ثلاثي الأبعاد · {a} × {b} × {c}',donut:'التوزيع حسب {d}',trend:'{m} عبر الزمن',dept:'{m} حسب {d}',perf:'الأعلى والأدنى ({e}) حسب {m}',
  top:'الأعلى',bottom:'الأدنى',webgl:'العرض ثلاثي الأبعاد غير متاح على هذا الجهاز — يتم عرض نسخة ثنائية الأبعاد',insTotal:'{n} سجل ضمن العرض ({p}% من الإجمالي)؛ إجمالي {m} = {v}.',insTopDim:'{d} «{k}» في الصدارة بقيمة {v} ({p}% من {m}).',
  insTrend:'اتجاه {m} {dir} ({c} من أول فترة لآخر فترة)؛ الذروة في {pk}.',insPerf:'الأعلى ({e}): {a} ({v})؛ الأدنى: {b} ({w}).',insOut:'{n} قيمة شاذة في {m} أعلى من {t}.',insStatus:'{p}% من السجلات حالتها «{k}».',
  up:'تصاعدي',down:'تنازلي',flat:'مستقر',language:'English',generated:'أُنشئ في {d} · المصدر: {f} · مهارة operations-html-report © a36zz',langSwitched:'تم تغيير اللغة',
  aliasAdded:'تم حفظ الاسم البديل',ruleAdded:'تم حفظ الشرط',pinnedOk:'تم تثبيت الفلاتر',invalidRule:'اختر حقلاً وقيمة رقمية'}
};
const C = REPORT_CONFIG;
const PAYLOAD = JSON.parse(document.getElementById('payload').textContent || '{}');
const STORE = 'opsReport:' + (C.reportId || 'default') + ':v1';
const PALETTE = ['#1D4ED8','#059669','#D97706','#DC2626','#0F172A','#64748B','#3B82F6','#10B981','#F59E0B','#7C3AED'];
const FONT = 'Tahoma, -apple-system, BlinkMacSystemFont, sans-serif';
const POS = /(complete|done|closed|deliver|won|active|approv|on.?time|success|paid|resolved|pass|مكتمل|منجز|مغلق|نشط|معتمد|تم|ناجح|مدفوع)/i;
const WARN = /(progress|pending|open|hold|review|wait|قيد|معلق|مفتوح|انتظار|مراجعة)/i;
const NEG = /(delay|overdue|late|lost|cancel|reject|fail|breach|unpaid|متأخر|ملغ|مرفوض|فشل|متعثر|غير مدفوع)/i;
const DEFAULT_MEMORY = () => ({schema:'operations-html-report/user_rules@1',prefs:{lang:null,autoRotate:true,pageSize:25,compact:true,currency:C.currency||'',hiddenColumns:[],rememberUpload:false},
  pinnedFilters:{dims:{},dateFrom:null,dateTo:null},rules:[],aliases:{},notes:'',updatedAt:null});

const state = { lang:'en', rows:[], headers:[], roles:{}, filtered:[], filters:{dims:{},dateFrom:null,dateTo:null,search:''},
  sort:{col:null,dir:1}, page:1, memory:DEFAULT_MEMORY(), source:{}, charts:{}, flagged:new Set(), webgl:hasWebGL(), mode:'replace' };

/* ---------------- helpers ---------------- */
const $ = (s, r = document) => r.querySelector(s);
const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
function t(k, vars) { let s = (I18N[state.lang] && I18N[state.lang][k]) || I18N.en[k] || k; if (vars) for (const v in vars) s = s.split('{' + v + '}').join(vars[v]); return s; }
function num(v) { if (typeof v === 'number') return isFinite(v) ? v : NaN; if (v == null || v === '' || typeof v === 'boolean') return NaN;
  const s = String(v).replace(/[٠-٩]/g, d => '٠١٢٣٤٥٦٧٨٩'.indexOf(d)).replace(/٫/g, '.').replace(/[,\s%]|SAR|AED|USD|ر\.س|ريال|[$€£]/g, '');
  return s === '' || isNaN(+s) ? NaN : +s; }
const nums = (rows, f) => rows.map(r => num(r[f])).filter(v => !isNaN(v));
const sum = a => a.reduce((x, y) => x + y, 0);
const H = { num, nums, sum, avg: a => a.length ? sum(a) / a.length : NaN,
  share: (rows, f, re) => rows.length ? 100 * rows.filter(r => re.test(String(r[f] ?? ''))).length / rows.length : NaN };
function hasWebGL() { try { const c = document.createElement('canvas'); return !!(window.WebGLRenderingContext && (c.getContext('webgl') || c.getContext('experimental-webgl'))); } catch (e) { return false; } }
function locale() { return state.lang === 'ar' ? 'ar-SA-u-nu-latn' : 'en-US'; }
function fmt(v, format, forceFull) {
  if (v == null || (typeof v === 'number' && isNaN(v))) return '—';
  if (typeof v !== 'number') return String(v);
  const compact = !forceFull && state.memory.prefs.compact && Math.abs(v) >= 10000;
  const opts = compact ? {notation:'compact', maximumFractionDigits:1} : {maximumFractionDigits: Math.abs(v) < 100 && !Number.isInteger(v) ? 2 : (Number.isInteger(v) ? 0 : 1)};
  let s = new Intl.NumberFormat(locale(), opts).format(v);
  if (format === 'percent') s = new Intl.NumberFormat(locale(), {maximumFractionDigits:1}).format(v) + '%';
  if (format === 'currency' && state.memory.prefs.currency) s = state.lang === 'ar' ? s + ' ' + state.memory.prefs.currency : state.memory.prefs.currency + ' ' + s;
  return s;
}
function fieldFormat(f) { const m = PAYLOAD.profile && PAYLOAD.profile.numeric && PAYLOAD.profile.numeric[f]; if (m) return m.format;
  if (/%|percent|rate|ratio|نسبة|معدل/i.test(f)) return 'percent'; if (/cost|amount|salary|revenue|sales|price|budget|spend|profit|expense|value|تكلفة|مبلغ|راتب|مبيعات|إيراد|سعر|ميزانية/i.test(f)) return 'currency'; return 'decimal'; }
function toast(msg) { const el = $('#toast'); el.textContent = msg; el.classList.add('show'); clearTimeout(toast._t); toast._t = setTimeout(() => el.classList.remove('show'), 3500); }
function parseDate(v) { if (v == null || v === '') return null; if (v instanceof Date) return isNaN(v) ? null : v;
  if (typeof v === 'number' && v > 20000 && v < 60000) return new Date(Math.round((v - 25569) * 864e5));
  const d = new Date(String(v).length <= 10 ? String(v) + 'T00:00:00' : v); return isNaN(d) ? null : d; }
function isoDay(d) { return d ? d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0') : null; }
function periodKey(d, g) { if (!d) return null; const y = d.getFullYear(), m = d.getMonth() + 1;
  return g === 'day' ? isoDay(d) : g === 'quarter' ? y + '-Q' + Math.ceil(m / 3) : y + '-' + String(m).padStart(2, '0'); }
function periodRange(key, g) { if (g === 'day') return [key, key];
  if (g === 'quarter') { const [y, q] = key.split('-Q').map(Number); return [isoDay(new Date(y, (q - 1) * 3, 1)), isoDay(new Date(y, q * 3, 0))]; }
  const [y, m] = key.split('-').map(Number); return [isoDay(new Date(y, m - 1, 1)), isoDay(new Date(y, m, 0))]; }
function statusColor(v, i) { const s = String(v); return POS.test(s) && !NEG.test(s) ? '#059669' : NEG.test(s) ? '#DC2626' : WARN.test(s) ? '#D97706' : PALETTE[[0,4,5,6,9][i % 5]]; }
function groupBy(rows, f) { const m = new Map(); for (const r of rows) { const k = r[f] == null || r[f] === '' ? '—' : String(r[f]); if (!m.has(k)) m.set(k, []); m.get(k).push(r); } return m; }
function aggregate(rows, f, how) { if (!f || how === 'count') return rows.length; const a = nums(rows, f); return how === 'avg' ? H.avg(a) : sum(a); }
const isCost = f => (C.costLike || []).includes(f) || /cost|expense|spend|overdue|delay|absence|attrition|defect|downtime|تكلفة|مصروف|تأخير|غياب|عيوب/i.test(f || '');

/* ---------------- memory (localStorage) ---------------- */
function loadMemory() { try { const raw = localStorage.getItem(STORE); if (raw) { const m = JSON.parse(raw); const d = DEFAULT_MEMORY();
  state.memory = Object.assign(d, m, {prefs: Object.assign(d.prefs, m.prefs || {}), pinnedFilters: Object.assign(d.pinnedFilters, m.pinnedFilters || {})}); } } catch (e) { console.warn('memory load failed', e); } }
function saveMemory(silent) { state.memory.updatedAt = new Date().toISOString(); try { localStorage.setItem(STORE, JSON.stringify(state.memory)); } catch (e) { console.warn('memory save failed', e); }
  if (!silent) toast(t('saved')); renderMemoryInfo(); }
function saveUpload(rows, source) { const key = STORE + ':data';
  if (!state.memory.prefs.rememberUpload) { try { localStorage.removeItem(key); } catch (e) {} return; }
  try { const s = JSON.stringify({rows, source}); if (s.length > 4e6) throw new Error('too large'); localStorage.setItem(key, s); } catch (e) { console.warn('upload not remembered:', e.message); } }
function loadUpload() { try { const s = localStorage.getItem(STORE + ':data'); return s ? JSON.parse(s) : null; } catch (e) { return null; } }

/* ---------------- roles (mirrors parse_excel.py) ---------------- */
const KW = { department:/(department|dept|division|section|business unit|function|team|cost cent|قسم|القسم|إدارة|الإدارة|ادارة|الوحدة|القطاع)/i,
  date:/(date|time|day|month|period|created|updated|hire|joining|due|تاريخ|التاريخ|شهر|الفترة|موعد)/i, status:/(status|state|stage|result|outcome|priority|الحالة|حالة|المرحلة|النتيجة|الأولوية)/i,
  entity:/(employee|name|staff|agent|driver|customer|client|vendor|supplier|product|item|project|branch|store|site|warehouse|manager|rep\b|الموظف|اسم|الاسم|العميل|المورد|المنتج|المشروع|الفرع|الموقع|المستودع|المدير|السائق)/i,
  id:/(\bid\b|code|number|\bno\.?$|#|ref|serial|رقم|الرقم|كود|المعرف)/i, money:/(salary|amount|cost|revenue|sales|price|budget|spend|profit|expense|value|total|الراتب|المبلغ|التكلفة|الإيرادات|المبيعات|السعر|الميزانية|القيمة|الإجمالي)/i };
function inferRoles(rows, headers) {
  const n = rows.length || 1, sample = rows.slice(0, 500), type = {};
  for (const h of headers) { const vals = sample.map(r => r[h]).filter(v => v != null && v !== ''); const u = new Set(vals.map(String)).size;
    if (!vals.length) type[h] = 'empty';
    else if (vals.filter(v => !isNaN(num(v))).length >= .9 * vals.length && !(KW.date.test(h) && vals.every(v => typeof v === 'string' && /[-/]/.test(v)))) type[h] = (KW.date.test(h) && vals.every(v => num(v) > 20000 && num(v) < 60000)) ? 'datetime' : 'numeric';
    else if ((KW.date.test(h) || vals.every(v => /^\d{1,4}[-/.]\d{1,2}[-/.]\d{1,4}/.test(String(v)))) && vals.filter(v => parseDate(v)).length >= .8 * vals.length) type[h] = 'datetime';
    else if (u <= Math.max(30, .05 * vals.length) || u / vals.length < .5) type[h] = 'categorical'; else type[h] = 'text'; }
  const pick = (re, types, extra) => headers.filter(h => types.includes(type[h]) && re.test(h) && (!extra || extra(h)))[0] || null;
  const roles = {}; roles.department = pick(KW.department, ['categorical','text']);
  roles.date = pick(KW.date, ['datetime']) || headers.find(h => type[h] === 'datetime') || null;
  roles.status = pick(KW.status, ['categorical']);
  roles.id = pick(KW.id, ['text','numeric','categorical'], h => new Set(rows.map(r => r[h])).size >= .95 * n);
  roles.entity = pick(KW.entity, ['text','categorical'], h => ![roles.department, roles.status, roles.id].includes(h));
  roles.metrics = headers.filter(h => type[h] === 'numeric' && h !== roles.id).sort((a, b) => (KW.money.test(b) ? 1 : 0) - (KW.money.test(a) ? 1 : 0));
  roles.primary_metric = roles.metrics[0] || null;
  const used = [roles.department, roles.status, roles.entity, roles.id];
  roles.categories = headers.filter(h => type[h] === 'categorical' && !used.includes(h));
  roles.filter_dimensions = [roles.department, roles.status, ...roles.categories].filter(Boolean).slice(0, 6);
  roles._types = type; return roles;
}
function normalizeRows(rows, roles) {
  const dateCols = Object.keys(roles._types || {}).filter(h => roles._types[h] === 'datetime'); if (roles.date && !dateCols.includes(roles.date)) dateCols.push(roles.date);
  for (const r of rows) { for (const m of roles.metrics || []) { const v = num(r[m]); r[m] = isNaN(v) ? null : v; } for (const d of dateCols) { const p = parseDate(r[d]); r[d] = p ? isoDay(p) : null; } }
  return rows;
}
function applyAliases(rows) { const a = state.memory.aliases || {}; if (!Object.keys(a).length) return rows;
  return rows.map(r => { const o = {}; for (const k in r) o[a[k] || a[String(k).trim()] || k] = r[k]; return o; }); }

/* ---------------- data loading ---------------- */
function loadRows(rows, source, keepRoles) {
  rows = applyAliases(rows.filter(r => Object.values(r).some(v => v != null && v !== '')));
  const headers = [...new Set(rows.flatMap(r => Object.keys(r)))].filter(h => !/^__EMPTY/.test(h));
  const prev = state.roles, required = [prev.department, prev.date, prev.primary_metric].filter(Boolean);
  const reuse = keepRoles || (prev.metrics && required.every(h => headers.includes(h)));
  const roles = reuse ? Object.assign({}, prev) : inferRoles(rows, headers);
  if (reuse) { roles.metrics = (prev.metrics || []).filter(h => headers.includes(h)); roles.filter_dimensions = (prev.filter_dimensions || []).filter(h => headers.includes(h)); }
  if (!roles._types) roles._types = Object.fromEntries((PAYLOAD.columns || []).map(c => [c.name, c.type]));
  state.rows = normalizeRows(rows, roles); state.headers = headers; state.roles = roles; state.source = source;
  const pf = state.memory.pinnedFilters || {};
  state.filters = {dims: JSON.parse(JSON.stringify(pf.dims || {})), dateFrom: pf.dateFrom || null, dateTo: pf.dateTo || null, search: ''};
  for (const d in state.filters.dims) if (!headers.includes(d)) delete state.filters.dims[d];
  state.page = 1; renderStatic(); applyFilters();
}

/* ---------------- filtering ---------------- */
function passes(r, skipDim) { const f = state.filters;
  for (const d in f.dims) { if (d === skipDim) continue; const sel = f.dims[d]; if (sel && sel.length && !sel.includes(r[d] == null || r[d] === '' ? '—' : String(r[d]))) return false; }
  const dc = state.roles.date; if (dc && (f.dateFrom || f.dateTo)) { const v = r[dc]; if (!v) return false; if (f.dateFrom && v < f.dateFrom) return false; if (f.dateTo && v > f.dateTo) return false; }
  if (f.search) { const q = f.search.toLowerCase(); if (!state.headers.some(h => r[h] != null && String(r[h]).toLowerCase().includes(q))) return false; }
  return true; }
function applyFilters() { state.filtered = state.rows.filter(r => passes(r)); evaluateRowRules(); state.page = Math.min(state.page, Math.max(1, Math.ceil(state.filtered.length / pageSize()))); renderAll(); }
function toggleFilter(dim, value) { if (!dim) return; value = String(value); const sel = state.filters.dims[dim] || (state.filters.dims[dim] = []);
  const i = sel.indexOf(value); i >= 0 ? sel.splice(i, 1) : sel.push(value); if (!sel.length) delete state.filters.dims[dim]; state.page = 1; applyFilters(); }
function resetFilters() { const pf = state.memory.pinnedFilters || {}; state.filters = {dims: JSON.parse(JSON.stringify(pf.dims || {})), dateFrom: pf.dateFrom || null, dateTo: pf.dateTo || null, search: ''};
  $('#search').value = ''; state.page = 1; applyFilters(); }
const pageSize = () => +state.memory.prefs.pageSize || 25;

/* ---------------- rules ---------------- */
function cmp(a, op, b) { switch (op) { case '>': return a > b; case '>=': return a >= b; case '<': return a < b; case '<=': return a <= b; case '==': return a == b; case '!=': return a != b; } return false; }
function evaluateRowRules() { state.flagged = new Set(); for (const ru of state.memory.rules) { if (!ru.enabled || ru.agg !== 'row') continue;
  state.filtered.forEach((r, i) => { const v = num(r[ru.field]); if (!isNaN(v) && cmp(v, ru.op, +ru.value)) state.flagged.add(r); }); } }
function ruleResults() { const out = []; for (const ru of state.memory.rules) { if (!ru.enabled || !state.headers.includes(ru.field)) continue;
  if (ru.agg === 'row') { const n = state.filtered.filter(r => { const v = num(r[ru.field]); return !isNaN(v) && cmp(v, ru.op, +ru.value); }).length;
    if (n) out.push({ru, text: t('breaches', {n: fmt(n, null, true), l: ru.label || ru.field})}); }
  else { const a = nums(state.filtered, ru.field); const v = {sum: sum(a), avg: H.avg(a), count: state.filtered.length, min: Math.min(...a), max: Math.max(...a)}[ru.agg];
    if (isFinite(v) && cmp(v, ru.op, +ru.value)) out.push({ru, text: t('ruleAgg', {l: ru.label || ru.field, v: fmt(v, fieldFormat(ru.field)), op: ru.op, t: fmt(+ru.value, fieldFormat(ru.field))})}); } }
  return out; }

/* ---------------- KPIs ---------------- */
function computeKpi(k, rows) { try { if (typeof k.compute === 'function') return k.compute(rows, H);
  const a = k.field ? nums(rows, k.field) : [];
  switch (k.agg) { case 'count': return rows.length; case 'sum': return sum(a); case 'avg': return H.avg(a); case 'min': return a.length ? Math.min(...a) : NaN; case 'max': return a.length ? Math.max(...a) : NaN;
    case 'distinct': return new Set(rows.map(r => r[k.field]).filter(v => v != null && v !== '')).size;
    case 'share': return H.share(rows, k.field, new RegExp(k.match || POS.source, 'i'));
    case 'ratio': { const d = sum(nums(rows, k.denominator)); return d ? sum(a) / d * (k.scale || 1) : NaN; } }
  } catch (e) { console.warn('KPI failed', k.id, e); } return NaN; }
function periodSeries(rows, fn) { const dc = state.roles.date; if (!dc) return null; const g = granularity(rows); const m = new Map();
  for (const r of rows) { const k = periodKey(parseDate(r[dc]), g); if (!k) continue; if (!m.has(k)) m.set(k, []); m.get(k).push(r); }
  const keys = [...m.keys()].sort(); return {keys, values: keys.map(k => fn(m.get(k))), g}; }
function granularity(rows) { const dc = state.roles.date; let mn = null, mx = null; for (const r of rows) { const v = r[dc]; if (!v) continue; if (!mn || v < mn) mn = v; if (!mx || v > mx) mx = v; }
  if (!mn) return 'month'; const days = (new Date(mx) - new Date(mn)) / 864e5; return days <= 62 ? 'day' : days <= 1100 ? 'month' : 'quarter'; }
function sparkSVG(vals, color) { const v = vals.filter(x => isFinite(x)); if (v.length < 2) return '<svg class="spark" viewBox="0 0 100 36"></svg>';
  const mn = Math.min(...v), mx = Math.max(...v), rg = mx - mn || 1, rtl = state.lang === 'ar';
  const pts = v.map((y, i) => { let x = i / (v.length - 1) * 100; if (rtl) x = 100 - x; return [x, 32 - (y - mn) / rg * 28]; });
  const line = pts.map((p, i) => (i ? 'L' : 'M') + p[0].toFixed(1) + ' ' + p[1].toFixed(1)).join(' '), id = 'g' + Math.random().toString(36).slice(2, 8);
  return `<svg class="spark" viewBox="0 0 100 36" preserveAspectRatio="none" aria-hidden="true"><defs><linearGradient id="${id}" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="${color}" stop-opacity=".18"/><stop offset="1" stop-color="${color}" stop-opacity="0"/></linearGradient></defs><path d="${line} L${pts[pts.length-1][0]} 36 L${pts[0][0]} 36 Z" fill="url(#${id})"/><path d="${line}" fill="none" stroke="${color}" stroke-width="2" vector-effect="non-scaling-stroke" stroke-linejoin="round"/></svg>`; }
function renderKPIs() { const wrap = $('#kpiRow'), breachedFields = new Set(ruleResults().map(r => r.ru.field));
  wrap.innerHTML = (C.kpis || []).map((k, i) => { const v = computeKpi(k, state.filtered); const ser = periodSeries(state.filtered, rows => computeKpi(k, rows));
    let delta = ''; if (ser && ser.values.length >= 2) { const a = ser.values[ser.values.length - 2], b = ser.values[ser.values.length - 1];
      if (isFinite(a) && isFinite(b) && a !== 0) { const p = (b - a) / Math.abs(a) * 100, good = (p >= 0) !== (k.better === 'lower' || isCost(k.field));
        delta = `<span class="delta ${Math.abs(p) < .05 ? '' : good ? 'good' : 'bad'}" title="${esc(t('vsPrev'))}"><bdi class="num">${p >= 0 ? '▲' : '▼'} ${fmt(Math.abs(p), 'percent')}</bdi></span>`; } }
    const label = (k.label && (k.label[state.lang] || k.label.en)) || k.id; const f = k.format || (k.field ? fieldFormat(k.field) : 'integer');
    return `<div class="card kpi span-3 reveal ${k.field && breachedFields.has(k.field) ? 'breach' : ''}" style="--i:${i + 2}" data-kpi="${esc(k.id)}">
      <div class="kpi-label">${esc(label)}</div><div class="kpi-value" title="${esc(fmt(v, f, true))}"><bdi class="num" data-target="${isFinite(v) ? v : ''}" data-format="${f}">${esc(fmt(v, f))}</bdi></div>
      <div class="kpi-foot">${delta}<span class="hint">${esc(ser && delta ? t('vsPrev') : '')}</span></div>${sparkSVG(ser ? ser.values : [], PALETTE[i % 4])}</div>`; }).join(''); }

/* ---------------- charts ---------------- */
function chart(id) { const el = document.getElementById(id); if (!el || !window.echarts) return null; let c = state.charts[id];
  if (!c || c.isDisposed()) { c = echarts.init(el, null, {renderer: 'canvas'}); state.charts[id] = c; } return c; }
function base() { const rtl = state.lang === 'ar'; return { textStyle: {fontFamily: FONT, color: '#475569'}, animationDuration: 800, animationDurationUpdate: 700, animationEasingUpdate: 'cubicOut', color: PALETTE,
  tooltip: {confine: true, backgroundColor: 'rgba(15,23,42,.92)', borderWidth: 0, textStyle: {color: '#fff', fontFamily: FONT}, extraCssText: 'border-radius:12px;direction:' + (rtl ? 'rtl' : 'ltr')} }; }
const axisLab = w => ({color: '#475569', fontFamily: FONT, width: w || 110, overflow: 'truncate', hideOverlap: true});
const cardShow = (id, on) => { const el = document.getElementById(id); if (el) el.hidden = !on; };
function setTitle(id, key, vars) { const el = document.getElementById(id); if (el) el.textContent = t(key, vars); }
function bindClick(c, handler) { c.off('click'); c.on('click', handler); }

function render3dBar() { const R = state.roles, dims = R.filter_dimensions || []; const x = R.department || dims[0], y = (R.status && R.status !== x) ? R.status : dims.find(d => d !== x);
  const m = R.primary_metric, how = m ? 'sum' : 'count'; cardShow('card3dBar', !!(x && y)); if (!x || !y) return;
  setTitle('t3dBar', 'bar3d', {x, y, m: m || t('records')});
  const xs = [...groupBy(state.rows, x).keys()].slice(0, 15), ys = [...groupBy(state.rows, y).keys()].slice(0, 10), data = [];
  const gx = groupBy(state.filtered, x); xs.forEach((xv, i) => { const gy = groupBy(gx.get(xv) || [], y); ys.forEach((yv, j) => { const rows = gy.get(yv) || []; data.push({value: [i, j, rows.length ? +aggregate(rows, m, how).toFixed(2) : 0]}); }); });
  const selX = state.filters.dims[x] || [], selY = state.filters.dims[y] || [], c = chart('c3dBar'); if (!c) return;
  data.forEach(d => { const on = (!selX.length || selX.includes(xs[d.value[0]])) && (!selY.length || selY.includes(ys[d.value[1]]));
    d.itemStyle = {color: statusColor(ys[d.value[1]], d.value[1]), opacity: on ? 1 : .25}; });
  const maxZ = Math.max(1, ...data.map(d => d.value[2])); const tip = p => `${esc(xs[p.value[0]])} · ${esc(ys[p.value[1]])}<br><b>${esc(fmt(p.value[2], fieldFormat(m)))}</b>`;
  let opt;
  if (use3D()) {
    opt = Object.assign(base(), { tooltip: Object.assign(base().tooltip, {formatter: tip}), visualMap: {show: false, min: 0, max: maxZ, inRange: {}},
      xAxis3D: {type: 'category', data: xs, name: '', axisLabel: {interval: 0, rotate: xs.length > 4 ? 20 : 0, margin: 8, color: '#475569', fontFamily: FONT, fontSize: 11}},
      yAxis3D: {type: 'category', data: ys, name: '', axisLabel: {color: '#475569', fontFamily: FONT, fontSize: 11}},
      zAxis3D: {type: 'value', name: '', axisLabel: {formatter: v => fmt(v), color: '#475569'}},
      grid3D: {boxWidth: 135, boxDepth: 65, environment: 'none', axisLine: {lineStyle: {color: '#CBD5E1'}}, splitLine: {lineStyle: {color: '#EEF2F7'}}, axisPointer: {lineStyle: {color: '#1D4ED8'}},
        viewControl: {autoRotate: !!state.memory.prefs.autoRotate, autoRotateSpeed: 6, autoRotateAfterStill: 4, distance: 255, alpha: 24, beta: state.lang === 'ar' ? -35 : 35, damping: .9},
        light: {main: {intensity: 1.2, shadow: true, alpha: 40, beta: 30}, ambient: {intensity: .35}}},
      series: [{type: 'bar3D', data, shading: 'lambert', bevelSize: .3, barSize: 9, label: {show: false}, emphasis: {label: {show: false}, itemStyle: {color: '#1D4ED8'}}}] });
  } else { opt = Object.assign(base(), { tooltip: Object.assign(base().tooltip, {formatter: p => tip({value: p.value})}), grid: {containLabel: true, left: 8, right: 8, top: 30, bottom: 50},
      title: {text: t('webgl'), textStyle: {fontSize: 11, color: '#94A3B8', fontWeight: 'normal', fontFamily: FONT}, right: state.lang === 'ar' ? undefined : 0, left: state.lang === 'ar' ? 0 : undefined},
      xAxis: {type: 'category', data: xs, inverse: state.lang === 'ar', axisLabel: axisLab(90)}, yAxis: {type: 'category', data: ys, position: state.lang === 'ar' ? 'right' : 'left', axisLabel: axisLab(90)},
      visualMap: {min: 0, max: maxZ, calculable: false, orient: 'horizontal', left: 'center', bottom: 0, itemHeight: 120, inRange: {color: ['#EFF6FF', '#1D4ED8']}, textStyle: {color: '#475569'}},
      series: [{type: 'heatmap', data: data.map(d => d.value), label: {show: xs.length * ys.length <= 40, formatter: p => fmt(p.value[2]), fontFamily: FONT}, itemStyle: {borderColor: '#fff', borderWidth: 2, borderRadius: 6}}] }); }
  c.setOption(opt, true); bindClick(c, p => { const v = p.value || (p.data && p.data.value); if (!v) return; toggleFilter(x, xs[v[0]]); if (y) toggleFilter(y, ys[v[1]]); }); }
function use3D() { return state.webgl && !!window['echarts-gl']; }

function renderDonut() { const R = state.roles, d = R.status || (R.filter_dimensions || []).find(x => x !== R.department) || R.department; cardShow('cardDonut', !!d); if (!d) return;
  setTitle('tDonut', 'donut', {d}); const sel = state.filters.dims[d] || []; const g = [...groupBy(state.filtered, d)].sort((a, b) => b[1].length - a[1].length);
  const top = g.slice(0, 7), rest = g.slice(7); const data = top.map(([k, rows], i) => ({name: k, value: rows.length, itemStyle: {color: statusColor(k, i), opacity: !sel.length || sel.includes(k) ? 1 : .35}}));
  if (rest.length) data.push({name: t('other'), value: sum(rest.map(r => r[1].length)), itemStyle: {color: '#CBD5E1'}});
  const c = chart('cDonut'); if (!c) return; const total = state.filtered.length;
  c.setOption(Object.assign(base(), { tooltip: Object.assign(base().tooltip, {trigger: 'item', formatter: p => `${esc(p.name)}<br><b>${fmt(p.value, null, true)}</b> (${p.percent}%)`}),
    legend: {bottom: 0, type: 'scroll', textStyle: {fontFamily: FONT, color: '#475569', width: 110, overflow: 'truncate'}, icon: 'circle', itemWidth: 8, itemHeight: 8},
    graphic: [{type: 'text', left: 'center', top: '38%', style: {text: fmt(total), fontSize: 26, fontWeight: 700, fill: '#0F172A', fontFamily: FONT, textAlign: 'center'}},
              {type: 'text', left: 'center', top: '50%', style: {text: t('records'), fontSize: 12, fill: '#94A3B8', fontFamily: FONT, textAlign: 'center'}}],
    series: [{type: 'pie', radius: ['58%', '80%'], center: ['50%', '45%'], data, label: {show: false}, itemStyle: {borderRadius: 8, borderColor: '#fff', borderWidth: 3}, emphasis: {scale: true, scaleSize: 6}}] }), true);
  bindClick(c, p => { if (p.name !== t('other')) toggleFilter(d, p.name); }); }

function renderTrend() { const R = state.roles, m = R.primary_metric; cardShow('cardTrend', !!R.date); if (!R.date) return;
  setTitle('tTrend', 'trend', {m: m || t('records')}); const s1 = periodSeries(state.filtered, rows => rows.length), s2 = periodSeries(state.filtered, rows => m ? sum(nums(rows, m)) : rows.length);
  const c = chart('cTrend'); if (!c || !s1) return; const rtl = state.lang === 'ar', g = s1.g;
  c.setOption(Object.assign(base(), { tooltip: Object.assign(base().tooltip, {trigger: 'axis', valueFormatter: v => fmt(v)}), legend: {top: 0, textStyle: {fontFamily: FONT, color: '#475569'}, icon: 'roundRect', itemWidth: 10, itemHeight: 10},
    grid: {containLabel: true, left: 8, right: 8, top: 36, bottom: 8}, xAxis: {type: 'category', data: s1.keys, inverse: rtl, axisLine: {lineStyle: {color: '#E2E8F0'}}, axisTick: {show: false}, axisLabel: axisLab(80)},
    yAxis: [{type: 'value', position: rtl ? 'right' : 'left', splitLine: {lineStyle: {color: '#EEF2F7'}}, axisLabel: {formatter: v => fmt(v), color: '#475569'}},
            {type: 'value', position: rtl ? 'left' : 'right', splitLine: {show: false}, axisLabel: {formatter: v => fmt(v), color: '#94A3B8'}}],
    series: [{name: t('records'), type: 'bar', yAxisIndex: 1, data: s1.values, barMaxWidth: 22, itemStyle: {color: 'rgba(29,78,216,.14)', borderRadius: [6, 6, 0, 0]}},
             {name: m || t('records'), type: 'line', smooth: true, symbol: 'circle', symbolSize: 6, data: s2.values, lineStyle: {width: 3, color: '#1D4ED8'}, itemStyle: {color: '#1D4ED8'},
              areaStyle: {color: new echarts.graphic.LinearGradient(0, 0, 0, 1, [{offset: 0, color: 'rgba(29,78,216,.22)'}, {offset: 1, color: 'rgba(29,78,216,0)'}])}}] }), true);
  bindClick(c, p => { const [a, b] = periodRange(p.name, g); const f = state.filters; if (f.dateFrom === a && f.dateTo === b) { f.dateFrom = f.dateTo = null; } else { f.dateFrom = a; f.dateTo = b; } applyFilters(); }); }

function hbar(id, cardId, titleId, titleKey, vars, dim, metric, how, limit, onClick, splitTopBottom) {
  cardShow(cardId, !!dim); if (!dim) return; setTitle(titleId, titleKey, vars); const c = chart(id); if (!c) return; const rtl = state.lang === 'ar';
  let items = [...groupBy(state.filtered, dim)].map(([k, rows]) => [k, aggregate(rows, metric, how)]).filter(x => isFinite(x[1])).sort((a, b) => b[1] - a[1]);
  if (splitTopBottom && items.length > limit * 2) { const topI = items.slice(0, limit), botI = items.slice(-limit); items = [...topI, ['…', null], ...botI]; } else items = items.slice(0, limit * (splitTopBottom ? 2 : 1));
  const sel = state.filters.dims[dim] || []; items.reverse();
  c.setOption(Object.assign(base(), { tooltip: Object.assign(base().tooltip, {trigger: 'axis', axisPointer: {type: 'shadow'}, valueFormatter: v => fmt(v, fieldFormat(metric), true)}),
    grid: {containLabel: true, left: rtl ? 76 : 12, right: rtl ? 12 : 76, top: 8, bottom: 8}, xAxis: {type: 'value', inverse: rtl, splitLine: {lineStyle: {color: '#EEF2F7'}}, axisLabel: {formatter: v => fmt(v), color: '#94A3B8', hideOverlap: true}},
    yAxis: {type: 'category', data: items.map(x => x[0]), position: rtl ? 'right' : 'left', axisTick: {show: false}, axisLine: {show: false}, axisLabel: axisLab(130)},
    series: [{type: 'bar', barMaxWidth: 18, data: items.map(([k, v], i) => ({value: v, itemStyle: {borderRadius: rtl ? [8, 0, 0, 8] : [0, 8, 8, 0],
      color: splitTopBottom ? (i >= items.length - limit ? '#059669' : '#DC2626') : '#1D4ED8', opacity: !sel.length || sel.includes(k) ? 1 : .35}})),
      label: {show: true, position: rtl ? 'left' : 'right', formatter: p => p.value == null ? '' : fmt(p.value), color: '#475569', fontFamily: FONT}}] }), true);
  bindClick(c, p => { if (p.name !== '…') onClick(p.name); }); }

function render3dScatter() { const R = state.roles, ms = (R.metrics || []).slice(0, 3); cardShow('card3dScatter', ms.length >= 2); if (ms.length < 2) return;
  const zLabel = ms[2] || R.date || '#'; setTitle('t3dScatter', 'scatter3d', {a: ms[0], b: ms[1], c: zLabel}); const c = chart('c3dScatter'); if (!c) return;
  const groupDim = R.department || (R.filter_dimensions || [])[0]; const groups = groupDim ? [...groupBy(state.filtered, groupDim)].sort((a, b) => b[1].length - a[1].length) : [[t('records'), state.filtered]];
  const main = groups.slice(0, 8), rest = groups.slice(8).flatMap(g => g[1]); if (rest.length) main.push([t('other'), rest]);
  const zOf = (r, i) => ms[2] ? num(r[ms[2]]) : R.date && r[R.date] ? new Date(r[R.date]).getTime() : i; const zIsTime = !ms[2] && !!R.date;
  const toData = rows => rows.slice(0, 1500).map((r, i) => [num(r[ms[0]]), num(r[ms[1]]), zOf(r, i), r[R.entity] ?? '']).filter(d => !isNaN(d[0]) && !isNaN(d[1]) && !isNaN(d[2]));
  const tip = p => `${esc(p.seriesName)}${p.value[3] ? ' · ' + esc(p.value[3]) : ''}<br>${esc(ms[0])}: <b>${fmt(p.value[0], null, true)}</b><br>${esc(ms[1])}: <b>${fmt(p.value[1], null, true)}</b>` + (ms[2] ? `<br>${esc(ms[2])}: <b>${fmt(p.value[2], null, true)}</b>` : '');
  const legend = {top: 0, type: 'scroll', textStyle: {fontFamily: FONT, color: '#475569', width: 100, overflow: 'truncate'}, icon: 'circle', itemWidth: 8, itemHeight: 8};
  if (use3D()) {
    c.setOption(Object.assign(base(), { tooltip: Object.assign(base().tooltip, {formatter: tip}), legend,
      xAxis3D: {type: 'value', scale: true, axisLabel: {formatter: v => fmt(v), color: '#475569'}}, yAxis3D: {type: 'value', scale: true, axisLabel: {formatter: v => fmt(v), color: '#475569'}},
      zAxis3D: {type: 'value', scale: true, axisLabel: {formatter: v => zIsTime ? isoDay(new Date(v)).slice(0, 7) : fmt(v), color: '#475569'}},
      grid3D: {environment: 'none', boxWidth: 100, boxDepth: 100, axisLine: {lineStyle: {color: '#CBD5E1'}}, splitLine: {lineStyle: {color: '#EEF2F7'}},
        viewControl: {autoRotate: !!state.memory.prefs.autoRotate, autoRotateSpeed: 5, autoRotateAfterStill: 4, distance: 225, damping: .9}},
      series: main.map(([k, rows], i) => ({type: 'scatter3D', name: k, data: toData(rows), symbolSize: 6, itemStyle: {color: PALETTE[i % PALETTE.length], opacity: .85}, emphasis: {itemStyle: {color: '#0F172A'}}})) }), true);
  } else {
    c.setOption(Object.assign(base(), { tooltip: Object.assign(base().tooltip, {formatter: tip}), legend, grid: {containLabel: true, left: 8, right: 8, top: 36, bottom: 8},
      xAxis: {type: 'value', scale: true, inverse: state.lang === 'ar', splitLine: {lineStyle: {color: '#EEF2F7'}}, axisLabel: {formatter: v => fmt(v), color: '#94A3B8'}}, yAxis: {type: 'value', scale: true, position: state.lang === 'ar' ? 'right' : 'left', splitLine: {lineStyle: {color: '#EEF2F7'}}, axisLabel: {formatter: v => fmt(v), color: '#94A3B8'}},
      series: main.map(([k, rows], i) => ({type: 'scatter', name: k, data: toData(rows), symbolSize: 7, itemStyle: {color: PALETTE[i % PALETTE.length], opacity: .8}})) }), true); }
  bindClick(c, p => { if (groupDim && p.seriesName !== t('other') && p.seriesName !== t('records')) toggleFilter(groupDim, p.seriesName); }); }

/* ---------------- insights / alerts ---------------- */
function renderInsights() { const R = state.roles, rows = state.filtered, m = R.primary_metric, out = [];
  const narrative = (C.narrative && (C.narrative[state.lang] || C.narrative.en)) || []; $('#narrativeWrap').hidden = !narrative.length;
  $('#narrative').innerHTML = narrative.map(s => `<li><span class="dot"></span><span>${esc(s)}</span></li>`).join('');
  if (!rows.length) { $('#insights').innerHTML = `<li><span class="dot warning"></span><span>${esc(t('noData'))}</span></li>`; return; }
  const mf = fieldFormat(m); out.push(['info', t('insTotal', {n: fmt(rows.length, null, true), p: fmt(rows.length / Math.max(1, state.rows.length) * 100, 'percent').replace('%', ''), m: m || t('records'), v: m ? fmt(sum(nums(rows, m)), mf) : fmt(rows.length)})]);
  const d = R.department || (R.filter_dimensions || [])[0]; if (d) { const g = [...groupBy(rows, d)].map(([k, rs]) => [k, aggregate(rs, m, m ? 'sum' : 'count')]).sort((a, b) => b[1] - a[1]);
    const tot = sum(g.map(x => x[1])); if (g.length > 1 && tot) out.push(['info', t('insTopDim', {d, k: g[0][0], v: fmt(g[0][1], mf), p: (g[0][1] / tot * 100).toFixed(0), m: m || t('records')})]); }
  const ser = periodSeries(rows, rs => m ? sum(nums(rs, m)) : rs.length); if (ser && ser.values.length >= 3) { const v = ser.values, n = v.length, xm = (n - 1) / 2, ym = H.avg(v);
    const slope = sum(v.map((y, i) => (i - xm) * (y - ym))) / sum(v.map((y, i) => (i - xm) ** 2)); const ch = v[0] ? (v[n - 1] - v[0]) / Math.abs(v[0]) * 100 : NaN; const dir = Math.abs(slope) < 1e-9 ? 'flat' : slope > 0 ? 'up' : 'down';
    out.push([dir === 'up' ? (isCost(m) ? 'warning' : 'positive') : dir === 'down' ? (isCost(m) ? 'positive' : 'warning') : 'info', t('insTrend', {m: m || t('records'), dir: t(dir), c: isFinite(ch) ? (ch >= 0 ? '+' : '') + ch.toFixed(1) + '%' : '—', pk: ser.keys[v.indexOf(Math.max(...v))]})]); }
  if (R.entity && m) { const g = [...groupBy(rows, R.entity)].map(([k, rs]) => [k, sum(nums(rs, m))]).sort((a, b) => b[1] - a[1]); if (g.length > 1) out.push(['info', t('insPerf', {e: R.entity, a: g[0][0], v: fmt(g[0][1], mf), b: g[g.length - 1][0], w: fmt(g[g.length - 1][1], mf)})]); }
  if (m) { const a = nums(rows, m).sort((x, y) => x - y); if (a.length >= 8) { const q = p => a[Math.floor(p * (a.length - 1))], hi = q(.75) + 1.5 * (q(.75) - q(.25)); const n = a.filter(x => x > hi).length; if (n && q(.75) > q(.25)) out.push(['warning', t('insOut', {n, m, t: fmt(hi, mf)})]); } }
  if (R.status) { const g = [...groupBy(rows, R.status)].sort((a, b) => b[1].length - a[1].length); if (g.length) { const k = g[0][0]; out.push([NEG.test(k) ? 'critical' : POS.test(k) ? 'positive' : 'info', t('insStatus', {p: (g[0][1].length / rows.length * 100).toFixed(0), k})]); } }
  $('#insights').innerHTML = out.slice(0, 6).map(([s, txt]) => `<li><span class="dot ${s}"></span><span>${esc(txt)}</span></li>`).join(''); }
function renderAlerts() { const res = ruleResults(); $('#alertsCard').hidden = !res.length;
  $('#alerts').innerHTML = res.map(r => `<span class="alert ${esc(r.ru.severity || 'warning')}"><b>${esc(t(r.ru.severity || 'warning'))}</b><span>${esc(r.text)}</span></span>`).join(''); }

/* ---------------- filters UI ---------------- */
function renderFilterUI() { const R = state.roles, dims = R.filter_dimensions || [];
  $('#filterGroups').innerHTML = dims.map(d => { const counts = groupBy(state.rows.filter(r => passes(r, d)), d), all = [...groupBy(state.rows, d).keys()];
    const sel = state.filters.dims[d] || []; const vals = all.sort((a, b) => (counts.get(b) || []).length - (counts.get(a) || []).length).slice(0, 14);
    return `<div class="fgroup"><div class="fgroup-title">${esc(d)}</div><div class="chips">${vals.map(v => `<button type="button" class="chip ${sel.includes(v) ? 'active' : ''}" data-dim="${esc(d)}" data-val="${esc(v)}" aria-pressed="${sel.includes(v)}"><span>${esc(v)}</span><span class="badge num">${fmt((counts.get(v) || []).length)}</span></button>`).join('')}</div></div>`; }).join('');
  const hasDate = !!R.date; $('#dateFromWrap').hidden = $('#dateToWrap').hidden = !hasDate; $('#dateFrom').value = state.filters.dateFrom || ''; $('#dateTo').value = state.filters.dateTo || '';
  const act = []; for (const d in state.filters.dims) for (const v of state.filters.dims[d]) act.push(`<button type="button" class="pill" data-dim="${esc(d)}" data-val="${esc(v)}">${esc(d)}: ${esc(v)} ✕</button>`);
  if (state.filters.dateFrom || state.filters.dateTo) act.push(`<button type="button" class="pill" data-date="1"><bdi class="num">${esc(state.filters.dateFrom || '…')} → ${esc(state.filters.dateTo || '…')}</bdi> ✕</button>`);
  $('#activeFilters').innerHTML = act.join('') || `<span class="hint">${esc(t('activeNone'))}</span>`; $('#filterCount').textContent = act.length ? act.length + ' ' + t('active') : ''; }

/* ---------------- table ---------------- */
function visibleCols() { const hidden = state.memory.prefs.hiddenColumns || []; return state.headers.filter(h => !hidden.includes(h)); }
function renderTable() { const cols = visibleCols(), metrics = new Set(state.roles.metrics || []); let rows = state.filtered.slice();
  if (state.sort.col) { const c = state.sort.col, d = state.sort.dir, isN = metrics.has(c); rows.sort((a, b) => { const x = a[c], y = b[c]; if (x == null) return 1; if (y == null) return -1; return (isN ? x - y : String(x).localeCompare(String(y), locale())) * d; }); }
  const ps = pageSize(), pages = Math.max(1, Math.ceil(rows.length / ps)); state.page = Math.min(state.page, pages); const slice = rows.slice((state.page - 1) * ps, state.page * ps);
  $('#thead').innerHTML = '<tr>' + cols.map(c => `<th data-col="${esc(c)}" scope="col">${esc(c)}${state.sort.col === c ? (state.sort.dir > 0 ? ' ▲' : ' ▼') : ''}</th>`).join('') + '</tr>';
  $('#tbody').innerHTML = slice.length ? slice.map(r => `<tr class="${state.flagged.has(r) ? 'flag' : ''}">` + cols.map(c => metrics.has(c) ? `<td class="n"><bdi class="num">${esc(fmt(r[c], fieldFormat(c), true))}</bdi></td>` : `<td>${esc(r[c] ?? '')}</td>`).join('') + '</tr>').join('')
    : `<tr><td colspan="${cols.length || 1}">${esc(t('noData'))}</td></tr>`;
  $('#tableCount').textContent = `${fmt(rows.length, null, true)} ${t('of')} ${fmt(state.rows.length, null, true)} ${t('rows')}`; $('#pageInfo').textContent = `${t('page')} ${state.page} / ${pages}`;
  $('#prevBtn').disabled = state.page <= 1; $('#nextBtn').disabled = state.page >= pages; }
function exportCSV() { const cols = visibleCols(); const q = v => { const s = v == null ? '' : String(v); return /[",\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s; };
  const csv = '\uFEFF' + [cols.map(q).join(','), ...state.filtered.map(r => cols.map(c => q(r[c])).join(','))].join('\n'); download(new Blob([csv], {type: 'text/csv;charset=utf-8'}), 'filtered_data.csv'); }
function download(blob, name) { const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 500); }

/* ---------------- refresh & memory views ---------------- */
function renderSourceInfo() { const s = state.source || {}; const R = state.roles;
  $('#sourceInfo').innerHTML = [[t('file'), s.name], [t('sheet'), s.sheet], [t('rowsLoaded'), fmt(state.rows.length, null, true)], [t('columns'), state.headers.length], [t('loadedAt'), s.uploadedAt ? new Date(s.uploadedAt).toLocaleString(locale()) : t('embedded')]]
    .map(([k, v]) => `<dt>${esc(k)}</dt><dd><bdi>${esc(v ?? '—')}</bdi></dd>`).join('');
  $('#roleInfo').innerHTML = [['Department / القسم', R.department], ['Date / التاريخ', R.date], ['Status / الحالة', R.status], ['Entity / الكيان', R.entity], ['Primary metric / المؤشر الرئيسي', R.primary_metric], ['Metrics / المقاييس', (R.metrics || []).join(' · ')], ['Filters / الفلاتر', (R.filter_dimensions || []).join(' · ')]]
    .map(([k, v]) => `<dt>${esc(k)}</dt><dd>${esc(v || '—')}</dd>`).join('');
  $('#rememberUpload').checked = !!state.memory.prefs.rememberUpload;
  const ub = $('#uploadBanner'); ub.hidden = !s.uploadedAt; if (s.uploadedAt) $('#uploadBannerText').textContent = t('fromUpload', {f: s.name, d: new Date(s.uploadedAt).toLocaleString(locale())}); }
function renderMemoryUI() { const p = state.memory.prefs; $('#prefRotate').checked = !!p.autoRotate; $('#prefCompact').checked = !!p.compact; $('#prefPage').value = String(p.pageSize); $('#prefCurrency').value = p.currency || ''; $('#notes').value = state.memory.notes || '';
  $('#hiddenCols').innerHTML = state.headers.map(h => `<button type="button" class="chip ${(p.hiddenColumns || []).includes(h) ? 'active' : ''}" data-hide="${esc(h)}">${esc(h)}</button>`).join('');
  const numeric = state.roles.metrics || []; $('#ruleField').innerHTML = numeric.map(h => `<option>${esc(h)}</option>`).join('');
  $('#ruleAgg').innerHTML = [['row', 'aggRow'], ['sum', 'aggSum'], ['avg', 'aggAvg'], ['count', 'aggCount'], ['min', 'aggMin'], ['max', 'aggMax']].map(([v, k]) => `<option value="${v}">${esc(t(k))}</option>`).join('');
  $('#ruleSev').innerHTML = ['critical', 'warning', 'info'].map(v => `<option value="${v}">${esc(t(v))}</option>`).join('');
  $('#aliasTo').innerHTML = state.headers.map(h => `<option>${esc(h)}</option>`).join('');
  $('#ruleList').innerHTML = state.memory.rules.map(r => `<div class="rule"><span><b>${esc(r.label || r.field)}</b> <span class="hint">· ${esc(r.field)} · ${esc(t({row: 'aggRow', sum: 'aggSum', avg: 'aggAvg', count: 'aggCount', min: 'aggMin', max: 'aggMax'}[r.agg]))} <bdi class="num">${esc(r.op)} ${esc(r.value)}</bdi> · ${esc(t(r.severity))}</span></span>
    <span class="actions"><button type="button" class="btn ghost" data-toggle-rule="${esc(r.id)}">${esc(r.enabled ? t('on') : t('off'))}</button><button type="button" class="btn danger" data-del-rule="${esc(r.id)}">${esc(t('del'))}</button></span></div>`).join('');
  $('#aliasList').innerHTML = Object.entries(state.memory.aliases || {}).map(([a, b]) => `<button type="button" class="pill" data-del-alias="${esc(a)}">${esc(a)} → ${esc(b)} ✕</button>`).join('');
  const pf = state.memory.pinnedFilters || {}, parts = Object.entries(pf.dims || {}).map(([d, v]) => d + ': ' + v.join(', ')); if (pf.dateFrom || pf.dateTo) parts.push((pf.dateFrom || '…') + ' → ' + (pf.dateTo || '…'));
  $('#pinnedInfo').textContent = parts.length ? parts.join(' · ') : t('pinnedNone'); renderMemoryInfo(); }
function renderMemoryInfo() { const d = state.memory.updatedAt; $('#memoryInfo').textContent = t('memInfo', {d: d ? new Date(d).toLocaleString(locale()) : t('never')}); }

/* ---------------- upload (SheetJS) ---------------- */
function handleFile(file) { if (!file) return; const status = $('#refreshStatus'); status.textContent = '…';
  if (!window.XLSX) { status.textContent = t('uploadErr', {e: 'SheetJS not loaded'}); return; }
  const reader = new FileReader(); reader.onerror = () => { status.textContent = t('uploadErr', {e: reader.error}); };
  reader.onload = e => { try { const wb = XLSX.read(new Uint8Array(e.target.result), {type: 'array', cellDates: true});
      const best = wb.SheetNames.map(n => [n, XLSX.utils.sheet_to_json(wb.Sheets[n], {defval: null, raw: true})]).sort((a, b) => b[1].length - a[1].length)[0];
      if (!best || !best[1].length) throw new Error(t('noRows'));
      let rows = best[1].map(r => { const o = {}; for (const k in r) { let v = r[k]; if (v instanceof Date) v = isoDay(v); if (typeof v === 'string') { v = v.trim(); if (v === '') v = null; } o[String(k).trim()] = v; } return o; });
      const source = {name: file.name, sheet: best[0], uploadedAt: new Date().toISOString()};
      if (state.mode === 'append') rows = state.rows.concat(applyAliases(rows));
      loadRows(rows, source); saveUpload(state.rows, source); status.textContent = t('uploadOk', {n: fmt(state.rows.length, null, true), f: file.name}); toast(status.textContent);
    } catch (err) { console.warn(err); status.textContent = t('uploadErr', {e: err.message || err}); toast(status.textContent); } };
  reader.readAsArrayBuffer(file); }

/* ---------------- render orchestration ---------------- */
function applyI18n() { const rtl = state.lang === 'ar'; document.documentElement.lang = state.lang; document.documentElement.dir = rtl ? 'rtl' : 'ltr';
  document.querySelectorAll('[data-i18n]').forEach(el => { el.textContent = t(el.dataset.i18n); }); $('#langBtn').textContent = t('language');
  const title = (C.title && (C.title[state.lang] || C.title.en)) || document.title; $('#title').textContent = title; document.title = title;
  $('#subtitle').textContent = (C.subtitle && (C.subtitle[state.lang] || C.subtitle.en)) || ''; $('#search').placeholder = t('search') + '…';
  const gen = PAYLOAD.meta ? new Date(PAYLOAD.meta.generated_at).toLocaleDateString(locale()) : ''; $('#foot').textContent = t('generated', {d: gen, f: (PAYLOAD.meta && PAYLOAD.meta.source_file) || '—'}); }
function renderStatic() { renderSourceInfo(); renderMemoryUI(); }
function renderAll() { const safe = (n, f) => { try { f(); } catch (e) { console.error('[render:' + n + ']', e); showError(n + ': ' + e.message); } };
  safe('filters', renderFilterUI); safe('kpis', renderKPIs); safe('alerts', renderAlerts);
  safe('bar3d', render3dBar); safe('donut', renderDonut); safe('trend', renderTrend);
  const R = state.roles, m = R.primary_metric, dd = R.department || (R.filter_dimensions || [])[0];
  safe('dept', () => hbar('cDept', 'cardDept', 'tDept', 'dept', {m: m || t('records'), d: dd}, dd, m, m ? 'sum' : 'count', 12, v => toggleFilter(dd, v)));
  safe('scatter', render3dScatter);
  safe('perf', () => { const ok = !!(R.entity && m); cardShow('cardPerf', ok); if (ok) hbar('cPerf', 'cardPerf', 'tPerf', 'perf', {e: R.entity, m}, R.entity, m, 'sum', 5, v => toggleFilter(R.entity, v), true); });
  safe('insights', renderInsights); safe('table', renderTable);
  requestAnimationFrame(() => Object.values(state.charts).forEach(c => c && !c.isDisposed() && c.resize())); }
function showError(msg) { const b = $('#errorBanner'); b.hidden = false; b.textContent = '⚠ ' + msg; }

/* ---------------- events ---------------- */
function bind() {
  document.querySelectorAll('.tab').forEach(b => b.addEventListener('click', () => { document.querySelectorAll('.tab').forEach(x => x.classList.toggle('active', x === b));
    ['dashboard', 'refresh', 'memory'].forEach(v => { $('#view-' + v).hidden = v !== b.dataset.tab; }); if (b.dataset.tab === 'dashboard') renderAll(); }));
  $('#langBtn').addEventListener('click', () => { state.lang = state.lang === 'ar' ? 'en' : 'ar'; state.memory.prefs.lang = state.lang; saveMemory(true);
    Object.values(state.charts).forEach(c => c && c.dispose()); state.charts = {}; applyI18n(); renderStatic(); renderAll(); toast(t('langSwitched')); });
  $('#resetBtn').addEventListener('click', resetFilters);
  document.addEventListener('click', e => { const chip = e.target.closest('.chip[data-dim], .pill[data-dim]'); if (chip) return toggleFilter(chip.dataset.dim, chip.dataset.val);
    if (e.target.closest('.pill[data-date]')) { state.filters.dateFrom = state.filters.dateTo = null; return applyFilters(); }
    const th = e.target.closest('th[data-col]'); if (th) { const c = th.dataset.col; state.sort = {col: c, dir: state.sort.col === c ? -state.sort.dir : 1}; return renderTable(); }
    const hide = e.target.closest('[data-hide]'); if (hide) { const h = state.memory.prefs.hiddenColumns, c = hide.dataset.hide, i = h.indexOf(c); i >= 0 ? h.splice(i, 1) : h.push(c); saveMemory(); renderMemoryUI(); return renderTable(); }
    const tr = e.target.closest('[data-toggle-rule]'); if (tr) { const r = state.memory.rules.find(x => x.id === tr.dataset.toggleRule); if (r) r.enabled = !r.enabled; saveMemory(); renderMemoryUI(); return applyFilters(); }
    const dr = e.target.closest('[data-del-rule]'); if (dr) { state.memory.rules = state.memory.rules.filter(x => x.id !== dr.dataset.delRule); saveMemory(); renderMemoryUI(); return applyFilters(); }
    const da = e.target.closest('[data-del-alias]'); if (da) { delete state.memory.aliases[da.dataset.delAlias]; saveMemory(); return renderMemoryUI(); } });
  $('#dateFrom').addEventListener('change', e => { state.filters.dateFrom = e.target.value || null; applyFilters(); });
  $('#dateTo').addEventListener('change', e => { state.filters.dateTo = e.target.value || null; applyFilters(); });
  let st; $('#search').addEventListener('input', e => { clearTimeout(st); st = setTimeout(() => { state.filters.search = e.target.value.trim(); state.page = 1; applyFilters(); }, 200); });
  $('#prevBtn').addEventListener('click', () => { state.page--; renderTable(); }); $('#nextBtn').addEventListener('click', () => { state.page++; renderTable(); });
  $('#csvBtn').addEventListener('click', exportCSV);
  const drop = $('#drop'); ['dragenter', 'dragover'].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.add('over'); }));
  ['dragleave', 'drop'].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.remove('over'); }));
  drop.addEventListener('drop', e => handleFile(e.dataTransfer.files[0])); $('#fileInput').addEventListener('change', e => { handleFile(e.target.files[0]); e.target.value = ''; });
  document.querySelectorAll('#modeSeg button').forEach(b => b.addEventListener('click', () => { state.mode = b.dataset.mode; document.querySelectorAll('#modeSeg button').forEach(x => x.classList.toggle('active', x === b)); }));
  $('#rememberUpload').addEventListener('change', e => { state.memory.prefs.rememberUpload = e.target.checked; saveMemory(); saveUpload(state.rows, state.source); });
  $('#revertBtn').addEventListener('click', () => { try { localStorage.removeItem(STORE + ':data'); } catch (e) {} state.roles = PAYLOAD.roles || {}; loadRows(JSON.parse(JSON.stringify(PAYLOAD.data || [])), embeddedSource(), true); });
  $('#prefRotate').addEventListener('change', e => { state.memory.prefs.autoRotate = e.target.checked; saveMemory(); });
  $('#prefCompact').addEventListener('change', e => { state.memory.prefs.compact = e.target.checked; saveMemory(); });
  $('#prefPage').addEventListener('change', e => { state.memory.prefs.pageSize = +e.target.value; saveMemory(); });
  $('#prefCurrency').addEventListener('change', e => { state.memory.prefs.currency = e.target.value.trim(); saveMemory(); });
  $('#notes').addEventListener('change', e => { state.memory.notes = e.target.value; saveMemory(); });
  $('#addRule').addEventListener('click', () => { const field = $('#ruleField').value, value = num($('#ruleValue').value); if (!field || isNaN(value)) return toast(t('invalidRule'));
    state.memory.rules.push({id: 'r' + Date.now().toString(36), label: $('#ruleLabel').value.trim() || field, field, agg: $('#ruleAgg').value, op: $('#ruleOp').value, value, severity: $('#ruleSev').value, enabled: true});
    $('#ruleLabel').value = ''; $('#ruleValue').value = ''; saveMemory(true); toast(t('ruleAdded')); renderMemoryUI(); applyFilters(); });
  $('#pinBtn').addEventListener('click', () => { const f = state.filters; state.memory.pinnedFilters = {dims: JSON.parse(JSON.stringify(f.dims)), dateFrom: f.dateFrom, dateTo: f.dateTo}; saveMemory(true); toast(t('pinnedOk')); renderMemoryUI(); });
  $('#addAlias').addEventListener('click', () => { const a = $('#aliasFrom').value.trim(), b = $('#aliasTo').value; if (!a || !b) return; state.memory.aliases[a] = b; $('#aliasFrom').value = ''; saveMemory(true); toast(t('aliasAdded')); renderMemoryUI(); });
  $('#exportRules').addEventListener('click', () => download(new Blob([JSON.stringify(state.memory, null, 2)], {type: 'application/json'}), 'user_rules.json'));
  $('#importRules').addEventListener('change', e => { const f = e.target.files[0]; if (!f) return; f.text().then(txt => { const m = JSON.parse(txt); const d = DEFAULT_MEMORY();
    state.memory = Object.assign(d, m, {prefs: Object.assign(d.prefs, m.prefs || {}), pinnedFilters: Object.assign(d.pinnedFilters, m.pinnedFilters || {})}); saveMemory(true); toast(t('importOk'));
    if (state.memory.prefs.lang && state.memory.prefs.lang !== state.lang) { state.lang = state.memory.prefs.lang; Object.values(state.charts).forEach(c => c.dispose()); state.charts = {}; applyI18n(); }
    renderStatic(); resetFilters(); }).catch(err => toast(t('uploadErr', {e: err.message}))); e.target.value = ''; });
  $('#clearMemory').addEventListener('click', () => { try { localStorage.removeItem(STORE); localStorage.removeItem(STORE + ':data'); } catch (e) {} state.memory = DEFAULT_MEMORY(); toast(t('cleared')); renderStatic(); resetFilters(); });
  let rt; window.addEventListener('resize', () => { clearTimeout(rt); rt = setTimeout(() => Object.values(state.charts).forEach(c => c && !c.isDisposed() && c.resize()), 120); });
}
function embeddedSource() { return {name: (PAYLOAD.meta && PAYLOAD.meta.source_file) || 'embedded', sheet: PAYLOAD.meta && PAYLOAD.meta.sheet, uploadedAt: null}; }

/* ---------------- boot ---------------- */
window.addEventListener('error', e => showError(e.message || 'Script error'));
function boot() {
  loadMemory(); state.lang = state.memory.prefs.lang || document.documentElement.lang || (PAYLOAD.language && PAYLOAD.language.lang) || 'en';
  if (!['ar', 'en'].includes(state.lang)) state.lang = 'en';
  if (!window.echarts) showError('Chart library failed to load (check internet connection / CDN access).');
  applyI18n(); bind(); state.roles = Object.assign({}, PAYLOAD.roles || {});
  const remembered = state.memory.prefs.rememberUpload ? loadUpload() : null;
  if (remembered && remembered.rows && remembered.rows.length) loadRows(remembered.rows, remembered.source);
  else loadRows(JSON.parse(JSON.stringify(PAYLOAD.data || [])), embeddedSource(), true);
  window.__REPORT__ = { state, toggleFilter, resetFilters, loadRows, saveMemory, applyFilters, config: C,
    snapshot: () => ({ rows: state.rows.length, filtered: state.filtered.length, kpis: [...document.querySelectorAll('.kpi-value')].map(e => e.textContent),
      table: $('#tableCount').textContent, charts: Object.fromEntries(Object.entries(state.charts).map(([k, c]) => [k, JSON.stringify((c.getOption().series || []).map(s => s.data)).length + ':' + JSON.stringify((c.getOption().series || []).map(s => s.data)).slice(0, 200)])) }) };
  window.__REPORT_READY__ = true;
}
if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', boot); else boot();
})();
</script>
</body>
</html>
```
<!-- END:report-template -->

### 3.5 Customization recipes
- **HR attrition KPI:** `{id:'attr', label:{en:'Attrition %',ar:'نسبة الدوران'}, compute:(rows,H)=>H.share(rows,'Status',/(resign|terminat|left|استقال|إنهاء)/i), format:'percent', better:'lower'}`
- **Finance variance:** `{id:'var', label:{en:'Budget variance',ar:'الانحراف عن الميزانية'}, compute:(rows,H)=>H.sum(H.nums(rows,'Actual'))-H.sum(H.nums(rows,'Budget')), format:'currency', better:'lower'}`
- **Logistics OTD:** `{id:'otd', agg:'share', field:'Delivery Status', match:'on.?time|في الوقت', format:'percent', label:{en:'On-time delivery',ar:'التسليم في الوقت'}}`
- **Sales win rate:** `{id:'win', agg:'share', field:'Stage', match:'won|مكتسب|فوز', format:'percent', label:{en:'Win rate',ar:'نسبة الفوز'}}`
- Add a custom chart: create a card with a unique chart `id`, write `renderX()` using `chart(id)` + `base()`, read `state.filtered`, call `toggleFilter(dim, value)` on click, and register it inside `renderAll()` via `safe('x', renderX)` so it joins cross-filtering.

**Gate 3:** ✅ single `report.html` · ✅ department-specific title/KPIs/narrative (EN + AR) · ✅ 3D bar + 3D scatter (or documented reason one is hidden) · ✅ every visual wired into `renderAll()` · ✅ Refresh + Memory tabs present.

---

## Phase 4 — Automated Verification & Quality Audit

### 4.1 Headless audit (preferred)
```bash
pip install playwright && python -m playwright install chromium   # once (skip install if Chrome exists)
python <SKILL>/scripts/parse_excel.py --verify report.html --upload "<data.xlsx>" --shots ./qa_shots
```
The verifier (Playwright) loads the report and asserts:
1. **Zero console errors / page errors**, all CDN libraries loaded, embedded JSON parsed (`rows > 0`), KPI cards rendered, each visible chart has a canvas.
2. **Layout safety** in LTR and RTL at 1440px and 390px: no horizontal page overflow, no text element escaping its card, no overlapping Bento cards.
3. **Cross-filtering:** clicking a filter chip changes KPI values, the table count **and** chart data together; Reset restores the original snapshot.
4. **Refresh:** uploading the test file through `#fileInput` re-parses rows, recalculates KPIs and re-renders charts with no errors.
5. **Memory:** a rule + preference written to localStorage survives a reload and is auto-applied (alert visible, table rows flagged).
It writes screenshots (`ltr-desktop.png`, `rtl-desktop.png`, `rtl-mobile.png`, …) and prints a JSON verdict; exit code 0 = pass.

### 4.2 If headless is unavailable
Use the agent's browser preview (Antigravity browser, Claude/Codex/Copilot preview tools) and manually run the same 5 checks; read the console. Open the screenshots and inspect them visually — checks are not done until you have looked.

### 4.3 Fix loop
Any failure ⇒ fix ⇒ re-run the full verifier. Never deliver with a failing check; if a check cannot run (no browser available), state that explicitly in the delivery message.

**Gate 4:** ✅ verifier passed (or manual checklist done and stated) · ✅ screenshots reviewed · ✅ delivery message lists: file path, department profile used, KPIs, how to Refresh, how Memory works.
