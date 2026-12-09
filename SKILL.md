---
name: operations-html-report
description: >-
  Convert Excel (.xlsx/.xlsm/.xls) or CSV data into an executive Apple-style
  single-file HTML Operations Dashboard (Bento Grid, 3D ECharts-GL charts,
  synchronized cross-filtering, tailored department KPIs for Operations/HR/
  Finance/Sales/Logistics, bilingual AR RTL / EN LTR layout, client-side
  SheetJS Excel Refresh, and localStorage Memory & Rules). Invoke for any
  request to build an executive or operations HTML dashboard from Excel/CSV.
  مهارة تحويل ملفات إكسل إلى داشبورد وتقرير عمليات تنفيذي تفاعلي من ملف HTML
  واحد بتصميم أبل (Bento Grid)، رسوم ثلاثية الأبعاد، فلترة تفاعلية شاملة،
  مؤشرات مخصصة للأقسام، دعم العربية RTL والإنجليزية LTR، وتحديث البيانات
  وحفظ الشروط في الذاكرة.
license: Proprietary - All Rights Reserved (Copyright 2026 a36zz)
metadata:
  author: a36zz
  repository: https://github.com/a36zz/operations-html-report-skill
  version: "1.0.0"
---

# Operations HTML Report — Executive Dashboard Builder

> **Author & Owner:** `@a36zz` (`https://github.com/a36zz/operations-html-report-skill`) · Copyright © 2026 `a36zz`. All Rights Reserved. See [LICENSE](./LICENSE).

Transform any `.xlsx`, `.xlsm`, `.xls`, or `.csv` dataset into a **self-contained, single-file `report.html`** following a **strict 4-phase sequential workflow**.

> **Cross-platform standard:** Uses relative paths from this skill's directory (`operations-html-report/`). Compatible with **Google Antigravity**, **Claude Code**, **OpenAI Codex**, and **GitHub Copilot**.

## Reference Files & Scripts

| File | Purpose | When to read / run |
|---|---|---|
| `scripts/parse_excel.py` | Profiles Excel/CSV, detects department & language, builds `report.html`, runs Playwright Phase 4 audit | Phase 1, Phase 3, Phase 4 |
| `references/design-system.md` | Palette, Tahoma typography, Bento Grid, strict RTL/overflow safety, motion, chart theming, canonical CSS foundation | Phase 2 & before any styling edit |
| `references/workflow-phases.md` | Full 4-phase playbook with gates, `user_rules.json` schema, customization recipes, and canonical HTML/JS report template | Phase 1–4 execution |
| `LICENSE` | Proprietary copyright & usage terms (`@a36zz`) | Attribution & licensing |

---

## Mandatory 4-Phase Execution Workflow

**Never skip a phase or jump straight to HTML generation.** Complete each gate before starting the next phase.

### Phase 1: Excel Ingestion & Department Intelligence
Read `references/workflow-phases.md` (§ Phase 1) and run the profiler:
```bash
python scripts/parse_excel.py "<input.xlsx>" -o profile.json --summary
# Optional: --sheet "Sheet Name"  --max-rows 20000
```
*(If `pandas`/`openpyxl` are missing, install with `pip install pandas openpyxl`; if the script cannot run, profile the file with Python manually reproducing the same fields.)*

1. **Department Rule (Critical):** Inspect `department` in `profile.json` (`column`, `mode`, `profile_key`). Identify the department context — **Operations**, **HR / People & Culture**, **Finance**, **Sales**, **Logistics**, **IT**, or **Customer Service** — and tailor every KPI, label, insight, and executive bullet to that department's domain vocabulary (never invent KPIs whose columns do not exist).
2. **Deep Data Profiling:** Review totals, averages, medians, dispersion (outliers via IQR), time trends (direction, % change, peak/low periods), distributions across dimensions, data quality (missing/duplicates), and top/bottom performers.
3. **Executive Brief:** Draft 5–8 concrete, number-backed bilingual (EN + AR) insights ready for `REPORT_CONFIG.narrative`.

**Gate 1:** `profile.json` inspected · department mode & profile selected · language/direction determined · KPIs mapped to real columns · bilingual executive brief written.

---

### Phase 2: UI/UX Architecture & Apple-Style Layout Planning
Read `references/design-system.md` completely and draft a brief layout plan mapping every Bento card to real columns from `profile.json`.

Enforce these **non-negotiable UI rules**:
- **Apple-inspired Bento Grid:** 12-column CSS grid, `border-radius: 20px–24px`, generous whitespace (`clamp(16px, 2vw, 24px)`), `1px solid #E2E8F0` hairlines, glassmorphic sticky header, zero visual clutter.
- **Official Executive Color Palette:** Deep Navy `#0F172A`, Slate `#1E293B`, Crisp Off-White `#F8FAFC`, Pure White `#FFFFFF` cards, Royal Blue `#1D4ED8`, Emerald `#059669`, Amber `#D97706`, Crimson `#DC2626`.
- **Typography & Bilingual Layout Safety (Strict Rule):**
  - Font family: `Tahoma, -apple-system, BlinkMacSystemFont, sans-serif`.
  - Auto-detect Arabic (`dir="rtl"`) vs English (`dir="ltr"`) from user prompt + Excel content, with a live **AR / EN** toggle.
  - Zero text collision or box overflow: `word-wrap: break-word; overflow-wrap: anywhere` (with `overflow-wrap: break-word; min-width: 105px` inside `.table-wrap`), `line-height: 1.5`, CSS logical properties (`margin-inline`, `padding-inline`, `text-align: start`), `min-width: 0` on all grid/flex items, and `<bdi class="num">` around numeric/currency tokens.

**Gate 2:** Layout plan written · cards mapped to real columns (missing-role cards hidden cleanly) · direction decided · department terminology applied.

---

### Phase 3: Interactive Build, 3D Charts & Live Refresh System
Read `references/workflow-phases.md` (§ Phase 3) and scaffold the self-contained single-file report:
```bash
python scripts/parse_excel.py "<input.xlsx>" --build-report report.html --summary
```
Then customize `REPORT_CONFIG` inside `report.html` with your department-specific `title`, `subtitle`, `kpis` (4 domain-accurate KPIs), `costLike` flags, and bilingual `narrative`. Keep all CDN libraries (`echarts@5.5.1`, `echarts-gl@2.0.9`, `xlsx@0.20.3`) and inline CSS/JS intact.

Verify the finished `report.html` includes all required engines:
1. **3D Visualizations & Animations:** Interactive ECharts-GL `bar3D` and `scatter3D` (rotation, zoom, hover tooltips, automatic 2D fallback if WebGL is unavailable) alongside 2D donut, trend area+bar, department horizontal bars, top/bottom performers, and inline SVG KPI sparklines with staggered entrance animations (`cubic-bezier(0.16, 1, 0.3, 1)`).
2. **100% Synchronized Cross-Filtering:** Clicking any filter chip, department bar, status donut slice, 3D bar, scatter series, performer bar, date range, or search input dynamically updates **every KPI card, every 3D/2D chart, live insights, rule alerts, and the data table** simultaneously. Include a **Reset Filters** button.
3. **Built-in "Refresh / تحديث البيانات" View:** Drag-and-drop or file-picker Excel/CSV uploader powered client-side by SheetJS (`xlsx.full.min.js`) supporting Replace or Append mode, automatic column-role re-detection, alias mapping, instant recalculation, and optional local persistence.
4. **Persistent User Memory ("Memory & Rules / الذاكرة والشروط"):** Backed by `localStorage` (`opsReport:<reportId>:v1`) + import/export `user_rules.json`. Persists user preferences (language, compact numbers, 3D auto-rotate, page size, currency, hidden columns), pinned default filters, column aliases, formatting notes, and row/aggregate threshold alert rules — automatically applied on open and after every Refresh upload.

**Gate 3:** Single-file `report.html` built · customized `REPORT_CONFIG` with department KPIs & bilingual narrative · all 3 tabs (Dashboard, Refresh, Memory & Rules) wired and working.

---

### Phase 4: Automated Verification & Quality Audit
Never deliver an unverified HTML report. Run the automated Playwright audit (`--verify`) or inspect via browser preview:
```bash
python scripts/parse_excel.py --verify report.html --upload "<input.xlsx>" --shots ./qa_shots
```
Confirm **all** of the following pass before delivery:
- Zero console errors, zero page errors, zero failed CDN requests, embedded JSON parsed (`rows > 0`).
- Zero text clipping, overflowing boxes, horizontal page scroll, or overlapping Bento cards in **both LTR and RTL** at desktop (`1440px`) and mobile (`390px`) widths.
- Cross-filtering (chips + chart clicks) updates KPIs, 3D/2D charts, and table simultaneously; **Reset Filters** restores baseline state.
- Uploading a spreadsheet in **Refresh / تحديث البيانات** parses rows, recalculates KPIs, and re-renders charts cleanly.
- Saving a rule/preference in **Memory & Rules / الذاكرة والشروط** persists across page reload and auto-applies alerts & table highlights.
- Inspect the generated screenshots visually before finishing.

**Gate 4:** All checks pass (fix & re-verify on any failure) · summarize delivered `report.html`, detected department profile, KPIs, and how to use Refresh & Memory.
