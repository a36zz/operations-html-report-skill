# Design System — Executive Apple-Style Operations Dashboard

> **Author & Owner:** `@a36zz` · Copyright © 2026 `a36zz`. All Rights Reserved.
> Single source of truth for every visual decision in `report.html`.
> The CSS between the `BEGIN:css-foundation` / `END:css-foundation` markers is the **canonical foundation**.
> `scripts/parse_excel.py --build-report` copies it into the report automatically. Do not rename the markers.

---

## 1. Design Principles

| Principle | Rule |
|---|---|
| **Calm executive clarity** | One message per card. Max 1 headline number + 1 supporting line + 1 visual per KPI card. |
| **Bento hierarchy** | 12-column grid. Big story (3D chart / trend) gets `span-8`; supporting context `span-4`; full-width table `span-12`. |
| **Generous whitespace** | Card padding `clamp(16px, 2vw, 24px)`. Grid gap `clamp(12px, 1.6vw, 20px)`. Never place two cards closer than the gap. |
| **Hairlines, not boxes** | `1px solid #E2E8F0` borders + very soft shadows. No heavy outlines, no gradients on backgrounds of data cards. |
| **Zero clutter** | No 3D effects on 2D charts, no chart borders, no more than 6 colors in one chart, grid lines at `#EEF2F7` only. |
| **Motion with purpose** | Staggered entrance (60 ms step) using `cubic-bezier(0.16, 1, 0.3, 1)`. Respect `prefers-reduced-motion`. |
| **Bilingual safety first** | Every text container can wrap. Numbers are bidi-isolated. Layout uses logical properties (`inline-start/end`). |

---

## 2. Official Executive Color Palette

| Token | Hex | Usage |
|---|---|---|
| `--navy` | `#0F172A` | Primary text, header logo, darkest data series |
| `--slate` | `#1E293B` | Secondary headings, dark surfaces |
| `--slate-600` | `#475569` | Body/supporting text, axis labels |
| `--slate-400` | `#94A3B8` | Captions, placeholders, disabled |
| `--hairline` | `#E2E8F0` | Card borders, dividers, table rules |
| `--bg` | `#F8FAFC` | Page background (Crisp Off-White) |
| `--card` | `#FFFFFF` | Card surfaces (Pure White) |
| `--blue` | `#1D4ED8` | Primary accent, primary metric series, active tab/chip |
| `--emerald` | `#059669` | Positive delta, on-target, success status, selection highlight |
| `--amber` | `#D97706` | Warning, near-threshold, "in progress" |
| `--crimson` | `#DC2626` | Critical, breach, negative delta, "delayed/failed" |

**Chart series order (max 10):** `#1D4ED8, #059669, #D97706, #DC2626, #0F172A, #64748B, #3B82F6, #10B981, #F59E0B, #7C3AED`.

**Semantic status mapping** (apply automatically when a status column exists):
- Positive (completed, done, closed, delivered, won, active, approved, on-time, مكتمل، منجز، مغلق، نشط، معتمد) → Emerald
- Warning (in progress, pending, open, قيد التنفيذ، معلق، مفتوح) → Amber
- Negative (delayed, overdue, lost, cancelled, rejected, failed, متأخر، ملغي، مرفوض) → Crimson
- Neutral/other → Blue → Slate series

Contrast: all text on white must be ≥ 4.5:1 (`--slate-600` on `#FFFFFF` = 7.5:1 ✔). Never put text on `--amber` fills.

---

## 3. Typography

- **Font family (mandatory):** `Tahoma, -apple-system, BlinkMacSystemFont, sans-serif` (Tahoma renders Arabic and Latin with matching x-heights; Apple system fonts are the fallback).
- **Line-height:** `1.5` for body and table; `1.25` for headline numbers only.
- **Scale (fluid):**

| Role | Size | Weight |
|---|---|---|
| Page title | `clamp(1.15rem, 1.8vw, 1.5rem)` | 700 |
| Card title | `0.95rem` | 700 |
| KPI value | `clamp(1.5rem, 2.4vw, 2rem)` | 700, tabular numerals |
| Body | `0.9rem` | 400 |
| Caption / hint | `0.78rem` | 400, `--slate-400` |
| Table | `0.85rem` | 400 (header 700, uppercase disabled for Arabic) |

- Never use `letter-spacing` on Arabic text (it breaks glyph joining). The foundation resets it to `0` under `[dir="rtl"]`.
- Never use `text-transform: uppercase` on Arabic text.

---

## 4. Layout — Bento Grid

```
┌──────────────────────── Glass top bar (sticky): title · tabs · AR/EN · Reset ───────────────────────┐
│ Alerts strip (rule breaches)                                                                        │
│ Filter bar card: chip groups per dimension · date range · global search · active-filter count       │
├──────────────┬──────────────┬──────────────┬──────────────┤
│ KPI (span-3) │ KPI (span-3) │ KPI (span-3) │ KPI (span-3) │   value · delta · sparkline
├──────────────┴──────────────┴──────────────┼──────────────┤
│ 3D bar: Department × Status (span-8)       │ Donut status │
│                                            │ (span-4)     │
├────────────────────────────────────────────┼──────────────┤
│ Trend over time (span-8)                   │ Insights     │
│                                            │ (span-4)     │
├─────────────────────────┬──────────────────┴──────────────┤
│ By department (span-6)  │ 3D scatter (span-6)             │
├─────────────────────────┴─────────────────────────────────┤
│ Top / bottom performers (span-12)                         │
├───────────────────────────────────────────────────────────┤
│ Interactive data table (span-12) · sort · paginate · CSV  │
└───────────────────────────────────────────────────────────┘
```

- **Breakpoints:** ≥1200px = 12 cols as drawn · 768–1199px = KPIs 2 per row, all charts full width except donut/insights (`span-6`) · <768px = everything `span-12`.
- **Card radius:** `24px` for large cards, `20px` for KPI cards, `12px` for inner elements (chips, inputs), pills `999px`.
- **Chart heights:** standard `320px`, tall (3D) `420px`, mobile `280px` / `340px`.
- Cards never have fixed heights for text content — only chart canvases have fixed heights.

---

## 5. Bilingual (RTL / LTR) & Overflow Safety — Strict Rules

1. `<html lang="ar" dir="rtl">` or `<html lang="en" dir="ltr">` — set from detected language, switchable via the AR/EN toggle (persisted in memory).
2. Use **logical properties only**: `margin-inline-start`, `padding-inline`, `inset-inline-end`, `text-align: start`, `border-inline-start`. Never hard-code `left`/`right` for layout.
3. Every text-bearing element inherits: `word-wrap: break-word; overflow-wrap: anywhere; line-height: 1.5; min-width: 0`.
4. Grid/flex children must have `min-width: 0` (prevents long Arabic words or numbers from stretching tracks).
5. Numbers, codes, dates and currencies are wrapped in `<bdi class="num">` (or `.num`) so `SAR 12,400` / `-4.2%` never flip in RTL.
6. KPI values use compact notation (`1.2M`, `12.4K`) when ≥ 10,000 so they always fit; the full value is in the `title` tooltip.
7. Chips/buttons wrap to new lines (`flex-wrap: wrap`) — never horizontal overflow except inside `.table-wrap` (`overflow-x: auto`, the only allowed scroll container).
8. ECharts: `containLabel: true`, truncate long category labels with `width` + `overflow: 'truncate'` and show the full label in the tooltip; tooltip gets `direction: rtl` in Arabic.
9. Long column headers in the table wrap (`white-space: normal`) with `max-width: 240px`.
10. Test both directions at 1440px and 390px wide (Phase 4).

---

## 6. Motion

- Easing token: `--ease: cubic-bezier(0.16, 1, 0.3, 1)`.
- Entrance: `.reveal` cards rise 16px + fade, `0.8s`, delay `calc(var(--i) * 60ms)`.
- Hover: cards lift `translateY(-2px)` + `--shadow-2`, `0.4s var(--ease)`.
- Data updates: ECharts `animationDurationUpdate: 700`, `animationEasingUpdate: 'cubicOut'`; KPI numbers count up over 600 ms.
- 3D charts auto-rotate slowly (`autoRotateSpeed: 6`), pause on hover, user-toggleable in Memory → Preferences.
- `@media (prefers-reduced-motion: reduce)` disables all of the above.

---

## 7. Components

| Component | Spec |
|---|---|
| **Top bar** | Sticky, glass (`backdrop-filter: saturate(180%) blur(20px)`, `rgba(248,250,252,.78)`), hairline bottom border, 64px min height, wraps on mobile. |
| **Tabs** | Segmented control: pill container `#EEF2F7`, active pill white + `--shadow-1`. Tabs: Dashboard · Refresh / تحديث البيانات · Memory & Rules / الذاكرة والشروط. |
| **KPI card** | Label (caption) → value (KPI size) → delta pill (▲ emerald / ▼ crimson, inverted for cost-like metrics) → sparkline SVG (36px high, area gradient). Breached rule → 3px crimson `border-inline-start`. |
| **Chip** | 32px min height, `--radius-sm`, hairline border; active = `--blue` fill + white text. Shows count in a muted badge. |
| **Insight item** | Colored 8px dot (severity) + sentence. Max ~25 words. |
| **Alert pill** | `--crimson-50` / `--amber-50` background with matching text, rule label + measured value. |
| **Table** | Sticky header, zebra `#FAFBFD`, row hover `--blue-50`, flagged rows `--crimson-50` + crimson inline-start bar. Numbers right-aligned in LTR / left-aligned in RTL (`text-align: end`). |
| **Drawer/Panels (Refresh, Memory)** | Same Bento cards. Drop zone: 2px dashed `--hairline`, `--radius-lg`, turns `--blue` on drag-over. |
| **Toast** | Bottom-center, navy pill, white text, auto-hide 3.5s. |
| **Buttons** | Primary: navy fill; Ghost: white + hairline; Danger: crimson text. 36px min height, radius 999px. |

---

## 8. Chart Theming (ECharts 5 + ECharts-GL 2)

- Global: `textStyle.fontFamily = 'Tahoma, -apple-system, BlinkMacSystemFont, sans-serif'`, axis labels `#475569`, axis lines `#E2E8F0`, split lines `#EEF2F7`, no chart border/background.
- **3D bar** (`bar3D`): category X (department) × category Y (status / category / period) × value Z. `shading: 'lambert'`, `bevelSize: 0.3`, main light intensity 1.2 with shadows, ambient 0.35, `environment: 'none'`. Selected cells opaque; others `opacity: 0.25` when a selection exists.
- **3D scatter** (`scatter3D`): metric × metric × metric/time, one series per department (max 8 + "Other"), `symbolSize: 6`, opacity 0.85.
- **Trend:** soft blue bars (record count, secondary axis, `rgba(29,78,216,.14)`) + smooth 3px blue line with gradient area (primary metric). Selected date range shown as `markArea`.
- **Donut:** radius `['58%','80%']`, `borderRadius: 8`, `borderColor: '#fff'`, `borderWidth: 3`, semantic status colors.
- **Horizontal bars:** `borderRadius: [0, 8, 8, 0]` (mirrored in RTL), bar max width 18px, value labels at end.
- Sparklines: inline SVG (no library) — `stroke: --blue` width 2, area gradient 18% → 0%.

---

## 9. CSS Foundation (canonical — copied into every report)

<!-- BEGIN:css-foundation -->
```css
:root{
  --navy:#0F172A; --slate:#1E293B; --slate-600:#475569; --slate-400:#94A3B8; --hairline:#E2E8F0;
  --bg:#F8FAFC; --card:#FFFFFF; --muted:#EEF2F7;
  --blue:#1D4ED8; --blue-50:#EFF6FF; --emerald:#059669; --emerald-50:#ECFDF5;
  --amber:#D97706; --amber-50:#FFFBEB; --crimson:#DC2626; --crimson-50:#FEF2F2;
  --radius-lg:24px; --radius:20px; --radius-sm:12px; --radius-pill:999px;
  --shadow-1:0 1px 2px rgba(15,23,42,.04),0 4px 16px rgba(15,23,42,.06);
  --shadow-2:0 2px 4px rgba(15,23,42,.06),0 14px 40px rgba(15,23,42,.10);
  --ease:cubic-bezier(0.16,1,0.3,1);
  --font:Tahoma,-apple-system,BlinkMacSystemFont,sans-serif;
  --gap:clamp(12px,1.6vw,20px); --pad:clamp(16px,2vw,24px);
  --fs-cap:.78rem; --fs-body:.9rem; --fs-title:.95rem; --fs-kpi:clamp(1.5rem,2.4vw,2rem);
}
*,*::before,*::after{box-sizing:border-box}
[hidden]{display:none!important}
html{-webkit-text-size-adjust:100%}
body{margin:0;font-family:var(--font);font-size:var(--fs-body);line-height:1.5;color:var(--navy);
  background:var(--bg);-webkit-font-smoothing:antialiased;text-rendering:optimizeLegibility}
h1,h2,h3,h4,p,span,small,strong,b,label,button,a,li,div{word-wrap:break-word;overflow-wrap:anywhere}
td,th{word-wrap:break-word;overflow-wrap:break-word}
h1,h2,h3,h4,p{margin:0}
[dir="rtl"] *{letter-spacing:0!important;text-transform:none!important}
button,input,select,textarea{font:inherit;color:inherit}
.num{font-variant-numeric:tabular-nums;unicode-bidi:isolate}
.wrap{max-width:1440px;margin-inline:auto;padding:var(--gap)}

/* Bento grid */
.bento{display:grid;grid-template-columns:repeat(12,minmax(0,1fr));gap:var(--gap);align-items:stretch}
.bento>*{min-width:0}
.span-3{grid-column:span 3}.span-4{grid-column:span 4}.span-6{grid-column:span 6}
.span-8{grid-column:span 8}.span-12{grid-column:span 12}
@media (max-width:1199px){.span-3{grid-column:span 6}.span-4{grid-column:span 6}.span-8{grid-column:span 12}}
@media (max-width:767px){.span-3,.span-4,.span-6,.span-8{grid-column:span 12}}

/* Cards */
.card{background:var(--card);border:1px solid var(--hairline);border-radius:var(--radius-lg);
  box-shadow:var(--shadow-1);padding:var(--pad);min-width:0;overflow:hidden;position:relative;
  transition:transform .4s var(--ease),box-shadow .4s var(--ease)}
.card:hover{transform:translateY(-2px);box-shadow:var(--shadow-2)}
.card *{min-width:0}
.card-head{display:flex;flex-wrap:wrap;align-items:flex-start;justify-content:space-between;gap:8px 12px;margin-block-end:12px}
.card-title{font-size:var(--fs-title);font-weight:700;color:var(--navy);line-height:1.4}
.hint{font-size:var(--fs-cap);color:var(--slate-400);line-height:1.5}
.glass{background:rgba(248,250,252,.78);-webkit-backdrop-filter:saturate(180%) blur(20px);backdrop-filter:saturate(180%) blur(20px)}

/* Motion */
@keyframes rise{from{opacity:0;transform:translateY(16px) scale(.985)}to{opacity:1;transform:none}}
.reveal{opacity:0;animation:rise .8s var(--ease) forwards;animation-delay:calc(var(--i,0) * 60ms)}
@media (prefers-reduced-motion:reduce){*{animation:none!important;transition:none!important}.reveal{opacity:1}}

/* Controls */
.btn{display:inline-flex;align-items:center;justify-content:center;gap:6px;min-height:36px;padding:6px 16px;
  border-radius:var(--radius-pill);border:1px solid var(--navy);background:var(--navy);color:#fff;cursor:pointer;
  font-size:.85rem;font-weight:700;line-height:1.3;transition:all .3s var(--ease);text-align:center}
.btn:hover{transform:translateY(-1px)}
.btn.ghost{background:#fff;color:var(--navy);border-color:var(--hairline)}
.btn.danger{background:#fff;color:var(--crimson);border-color:#FECACA}
.btn:focus-visible,.chip:focus-visible,.tab:focus-visible{outline:2px solid var(--blue);outline-offset:2px}
.chip{display:inline-flex;align-items:center;gap:6px;min-height:32px;padding:4px 12px;border-radius:var(--radius-sm);
  border:1px solid var(--hairline);background:#fff;color:var(--slate);cursor:pointer;font-size:.82rem;line-height:1.4;
  transition:all .3s var(--ease);max-width:100%;text-align:start}
.chip:hover{border-color:var(--blue)}
.chip.active{background:var(--blue);border-color:var(--blue);color:#fff}
.chip .badge{font-size:.72rem;opacity:.7}
.input,select.input,textarea.input{min-height:36px;padding:6px 12px;border:1px solid var(--hairline);border-radius:var(--radius-sm);
  background:#fff;width:100%;max-width:100%;line-height:1.5}
.input:focus{outline:2px solid var(--blue-50);border-color:var(--blue)}
```
<!-- END:css-foundation -->

---

## 10. Reference-Image Override (customize your house style)

When the user supplies a reference screenshot and says *"Update `references/design-system.md` to match this image"*, edit **only**:
1. The palette table + `:root` tokens (keep the token names).
2. Section 4 layout map (card spans, order, heights).
3. Radius / padding / gap tokens.
4. Add a bullet list here describing the reference (density, header style, chart types, card proportions).

Current reference: _none provided — using the default executive Apple-style system above._
