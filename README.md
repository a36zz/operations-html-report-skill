# operations-html-report-skill

> **Author & Owner:** `@a36zz` · **Repository:** `https://github.com/a36zz/operations-html-report-skill`  
> **License:** Proprietary — All Rights Reserved (see [LICENSE](./LICENSE)).

Cross-platform **Agent Skill** (Open Agent Skills Standard) that transforms raw Excel (`.xlsx`, `.xlsm`, `.xls`) or `.csv` files into an executive, Apple-style interactive single-file HTML Operations Dashboard (`report.html`).

## Key Capabilities

- **Department Intelligence:** Automatically detects the Department column (Operations, HR / People & Culture, Finance, Sales, Logistics, IT, Customer Service) and tailors KPIs, insights, and executive narrative.
- **Apple-Style Bento Grid:** Crisp `#F8FAFC` off-white canvas, pure white `#FFFFFF` cards (`20px–24px` radius), `1px solid #E2E8F0` hairlines, glassmorphic sticky header, Tahoma bilingual typography.
- **3D & 2D Interactive Charts:** ECharts-GL `bar3D` and `scatter3D` (rotate, zoom, tooltips, 2D WebGL fallback) + status donut, trend line/bars, department breakdown, top/bottom performers, and KPI sparklines with staggered `cubic-bezier(0.16, 1, 0.3, 1)` motion.
- **100% Synchronized Cross-Filtering:** Clicking any filter chip, chart bar/slice/3D column, date period, or search updates all KPIs, charts, insights, alerts, and the data table together.
- **Bilingual Arabic (RTL) & English (LTR):** Auto-detects language/direction with a live `AR / EN` toggle and strict overflow/clipping protection.
- **Built-in Live Refresh (`Refresh / تحديث البيانات`):** Drag-and-drop a new Excel/CSV directly in the browser (powered by SheetJS `xlsx.full.min.js`) to recalculate everything instantaneously without re-running the AI prompt.
- **Persistent User Memory (`Memory & Rules / الذاكرة والشروط`):** Saves threshold alert rules, pinned filters, column aliases, formatting notes, and preferences in `localStorage`, plus JSON import/export (`user_rules.json`).

---

## Folder Structure

```text
operations-html-report/
├── SKILL.md
├── README.md
├── LICENSE
├── SIGNATURE.sha256
├── references/
│   ├── design-system.md
│   └── workflow-phases.md
└── scripts/
    └── parse_excel.py
```

---

## Installation (Cross-Platform)

Clone or copy this skill into the skill directory for your AI coding tool (naming the target folder `operations-html-report` so it matches `name: operations-html-report` in `SKILL.md`):

| Tool | Global Install Path | Project-Level Path |
| :--- | :--- | :--- |
| **Google Antigravity** | `~/.gemini/antigravity/skills/operations-html-report/` | `.agent/skills/operations-html-report/` |
| **Claude Code** | `~/.claude/skills/operations-html-report/` | `.claude/skills/operations-html-report/` |
| **OpenAI Codex** | `~/.codex/skills/operations-html-report/` | `.agents/skills/operations-html-report/` |
| **GitHub Copilot** | `~/.copilot/skills/operations-html-report/` | `.github/skills/operations-html-report/` |

### Quick Install via `git clone`

```bash
# Google Antigravity
git clone https://github.com/a36zz/operations-html-report-skill.git ~/.gemini/antigravity/skills/operations-html-report

# Claude Code
git clone https://github.com/a36zz/operations-html-report-skill.git ~/.claude/skills/operations-html-report

# OpenAI Codex
git clone https://github.com/a36zz/operations-html-report-skill.git ~/.codex/skills/operations-html-report

# GitHub Copilot
git clone https://github.com/a36zz/operations-html-report-skill.git ~/.copilot/skills/operations-html-report
```

### Python Dependencies (for Phase 1 profiling & Phase 4 automated verification)

```bash
pip install pandas openpyxl
# Optional for automated headless browser audit (Phase 4):
pip install playwright && python -m playwright install chromium
```

---

## Usage

Once installed, simply attach or point to your Excel/CSV file and ask your agent:

- **English:** *"Build an executive operations HTML dashboard from `data.xlsx`."*
- **Arabic:** *"حوّل ملف الإكسل `data.xlsx` إلى تقرير عمليات تنفيذي تفاعلي بصيغة HTML."*

### Customizing Your House Visual Style

Attach a reference dashboard screenshot and tell your agent:

> *"Update `references/design-system.md` to match the exact visual hierarchy, card proportions, and spacing of this reference image."*

---

## Ownership, Integrity & Copyright

All files in this skill are signed and owned by **`@a36zz`** (`Copyright © 2026 a36zz. All Rights Reserved.`).  
Verify file authenticity against `SIGNATURE.sha256` with:

```bash
sha256sum -c SIGNATURE.sha256
```
