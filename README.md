# Operations HTML Report Skill

> **Author & Owner:** [@a36zz](https://github.com/a36zz) · **Repository:** `https://github.com/a36zz/operations-html-report-skill`  
> **License:** Proprietary — All Rights Reserved (see [LICENSE](./LICENSE)).

A cross-platform **Agent Skill** built on the **Open Agent Skills Standard** that transforms raw Excel (`.xlsx`, `.xlsm`, `.xls`) and `.csv` datasets into an executive, Apple-inspired, single-file interactive HTML Operations Dashboard (`report.html`).

---

## Key Capabilities

- **Department-Aware Intelligence:** Automatically detects the organizational Department column (Operations, People & Culture / HR, Finance, Sales, Logistics, IT, or Customer Service) and tailors KPIs, analytical insights, and executive narratives to the corresponding domain.
- **Executive Apple-Style Bento Grid:** Features a clean `#F8FAFC` off-white canvas, pure white `#FFFFFF` cards (`20px–24px` border radius), `1px solid #E2E8F0` hairline dividers, a glassmorphic sticky header, and crisp bilingual typography (`Tahoma` stack).
- **Interactive 3D & 2D Visualizations:** Powered by Apache ECharts and ECharts-GL (`bar3D` and `scatter3D` with mouse rotation, zoom, rich hover tooltips, and automatic 2D WebGL fallback), alongside status donuts, trend combo charts, department breakdowns, top/bottom performer rankings, and inline SVG KPI sparklines with staggered `cubic-bezier(0.16, 1, 0.3, 1)` motion.
- **100% Synchronized Cross-Filtering:** Clicking any filter chip, chart bar, donut slice, 3D column, date period, or search query dynamically updates every KPI card, visualization, live insight, rule alert, and table row simultaneously.
- **Full Bilingual & Directional Support (LTR / RTL):** Automatically detects English (`LTR`) or Arabic (`RTL`) content with an instant header toggle and strict layout overflow protection.
- **Client-Side Live Data Refresh:** Includes a built-in **Refresh Data** view powered by SheetJS (`xlsx.full.min.js`), allowing users to drag and drop new Excel or CSV files directly in the browser to recalculate metrics and re-render charts immediately without re-running the AI agent.
- **Persistent User Memory & Business Rules Engine:** Stores custom threshold alert rules, pinned default filters, column aliases, formatting notes, and display preferences in browser `localStorage`, complete with `user_rules.json` export and import capabilities.

---

## Repository Structure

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

## Cross-Platform Installation

Install this skill by cloning or copying it into the skill directory of your preferred AI coding assistant. Ensure the target directory is named `operations-html-report` to match `name: operations-html-report` in `SKILL.md`.

| AI Coding Assistant | Global Installation Path | Project-Level Path |
| :--- | :--- | :--- |
| **Google Antigravity** | `~/.gemini/antigravity/skills/operations-html-report/` | `.agent/skills/operations-html-report/` |
| **Claude Code** | `~/.claude/skills/operations-html-report/` | `.claude/skills/operations-html-report/` |
| **OpenAI Codex** | `~/.codex/skills/operations-html-report/` | `.agents/skills/operations-html-report/` |
| **GitHub Copilot** | `~/.copilot/skills/operations-html-report/` | `.github/skills/operations-html-report/` |

### Quick CLI Install (`npx skills`)

```bash
npx skills add a36zz/operations-html-report-skill
```

### Manual Installation via `git clone`

```bash
# Google Antigravity
git clone [https://github.com/a36zz/operations-html-report-skill.git](https://github.com/a36zz/operations-html-report-skill.git) ~/.gemini/antigravity/skills/operations-html-report

# Claude Code
git clone [https://github.com/a36zz/operations-html-report-skill.git](https://github.com/a36zz/operations-html-report-skill.git) ~/.claude/skills/operations-html-report

# OpenAI Codex
git clone [https://github.com/a36zz/operations-html-report-skill.git](https://github.com/a36zz/operations-html-report-skill.git) ~/.codex/skills/operations-html-report

# GitHub Copilot
git clone [https://github.com/a36zz/operations-html-report-skill.git](https://github.com/a36zz/operations-html-report-skill.git) ~/.copilot/skills/operations-html-report
```

### Python Environment Setup

Required for Phase 1 automated Excel profiling and Phase 4 headless browser verification:

```bash
pip install pandas openpyxl

# Optional: Headless browser verification suite (Phase 4)
pip install playwright && python -m playwright install chromium
```

---

## Usage

Once installed, attach or reference your spreadsheet and prompt your agent:

- **Standard Executive Report:**
  > *"Build an executive operations HTML dashboard from `data.xlsx`."*
- **Bilingual / RTL Dataset:**
  > *"Generate an interactive operations HTML report from `operations_data.xlsx` with RTL layout support."*

### Customizing the Visual System

To align the dashboard layout and palette with a custom corporate style, attach a reference screenshot and instruct your agent:

> *"Update `references/design-system.md` to match the exact visual hierarchy, card proportions, and spacing of this reference image."*

---

## Ownership, Integrity & Copyright

All source files, specifications, and scripts in this repository are authored and owned by **[@a36zz](https://github.com/a36zz)** (`Copyright © 2026 a36zz. All Rights Reserved.`).

Verify file integrity against the cryptographic manifest in `SIGNATURE.sha256`:

```bash
sha256sum -c SIGNATURE.sha256
```
