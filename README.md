# Incident Management Hub (IMH) v1.0

**AI-powered incident management platform that automates case review workflows end-to-end. Cuts manual review time by ~90%. Built with Python and Streamlit.**

> Previously distributed as **Case Review Automation (CRA)**. See [Changelog](#changelog) for migration notes.

---

## What It Does

IMH automates the end-to-end case review and escalation workflow for enterprise support teams. It ingests portfolio exports from case management systems, generates structured AI prompts for bulk processing, parses results into formatted Excel reports, and tracks reviewer metrics over time.

Manual case review: ~2.5 minutes per case. IMH-assisted: ~15 seconds at portfolio scale. That's roughly 90% reduction in review time, with consistent escalation criteria applied across every case.

It is not a prototype. It runs in production, was built through iterative real-user feedback, and handles portfolios at scale.

---

## Architecture

4-stage pipeline, locally hosted, no cloud sync required:

```
Portfolio Export (CSV/XLSX)
        ↓
  [Stage 1: Prompt Generation]
  Load and validate data → select review type
  → customize thresholds → generate AI prompts
        ↓
  AI_Input_*.csv  →  [External AI Processing]  →  PromptResponse.csv
        ↓
  [Stage 2: Report Generation & Review]
  Parse AI responses → inline editing → generate Excel reports
        ↓
  [Stage 3: Smart Suggestions]
  Risk/priority scoring → escalation templates → optional ICM enrichment
        ↓
  [Stage 4: Metrics & Distribution]
  Log review metadata → dashboard → webhook alerts → Power BI export
```

All processing runs locally. The only external call is the manual AI prompt upload/download step. Data never leaves the user's machine automatically.

---

## Key Features

### Review Pipeline
- **9 review types** — Standard, Executive Summary, IM Escalation, Customer Communication, Long Running 30-Day, Long Running 100-Day, After Action, Internal Case & Bug Detection, Reactive Support Summary
- **Configurable escalation thresholds** injected directly into AI prompts (Sev B/C days, pending customer grace period, Long-running warning/critical bands)
- **Prompt template management** — save, load, and import/export named templates as JSON
- **Report formatting templates** — column order, color scheme, grouping mode, all persistable

### Human-in-the-Loop Governance
- Fully editable review grid — every AI-derived field can be validated, overridden, or annotated
- Clear separation between AI recommendation and human decision
- Manual overrides preserved in final outputs
- Persistent JSONL audit log of all reviewer actions, filterable by date range, downloadable for compliance

### Collaboration
- **Network share workspace mode** — publish session packages (`session.json`, `README.txt`, optional master Excel) to a shared path for multi-reviewer handoff
- Lock file safety with stale-lock override after 5 minutes
- Timestamped shared comments and assignment tracking
- Review lifecycle status: `Reviewed`, `Pending IM`, `Escalated`, `Resolved`
- Bulk actions on filtered row sets

### Reporting & Distribution
- Customer-separated Excel workbooks + consolidated master `All Cases` file
- Conditional formatting for urgency, sentiment, and case age
- **Executive PDF export** — one-click KPI rollup and top-priority case table for leadership handoff
- Teams and Slack webhook integration with threshold-only notification mode (configurable IM YES / AT RISK limits)
- Optional Outlook COM integration for draft email generation (user-controlled send)
- Power BI-ready CSV export with time-dimension columns and efficiency ratios

### Analytics
- **Insights & Forecasting** — heatmaps, sentiment gauge, LRC 100-day forecast alerts, CSAT recovery tracking, month-over-month comparison
- **Dependencies & Portfolio** — linked case clustering by shared Internal Case/Bug IDs, customer drilldown, parent-child relationship suggestions
- **WINS tab** — baseline vs. current customer movement, top-5 wins summary card
- **Leaderboard** — reviewer rankings, badges, monthly goal tracking

### Operations
- **Weekly scheduler automation** — one-click Windows Task Scheduler setup via `SETUP_WEEKLY_SCHEDULED_REVIEW.bat`
- Security controls: env-configured auth gate, redaction mode
- Keyboard shortcuts: `Ctrl+S`, `Ctrl+E`, `Ctrl+G`, `Ctrl+1..9`
- Dark/light mode with cross-tab contrast consistency
- Pagination and lazy loading for large datasets

---

## Technical Stack

| Component | Purpose |
|---|---|
| Python 3.10+ | Core runtime |
| Streamlit | Web UI framework |
| Pandas | Data processing |
| OpenPyXL | Excel generation and formatting |
| Plotly | Data visualization |
| pywin32 *(optional)* | Outlook COM integration |

No cloud dependencies. No telemetry (`gatherUsageStats = false`). All configuration through the UI.

---

## Installation

**Prerequisites:** Python 3.10+, Windows 10+

```bash
# 1. Extract the release folder to a local path
# 2. Run the installer
_internal/install.bat

# 3. Launch
START_HERE.bat
```

Or from terminal:
```bash
python -m streamlit run _internal/streamlit_app.py
```

See `USER GUIDES/` for full setup docs, including network share workspace configuration, Outlook integration troubleshooting, and weekly scheduler setup.

---

## File Structure

```
IMH_v1.0/
├── START_HERE.bat                    # Launch script
├── _internal/
│   ├── streamlit_app.py              # Main application
│   ├── install.bat                   # Environment setup
│   ├── config.toml                   # Streamlit configuration
│   └── setup_weekly_task.ps1         # Scheduler installer
├── sample_data/                      # Sample portfolios and test files
├── USER GUIDES/
│   ├── FIRST_TIME_USER_GUIDE.docx
│   ├── NETWORK_SHARE_WORKSPACE_MODE_USER_GUIDE.txt
│   ├── WEEKLY_SCHEDULER_SETUP.txt
│   └── GITHUB_COPILOT_SETUP_GUIDE.txt
├── requirements.txt
├── spec.md                           # Full technical specification
└── metrics_log.csv                   # Runtime metrics log (auto-generated)
```

---

## Usage

### Typical workflow

| Phase | Time | What happens |
|---|---|---|
| Stage 1 — load, validate, generate prompts | 2–5 min | Upload portfolio, select review type, customize thresholds, download AI input CSV |
| AI processing *(external)* | 5–30 min | Upload CSV to AI engine, wait for background processing, download response |
| Stage 2 — parse, review, generate files | 10–20 min | Upload AI response, review/edit parsed cases, generate Excel reports |
| Stage 3 — smart suggestions | 3–10 min | Review risk scoring and escalation guidance |
| Stage 4 — metrics and distribution | 2–8 min | Log review, send webhook alerts, export to Power BI |

### Review type selection

```
Start review
  └── Primary audience?
      ├── Leadership → Executive Summary Review
      ├── Escalation team
      │   ├── Need assignment-level detail? → IM Escalation Review
      │   └── No → Standard Case Review
      └── CSM / portfolio owner
          ├── Focus on product defects? → ICM & Bug Detection Review
          └── No → Standard Case Review
```

---

## Metrics & ROI

Time savings calculated against a 2.5-minute-per-case manual review baseline. Formula: `1 - (assisted_time / manual_time)`.

Default value rate: $75/hour (configurable). Monetary tracking is optional — the dashboard also supports non-dollar KPIs, including cases-per-reviewer-hour, escalation prevention rate, and customer sentiment recovery ratio.

Power BI export includes pre-built time dimensions and efficiency ratios. Sample DAX formulas in `spec.md`.

---

## Security & Privacy

- All processing runs locally on the user's machine
- No automatic data transmission — the only external step is a manual AI CSV upload/download
- No telemetry or cloud sync
- Optional Outlook integration opens drafts only; user controls send
- Audit log (`error_log.jsonl`) and workflow audit log available from the Feedback/Audits tab
- Redaction mode and env-configured auth gate available for sensitive environments

---

## Upgrading from CRA

No breaking changes from CRA v2.1 or v2.2. The `metrics_log.csv` format is compatible — no conversion needed.

1. Back up `metrics_log.csv` and any generated reports
2. Replace the application folder with the IMH v1.0 build
3. Re-run `_internal/install.bat`
4. Launch via `START_HERE.bat` and verify Stage 1/Stage 2 run successfully

---

## Changelog

### v1.0 — March 2026 *(current)*
Official rebrand from CRA to Incident Management Hub. Version reset to 1.0 to reflect the platform's scope relative to its origin as a single-purpose review script.

Key additions over CRA v2.2:
- WINS tab with baseline-vs-current customer movement analysis
- Consolidated stage navigation and improved tab organization
- Full spec documentation coverage

### CRA v2.2 — March 2026 *(final CRA release)*
Feature-complete baseline before IMH rename. Major additions included network share collaboration, Stage 3 smart suggestions, leaderboard, weekly scheduler automation, audit logging, security controls, executive PDF export, Teams/Slack webhook integration, and full Insights & Dependencies modules.

### CRA v2.1 — November 2025
Initial Streamlit UI release with Excel formatting and metrics dashboard.

---

## Roadmap

- Direct AI API integration (eliminate manual upload/download step)
- Automated multi-customer Outlook distribution
- Machine learning feedback loop on reviewer override patterns
- Case-level audit trail for compliance reporting

---

## Author

Built by Olivia Keiter — AI Operations & Automation  
Spec-driven development. Iterative. Built to solve a real problem.

