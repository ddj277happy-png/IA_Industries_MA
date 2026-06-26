# IA_Mada_MA

Research workspace for a comparative political economy project on politically embedded capital in Morocco, Egypt, and Gulf states.

## Working Research Question

**How do different types of politically embedded capital reshape private sector space, competitive neutrality, and industrial upgrading opportunities?**

The project compares three institutional forms:

| Case | Capital Type | Representative Institution |
|---|---|---|
| Morocco | Royal-linked private investment group | Al Mada |
| Egypt | Military/state-security economic system | Military-affiliated and state-owned enterprises |
| Gulf states | State capital and sovereign development funds | Saudi PIF, Mubadala, ADQ, QIA |

## Current Structure

- `reports/`: completed or near-complete report deliverables, organized one folder per report.
- `data/`: report-specific cleaned datasets.
- `research/`: report-specific source files and research notes.
- `docs/`: working documents that are still in the organization stage.
- `scripts/`: reproducible document and chart generation scripts.
- `tmp/`: local render checks and scratch outputs; not committed.
- `tools/`: local tooling; not committed unless explicitly documented.

## Completed Report Units

- `reports/morocco_country_macro_background/`: Morocco country overview and macroeconomic background report.
- `reports/morocco_market_entry_operational_risk/`: Morocco foreign-investment market entry and operational risk assessment.

Each completed report folder separates:

- `final/`: current deliverable.
- `versions/`: recent historical versions, capped at the latest four working versions.
- `assets/`: charts, process maps, and other report figures.

## Working Documents

- `docs/comparative_research_plan.md`: initial research design, industry selection, metrics, and data strategy.
- `docs/al_mada_descriptive_report.md`: descriptive report outline and data table for Al Mada's industrial portfolio.

## Project Logic

The project starts with descriptive mapping rather than immediate causal modeling. The first step is to identify where each form of politically embedded capital operates, what data are available, and which sectors can support a later quantitative model.

The main empirical unit will likely be:

```text
country-sector-year
```

with supporting portfolio-level data at the company or project level.
