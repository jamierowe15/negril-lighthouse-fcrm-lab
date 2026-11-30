# Negril Lighthouse FCRM Control Testing Lab

A single, self-executing Python lab (standard library only) that simulates a second-line-of-defence
testing engagement over **Financial Crime Risk Management (FCRM) technology controls**. It is named after
the Negril Lighthouse in Jamaica, because monitoring and screening controls are the bank's lighthouse.

Built to back my application for **TD FCRM Testing Analyst - Technology Testing (R_1514256)**.

## What it does
| Phase | Activity |
|---|---|
| 1 Planning | Builds a simulated FCRM estate in SQLite (customers, 6,000+ transactions, fictional watchlist, 40 ISO 20022 pacs.008 payments, users and access, change log, G&E register, a legacy VBA macro) and a risk & control matrix |
| 2 Fieldwork | Test of Design + Test of Operating Effectiveness for 16 controls: transaction monitoring (LCTR, 24-hour rule, EFTR, high-risk jurisdictions), client and payment name screening, client risk rating, STR/LCTR reporting, FIU disposition, ABAC, ITGC access and change, VBA macro |
| 3 Findings | Condition, criteria, cause, effect, recommendation, owner, due date; escalation log; judgement log |
| 4 Follow-up | Management remediation through approved changes, then a full retest; findings closed or tracked on action plans |
| 5 QA | Unit tests over the tester's own toolkit (Jaro-Winkler, normalisation, rolling window, VBA and XML parsers) |
| 6 Cloud | Detects GitHub Actions or Azure Cloud Shell; ships a CI workflow |
| 7 Reporting | engagement_report.md, findings.csv, results.json and a requirements checklist mapped to the posting |

## Run it
```powershell
# Windows PowerShell / WSL / macOS / Linux - Python 3.8+, nothing to install
python negril_lighthouse_fcrm_lab.py
```
**In the cloud:**
- **GitHub Actions:** push this repo. The workflow in `.github/workflows/` runs the lab on a hosted runner and uploads the workpapers as an artifact.
- **Azure Cloud Shell:** upload the file and run `python3 negril_lighthouse_fcrm_lab.py`.

## Skills demonstrated
SQL (self-joins, CTEs, reconciliations) | Python (parsing XML/VBA, fuzzy matching, analytics, unittest) |
control testing (TOD/TOE, sampling, re-performance) | AML/ATF (PCMLTFA/FINTRAC LCTR, EFTR, 24-hour rule, STR) |
sanctions screening (SEMA/JVCFOA, test decks) | ABAC (CFPOA) | ITGC (access, SoD, change management) | written reporting

> All data and names are fictional. The thresholds are modelled on Canadian rules for learning only. This is not affiliated with TD.
