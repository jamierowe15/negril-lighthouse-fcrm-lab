<a id="readme-top"></a>

# Negril Lighthouse FCRM Control Testing Lab

[![Lab run](https://github.com/jamierowe15/negril-lighthouse-fcrm-lab/actions/workflows/negril-lighthouse-lab.yml/badge.svg)](https://github.com/jamierowe15/negril-lighthouse-fcrm-lab/actions/workflows/negril-lighthouse-lab.yml)
![Python](https://img.shields.io/badge/python-3.8%2B-blue)
![Dependencies](https://img.shields.io/badge/dependencies-none-brightgreen)
![License](https://img.shields.io/badge/license-MIT-lightgrey)

A single, self-executing Python lab that simulates an **independent second-line-of-defence (2LoD) testing engagement**
over **Financial Crime Risk Management (FCRM) technology controls**: AML/ATF transaction monitoring, sanctions name
and payment screening, client risk rating, regulatory reporting, FIU alert disposition, ABAC and IT General Controls.

It's named after the Negril Lighthouse in Jamaica. Monitoring and screening controls are a bank's lighthouse: if the light
goes out, nobody notices until something runs aground. This lab checks that the light is on.

<!-- polish:demo:start -->
<p align="center"><img src=".github/assets/demo.svg" alt="Live run of this lab" width="90%"></p>
<p align="center"><sub>Real output, recorded automatically by GitHub Actions on every change (<a href=".github/workflows/demo.yml">demo workflow</a>)</sub></p>
<!-- polish:demo:end -->

<!-- polish:toc:start -->
## 📑 Contents

- [Quick start](#-quick-start)
- [The engagement, end to end](#-the-engagement-end-to-end)
- [Controls tested](#-controls-tested)
- [What the lab finds](#-what-the-lab-finds)
- [Workpapers produced](#-workpapers-produced)
- [Options](#-options)
- [Skills demonstrated](#-skills-demonstrated)
- [Author](#-author)
- [Architecture diagram](#-architecture-diagram)
- [Roadmap](#-roadmap)
- [License](#-license)
<!-- polish:toc:end -->

## 🚀 Quick start
```powershell
# Windows PowerShell / WSL / macOS / Linux - Python 3.8+, standard library only
python negril_lighthouse_fcrm_lab.py
```
It runs in about one second, prints every test result, and writes a full set of workpapers to `negril_workpapers/`.
It also runs in the cloud on every push through **GitHub Actions**. Open the **Actions** tab and download the
`negril-lighthouse-workpapers` artifact.

## 🧭 The engagement, end to end
| Phase | What happens |
|---|---|
| 1. Planning | Builds a simulated FCRM estate in SQLite: 423 clients, 6,000+ transactions, a fictional watchlist, 40 ISO 20022 `pacs.008` payments, users and entitlements, a change log, a gifts & entertainment register and a legacy Excel VBA macro. Writes the risk & control matrix. |
| 2. Fieldwork | A **Test of Design** and a **Test of Operating Effectiveness** for each of 16 controls. Automated controls are re-performed over 100% of the population; manual controls are sampled using a frequency-based table, plus full-population analytics. |
| 3. Findings | Each finding is written up as condition, criteria, cause, effect and recommendation, with an owner, a severity and a due date. High findings and potential sanctions matches are escalated, and judgement calls are logged. |
| 4. Follow-up | Management remediation goes through approved change tickets, and every affected control is retested. Findings are closed as validated or tracked on a management action plan. |
| 5. QA | Unit tests check the tester's own toolkit (Jaro-Winkler, name normalisation, rolling 24-hour window, VBA and XML parsers). |
| 6. Cloud | Detects GitHub Actions or Azure Cloud Shell; the CI workflow publishes the workpapers as an artifact. |
| 7. Reporting | Engagement report, results dashboard, memo to control partners and a requirements checklist. |

## 🧪 Controls tested
| ID | Area | Control | Criteria (modelled on) |
|---|---|---|---|
| TM-01 | Transaction monitoring | Large cash of CAD 10,000+ flagged for LCTR | PCMLTFR / FINTRAC LCTR |
| TM-02 | Transaction monitoring | 24-hour rule: rolling-window cash aggregation | PCMLTFR 24-hour rule |
| TM-03 | Transaction monitoring | International EFTs of CAD 10,000+ after FX conversion | FINTRAC EFTR |
| TM-04 | Transaction monitoring | Flows to/from FATF call-for-action jurisdictions | FATF / ministerial directives |
| NS-01 | Sanctions screening | Client fuzzy name screening + 90-record test deck | SEMA, JVCFOA |
| NS-02 | Sanctions screening | ISO 20022 payment screening (debtor and creditor) | SEMA, JVCFOA |
| CRR-01 | Client risk rating | Risk model incl. PEP override, re-calculated for 100% of clients | PCMLTFR risk assessment |
| CRR-02 | Client risk rating | 12-month enhanced review for high-risk clients | PCMLTFR enhanced measures |
| RPT-01 | Reporting | Every escalated case reaches the STR queue | PCMLTFA s.7 |
| RPT-02 / 03 | Reporting | LCTR completeness and 15-day timeliness | FINTRAC LCTR |
| FIU-01 | FIU | Rationale, four-eyes review and 30-day SLA on alert dispositions | FIU procedure |
| ABAC-01 | ABAC | Pre-approval of gifts & entertainment and anything to public officials | CFPOA |
| ITGC-01 | ITGC - access | Leaver access removal and edit/approve segregation | ITGC standard |
| ITGC-02 | ITGC - change | Approved, independent ticket before any rule change | ITGC standard |
| CODE-01 | End-user computing | Legacy VBA macro read, parsed and re-performed in Python | LCTR |

## 🔎 What the lab finds
The simulated platform has realistic defects seeded in it. The baseline test run raises **16 findings (9 High)**, for example:
- A large-cash rule that misses deposits of **exactly** CAD 10,000. It traces back to an **unapproved configuration change**.
- A 24-hour rule that groups by calendar day, so structuring split across midnight gets through.
- Foreign-currency EFTs compared to the threshold without converting to CAD.
- Screening switched to exact match by a **self-approved** change, catching only 16.7% of the test deck (100% after the fix).
- Payment screening that ignores the creditor, letting a payment to a listed entity through.

After remediation and retest, **14 findings close as validated**. Two stay open on management action plans, because
historical late filings and missed approvals can't be undone.

## 📂 Workpapers produced
```
negril_workpapers/
  engagement_report.md          executive summary, dashboard, findings, escalations, control-partner memo
  checklist.md                  requirement -> evidence -> status
  00_risk_control_matrix.csv    controls, risks, criteria, sampling approach
  findings.csv  escalation_log.csv  ambiguity_judgement_log.csv  remediation_log.csv
  tests/baseline/*.csv  tests/retest/*.csv     evidence and exceptions for every procedure
  wires/*.xml                   ISO 20022 pacs.008 population
  legacy/*.bas                  VBA macro before and after the fix
  fcrm_lab.db                   SQLite database - query it yourself
  results.json  self_tests.txt
```

## 🎛️ Options
```
python negril_lighthouse_fcrm_lab.py --out my_folder   # choose the workpaper folder
python negril_lighthouse_fcrm_lab.py --seed 7          # different simulated data
python negril_lighthouse_fcrm_lab.py --init-repo       # write README, .gitignore and the CI workflow
```

## 🎯 Skills demonstrated
**SQL:** self-joins for rolling windows, CTEs for FX conversion, population-to-report reconciliations |
**Python:** XML and VBA parsing, fuzzy matching, analytics, unittest |
**Control testing:** TOD/TOE, sampling, re-performance, root cause, finding follow-up |
**AML/ATF:** LCTR, EFTR, 24-hour rule, STR |
**Sanctions:** screening and test-deck design |
**ABAC** | **ITGC:** access, SoD, change management |
**Cloud:** GitHub Actions

## 👤 Author
**Jamie Rowe** - [github.com/jamierowe15](https://github.com/jamierowe15)

> All data, names and watchlist entries are fictional. Thresholds are modelled on Canadian rules for learning only.
> This project is not affiliated with any financial institution or regulator.

<!-- polish:diagram -->
## 🏗️ Architecture diagram

```mermaid
flowchart LR
  subgraph EST["Simulated FCRM estate - SQLite"]
    C[("423 clients, 6,000+ transactions")]
    W[("Fictional watchlist")]
    X[("ISO 20022 pacs.008 payments")]
    E[("Users, entitlements, change log")]
  end
  P["1 Planning: risk and control matrix"] --> F["2 Fieldwork: design + operating effectiveness, 16 controls"]
  EST -.-> F
  F --> FI["3 Findings: condition, criteria, cause, effect, recommendation"]
  FI --> FU["4 Follow-up: remediation tickets + retest"]
  FU --> QA["5 QA: unit tests of the tester toolkit"]
  QA --> WP[/"Workpapers + GitHub Actions artifact"/]
```

<!-- polish:roadmap -->
## 🗺️ Roadmap

- [ ] Scheduled pipeline runs with alerts
- [ ] Dashboard of results and exceptions
- [ ] More data-quality rules

## 📄 License

[MIT](LICENSE) © 2026 Jamie Rowe

<!-- polish:footer:start -->
---

<p align="center">Built by <a href="https://github.com/jamierowe15">Jamie Rowe</a> · <a href="https://github.com/jamierowe15?tab=repositories">More projects</a> · <a href="#readme-top">Back to top ↑</a></p>
<!-- polish:footer:end -->
