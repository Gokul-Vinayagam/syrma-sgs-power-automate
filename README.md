# Business Process Automation — Microsoft Power Automate Suite

Automated departmental monitoring, alert routing, and reporting workflows built with **Microsoft Power Automate**, **Excel Online (Business)**, **OneDrive for Business**, and **Office 365 Outlook** during my IT internship at **Syrma SGS Technology Limited** *(MEPZ, Tambaram, Chennai · May 13, 2026 – June 12, 2026)*.

> **Confidentiality notice:** Original corporate documentation, internship reports, internal email addresses, and production spreadsheets are intentionally excluded. All workflow definitions, HTML templates, and sample Excel workbooks in this repository were authored from scratch using synthetic placeholder data (`@example.com`).

---

## Why This Project Exists

Across quality assurance, metrology, supplier quality, and workforce training teams, engineers spent recurring hours manually inspecting Excel trackers for approaching deadlines, formatting summary tables, and emailing department owners one by one.

This suite replaces manual spreadsheet checks with scheduled cloud workflows that:
- Read live Excel tables (`Table1`) hosted on **OneDrive for Business**
- Normalize both ISO-8601 timestamps and raw Excel serial dates relative to **India Standard Time (`UTC+05:30`)**
- Filter records due within **30 days** or already **overdue**, while safely skipping blank separator rows and unmapped owners
- Deduplicate recipients via `union()` and consolidate multiple records into **one styled HTML email per recipient**
- Short-circuit cleanly (`Terminate: Succeeded`) when zero records require action

---

## Automated Modules

| # | Workflow | Department | Schedule (`IST`) | Key Logic | Definition & Template |
| :-: | :--- | :--- | :--- | :--- | :--- |
| **01** | **QSP Daily Review Alert** | Document Control | Daily · `06:00 AM` | Dual date parsing, overdue status tagging, 30-day lookahead | [`01-qsp-document-review-alert`](workflows/01-qsp-document-review-alert/) |
| **02** | **Calibration Due Alert** | Calibration & Metrology | Weekly (Mon) · `06:00 AM` | Nested 2-arg `and()`, blank-row guard, `Equipment .No` / `Model.No` mapping | [`02-calibration-due-alert`](workflows/02-calibration-due-alert/) |
| **03** | **Supplier Scorecard Distribution** | Supplier Quality | Monthly (8th) · `06:00 AM` | Validated supplier KPI extraction and grouped digest per owner | [`03-supplier-scorecard-distribution`](workflows/03-supplier-scorecard-distribution/) |
| **04** | **Training & Certification Alerts** | Skill Development Centre | Weekly (Mon) · `06:00 AM` | Excludes completed modules; alerts coordinators on due/overdue assessments | [`04-skill-development-reminders`](workflows/04-skill-development-reminders/) |

---

## Architecture Overview

### Flow Blueprint (QSP Daily Review Example)

<p align="center">
  <img src="assets/qsp-flow-diagram.png" alt="QSP Daily Review Reminder — End-to-End Power Automate Flow Architecture" width="92%" />
</p>

### Shared 7-Stage Pipeline

```mermaid
flowchart LR
    A["Recurrence Trigger<br/>06:00 AM IST"] --> B["List Rows<br/>Excel Table1"]
    B --> C["IST Date Threshold<br/>Today + 30 Days"]
    C --> D["Filter Array<br/>Valid Email & Date"]
    D --> E{"Empty?"}
    E -- "Yes" --> F["Terminate<br/>(Succeeded)"]
    E -- "No" --> G["Select + union()<br/>Unique Emails"]
    G --> H["Apply to Each<br/>Filter & HTML Table"]
    H --> I["Outlook V2<br/>1 Email / Owner"]
```

---

## Real-World Power Automate Quirks Solved

Building reliable flows on real operational spreadsheets meant solving several subtle platform behaviors:

1. **Mixed Excel date representations:** Excel Online returns formatted cells as ISO strings (`2026-06-20T00:00:00Z`) and numeric/unformatted cells as Excel day serials (`46182`). Every flow normalizes both dynamically from the `1899-12-30` epoch via `if(contains(string(...), 'T'), ..., addDays('1899-12-30', int(string(...))))`.
2. **Blank gap rows crashing `int()`:** Multi-section workbooks often contain empty spacer rows inside `Table1`. Nesting two 2-argument `and()` expressions ensures `not(empty(date))` is guaranteed before type conversion runs.
3. **Literal special characters in column headers:** Headers like `Equipment .No` (space before the dot) and `Model.No` silently evaluate to empty columns unless bracketed keys match character-for-character (`item()?['Equipment .No']`).
4. **Recipient deduplication without duplicate emails:** Extracting emails with `Select` and applying `union(body('Select'), body('Select'))` deduplicates recipients natively before looping, preventing inbox spam when one engineer owns five instruments.
5. **No-op runs on clean days:** Checking `empty(...)` before entering `Apply to each` terminates empty runs cleanly without generating blank digests.

See [`docs/expressions-reference.md`](docs/expressions-reference.md) and [`docs/troubleshooting.md`](docs/troubleshooting.md) for the complete expression library and runbook.

---

## Local Simulation & Verification

Because Power Automate flows execute inside Microsoft 365, this repository includes a zero-dependency Python simulator (`scripts/simulate_flows.py`) and unit test suite (`tests/test_workflows.py`) that execute the exact IST date math, Excel serial parsing, `union()` recipient grouping, and HTML email generation against the sanitized `.xlsx` workbooks in [`templates/`](templates/).

```bash
# Run full unit test suite (schema, date parsing, grouping, confidentiality checks)
python -m unittest discover -s tests -v

# Simulate all 4 flows for a reference date and render local HTML email previews
python scripts/simulate_flows.py --date 2026-06-01 --write-previews
```

HTML previews are written to `preview_output/` (git-ignored) so you can inspect the exact Outlook tables locally in any browser.

---

## Repository Structure

```text
├── assets/                          # Internship certificate, scanned LOR, and QSP flow visual
├── docs/                            # Architecture, WDL expression reference, deployment & troubleshooting
├── scripts/
│   └── simulate_flows.py            # Zero-dependency workflow validator & HTML digest simulator
├── templates/                       # Sanitized sample CSV & Excel (.xlsx with Table1) workbooks
├── tests/
│   └── test_workflows.py            # Automated tests for date logic, grouping, schemas & sanitization
└── workflows/
    ├── 01-qsp-document-review-alert/
    ├── 02-calibration-due-alert/
    ├── 03-supplier-scorecard-distribution/
    └── 04-skill-development-reminders/
```

---

## Documentation

- [System Architecture & Scheduling](docs/architecture.md)
- [Power Automate Expressions Reference](docs/expressions-reference.md)
- [Deployment & Setup Guide](docs/deployment-guide.md)
- [Troubleshooting & Lessons Learned](docs/troubleshooting.md)

---

## Internship Credentials

<table>
  <tr>
    <td align="center" width="50%">
      <strong>Internship Completion Certificate</strong><br />
      <sub>Syrma SGS Technology Limited · IT Department (May 13 – June 12, 2026)</sub><br /><br />
      <img src="assets/internship-certificate.png" alt="Syrma SGS Technology Limited Internship Completion Certificate" width="100%" />
    </td>
    <td align="center" width="50%">
      <strong>Letter of Recommendation</strong><br />
      <sub>B.S. Abdur Rahman Crescent Institute of Science &amp; Technology</sub><br /><br />
      <img src="assets/letter-of-recommendation.png" alt="Academic Letter of Recommendation for Summer Internship" width="100%" />
    </td>
  </tr>
</table>

---

## License

Released under the [MIT License](LICENSE).
