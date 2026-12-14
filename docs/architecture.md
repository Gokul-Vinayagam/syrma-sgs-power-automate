# System Architecture

All four departmental automations follow a consistent, idempotent seven-stage batch pipeline built exclusively on built-in **Microsoft Power Automate** standard connectors: **OneDrive for Business**, **Excel Online (Business)**, and **Office 365 Outlook**.

## End-to-End Pipeline

```mermaid
flowchart TD
    A["1. Scheduled Recurrence Trigger<br/>06:00 AM IST (00:30 UTC)"] --> B["2. List Rows Present in a Table<br/>OneDrive Excel Table1"]
    B --> C["3. Initialize IST Date Variables<br/>varTodayIST & varThreshold (+30 days)"]
    C --> D["4. Filter Array<br/>Valid email + non-blank date + due <= threshold"]
    D --> E{"5. Empty Result Guard<br/>empty(body('Filter')) == true?"}
    E -- "Yes (0 matches)" --> F["Terminate (Succeeded)<br/>No empty emails sent"]
    E -- "No (Matches found)" --> G["6. Select Email Column &<br/>Compose union() Deduplication"]
    G --> H["7. Apply to Each Unique Recipient"]
    H --> I["Filter Rows for Current Recipient"]
    I --> J["Select & Shape Display Columns<br/>Format Dates to dd-MMM-yyyy"]
    J --> K["Create HTML Table (Automatic)"]
    K --> L["Send an Email (V2)<br/>1 Consolidated Styled Digest"]
```

## Departmental Workflows & Schedules

Because Microsoft Power Automate recurrence triggers evaluate UTC timestamps unless an explicit timezone offset is bound, every `06:00 AM IST` (`UTC+05:30`) schedule maps to `00:30 UTC`:

| Module | Department | Cadence | Trigger Time | Lookahead Rule | Digest Output |
| :--- | :--- | :--- | :--- | :--- | :--- |
| [01-qsp-document-review-alert](../workflows/01-qsp-document-review-alert/) | Document Control | Daily | `06:00 AM IST` | `NEXT REVIEW DATE <= Today + 30d` (includes overdue) | High-importance HTML document review table |
| [02-calibration-due-alert](../workflows/02-calibration-due-alert/) | Calibration & Metrology | Weekly (Monday) | `06:00 AM IST` | `Calibration Due <= Today + 30d` (includes overdue) | High-importance 6-column instrument calibration table |
| [03-supplier-scorecard-distribution](../workflows/03-supplier-scorecard-distribution/) | Supplier Quality | Monthly (8th) | `06:00 AM IST` | Active records with assigned `Recipient Email` | Monthly supplier quality & delivery scorecard table |
| [04-skill-development-reminders](../workflows/04-skill-development-reminders/) | Skill Development Centre | Weekly (Monday) | `06:00 AM IST` | `Status != Completed` and `Due Date <= Today + 30d` | Coordinator reminder table for training & audits |

## Core Design Principles

1. **One consolidated digest per recipient:** Naive `Apply to each` loops over Excel rows spam engineers with one email per overdue line item. Extracting the recipient column with `Select`, deduplicating with `union(arr, arr)`, and re-filtering inside the outer loop guarantees each owner receives exactly **one** consolidated table per run.
2. **Zero-match short-circuiting:** Checking `empty(...)` before entering the `Apply to each` block terminates the run cleanly as `Succeeded`, eliminating empty notification emails and noisy failed runs.
3. **Standard connector footprint:** Relying solely on `Excel Online (Business)`, `OneDrive for Business`, and `Office 365 Outlook` avoids Power Automate Premium licensing requirements while integrating cleanly with existing spreadsheet trackers.
4. **Defensive Excel parsing:** Production spreadsheets frequently mix ISO-8601 strings and raw Excel serial numbers, include blank visual separator rows inside `Table1`, or contain punctuation/spaces in column names (`Equipment .No`, `Model.No`). Every filter expression validates non-emptiness before casting types.
