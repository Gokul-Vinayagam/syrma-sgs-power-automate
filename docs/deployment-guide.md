# Deployment Guide

Follow these steps to deploy any of the four automation flows in a Microsoft 365 tenant using **OneDrive for Business**, **Excel Online (Business)**, **Power Automate**, and **Office 365 Outlook**.

## Prerequisites

- Microsoft 365 account with access to **make.powerautomate.com**, **OneDrive for Business**, and **Office 365 Outlook** (all flows use standard connectors — no Power Automate Premium license is needed).
- A clean workbook uploaded to OneDrive for Business with data formatted as a named Excel Table (`Table1`).

## Step 1: Prepare the Excel Workbook

Ready-to-use sanitized workbooks (with `Table1` already created) are provided in [`templates/`](../templates/):

| Flow | Sample Workbook | Required Table Name |
| :--- | :--- | :--- |
| QSP Document Review Alert | [`qsp-document-review-sample.xlsx`](../templates/qsp-document-review-sample.xlsx) | `Table1` |
| Calibration Due Alert | [`calibration-tracker-sample.xlsx`](../templates/calibration-tracker-sample.xlsx) | `Table1` |
| Supplier Scorecard Distribution | [`supplier-scorecard-sample.xlsx`](../templates/supplier-scorecard-sample.xlsx) | `Table1` |
| Skill Development Centre Reminders | [`sdc-training-sample.xlsx`](../templates/sdc-training-sample.xlsx) | `Table1` |

If preparing your own spreadsheet:
1. Select your header and data rows, then choose **Insert -> Table** (`My table has headers`).
2. Open **Table Design -> Table Name** and rename it strictly to `Table1`.
3. Verify exact column headers (including `Equipment .No` with the space before the dot and `Model.No` in the Calibration sheet).
4. Close the workbook in Excel desktop/web to avoid temporary file locks before running a manual test.

## Step 2: Configure the Flow in Power Automate

You can either build the flow step-by-step using the reference definitions in [`workflows/`](../workflows/) or adapt the JSON definitions directly:

1. Navigate to **make.powerautomate.com -> + Create -> Scheduled cloud flow**.
2. Set the trigger schedule to match the target department (`06:00 AM IST`, start timestamp `2026-01-01T00:30:00Z` in UTC).
3. Add **Excel Online (Business) -> List rows present in a table**, select **OneDrive for Business / OneDrive**, pick your workbook, and select `Table1`. Leave **Filter Query** and **Top Count** blank.
4. Add the two `Initialize variable` actions (`varTodayIST` and `varThreshold`) using the IST timezone expressions from [`docs/expressions-reference.md`](expressions-reference.md).
5. Add **Filter array** (`Edit in advanced mode`), **Condition** (`empty(...)`), and place `Terminate (Succeeded)` in the **Yes** branch.
6. Inside the **No** branch, add **Select** (extract email column), **Compose** (`union()` deduplication), and **Apply to each** looping over the Compose output.
7. Inside the **Apply to each** loop, add:
   - **Filter array** matching the recipient email against `items('<Loop_Action_Name>')`
   - **Select** shaping the clean table headers and formatting dates (`dd-MMM-yyyy` / `dd-MMM-yy`)
   - **Create HTML table** (`Columns: Automatic`)
   - **Send an email (V2)** — toggle **`</>` Code View** in the email body, paste the CSS and HTML wrapper from the corresponding `email-template.html`, and insert the `Create HTML table` **Output** token from Dynamic Content.

## Step 3: Validate Offline Before Going Live

Before touching your live mailbox, you can verify the exact row filtering, serial-date parsing, recipient grouping, and rendered HTML email layout locally with Python 3:

```bash
python scripts/simulate_flows.py --date 2026-06-01 --write-previews
```

Generated HTML email previews are written to `preview_output/` (git-ignored) so you can inspect every table and recipient group in a browser before turning the flow on in Power Automate.
