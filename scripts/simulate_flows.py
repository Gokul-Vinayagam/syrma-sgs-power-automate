"""Local simulator and validator for the Power Automate business process suite.

Executes the exact filtering, Excel serial-date conversion, IST timezone
calculation, union() recipient deduplication, and HTML digest generation logic
used by the four Power Automate cloud flows in ``workflows/``.
"""

from __future__ import annotations

import argparse
import datetime as dt
import html
import json
import re
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any


ROOT_DIR = Path(__file__).resolve().parent.parent
WORKFLOWS_DIR = ROOT_DIR / "workflows"
TEMPLATES_DIR = ROOT_DIR / "templates"

EXCEL_EPOCH = dt.date(1899, 12, 30)
IST_OFFSET = dt.timedelta(hours=5, minutes=30)
IST_TZ = dt.timezone(IST_OFFSET, name="IST")

TABLE_CSS = (
    "<style>"
    "table{border-collapse:collapse;width:100%;font-family:Arial,sans-serif;}"
    "th{background-color:#1F4E79;color:#ffffff;padding:10px 14px;text-align:left;font-size:13px;}"
    "td{padding:9px 14px;border:1px solid #cccccc;font-size:13px;color:#1a1a2e;}"
    "tr:nth-child(even) td{background-color:#f2f8ff;}"
    "tr:nth-child(odd) td{background-color:#ffffff;}"
    "</style>"
)


@dataclass(frozen=True)
class SimulatedEmail:
    workflow: str
    recipient: str
    subject: str
    importance: str
    row_count: int
    html_body: str


def today_ist(reference_utc: dt.datetime | None = None) -> dt.date:
    """Equivalent to convertTimeZone(utcNow(), 'UTC', 'India Standard Time', 'yyyy-MM-dd')."""
    now_utc = reference_utc or dt.datetime.now(dt.timezone.utc)
    if now_utc.tzinfo is None:
        now_utc = now_utc.replace(tzinfo=dt.timezone.utc)
    return now_utc.astimezone(IST_TZ).date()


def parse_power_automate_date(raw_value: Any) -> dt.date | None:
    """Mirror EXP-03: parse either an ISO-8601 string ('...T...') or Excel serial number."""
    if raw_value is None:
        return None
    text = str(raw_value).strip()
    if not text:
        return None
    if "T" in text:
        return dt.date.fromisoformat(text.split("T", 1)[0])
    # Support plain YYYY-MM-DD strings as well as integer/float Excel serials
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}", text):
        return dt.date.fromisoformat(text)
    serial = int(float(text))
    return EXCEL_EPOCH + dt.timedelta(days=serial)


def _col_index_from_ref(cell_ref: str) -> int:
    letters = "".join(ch for ch in cell_ref if ch.isalpha())
    idx = 0
    for ch in letters:
        idx = idx * 26 + (ord(ch.upper()) - ord("A") + 1)
    return idx - 1


def read_xlsx_table(path: Path, expected_table: str = "Table1") -> list[dict[str, str]]:
    """Read rows from the named Excel table inside an OOXML .xlsx workbook."""
    ns = {"main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    with zipfile.ZipFile(path, "r") as zf:
        names = set(zf.namelist())
        if "xl/tables/table1.xml" in names:
            t_root = ET.fromstring(zf.read("xl/tables/table1.xml"))
            table_name = t_root.attrib.get("name") or t_root.attrib.get("displayName")
            if table_name != expected_table:
                raise ValueError(f"Expected table '{expected_table}' in {path.name}, found '{table_name}'")

        shared_strings: list[str] = []
        if "xl/sharedStrings.xml" in names:
            ss_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in ss_root.findall("main:si", ns):
                parts = [t.text or "" for t in si.findall(".//main:t", ns)]
                shared_strings.append("".join(parts))

        s_root = ET.fromstring(zf.read("xl/worksheets/sheet1.xml"))
        sheet_data = s_root.find("main:sheetData", ns)
        if sheet_data is None:
            return []

        raw_rows: list[dict[int, str]] = []
        for row_el in sheet_data.findall("main:row", ns):
            row_map: dict[int, str] = {}
            for cell in row_el.findall("main:c", ns):
                col_idx = _col_index_from_ref(cell.attrib["r"])
                ctype = cell.attrib.get("t", "")
                val = ""
                if ctype == "inlineStr":
                    t_el = cell.find("main:is/main:t", ns)
                    val = t_el.text if t_el is not None and t_el.text is not None else ""
                elif ctype == "s":
                    v_el = cell.find("main:v", ns)
                    if v_el is not None and v_el.text is not None:
                        val = shared_strings[int(v_el.text)]
                else:
                    v_el = cell.find("main:v", ns)
                    val = v_el.text if v_el is not None and v_el.text is not None else ""
                row_map[col_idx] = val
            raw_rows.append(row_map)

    if not raw_rows:
        return []
    header_map = raw_rows[0]
    max_col = max(header_map.keys())
    headers = [header_map.get(i, "") for i in range(max_col + 1)]
    records: list[dict[str, str]] = []
    for row_map in raw_rows[1:]:
        records.append({headers[i]: row_map.get(i, "") for i in range(len(headers)) if headers[i]})
    return records


def dedupe_preserve_order(values: list[str]) -> list[str]:
    """Mirror Power Automate union(body('Select'), body('Select')) deduplication."""
    seen: set[str] = set()
    unique: list[str] = []
    for item in values:
        cleaned = item.strip()
        if cleaned and cleaned not in seen:
            seen.add(cleaned)
            unique.append(cleaned)
    return unique


def build_html_table(columns: list[str], rows: list[dict[str, str]]) -> str:
    """Mirror Power Automate Create HTML table (Automatic columns)."""
    head_cells = "".join(f"<th>{html.escape(col)}</th>" for col in columns)
    body_rows = []
    for row in rows:
        cells = "".join(f"<td>{html.escape(str(row.get(col, '')))}</td>" for col in columns)
        body_rows.append(f"<tr>{cells}</tr>")
    return f"<table><thead><tr>{head_cells}</tr></thead><tbody>{''.join(body_rows)}</tbody></table>"


def simulate_qsp_flow(
    rows: list[dict[str, str]],
    ref_utc: dt.datetime | None = None,
    lookahead_days: int = 30,
) -> list[SimulatedEmail]:
    today = today_ist(ref_utc)
    threshold = today + dt.timedelta(days=lookahead_days)

    matched: list[tuple[dict[str, str], dt.date]] = []
    for row in rows:
        email = row.get("Email Alert", "").strip()
        due = parse_power_automate_date(row.get("NEXT REVIEW DATE"))
        if email and due is not None and due <= threshold:
            matched.append((row, due))

    if not matched:
        return []

    recipients = dedupe_preserve_order([r["Email Alert"] for r, _ in matched])
    emails: list[SimulatedEmail] = []
    cols = ["Document Number", "Description", "Expires On", "Status"]
    for recipient in recipients:
        for_recipient = [
            {
                "Document Number": row.get("DOCUMENT NUMBER", ""),
                "Description": row.get("DESCRIPTION", ""),
                "Expires On": due.strftime("%d-%b-%Y"),
                "Status": "Overdue" if due < today else "Due Within 30 Days",
            }
            for row, due in matched
            if row.get("Email Alert", "").strip() == recipient
        ]
        table_html = build_html_table(cols, for_recipient)
        body = (
            "<p>Dear Team,</p>"
            "<p>Please review and initiate the below Document(s) on or before the next review date.</p>"
            f"<br>{TABLE_CSS}{table_html}<br>"
            "<p>Thanks &amp; Regards,<br><strong>Document Control</strong></p>"
        )
        emails.append(
            SimulatedEmail(
                workflow="01-qsp-document-review-alert",
                recipient=recipient,
                subject="Document Next Review Alert Mail",
                importance="High",
                row_count=len(for_recipient),
                html_body=body,
            )
        )
    return emails


def simulate_calibration_flow(
    rows: list[dict[str, str]],
    ref_utc: dt.datetime | None = None,
    lookahead_days: int = 30,
) -> list[SimulatedEmail]:
    today = today_ist(ref_utc)
    threshold = today + dt.timedelta(days=lookahead_days)

    matched: list[tuple[dict[str, str], dt.date]] = []
    for row in rows:
        email = row.get("Alert", "").strip()
        due = parse_power_automate_date(row.get("Calibration Due"))
        if email and due is not None and due <= threshold:
            matched.append((row, due))

    if not matched:
        return []

    recipients = dedupe_preserve_order([r["Alert"] for r, _ in matched])
    emails: list[SimulatedEmail] = []
    cols = ["Equipment .No", "Description", "Calibration Due", "Model.No", "Make", "Location"]
    for recipient in recipients:
        for_recipient = [
            {
                "Equipment .No": row.get("Equipment .No", ""),
                "Description": row.get("Description", ""),
                "Calibration Due": due.strftime("%d-%b-%y"),
                "Model.No": row.get("Model.No", ""),
                "Make": row.get("Make", ""),
                "Location": row.get("Location", ""),
            }
            for row, due in matched
            if row.get("Alert", "").strip() == recipient
        ]
        table_html = build_html_table(cols, for_recipient)
        body = (
            "<p>Dear Team,</p>"
            "<p>Calibration due for the below instrument(s) expires shortly. "
            "Please initiate the calibration process on or before the next calibration due.</p>"
            f"<br>{TABLE_CSS}{table_html}<br>"
            "<p>Thanks &amp; Regards,<br><strong>CALIBRATION TEAM</strong></p>"
        )
        emails.append(
            SimulatedEmail(
                workflow="02-calibration-due-alert",
                recipient=recipient,
                subject="Calibration Due Alert",
                importance="High",
                row_count=len(for_recipient),
                html_body=body,
            )
        )
    return emails


def simulate_supplier_scorecard_flow(
    rows: list[dict[str, str]],
    ref_utc: dt.datetime | None = None,
) -> list[SimulatedEmail]:
    month_label = today_ist(ref_utc).strftime("%b-%Y")
    matched = [
        row for row in rows
        if row.get("Recipient Email", "").strip() and row.get("Supplier ID", "").strip()
    ]
    if not matched:
        return []

    recipients = dedupe_preserve_order([r["Recipient Email"] for r in matched])
    cols = [
        "Supplier ID",
        "Supplier Name",
        "Category",
        "Quality Score",
        "Delivery Score",
        "Overall Rating",
        "Review Month",
    ]
    emails: list[SimulatedEmail] = []
    for recipient in recipients:
        for_recipient = [
            {col: row.get(col, "") for col in cols}
            for row in matched
            if row.get("Recipient Email", "").strip() == recipient
        ]
        table_html = build_html_table(cols, for_recipient)
        body = (
            "<p>Dear Team,</p>"
            "<p>Please find the monthly supplier quality and delivery scorecard summary below "
            "for your review and follow-up on any open corrective actions.</p>"
            f"<br>{TABLE_CSS}{table_html}<br>"
            "<p>Thanks &amp; Regards,<br><strong>Supplier Quality Team</strong></p>"
        )
        emails.append(
            SimulatedEmail(
                workflow="03-supplier-scorecard-distribution",
                recipient=recipient,
                subject=f"Monthly Supplier Scorecard Summary - {month_label}",
                importance="Normal",
                row_count=len(for_recipient),
                html_body=body,
            )
        )
    return emails


def simulate_sdc_flow(
    rows: list[dict[str, str]],
    ref_utc: dt.datetime | None = None,
    lookahead_days: int = 30,
) -> list[SimulatedEmail]:
    today = today_ist(ref_utc)
    threshold = today + dt.timedelta(days=lookahead_days)

    matched: list[tuple[dict[str, str], dt.date]] = []
    for row in rows:
        email = row.get("Coordinator Email", "").strip()
        due = parse_power_automate_date(row.get("Due Date"))
        status = row.get("Completion Status", "").strip().lower()
        if email and due is not None and status != "completed" and due <= threshold:
            matched.append((row, due))

    if not matched:
        return []

    recipients = dedupe_preserve_order([r["Coordinator Email"] for r, _ in matched])
    cols = ["Employee ID", "Trainee Role", "Module Name", "Assessment Type", "Due Date", "Completion Status"]
    emails: list[SimulatedEmail] = []
    for recipient in recipients:
        for_recipient = [
            {
                "Employee ID": row.get("Employee ID", ""),
                "Trainee Role": row.get("Trainee Role", ""),
                "Module Name": row.get("Module Name", ""),
                "Assessment Type": row.get("Assessment Type", ""),
                "Due Date": due.strftime("%d-%b-%Y"),
                "Completion Status": row.get("Completion Status", ""),
            }
            for row, due in matched
            if row.get("Coordinator Email", "").strip() == recipient
        ]
        table_html = build_html_table(cols, for_recipient)
        body = (
            "<p>Dear Coordinator,</p>"
            "<p>The following training modules, certifications, and skill assessments are due "
            "within 30 days or overdue. Please coordinate completion on schedule.</p>"
            f"<br>{TABLE_CSS}{table_html}<br>"
            "<p>Thanks &amp; Regards,<br><strong>Skill Development Centre</strong></p>"
        )
        emails.append(
            SimulatedEmail(
                workflow="04-skill-development-reminders",
                recipient=recipient,
                subject="Skill Development Centre - Training & Certification Reminder",
                importance="Normal",
                row_count=len(for_recipient),
                html_body=body,
            )
        )
    return emails


def validate_flow_definitions() -> list[str]:
    """Validate JSON syntax, required Logic Apps schema keys, and sanitized placeholders."""
    issues: list[str] = []
    for flow_dir in sorted(WORKFLOWS_DIR.iterdir()):
        if not flow_dir.is_dir():
            continue
        def_path = flow_dir / "flow-definition.json"
        if not def_path.exists():
            issues.append(f"Missing flow-definition.json in {flow_dir.name}")
            continue
        data = json.loads(def_path.read_text(encoding="utf-8"))
        for key in ("$schema", "contentVersion", "metadata", "parameters", "triggers", "actions"):
            if key not in data:
                issues.append(f"{flow_dir.name}: missing top-level key '{key}'")
        raw_text = def_path.read_text(encoding="utf-8")
        if "syrmasgs.com" in raw_text.lower() or "gmail.com" in raw_text.lower():
            issues.append(f"{flow_dir.name}: contains non-sanitized email domain")
    return issues


def run_all(ref_utc: dt.datetime, write_previews: Path | None = None) -> list[SimulatedEmail]:
    all_emails: list[SimulatedEmail] = []
    all_emails.extend(simulate_qsp_flow(read_xlsx_table(TEMPLATES_DIR / "qsp-document-review-sample.xlsx"), ref_utc))
    all_emails.extend(simulate_calibration_flow(read_xlsx_table(TEMPLATES_DIR / "calibration-tracker-sample.xlsx"), ref_utc))
    all_emails.extend(simulate_supplier_scorecard_flow(read_xlsx_table(TEMPLATES_DIR / "supplier-scorecard-sample.xlsx"), ref_utc))
    all_emails.extend(simulate_sdc_flow(read_xlsx_table(TEMPLATES_DIR / "sdc-training-sample.xlsx"), ref_utc))

    if write_previews is not None:
        write_previews.mkdir(parents=True, exist_ok=True)
        for idx, msg in enumerate(all_emails, start=1):
            safe_rcpt = re.sub(r"[^a-zA-Z0-9._-]+", "_", msg.recipient)
            out_file = write_previews / f"{idx:02d}_{msg.workflow}_{safe_rcpt}.html"
            out_file.write_text(
                f"<!DOCTYPE html><html><head><meta charset='utf-8'><title>{html.escape(msg.subject)}</title></head>"
                f"<body style='font-family:Arial,sans-serif;padding:24px;'>"
                f"<div style='font-size:12px;color:#555;margin-bottom:12px;'>"
                f"<strong>To:</strong> {html.escape(msg.recipient)} &nbsp;|&nbsp; "
                f"<strong>Subject:</strong> {html.escape(msg.subject)} &nbsp;|&nbsp; "
                f"<strong>Importance:</strong> {html.escape(msg.importance)}"
                f"</div><hr>{msg.html_body}</body></html>",
                encoding="utf-8",
            )
    return all_emails


def main() -> int:
    parser = argparse.ArgumentParser(description="Validate Power Automate flows and simulate email digests.")
    parser.add_argument("--date", default="2026-06-01", help="Reference IST date YYYY-MM-DD (default: 2026-06-01)")
    parser.add_argument("--write-previews", action="store_true", help="Write rendered HTML previews into preview_output/")
    args = parser.parse_args()

    issues = validate_flow_definitions()
    if issues:
        for issue in issues:
            print("ERROR:", issue)
        return 1

    ref_date = dt.date.fromisoformat(args.date)
    ref_utc = dt.datetime.combine(ref_date, dt.time(0, 30), tzinfo=dt.timezone.utc)
    out_dir = (ROOT_DIR / "preview_output") if args.write_previews else None
    emails = run_all(ref_utc=ref_utc, write_previews=out_dir)

    print(f"Validated 4 flow definitions successfully. Simulated {len(emails)} consolidated email(s) for {ref_date.isoformat()} IST:")
    for msg in emails:
        print(f"  - [{msg.workflow}] -> {msg.recipient} ({msg.row_count} row(s), Importance={msg.importance})")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
