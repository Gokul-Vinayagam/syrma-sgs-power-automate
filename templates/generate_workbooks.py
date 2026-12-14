"""Generate sanitized sample CSV and Excel (.xlsx) workbooks with named Table1 tables.

Each workbook mirrors the exact column schema expected by the corresponding
Microsoft Power Automate flow (including real-world column-name quirks such as
'Equipment .No' and 'Model.No') using strictly synthetic sample records.
"""

from __future__ import annotations

import csv
import datetime as dt
import os
import xml.sax.saxutils as sax
import zipfile
from pathlib import Path


TEMPLATES_DIR = Path(__file__).resolve().parent


def col_letter(idx: int) -> str:
    """Convert 1-based column index to Excel column letters (1 -> A, 27 -> AA)."""
    out = []
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        out.append(chr(65 + rem))
    return "".join(reversed(out))


def excel_serial(d: dt.date) -> int:
    """Convert a Python date to Excel serial number (1899-12-30 epoch)."""
    return (d - dt.date(1899, 12, 30)).days


def write_csv(path: Path, headers: list[str], rows: list[list[object]]) -> None:
    with path.open("w", newline="", encoding="utf-8") as fh:
        writer = csv.writer(fh)
        writer.writerow(headers)
        for row in rows:
            writer.writerow(["" if v is None else v for v in row])


def write_xlsx_with_table1(
    path: Path,
    sheet_name: str,
    headers: list[str],
    rows: list[list[object]],
    date_cols: set[int] | None = None,
) -> None:
    """Write a minimal, standards-compliant OOXML .xlsx file containing Table1."""
    date_cols = date_cols or set()
    num_cols = len(headers)
    total_rows = 1 + len(rows)
    last_col = col_letter(num_cols)
    ref = f"A1:{last_col}{total_rows}"

    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>'
        '</Types>'
    )

    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '</Relationships>'
    )

    wb_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheets>'
        f'<sheet name="{sax.escape(sheet_name)}" sheetId="1" r:id="rId1"/>'
        '</sheets>'
        '</workbook>'
    )

    wb_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '</Relationships>'
    )

    # Style 0 = General, Style 1 = Header bold navy fill, Style 2 = dd-MMM-yyyy date format (numFmtId 164)
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<numFmts count="1"><numFmt numFmtId="164" formatCode="dd-mmm-yyyy"/></numFmts>'
        '<fonts count="2">'
        '<font><sz val="11"/><name val="Calibri"/></font>'
        '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>'
        '</fonts>'
        '<fills count="3">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FF1F4E79"/></patternFill></fill>'
        '</fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="3">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>'
        '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
        '</cellXfs>'
        '</styleSheet>'
    )

    sheet_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/>'
        '</Relationships>'
    )

    cols_xml = "<cols>" + "".join(
        f'<col min="{i}" max="{i}" width="24" customWidth="1"/>'
        for i in range(1, num_cols + 1)
    ) + "</cols>"

    row_xml_parts: list[str] = []
    # Header row (r=1)
    hdr_cells = "".join(
        f'<c r="{col_letter(c)}1" t="inlineStr" s="1"><is><t xml:space="preserve">{sax.escape(h)}</t></is></c>'
        for c, h in enumerate(headers, start=1)
    )
    row_xml_parts.append(f'<row r="1">{hdr_cells}</row>')

    # Data rows
    for r_idx, row in enumerate(rows, start=2):
        cells = []
        for c_idx, val in enumerate(row, start=1):
            coord = f"{col_letter(c_idx)}{r_idx}"
            if val is None or val == "":
                continue
            if isinstance(val, (int, float)) and not isinstance(val, bool):
                style_attr = ' s="2"' if (c_idx - 1) in date_cols else ""
                cells.append(f'<c r="{coord}"{style_attr}><v>{val}</v></c>')
            else:
                cells.append(
                    f'<c r="{coord}" t="inlineStr"><is><t xml:space="preserve">{sax.escape(str(val))}</t></is></c>'
                )
        row_xml_parts.append(f'<row r="{r_idx}">{"".join(cells)}</row>')

    sheet_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<dimension ref="{ref}"/>'
        f'{cols_xml}'
        f'<sheetData>{"".join(row_xml_parts)}</sheetData>'
        '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>'
        '</worksheet>'
    )

    table_cols_xml = "".join(
        f'<tableColumn id="{i}" name="{sax.escape(h)}"/>'
        for i, h in enumerate(headers, start=1)
    )
    table_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Table1" displayName="Table1" ref="{ref}" totalsRowShown="0">'
        f'<autoFilter ref="{ref}"/>'
        f'<tableColumns count="{num_cols}">{table_cols_xml}</tableColumns>'
        '<tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>'
        '</table>'
    )

    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", wb_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        zf.writestr("xl/styles.xml", styles_xml)
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)
        zf.writestr("xl/worksheets/_rels/sheet1.xml.rels", sheet_rels)
        zf.writestr("xl/tables/table1.xml", table_xml)


def build_all(base_date: dt.date | None = None) -> None:
    """Create sanitized CSV and XLSX samples anchored cleanly around base_date."""
    ref = base_date or dt.date(2026, 6, 1)

    # 1. QSP Document Review Tracker
    qsp_headers = ["DOCUMENT NUMBER", "DESCRIPTION", "NEXT REVIEW DATE", "Email Alert"]
    qsp_rows = [
        ["QSP-QA-001", "Document Control & Record Retention SOP", f"{(ref + dt.timedelta(days=10)).isoformat()}T00:00:00Z", "qa.lead@example.com"],
        ["QSP-PRD-004", "SMT Reflow Solder Profile Standard", excel_serial(ref + dt.timedelta(days=21)), "qa.lead@example.com"],
        ["QSP-CAL-007", "Measuring Instrument Calibration Procedure", f"{(ref - dt.timedelta(days=5)).isoformat()}T00:00:00Z", "metrology.lead@example.com"],
        ["QSP-ESD-012", "ESD Workstation Audit Checklist", f"{(ref + dt.timedelta(days=75)).isoformat()}T00:00:00Z", "esd.owner@example.com"],
        ["QSP-PKG-019", "Finished Goods Packaging Specification", excel_serial(ref + dt.timedelta(days=5)), ""],
        ["QSP-IQC-023", "Incoming Material Inspection Guideline", excel_serial(ref + dt.timedelta(days=3)), "metrology.lead@example.com"],
    ]
    write_csv(TEMPLATES_DIR / "qsp-document-review-sample.csv", qsp_headers, qsp_rows)
    write_xlsx_with_table1(TEMPLATES_DIR / "qsp-document-review-sample.xlsx", "QSP Review Tracker", qsp_headers, qsp_rows, date_cols={2})

    # 2. Calibration Master Tracker (preserves exact 'Equipment .No' and 'Model.No' header quirks + blank gap row)
    cal_headers = ["Equipment .No", "Description", "Model.No", "Make", "Calibration Due", "Location", "Alert"]
    cal_rows = [
        ["CAL-MTR-101", "Digital Multimeter", "FLUKE-87V", "Fluke", excel_serial(ref + dt.timedelta(days=12)), "Metrology Lab A", "calibration.owner@example.com"],
        ["CAL-OSC-104", "Mixed Domain Oscilloscope", "MDO3024", "Tektronix", f"{(ref + dt.timedelta(days=25)).isoformat()}T00:00:00Z", "SMT Line 2", "calibration.owner@example.com"],
        ["", "", "", "", "", "", ""],  # Intentional blank separator row to verify null-safe filter logic
        ["CAL-TRQ-208", "Digital Torque Screwdriver", "DTD-400", "Tohnichi", excel_serial(ref - dt.timedelta(days=2)), "Final Assembly Bay", "assembly.eng@example.com"],
        ["CAL-THM-311", "Environmental Thermal Chamber", "SH-642", "Espec", excel_serial(ref + dt.timedelta(days=90)), "Reliability Lab", "reliability.lead@example.com"],
        ["CAL-VER-402", "Digital Vernier Caliper", "CD-6-ASX", "Mitutoyo", excel_serial(ref + dt.timedelta(days=8)), "Incoming QC", ""],
    ]
    write_csv(TEMPLATES_DIR / "calibration-tracker-sample.csv", cal_headers, cal_rows)
    write_xlsx_with_table1(TEMPLATES_DIR / "calibration-tracker-sample.xlsx", "Calibration Master", cal_headers, cal_rows, date_cols={4})

    # 3. Supplier Scorecard Distribution
    sup_headers = ["Supplier ID", "Supplier Name", "Category", "Quality Score", "Delivery Score", "Overall Rating", "Review Month", "Recipient Email"]
    sup_rows = [
        ["SUP-101", "Apex Precision Components", "Mechanical Assemblies", 96, 94, "Preferred", ref.strftime("%b-%Y"), "procurement.lead@example.com"],
        ["SUP-104", "Nova Circuit Materials", "PCBs & Laminates", 91, 88, "Approved", ref.strftime("%b-%Y"), "procurement.lead@example.com"],
        ["SUP-112", "Vertex Packaging Systems", "ESD Packaging", 78, 82, "Needs Review", ref.strftime("%b-%Y"), "supplier.quality@example.com"],
        ["SUP-119", "Kestrel Passive Tech", "Passive Components", 94, 96, "Preferred", ref.strftime("%b-%Y"), ""],
    ]
    write_csv(TEMPLATES_DIR / "supplier-scorecard-sample.csv", sup_headers, sup_rows)
    write_xlsx_with_table1(TEMPLATES_DIR / "supplier-scorecard-sample.xlsx", "Supplier Scorecards", sup_headers, sup_rows)

    # 4. Skill Development Centre Training & Certification Tracker
    sdc_headers = ["Employee ID", "Trainee Role", "Module Name", "Assessment Type", "Due Date", "Completion Status", "Coordinator Email"]
    sdc_rows = [
        ["EMP-1001", "SMT Line Operator", "IPC-A-610 Visual Inspection", "Annual Recertification", excel_serial(ref + dt.timedelta(days=14)), "Pending", "sdc.coordinator@example.com"],
        ["EMP-1002", "Quality Inspector", "ESD Control & Grounding Audit", "Practical Assessment", f"{(ref - dt.timedelta(days=3)).isoformat()}T00:00:00Z", "Overdue", "sdc.coordinator@example.com"],
        ["EMP-1003", "Test Technician", "High-Voltage Safety Refresher", "Safety Certification", excel_serial(ref + dt.timedelta(days=10)), "Completed", "sdc.coordinator@example.com"],
        ["EMP-1004", "Assembly Technician", "Lead-Free Hand Soldering", "Skill Matrix Audit", excel_serial(ref + dt.timedelta(days=65)), "Scheduled", "line.supervisor@example.com"],
        ["EMP-1005", "Process Engineer", "5S & Lean Floor Compliance", "Internal Audit", excel_serial(ref + dt.timedelta(days=6)), "Pending", "line.supervisor@example.com"],
    ]
    write_csv(TEMPLATES_DIR / "sdc-training-sample.csv", sdc_headers, sdc_rows)
    write_xlsx_with_table1(TEMPLATES_DIR / "sdc-training-sample.xlsx", "SDC Training Tracker", sdc_headers, sdc_rows, date_cols={4})


if __name__ == "__main__":
    build_all()
    print("Generated sanitized sample CSV and XLSX workbooks in:", TEMPLATES_DIR)
