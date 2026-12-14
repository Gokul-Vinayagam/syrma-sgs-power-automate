"""Verification tests for workflow definitions, OOXML templates, and flow simulator."""

from __future__ import annotations

import datetime as dt
import re
import sys
import unittest
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT_DIR / "scripts"))

import simulate_flows as sf  # noqa: E402


class WorkflowValidationTests(unittest.TestCase):
    REF_UTC = dt.datetime(2026, 6, 1, 0, 30, tzinfo=dt.timezone.utc)

    def test_flow_definitions_valid_and_sanitized(self) -> None:
        self.assertEqual(sf.validate_flow_definitions(), [])

    def test_parse_iso_and_excel_serial_dates(self) -> None:
        # 46174 days after 1899-12-30 == 2026-06-01
        self.assertEqual(sf.parse_power_automate_date("46174"), dt.date(2026, 6, 1))
        self.assertEqual(sf.parse_power_automate_date("2026-06-15T00:00:00Z"), dt.date(2026, 6, 15))
        self.assertIsNone(sf.parse_power_automate_date(""))
        self.assertIsNone(sf.parse_power_automate_date(None))

    def test_qsp_flow_groups_by_recipient_and_skips_empty_email(self) -> None:
        rows = sf.read_xlsx_table(sf.TEMPLATES_DIR / "qsp-document-review-sample.xlsx")
        emails = sf.simulate_qsp_flow(rows, ref_utc=self.REF_UTC)
        by_rcpt = {m.recipient: m for m in emails}

        self.assertEqual(set(by_rcpt.keys()), {"qa.lead@example.com", "metrology.lead@example.com"})
        self.assertEqual(by_rcpt["qa.lead@example.com"].row_count, 2)
        self.assertEqual(by_rcpt["metrology.lead@example.com"].row_count, 2)
        self.assertIn("Overdue", by_rcpt["metrology.lead@example.com"].html_body)
        self.assertNotIn("QSP-PKG-019", "".join(m.html_body for m in emails))
        self.assertNotIn("QSP-ESD-012", "".join(m.html_body for m in emails))

    def test_calibration_flow_handles_special_headers_and_blank_separator_rows(self) -> None:
        rows = sf.read_xlsx_table(sf.TEMPLATES_DIR / "calibration-tracker-sample.xlsx")
        emails = sf.simulate_calibration_flow(rows, ref_utc=self.REF_UTC)
        by_rcpt = {m.recipient: m for m in emails}

        self.assertEqual(set(by_rcpt.keys()), {"calibration.owner@example.com", "assembly.eng@example.com"})
        self.assertEqual(by_rcpt["calibration.owner@example.com"].row_count, 2)
        self.assertIn("Equipment .No", by_rcpt["calibration.owner@example.com"].html_body)
        self.assertIn("Model.No", by_rcpt["calibration.owner@example.com"].html_body)
        self.assertIn("FLUKE-87V", by_rcpt["calibration.owner@example.com"].html_body)
        self.assertNotIn("CAL-THM-311", "".join(m.html_body for m in emails))
        self.assertNotIn("CAL-VER-402", "".join(m.html_body for m in emails))

    def test_empty_filter_terminates_cleanly_with_zero_emails(self) -> None:
        # Far-past reference date where nothing is due within 30 days
        past_utc = dt.datetime(2025, 1, 1, 0, 30, tzinfo=dt.timezone.utc)
        rows = sf.read_xlsx_table(sf.TEMPLATES_DIR / "qsp-document-review-sample.xlsx")
        self.assertEqual(sf.simulate_qsp_flow(rows, ref_utc=past_utc), [])

    def test_supplier_scorecard_groups_recipients(self) -> None:
        rows = sf.read_xlsx_table(sf.TEMPLATES_DIR / "supplier-scorecard-sample.xlsx")
        emails = sf.simulate_supplier_scorecard_flow(rows, ref_utc=self.REF_UTC)
        by_rcpt = {m.recipient: m for m in emails}
        self.assertEqual(set(by_rcpt.keys()), {"procurement.lead@example.com", "supplier.quality@example.com"})
        self.assertEqual(by_rcpt["procurement.lead@example.com"].row_count, 2)
        self.assertEqual(by_rcpt["supplier.quality@example.com"].row_count, 1)

    def test_sdc_flow_excludes_completed_records(self) -> None:
        rows = sf.read_xlsx_table(sf.TEMPLATES_DIR / "sdc-training-sample.xlsx")
        emails = sf.simulate_sdc_flow(rows, ref_utc=self.REF_UTC)
        by_rcpt = {m.recipient: m for m in emails}
        self.assertEqual(set(by_rcpt.keys()), {"sdc.coordinator@example.com", "line.supervisor@example.com"})
        self.assertEqual(by_rcpt["sdc.coordinator@example.com"].row_count, 2)
        self.assertNotIn("EMP-1003", by_rcpt["sdc.coordinator@example.com"].html_body)
        self.assertEqual(by_rcpt["line.supervisor@example.com"].row_count, 1)

    def test_repository_text_contains_no_confidential_patterns(self) -> None:
        forbidden = [
            "powerauto005",
            "gokulvinayagam123",
            "gokul.techster",
            "DocumentControlSystem@",
            "Master_List_of_Equipments",
            "MASTER LIST OF QSP",
            "9043242712",
            "noorfasla@",
        ]
        for path in ROOT_DIR.rglob("*"):
            if path.is_dir() or any(p in {".git", "__pycache__", "preview_output"} for p in path.parts):
                continue
            if path.suffix.lower() in {".png", ".pyc"} or path.name == "test_workflows.py":
                continue
            if path.suffix.lower() == ".xlsx":
                import zipfile
                with zipfile.ZipFile(path, "r") as zf:
                    text = "\n".join(zf.read(n).decode("utf-8", errors="ignore") for n in zf.namelist())
            else:
                text = path.read_text(encoding="utf-8", errors="ignore")
            for pattern in forbidden:
                self.assertNotIn(pattern.lower(), text.lower(), f"Confidential string '{pattern}' found in {path}")


if __name__ == "__main__":
    unittest.main()
