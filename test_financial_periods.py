"""Offline regression tests. All DART responses are synthetic; no network or mail."""
import json
import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

os.environ.setdefault("DART_API_KEY", "offline-placeholder")
os.environ.setdefault("TELEGRAM_BOT_TOKEN", "offline-placeholder")
os.environ.setdefault("TELEGRAM_CHAT_ID", "offline-placeholder")

import dart_monitor as monitor
from openpyxl import load_workbook
from report_archive import render_financial_table

NO_DATA = {"status": "013", "message": "no data"}
DATE = "20261116"
CORP = "00000001"


def filing(receipt="20261116000001", name="분기보고서 (2026.09)", corp=CORP):
    return {"corp_code": corp, "corp_name": "가상 기업", "stock_code": "123456",
            "rcept_no": receipt, "rcept_dt": DATE, "report_nm": name}


def response(receipt, code, year="2026", current=90, prior=60, previous_quarter=40,
             corp=CORP, current_annual="120", previous_annual="100"):
    rows = []
    for label, ids in monitor.ACCOUNT_MAP.items():
        rows.append({
            "rcept_no": receipt, "corp_code": corp, "reprt_code": code,
            "bsns_year": year, "sj_div": "IS", "account_id": ids[0],
            "account_nm": label, "thstrm_add_amount": str(current),
            "frmtrm_add_amount": "" if prior is None else str(prior),
            "frmtrm_q_amount": str(previous_quarter),
            "thstrm_amount": current_annual, "frmtrm_amount": previous_annual,
        })
    return {"status": "000", "list": rows}


class PeriodTests(unittest.TestCase):
    def collect(self, filings, financials, date=DATE):
        """Mock dart_get and call the real list -> finance -> selection path."""
        seen = []
        def fake_api(endpoint, params):
            seen.append((endpoint, dict(params)))
            if endpoint == "list":
                items = filings.get(params["pblntf_detail_ty"], [])
                return {"status": "000", "list": items, "total_count": str(len(items))} if items else NO_DATA
            key = (params["corp_code"], params["bsns_year"], params["reprt_code"], params["fs_div"])
            return financials.get(key, NO_DATA)
        with patch.object(monitor, "dart_get", side_effect=fake_api), patch.object(monitor.time, "sleep"):
            return monitor.collect_data(date), seen

    def test_q3_not_q1_even_with_other_receipt(self):
        report = filing()
        (df, base, count), calls = self.collect({"A003": [report]}, {
            (CORP, "2026", "11013", "CFS"): response("20260515000001", "11013", current=300),
            (CORP, "2026", "11014", "CFS"): response(report["rcept_no"], "11014"),
        })
        self.assertEqual((base, count, len(df)), (DATE, 1, 1))
        self.assertEqual(df.iloc[0]["보고서유형"], "분기보고서(3분기)")
        self.assertEqual(df.iloc[0]["매출액_당기"], 90)
        self.assertEqual(df.attrs["audit"][0]["접수번호"], report["rcept_no"])
        self.assertNotIn("A004", [p["pblntf_detail_ty"] for ep,p in calls if ep == "list"])

    def test_q1_same_category(self):
        report = filing("20260515000001", "분기보고서 (2026.03)")
        (df, _, _), _ = self.collect({"A003": [report]}, {
            (CORP, "2026", "11013", "CFS"): response(report["rcept_no"], "11013")
        })
        self.assertEqual(df.iloc[0]["보고서유형"], "분기보고서(1분기)")

    def test_amended_q3_uses_period_year_not_receipt_year(self):
        report = filing("20261116000002", "[기재정정]분기보고서 (2025.09)")
        (df, _, _), _ = self.collect({"A003": [report]}, {
            (CORP, "2025", "11014", "CFS"): response(report["rcept_no"], "11014", "2025")
        })
        self.assertEqual(df.iloc[0]["기준연도"], "2025")
        self.assertEqual(df.attrs["audit"][0]["공시명"], report["report_nm"])

    def test_non_december_fiscal_year_verified_not_calendar_month(self):
        # September is Q1 of a June year-end company; fiscal year could be 2027.
        report = filing()
        (df, _, _), _ = self.collect({"A003": [report]}, {
            (CORP, "2026", "11014", "CFS"): response("20250615000001", "11014"),
            (CORP, "2027", "11013", "CFS"): response(report["rcept_no"], "11013", "2027"),
        })
        self.assertEqual(df.iloc[0]["보고서유형"], "분기보고서(1분기)")
        self.assertEqual(df.iloc[0]["기준연도"], "2027")

    def test_annual_previous_year_and_annual_amounts(self):
        report = filing(name="사업보고서 (2025.12)")
        (df, _, _), _ = self.collect({"A001": [report]}, {
            (CORP, "2025", "11011", "CFS"): response(report["rcept_no"], "11011", "2025", current=1, prior=None)
        })
        self.assertEqual(df.iloc[0]["기준연도"], "2025")
        self.assertEqual(df.iloc[0]["매출액_당기"], 120)
        self.assertEqual(df.iloc[0]["매출액_전년동기"], 100)

    def test_half_year_uses_cumulative_and_ofs(self):
        report = filing(name="반기보고서 (2026.06)")
        (df, _, _), _ = self.collect({"A002": [report]}, {
            (CORP, "2026", "11012", "OFS"): response(report["rcept_no"], "11012", prior=80)
        })
        self.assertEqual(df.iloc[0]["매출액_전년동기"], 80)
        self.assertEqual(df.iloc[0]["재무제표구분"], "별도")

    def test_missing_prior_cumulative_is_not_growth(self):
        report = filing()
        (df, _, _), _ = self.collect({"A003": [report]}, {
            (CORP, "2026", "11014", "CFS"): response(report["rcept_no"], "11014", prior=None)
        })
        self.assertTrue(df.empty)
        self.assertEqual(df.attrs["audit"][0]["판정"], "검토 필요")
        self.assertIn("금액 누락", df.attrs["audit"][0]["사유"])

    def test_same_period_can_fail_growth(self):
        report = filing()
        (df, _, _), _ = self.collect({"A003": [report]}, {
            (CORP, "2026", "11014", "CFS"): response(report["rcept_no"], "11014", prior=100)
        })
        self.assertTrue(df.empty)
        self.assertEqual(df.attrs["audit"][0]["판정"], "조건 미충족")

    def test_wrong_receipt_not_admitted(self):
        report = filing()
        (df, _, _), _ = self.collect({"A003": [report]}, {
            (CORP, "2026", "11013", "CFS"): response("20260515000001", "11013"),
            (CORP, "2026", "11014", "CFS"): response("20261116000009", "11014"),
        })
        self.assertTrue(df.empty)
        self.assertEqual(df.attrs["audit"][0]["판정"], "검토 필요")

    def test_mixed_receipt_rows_rejected(self):
        report = filing()
        data = response(report["rcept_no"], "11014")
        data["list"][1]["rcept_no"] = "20261116000009"
        (df, _, _), _ = self.collect({"A003": [report]}, {(CORP,"2026","11014","CFS"):data})
        self.assertTrue(df.empty)

    def test_unknown_report_date_never_queries_financials(self):
        report = filing(name="분기보고서")
        (df, _, _), calls = self.collect({"A003": [report]}, {})
        self.assertTrue(df.empty)
        self.assertEqual(df.attrs["audit"][0]["판정"], "검토 필요")
        self.assertFalse(any(ep != "list" for ep, _ in calls))

    def test_dedup_exact_receipt_only(self):
        report = filing()
        correction = filing("20261116000002", "[기재정정]분기보고서 (2026.09)")
        (df, _, count), _ = self.collect({"A003": [report, report, correction]}, {
            (CORP, "2026", "11014", "CFS"): response(correction["rcept_no"], "11014")
        })
        self.assertEqual((len(df), count), (1, 2))
        self.assertEqual([r["판정"] for r in df.attrs["audit"]], ["검토 필요", "조건 충족"])

    def test_explicit_date_never_backtracks(self):
        (df, base, count), calls = self.collect({}, {})
        self.assertTrue(df.empty)
        self.assertEqual((base, count), (DATE, 0))
        self.assertTrue(all(p["bgn_de"] == DATE and p["end_de"] == DATE for _,p in calls))
        self.assertEqual(len(calls), 3)

    def test_api_error_not_no_disclosures(self):
        with patch.object(monitor, "dart_get", return_value=None):
            with self.assertRaisesRegex(RuntimeError, "공시 목록 조회 실패"):
                monitor.get_recent_disclosures(DATE)

    def test_dart_status_013_returns_immediately(self):
        with patch.object(monitor.requests, "get") as get:
            get.return_value.json.return_value = NO_DATA
            self.assertEqual(monitor.dart_get("list", {}), NO_DATA)
            get.assert_called_once()

    def test_cli_dry_run_no_outbound_and_workbook_compatible(self):
        report = filing()
        from unittest.mock import Mock

        def simulated_http(url, params, **kwargs):
            if url.endswith("/list.json"):
                records = [report] if params["pblntf_detail_ty"] == "A003" else []
                data = {"status":"000","list":records,"total_count":len(records)} if records else NO_DATA
            elif url.endswith("/fnlttSinglAcntAll.json") and params["reprt_code"] == "11014":
                data = response(report["rcept_no"], "11014")
            else:
                data = NO_DATA
            result = Mock()
            result.json.return_value = data
            return result

        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp)
            with patch.object(monitor.requests,"get",side_effect=simulated_http) as get, \
                 patch.object(monitor,"send_message") as tg, patch.object(monitor,"send_file") as tf, \
                 patch.object(monitor,"send_email") as email, patch.object(monitor,"archive_report") as archive, \
                 patch.object(monitor.requests,"post") as post, patch.object(monitor.time,"sleep"):
                monitor.cli(["--dry-run","--date",DATE,"--output-dir",str(out)])
                for mock in (tg,tf,email,archive,post):
                    mock.assert_not_called()
                self.assertEqual(get.call_count, 4)
                with self.assertRaises(FileExistsError):
                    monitor.cli(["--dry-run","--date",DATE,"--output-dir",str(out)])
                self.assertEqual(get.call_count, 4)
            record = json.loads((out/f"review_{DATE}.json").read_text())
            self.assertEqual(record["audit"][0]["접수번호"], report["rcept_no"])
            path = out/f"review_{DATE}.xlsx"
            wb = load_workbook(path,read_only=True)
            try:
                self.assertEqual(wb["증가 기업 목록"].max_column, 15)
                self.assertEqual(wb["조회 검증"]["D2"].value, report["rcept_no"])
            finally:
                wb.close()
            self.assertIn("분기보고서(3분기)", render_financial_table(path, DATE))


if __name__ == "__main__":
    unittest.main()
