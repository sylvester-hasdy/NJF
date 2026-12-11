"""Unit and integration tests for check_contracts.py."""

from __future__ import annotations

import csv
import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import openpyxl

import check_contracts as cc


class TestCheckContracts(unittest.TestCase):
    def test_build_payload_matches_spec(self) -> None:
        payload = cc.build_payload("041126111927")
        self.assertEqual(
            payload,
            {
                "filter": [
                    {
                        "fieldName": "d.CONT_NO",
                        "value": "041126111927",
                        "dataType": "STRING",
                        "operation": "EQUALS",
                    }
                ]
            },
        )

    def test_extract_installment_numbers_various_shapes(self) -> None:
        nested = {
            "status": 200,
            "data": {
                "content": [
                    {
                        "contNo": "041126111927",
                        "contractualFlow": [
                            {"installmentNumber": 1},
                            {"installmentNumber": "07"},
                            {"installmentNumber": 34.0},
                        ],
                    }
                ]
            },
        }
        self.assertEqual(cc.extract_installment_numbers(nested), {"1", "7", "34"})

        direct = {"data": {"contractualFlow": [{"installmentNumber": 12}]}}
        self.assertEqual(cc.extract_installment_numbers(direct), {"12"})
        self.assertEqual(cc.extract_installment_numbers({"data": None}), set())

    def test_determine_status(self) -> None:
        ok_res = cc.ApiResult(
            cont_no="041126111927",
            ok=True,
            http_code=200,
            installment_numbers=frozenset({"7", "8"}),
        )
        self.assertEqual(cc.determine_status("7", ok_res), "double")
        self.assertEqual(cc.determine_status("07", ok_res), "double")
        self.assertEqual(cc.determine_status("9", ok_res), "tidak di temukan")

        err_res = cc.ApiResult(
            cont_no="041126111927",
            ok=False,
            http_code=401,
            installment_numbers=frozenset(),
            error="HTTP 401 Unauthorized",
        )
        self.assertTrue(cc.determine_status("7", err_res).startswith("ERROR:"))

    def test_xlsx_update_preserves_leading_zeros_and_deduplicates_api_calls(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            in_xlsx = tmp_dir / "in.xlsx"
            out_xlsx = tmp_dir / "out.xlsx"

            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(["CONT_NO", "SCHD NO"])
            ws.append(["041126111927", 7])
            ws.append(["041126111927", 99])
            ws.append(["630123120118", 34])
            ws.cell(row=2, column=1).number_format = "@"
            ws.cell(row=3, column=1).number_format = "@"
            ws.cell(row=4, column=1).number_format = "@"
            wb.save(in_xlsx)

            called_conts: list[str] = []

            def fake_curl(**kwargs) -> cc.ApiResult:
                cont = kwargs["cont_no"]
                called_conts.append(cont)
                if cont == "041126111927":
                    return cc.ApiResult(cont, True, 200, frozenset({"7"}))
                return cc.ApiResult(cont, True, 200, frozenset())

            with patch.object(cc, "call_api_with_curl", side_effect=fake_curl):
                exit_code = cc.main(["-i", str(in_xlsx), "-o", str(out_xlsx), "--workers", "1"])

            self.assertEqual(exit_code, 0)
            self.assertEqual(called_conts, ["041126111927", "630123120118"])

            out_wb = openpyxl.load_workbook(out_xlsx)
            out_ws = out_wb.active
            self.assertEqual(out_ws["C1"].value, "STATUS")
            self.assertEqual(out_ws["A2"].value, "041126111927")
            self.assertEqual(out_ws["C2"].value, "double")
            self.assertEqual(out_ws["C3"].value, "tidak di temukan")
            self.assertEqual(out_ws["C4"].value, "tidak di temukan")

    def test_csv_with_mock_dir(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            in_csv = tmp_dir / "in.csv"
            out_csv = tmp_dir / "out.csv"
            mock_dir = tmp_dir / "mocks"
            mock_dir.mkdir()

            in_csv.write_text("CONT_NO,SCHD NO\n041126111927,7\n041126111927,10\n", encoding="utf-8")
            (mock_dir / "041126111927.json").write_text(
                json.dumps({"data": {"contractualFlow": [{"installmentNumber": 7}]}}),
                encoding="utf-8",
            )

            exit_code = cc.main(["-i", str(in_csv), "-o", str(out_csv), "--mock-dir", str(mock_dir)])
            self.assertEqual(exit_code, 0)

            with out_csv.open("r", encoding="utf-8", newline="") as f:
                rows = list(csv.reader(f))
            self.assertEqual(rows[0], ["CONT_NO", "SCHD NO", "STATUS"])
            self.assertEqual(rows[1], ["041126111927", "7", "double"])
            self.assertEqual(rows[2], ["041126111927", "10", "tidak di temukan"])

    def test_build_curl_command_normalizes_bearer_prefix(self) -> None:
        cmd1 = cc.build_curl_command("curl.exe", cc.DEFAULT_API_URL, cc.build_payload("041126111927"), token="abc123")
        cmd2 = cc.build_curl_command("curl.exe", cc.DEFAULT_API_URL, cc.build_payload("041126111927"), token="Bearer abc123")
        # Token dikirim lewat stdin (curl -K -), TIDAK lewat argumen proses.
        for cmd in (cmd1, cmd2):
            self.assertIn('header = "Authorization: Bearer abc123"', cmd.stdin_config)
            self.assertNotIn("abc123", "\n".join(cmd))

    def test_is_funding_true_rehits_funding_url(self) -> None:
        called_urls: list[str] = []

        def fake_run_curl(cmd: list[str], retries: int = 2):
            url = cmd[cmd.index("POST") + 1]
            called_urls.append(url)
            if url == cc.DEFAULT_API_URL:
                return True, 200, {"data": {"isFunding": True, "list": {"contractualFlow": []}}}, ""
            return True, 200, {"data": {"isFunding": True, "list": {"contractualFlow": [{"installmentNumber": 5}]}}}, ""

        with patch.object(cc, "_run_curl_json", side_effect=fake_run_curl):
            res = cc.call_api_with_curl("070325410460", "curl.exe", cc.DEFAULT_API_URL, token="tok")

        self.assertTrue(res.ok)
        self.assertEqual(called_urls, [cc.DEFAULT_API_URL, cc.DEFAULT_FUNDING_API_URL])
        self.assertTrue(res.is_funding)
        self.assertEqual(res.installment_numbers, frozenset({"5"}))


if __name__ == "__main__":
    unittest.main()

