"""Unit and integration tests for check_contract_status.py."""

from __future__ import annotations

import csv
import io
import json
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest.mock import patch

import openpyxl

import check_contract_status as ccs


class TestCheckContractStatus(unittest.TestCase):
    def test_extract_contract_detail_fields_from_detail_array(self) -> None:
        sample = {
            "code": "00000",
            "message": "Success",
            "data": {
                "detail": [
                    {"label": "Tanggal PPD", "value": "6 May 2026"},
                    {"label": "Nomor PK", "value": "041126111927"},
                    {"label": "Sisa Tenor", "value": "11 Bulan"},
                    {"label": "Sisa Hutang", "value": "Rp 9.054.860"},
                    {"label": "Status Kontrak", "value": "Aktif"},
                    {"label": "Status Pinjaman", "value": "NORMAL"},
                ]
            },
        }
        fields = ccs.extract_contract_detail_fields(sample)
        self.assertEqual(
            fields,
            {
                "Status Kontrak": "Aktif",
                "Status Pinjaman": "NORMAL",
                "Sisa Hutang": "Rp 9.054.860",
                "Sisa Tenor": "11 Bulan",
                "Tanggal PPD": "6 May 2026",
            },
        )

    def test_extract_contract_detail_fields_missing_or_direct_keys(self) -> None:
        direct = {
            "data": {
                "statusKontrak": "Lunas",
                "statusPinjaman": "CLOSE",
                "sisaHutang": "Rp 0",
                "sisaTenor": "0 Bulan",
                "tanggalPpd": "30 Dec 2023",
            }
        }
        self.assertEqual(
            ccs.extract_contract_detail_fields(direct),
            {
                "Status Kontrak": "Lunas",
                "Status Pinjaman": "CLOSE",
                "Sisa Hutang": "Rp 0",
                "Sisa Tenor": "0 Bulan",
                "Tanggal PPD": "30 Dec 2023",
            },
        )
        self.assertEqual(
            ccs.extract_contract_detail_fields({"data": None}),
            {f: "" for f in ccs.STATUS_DETAIL_FIELDS},
        )

    def test_single_cont_no_outputs_json_with_all_5_fields(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            mock_dir = Path(tmp)
            (mock_dir / "041126111927.json").write_text(
                json.dumps(
                    {
                        "data": {
                            "detail": [
                                {"label": "Tanggal PPD", "value": "6 May 2026"},
                                {"label": "Sisa Tenor", "value": "11 Bulan"},
                                {"label": "Sisa Hutang", "value": "Rp 9.054.860"},
                                {"label": "Status Kontrak", "value": "Aktif"},
                                {"label": "Status Pinjaman", "value": "NORMAL"},
                            ]
                        }
                    }
                ),
                encoding="utf-8",
            )
            buf = io.StringIO()
            with redirect_stdout(buf):
                rc = ccs.main(["-c", "041126111927", "--mock-dir", str(mock_dir)])

            self.assertEqual(rc, 0)
            out = json.loads(buf.getvalue())
            self.assertEqual(out["CONT_NO"], "041126111927")
            self.assertEqual(out["Status Kontrak"], "Aktif")
            self.assertEqual(out["Status Pinjaman"], "NORMAL")
            self.assertEqual(out["Sisa Hutang"], "Rp 9.054.860")
            self.assertEqual(out["Sisa Tenor"], "11 Bulan")
            self.assertEqual(out["Tanggal PPD"], "6 May 2026")

    def test_batch_xlsx_updates_existing_5_columns_and_deduplicates(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            in_xlsx = tmp_dir / "in.xlsx"
            out_xlsx = tmp_dir / "out.xlsx"
            json_out = tmp_dir / "summary.json"

            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(["CONT_NO", *ccs.STATUS_DETAIL_FIELDS])
            ws.append(["041126111927", None, None, None, None, None])
            ws.append(["041126111927", None, None, None, None, None])
            ws.append(["630123120118", None, None, None, None, None])
            for r in (2, 3, 4):
                ws.cell(row=r, column=1).number_format = "@"
            wb.save(in_xlsx)

            called: list[str] = []

            def fake_call(**kwargs) -> ccs.ContractStatusResult:
                cont = kwargs["cont_no"]
                called.append(cont)
                if cont == "041126111927":
                    return ccs.ContractStatusResult(
                        cont,
                        True,
                        200,
                        {
                            "Status Kontrak": "Aktif",
                            "Status Pinjaman": "NORMAL",
                            "Sisa Hutang": "Rp 9.054.860",
                            "Sisa Tenor": "11 Bulan",
                            "Tanggal PPD": "6 May 2026",
                        },
                    )
                return ccs.ContractStatusResult(
                    cont,
                    True,
                    200,
                    {
                        "Status Kontrak": "Aktif",
                        "Status Pinjaman": "NORMAL",
                        "Sisa Hutang": "Rp 0",
                        "Sisa Tenor": "0 Bulan",
                        "Tanggal PPD": "30 Dec 2023",
                    },
                )

            with patch.object(ccs, "load_dotenv", return_value={}), patch.object(
                ccs, "login_with_curl", return_value=(True, "tok", {}, "")
            ), patch.object(ccs, "call_status_api_with_curl", side_effect=fake_call):
                rc = ccs.main(
                    [
                        "-i",
                        str(in_xlsx),
                        "-o",
                        str(out_xlsx),
                        "--json-output",
                        str(json_out),
                        "--username",
                        "u",
                        "--password",
                        "p",
                        "--workers",
                        "1",
                    ]
                )

            self.assertEqual(rc, 0)
            self.assertEqual(called, ["041126111927", "630123120118"])

            out_wb = openpyxl.load_workbook(out_xlsx)
            out_ws = out_wb.active
            headers = [out_ws.cell(row=1, column=c).value for c in range(1, 7)]
            self.assertEqual(headers, ["CONT_NO", *ccs.STATUS_DETAIL_FIELDS])
            row2 = [out_ws.cell(row=2, column=c).value for c in range(1, 7)]
            self.assertEqual(row2, ["041126111927", "Aktif", "NORMAL", "Rp 9.054.860", "11 Bulan", "6 May 2026"])
            row4 = [out_ws.cell(row=4, column=c).value for c in range(1, 7)]
            self.assertEqual(row4, ["630123120118", "Aktif", "NORMAL", "Rp 0", "0 Bulan", "30 Dec 2023"])

            summary = json.loads(json_out.read_text(encoding="utf-8"))
            self.assertEqual(len(summary), 3)
            self.assertEqual(summary[0]["Sisa Hutang"], "Rp 9.054.860")

    def test_batch_csv_appends_missing_columns_and_handles_error(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            in_csv = tmp_dir / "in.csv"
            out_csv = tmp_dir / "out.csv"
            in_csv.write_text("CONT_NO\n041126111927\n", encoding="utf-8")

            err_res = ccs.ContractStatusResult(
                "041126111927",
                False,
                500,
                {f: "" for f in ccs.STATUS_DETAIL_FIELDS},
                error="HTTP 500 Server Error",
            )
            with patch.object(ccs, "load_dotenv", return_value={}), patch.object(
                ccs, "call_status_api_with_curl", return_value=err_res
            ):
                rc = ccs.main(["-i", str(in_csv), "-o", str(out_csv), "--token", "tok"])

            self.assertEqual(rc, 0)
            with out_csv.open("r", encoding="utf-8", newline="") as f:
                rows = list(csv.reader(f))
            self.assertEqual(rows[0], ["CONT_NO", *ccs.STATUS_DETAIL_FIELDS])
            for col_idx in range(1, 6):
                self.assertTrue(rows[1][col_idx].startswith("ERROR:"))

    def test_is_funding_false_uses_initial_response_only(self) -> None:
        called_urls: list[str] = []

        def fake_run_curl(cmd: list[str], retries: int = 2):
            url = cmd[cmd.index("POST") + 1]
            called_urls.append(url)
            return (
                True,
                200,
                {
                    "data": {
                        "isFunding": False,
                        "detail": [
                            {"label": "Status Kontrak", "value": "Aktif"},
                            {"label": "Status Pinjaman", "value": "NORMAL"},
                            {"label": "Sisa Hutang", "value": "Rp 9.054.860"},
                            {"label": "Sisa Tenor", "value": "11 Bulan"},
                            {"label": "Tanggal PPD", "value": "6 May 2026"},
                        ],
                    }
                },
                "",
            )

        with patch.object(ccs, "_run_curl_json", side_effect=fake_run_curl):
            res = ccs.call_status_api_with_curl(
                cont_no="041126111927",
                curl_bin="curl.exe",
                api_url=ccs.DEFAULT_API_URL,
                token="tok",
            )

        self.assertTrue(res.ok)
        self.assertEqual(called_urls, [ccs.DEFAULT_API_URL])
        self.assertFalse(res.is_funding)
        self.assertEqual(res.contract_type, "JF")
        self.assertEqual(res.fields["Sisa Hutang"], "Rp 9.054.860")

    def test_is_funding_true_rehits_funding_endpoint_and_maps_os_pembiayaan(self) -> None:
        called_urls: list[str] = []

        def fake_run_curl(cmd: list[str], retries: int = 2):
            url = cmd[cmd.index("POST") + 1]
            called_urls.append(url)
            if url == ccs.DEFAULT_API_URL:
                return (
                    True,
                    200,
                    {
                        "data": {
                            "isFunding": True,
                            "detail": [
                                {"label": "Status Kontrak", "value": "Aktif"},
                                {"label": "Status Pinjaman", "value": "OLD"},
                            ],
                        }
                    },
                    "",
                )
            return (
                True,
                200,
                {
                    "data": {
                        "isFunding": True,
                        "detail": [
                            {"label": "Status Kontrak", "value": "Aktif"},
                            {"label": "Status Pinjaman", "value": "WO REGULER"},
                            {"label": "OS Pembiayaan", "value": "Rp 1.250.000"},
                            {"label": "Sisa Tenor", "value": "3"},
                            {"label": "Tanggal PPD", "value": "23 Jan 2025"},
                        ],
                        "list": {
                            "contractualFlow": [
                                {"installmentNumber": 1, "installmentStatus": "PAID"},
                                {"installmentNumber": 2, "installmentStatus": "UNPAID"},
                            ]
                        },
                    }
                },
                "",
            )

        with patch.object(ccs, "_run_curl_json", side_effect=fake_run_curl):
            res = ccs.call_status_api_with_curl(
                cont_no="070325410460",
                curl_bin="curl.exe",
                api_url=ccs.DEFAULT_API_URL,
                token="tok",
            )

        self.assertTrue(res.ok)
        self.assertEqual(called_urls, [ccs.DEFAULT_API_URL, ccs.DEFAULT_FUNDING_API_URL])
        self.assertTrue(res.is_funding)
        self.assertEqual(res.contract_type, "Funding")
        self.assertEqual(res.source_url, ccs.DEFAULT_FUNDING_API_URL)
        self.assertEqual(res.fields["Status Pinjaman"], "WO REGULER")
        self.assertEqual(res.fields["Sisa Hutang"], "Rp 1.250.000")
        self.assertEqual(res.fields["Sisa Tenor"], "3")
        out_json = res.to_output_dict()
        self.assertEqual(out_json["OS Pembiayaan"], "Rp 1.250.000")
        self.assertEqual(len(out_json["contractualFlow"]), 2)
        self.assertEqual(out_json["contractualFlow"][0]["installmentStatus"], "PAID")


if __name__ == "__main__":
    unittest.main()
