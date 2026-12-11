"""Unit and integration tests for check_skip_paid.py (program ke-3: cek Skip Angsuran)."""

from __future__ import annotations

import csv
import io
import json
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from typing import Any

import openpyxl

import check_contract_status as ccs
import check_skip_paid as csp


def make_flow(total: int, unpaid: tuple[int, ...] = (), version: int = 1) -> list[dict[str, Any]]:
    """Bangun contractualFlow sintetis: semua PAID kecuali nomor di `unpaid`."""
    flow: list[dict[str, Any]] = []
    for n in range(1, total + 1):
        paid = n not in unpaid
        flow.append(
            {
                "installmentNumber": n,
                "installmentDate": f"2025-{(n % 12) + 1:02d}-04",
                "installmentStatus": "PAID" if paid else "UNPAID",
                "version": version,
                "trxDate": "2025-01-01" if paid else None,
            }
        )
    return flow


def write_mock(
    mock_dir: Path,
    cont_no: str,
    flow: list[dict[str, Any]],
    funding: bool = False,
    os_value: str = "",
) -> None:
    detail: list[dict[str, str]] = [{"label": "Status Kontrak", "value": "Aktif"}]
    if funding:
        detail.append({"label": "OS Pembiayaan", "value": os_value})
    payload = {
        "code": "00000",
        "data": {"isFunding": funding, "detail": detail, "contractualFlow": flow},
    }
    (mock_dir / f"{cont_no}.json").write_text(json.dumps(payload), encoding="utf-8")


class TestAnalyzeSkipPaid(unittest.TestCase):
    def test_contoh_user_angsuran_8_skip_terakhir_11(self) -> None:
        # 010425428951: angsuran terakhir terbayar 11, angsuran 8 belum terbayar.
        res = csp.analyze_skip_paid(make_flow(12, unpaid=(8, 12)))
        self.assertEqual(res.status, csp.STATUS_SKIP)
        self.assertEqual(res.skipped, (8,))
        self.assertEqual(res.last_paid, 11)

    def test_banyak_angsuran_skip(self) -> None:
        res = csp.analyze_skip_paid(make_flow(10, unpaid=(3, 5, 7, 8, 9, 10)))
        self.assertEqual(res.status, csp.STATUS_SKIP)
        self.assertEqual(res.skipped, (3, 5))
        self.assertEqual(res.last_paid, 6)

    def test_tanpa_skip_semua_unpaid_setelah_terakhir_bayar(self) -> None:
        res = csp.analyze_skip_paid(make_flow(12, unpaid=tuple(range(5, 13))))
        self.assertEqual(res.status, csp.STATUS_NO_SKIP)
        self.assertEqual(res.skipped, ())
        self.assertEqual(res.last_paid, 4)

    def test_lunas_semua_paid_bukan_skip(self) -> None:
        res = csp.analyze_skip_paid(make_flow(6))
        self.assertEqual(res.status, csp.STATUS_NO_SKIP)
        self.assertEqual(res.last_paid, 6)

    def test_belum_ada_pembayaran(self) -> None:
        res = csp.analyze_skip_paid(make_flow(6, unpaid=tuple(range(1, 7))))
        self.assertEqual(res.status, csp.STATUS_NO_PAYMENT)
        self.assertEqual(res.skipped, ())
        self.assertIsNone(res.last_paid)

    def test_flow_kosong_tidak_ditemukan(self) -> None:
        for empty in ([], (), None):
            res = csp.analyze_skip_paid(empty)  # type: ignore[arg-type]
            self.assertEqual(res.status, ccs.STATUS_NOT_FOUND)
            self.assertEqual(res.skipped, ())
            self.assertIsNone(res.last_paid)

    def test_status_non_paid_selain_unpaid_tetap_dihitung_skip(self) -> None:
        flow = make_flow(5)
        flow[1]["installmentStatus"] = "OVERDUE"
        flow[2]["installmentStatus"] = None
        res = csp.analyze_skip_paid(flow)
        self.assertEqual(res.skipped, (2, 3))
        self.assertEqual(res.last_paid, 5)

    def test_status_paid_tidak_peka_huruf_dan_spasi(self) -> None:
        flow = make_flow(4, unpaid=(2, 3, 4))
        flow[3]["installmentStatus"] = " paid "
        res = csp.analyze_skip_paid(flow)
        self.assertEqual(res.last_paid, 4)
        self.assertEqual(res.skipped, (2, 3))

    def test_nomor_angsuran_string_dan_item_rusak_diabaikan(self) -> None:
        flow: list[Any] = [
            {"installmentNumber": "01", "installmentStatus": "PAID"},
            {"installmentNumber": "2", "installmentStatus": "UNPAID"},
            {"installmentNumber": 3.0, "installmentStatus": "PAID"},
            {"installmentNumber": None, "installmentStatus": "PAID"},
            {"installmentNumber": "abc", "installmentStatus": "PAID"},
            "bukan dict",
            None,
        ]
        res = csp.analyze_skip_paid(flow)
        self.assertEqual(res.skipped, (2,))
        self.assertEqual(res.last_paid, 3)

    def test_urutan_flow_tidak_berpengaruh(self) -> None:
        flow = make_flow(12, unpaid=(8, 12))
        flow.reverse()
        res = csp.analyze_skip_paid(flow)
        self.assertEqual(res.skipped, (8,))
        self.assertEqual(res.last_paid, 11)

    def test_version_tertinggi_per_angsuran_yang_dipakai(self) -> None:
        # Angsuran 8: v1 UNPAID lalu v2 PAID -> tidak skip.
        flow = make_flow(11, unpaid=(8,))
        flow.append({"installmentNumber": 8, "installmentStatus": "PAID", "version": 2})
        res = csp.analyze_skip_paid(flow)
        self.assertEqual(res.status, csp.STATUS_NO_SKIP)
        self.assertEqual(res.last_paid, 11)

        # Angsuran 8: v1 PAID lalu v2 UNPAID -> skip.
        flow2 = make_flow(11)
        flow2.append({"installmentNumber": 8, "installmentStatus": "UNPAID", "version": 2})
        res2 = csp.analyze_skip_paid(flow2)
        self.assertEqual(res2.status, csp.STATUS_SKIP)
        self.assertEqual(res2.skipped, (8,))


class TestBuildSkipRowValues(unittest.TestCase):
    def _result(self, flow: list[dict[str, Any]], is_funding: bool | None, sisa: str = "") -> ccs.ContractStatusResult:
        fields = {f: "" for f in ccs.STATUS_DETAIL_FIELDS}
        fields["Sisa Hutang"] = sisa
        return ccs.ContractStatusResult(
            cont_no="X",
            ok=True,
            http_code=200,
            fields=fields,
            is_funding=is_funding,
            contractual_flow=tuple(flow),
        )

    def test_jf_os_pembiayaan_kosong_dan_skip_satu_berupa_angka(self) -> None:
        row = csp.build_skip_row_values(self._result(make_flow(12, unpaid=(8, 12)), False, "Rp 90.917.939"))
        self.assertEqual(
            row,
            {
                "Status": "Skip Angsuran",
                "OS Pembiayaan": None,
                "Angsuran ke Skip": 8,
                "Angsuran Terakhir": 11,
            },
        )

    def test_funding_mengisi_os_pembiayaan(self) -> None:
        row = csp.build_skip_row_values(self._result(make_flow(12, unpaid=(8, 12)), True, "Rp 4.681.731"))
        self.assertEqual(row["OS Pembiayaan"], "Rp 4.681.731")
        self.assertEqual(row["Status"], "Skip Angsuran")

    def test_banyak_skip_digabung_koma(self) -> None:
        row = csp.build_skip_row_values(self._result(make_flow(10, unpaid=(3, 5, 7, 8, 9, 10)), False))
        self.assertEqual(row["Angsuran ke Skip"], "3, 5")
        self.assertEqual(row["Angsuran Terakhir"], 6)

    def test_tanpa_skip_kolom_skip_kosong(self) -> None:
        row = csp.build_skip_row_values(self._result(make_flow(6, unpaid=(5, 6)), False))
        self.assertEqual(row["Status"], csp.STATUS_NO_SKIP)
        self.assertIsNone(row["Angsuran ke Skip"])
        self.assertEqual(row["Angsuran Terakhir"], 4)

    def test_error_api(self) -> None:
        res = ccs.ContractStatusResult(
            cont_no="X",
            ok=False,
            http_code=500,
            fields={f: "" for f in ccs.STATUS_DETAIL_FIELDS},
            error="HTTP 500 boom",
        )
        row = csp.build_skip_row_values(res)
        self.assertEqual(row["Status"], "ERROR: HTTP 500 boom")
        self.assertIsNone(row["OS Pembiayaan"])
        self.assertIsNone(row["Angsuran ke Skip"])
        self.assertIsNone(row["Angsuran Terakhir"])


class TestFindSkipColumns(unittest.TestCase):
    def test_header_template_dikenali(self) -> None:
        cont_idx, cols = csp.find_skip_columns(
            ["CONT_NO", "Status", "OS Pembiayaan", "Angsuran ke Skip", "Angsuran Terakhir"]
        )
        self.assertEqual(cont_idx, 0)
        self.assertEqual(
            cols,
            {"Status": 1, "OS Pembiayaan": 2, "Angsuran ke Skip": 3, "Angsuran Terakhir": 4},
        )

    def test_header_longgar_dan_kolom_belum_ada(self) -> None:
        cont_idx, cols = csp.find_skip_columns(["cont no", "STATUS", "angsuran_terakhir"])
        self.assertEqual(cont_idx, 0)
        self.assertEqual(cols["Status"], 1)
        self.assertEqual(cols["Angsuran Terakhir"], 2)
        self.assertIsNone(cols["OS Pembiayaan"])
        self.assertIsNone(cols["Angsuran ke Skip"])

    def test_tanpa_cont_no_error(self) -> None:
        with self.assertRaises(ValueError):
            csp.find_skip_columns(["A", "B"])


class TestBatchEndToEnd(unittest.TestCase):
    def test_xlsx_template_user_jf_funding_dan_error(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            mock_dir = tmp_dir / "mock"
            mock_dir.mkdir()
            write_mock(mock_dir, "010425428951", make_flow(12, unpaid=(8, 12)))
            write_mock(mock_dir, "080226413717", make_flow(12, unpaid=(6, 10, 11, 12)), True, "Rp 4.681.731")
            write_mock(mock_dir, "999900000001", make_flow(12, unpaid=tuple(range(4, 13))))
            # 111111111111 sengaja tidak punya file mock -> error

            in_xlsx = tmp_dir / "3.check.xlsx"
            out_xlsx = tmp_dir / "out.xlsx"
            json_out = tmp_dir / "ringkasan.json"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(["CONT_NO", "Status", "OS Pembiayaan", "Angsuran ke Skip", "Angsuran Terakhir"])
            ws.append(["010425428951", "lama", "lama", "lama", "lama"])
            ws.append(["080226413717", None, None, None, None])
            ws.append(["999900000001", None, None, None, None])
            ws.append(["111111111111", None, None, None, None])
            ws.append(["010425428951", None, None, None, None])  # duplikat CONT_NO
            wb.save(in_xlsx)

            buf = io.StringIO()
            with redirect_stdout(buf):
                rc = csp.main(
                    ["-i", str(in_xlsx), "-o", str(out_xlsx), "--mock-dir", str(mock_dir), "--json-output", str(json_out)]
                )
            self.assertEqual(rc, 0)

            ws_out = openpyxl.load_workbook(out_xlsx).active
            rows = [list(r) for r in ws_out.iter_rows(values_only=True)]
            self.assertEqual(rows[0], ["CONT_NO", "Status", "OS Pembiayaan", "Angsuran ke Skip", "Angsuran Terakhir"])
            # Kontrak contoh user, nilai lama ditimpa; OS Pembiayaan kosong (JF); angka bertipe int.
            self.assertEqual(rows[1], ["010425428951", "Skip Angsuran", None, 8, 9 + 2])
            self.assertIsInstance(rows[1][3], int)
            self.assertIsInstance(rows[1][4], int)
            # Funding -> OS Pembiayaan terisi, skip 6 (terakhir terbayar 9).
            self.assertEqual(rows[2], ["080226413717", "Skip Angsuran", "Rp 4.681.731", 6, 9])
            # Tanpa skip.
            self.assertEqual(rows[3], ["999900000001", csp.STATUS_NO_SKIP, None, None, 3])
            # Error (file mock tidak ada).
            self.assertTrue(str(rows[4][1]).startswith("ERROR:"))
            self.assertIsNone(rows[4][2])
            # Duplikat CONT_NO diproses dengan hasil sama.
            self.assertEqual(rows[5], ["010425428951", "Skip Angsuran", None, 8, 11])

            summary = json.loads(json_out.read_text(encoding="utf-8"))
            self.assertEqual(len(summary), 5)
            first = summary[0]
            self.assertEqual(first["CONT_NO"], "010425428951")
            self.assertEqual(first["Status"], "Skip Angsuran")
            self.assertEqual(first["Angsuran ke Skip"], 8)
            self.assertEqual(first["Angsuran Terakhir"], 11)
            self.assertEqual(first["contract_type"], "JF")
            self.assertEqual(summary[1]["contract_type"], "Funding")
            self.assertEqual(summary[1]["OS Pembiayaan"], "Rp 4.681.731")
            self.assertFalse(summary[3]["ok"])

            out_text = buf.getvalue()
            self.assertIn("Total diproses", out_text)

    def test_regresi_data_live_010425428951_funding_34_angsuran(self) -> None:
        # Bentuk data live: kontrak Funding, 34 angsuran, #8 UNPAID, #1-7 & #9-11 PAID, #12-34 UNPAID.
        with tempfile.TemporaryDirectory() as tmp:
            mock_dir = Path(tmp)
            unpaid = (8, *range(12, 35))
            write_mock(mock_dir, "010425428951", make_flow(34, unpaid=unpaid), True, "Rp 25.575.672")
            buf = io.StringIO()
            with redirect_stdout(buf):
                rc = csp.main(["-c", "010425428951", "--mock-dir", str(mock_dir)])
            self.assertEqual(rc, 0)
            out = json.loads(buf.getvalue())
            self.assertEqual(out["Status"], "Skip Angsuran")
            self.assertEqual(out["OS Pembiayaan"], "Rp 25.575.672")
            self.assertEqual(out["Angsuran ke Skip"], 8)
            self.assertEqual(out["Angsuran Terakhir"], 11)
            self.assertEqual(out["contract_type"], "Funding")

    def test_xlsx_tanpa_kolom_output_ditambahkan_di_kanan(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            mock_dir = tmp_dir / "mock"
            mock_dir.mkdir()
            write_mock(mock_dir, "010425428951", make_flow(12, unpaid=(8, 12)))

            in_xlsx = tmp_dir / "in.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(["CONT_NO", "Catatan"])
            ws.append(["010425428951", "x"])
            wb.save(in_xlsx)

            with redirect_stdout(io.StringIO()):
                rc = csp.main(["-i", str(in_xlsx), "--mock-dir", str(mock_dir)])
            self.assertEqual(rc, 0)

            default_out = tmp_dir / "in_skip_result.xlsx"
            self.assertTrue(default_out.is_file())
            rows = [list(r) for r in openpyxl.load_workbook(default_out).active.iter_rows(values_only=True)]
            self.assertEqual(
                rows[0],
                ["CONT_NO", "Catatan", "Status", "OS Pembiayaan", "Angsuran ke Skip", "Angsuran Terakhir"],
            )
            self.assertEqual(rows[1], ["010425428951", "x", "Skip Angsuran", None, 8, 11])

    def test_csv_batch(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            mock_dir = tmp_dir / "mock"
            mock_dir.mkdir()
            write_mock(mock_dir, "010425428951", make_flow(12, unpaid=(8, 12)))
            write_mock(mock_dir, "080226413717", make_flow(12, unpaid=(9, 10, 11, 12)), True, "Rp 1.000")

            in_csv = tmp_dir / "in.csv"
            out_csv = tmp_dir / "out.csv"
            with in_csv.open("w", encoding="utf-8", newline="") as f:
                w = csv.writer(f)
                w.writerow(["CONT_NO"])
                w.writerow(["010425428951"])
                w.writerow(["080226413717"])

            with redirect_stdout(io.StringIO()):
                rc = csp.main(["-i", str(in_csv), "-o", str(out_csv), "--mock-dir", str(mock_dir)])
            self.assertEqual(rc, 0)

            with out_csv.open("r", encoding="utf-8", newline="") as f:
                rows = list(csv.reader(f))
            self.assertEqual(rows[0], ["CONT_NO", *csp.SKIP_FIELDS])
            self.assertEqual(rows[1], ["010425428951", "Skip Angsuran", "", "8", "11"])
            self.assertEqual(rows[2], ["080226413717", csp.STATUS_NO_SKIP, "Rp 1.000", "", "8"])

    def test_limit_membatasi_baris(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            mock_dir = tmp_dir / "mock"
            mock_dir.mkdir()
            write_mock(mock_dir, "A1", make_flow(5, unpaid=(2, 5)))
            write_mock(mock_dir, "A2", make_flow(5, unpaid=(2, 5)))

            in_xlsx = tmp_dir / "in.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(["CONT_NO"])
            ws.append(["A1"])
            ws.append(["A2"])
            wb.save(in_xlsx)

            with redirect_stdout(io.StringIO()):
                csp.main(["-i", str(in_xlsx), "--mock-dir", str(mock_dir), "--limit", "1"])
            rows = [
                list(r)
                for r in openpyxl.load_workbook(tmp_dir / "in_skip_result.xlsx").active.iter_rows(values_only=True)
            ]
            self.assertEqual(rows[1][1], "Skip Angsuran")
            self.assertIsNone(rows[2][1])

    def test_cek_cepat_cont_no_output_json(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            mock_dir = Path(tmp)
            write_mock(mock_dir, "010425428951", make_flow(12, unpaid=(8, 12)))
            buf = io.StringIO()
            with redirect_stdout(buf):
                rc = csp.main(["-c", "010425428951", "--mock-dir", str(mock_dir)])
            self.assertEqual(rc, 0)
            out = json.loads(buf.getvalue())
            self.assertEqual(out["CONT_NO"], "010425428951")
            self.assertEqual(out["Status"], "Skip Angsuran")
            self.assertEqual(out["Angsuran ke Skip"], 8)
            self.assertEqual(out["Angsuran Terakhir"], 11)
            self.assertEqual(out["contract_type"], "JF")

    def test_file_input_tidak_ada(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            rc = csp.main(["-i", str(Path(tmp) / "tidak_ada.xlsx"), "--mock-dir", tmp])
            self.assertEqual(rc, 1)


if __name__ == "__main__":
    unittest.main()
