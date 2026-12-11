"""Unit tests for GUI Stop / cancellation logic in app_gui.py."""

from __future__ import annotations

import tempfile
import threading
import time
import tkinter as tk
import unittest
from pathlib import Path
from unittest.mock import patch

import openpyxl

import app_gui
import check_contract_status as ccs
from test_check_skip_paid import make_flow, write_mock


class TestGuiStop(unittest.TestCase):
    def test_execute_cancellable_tasks_stops_early_when_stop_event_set(self) -> None:
        stop_event = threading.Event()
        items = [f"CONT_{i:03d}" for i in range(20)]
        processed: list[str] = []

        def fake_task(item: str) -> str:
            time.sleep(0.05)
            return item

        def on_result(res: str, done: int, total: int) -> bool:
            processed.append(res)
            if done >= 2:
                stop_event.set()
            return False

        results, stopped = app_gui.execute_cancellable_tasks(
            items=items,
            workers=1,
            stop_event=stop_event,
            task_fn=fake_task,
            on_result=on_result,
        )

        self.assertTrue(stopped)
        self.assertLess(len(results), len(items))
        self.assertGreaterEqual(len(processed), 2)

    def test_gui_has_stop_buttons_wired_to_stop_event(self) -> None:
        try:
            root = tk.Tk()
        except tk.TclError as exc:
            self.skipTest(f"Tkinter display tidak tersedia: {exc}")
            return

        try:
            root.withdraw()
            app = app_gui.ContractCheckerApp(root)
            self.assertEqual(str(app.schd_stop_btn["state"]), "disabled")
            self.assertEqual(str(app.quick_stop_btn["state"]), "disabled")
            self.assertEqual(str(app.status_stop_btn["state"]), "disabled")

            app._set_busy(True, mode="batch_status")
            self.assertEqual(str(app.status_stop_btn["state"]), "normal")
            self.assertEqual(str(app.status_run_btn["state"]), "disabled")

            app._on_stop_click()
            self.assertTrue(app.stop_event.is_set())
            self.assertEqual(str(app.status_stop_btn["state"]), "disabled")
        finally:
            root.destroy()


class TestGuiSkipTab(unittest.TestCase):
    def _open_app(self) -> tuple[tk.Tk, app_gui.ContractCheckerApp]:
        try:
            root = tk.Tk()
        except tk.TclError as exc:
            self.skipTest(f"Tkinter display tidak tersedia: {exc}")
            raise
        root.withdraw()
        return root, app_gui.ContractCheckerApp(root)

    def test_tab_ketiga_ada_dan_stop_mode_skip_terhubung(self) -> None:
        root, app = self._open_app()
        try:
            self.assertEqual(len(app.notebook.tabs()), 3)
            self.assertEqual(str(app.skip_stop_btn["state"]), "disabled")
            self.assertTrue(app.skip_input_var.get().endswith("3.check.xlsx"))
            self.assertTrue(app.skip_output_var.get().endswith("3.check_skip_result.xlsx"))

            app._set_busy(True, mode="skip")
            self.assertEqual(str(app.skip_stop_btn["state"]), "normal")
            self.assertEqual(str(app.skip_run_btn["state"]), "disabled")
            self.assertEqual(str(app.status_stop_btn["state"]), "disabled")

            app._on_stop_click()
            self.assertTrue(app.stop_event.is_set())
            self.assertEqual(str(app.skip_stop_btn["state"]), "disabled")
            self.assertIn("[STOP]", app.skip_log_box.get("1.0", "end"))
            self.assertNotIn("[STOP]", app.status_log_box.get("1.0", "end"))
        finally:
            root.destroy()

    def test_worker_skip_menulis_output_dan_mengirim_event_selesai(self) -> None:
        root, app = self._open_app()
        try:
            with tempfile.TemporaryDirectory() as tmp:
                tmp_dir = Path(tmp)
                mock_dir = tmp_dir / "mock"
                mock_dir.mkdir()
                write_mock(mock_dir, "010425428951", make_flow(12, unpaid=(8, 12)))
                write_mock(mock_dir, "080226413717", make_flow(12, unpaid=(5, 6, 12)), True, "Rp 4.681.731")

                in_xlsx = tmp_dir / "3.check.xlsx"
                out_xlsx = tmp_dir / "3.check_skip_result.xlsx"
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.append(["CONT_NO", "Status", "OS Pembiayaan", "Angsuran ke Skip", "Angsuran Terakhir"])
                ws.append(["010425428951", None, None, None, None])
                ws.append(["080226413717", None, None, None, None])
                wb.save(in_xlsx)

                def fake_api(cont_no: str, **_kwargs: object) -> ccs.ContractStatusResult:
                    return ccs.load_from_mock_dir(cont_no, mock_dir)

                with patch.object(app_gui, "call_status_api_with_curl", side_effect=fake_api):
                    app._run_skip_worker(in_xlsx, out_xlsx, "http://x", 1, 0)

                events = []
                while not app.ui_queue.empty():
                    events.append(app.ui_queue.get_nowait())
                names = [name for name, _ in events]
                self.assertIn("skip_progress", names)
                done = [payload for name, payload in events if name == "skip_done"]
                self.assertEqual(len(done), 1)
                success, stats, out_info = done[0]
                self.assertTrue(success)
                self.assertEqual(stats["processed"], 2)
                self.assertEqual(stats["skip"], 2)
                self.assertFalse(stats["stopped"])
                self.assertIn(str(out_xlsx), out_info)

                rows = [list(r) for r in openpyxl.load_workbook(out_xlsx).active.iter_rows(values_only=True)]
                self.assertEqual(rows[1], ["010425428951", "Skip Angsuran", None, 8, 11])
                self.assertEqual(rows[2], ["080226413717", "Skip Angsuran", "Rp 4.681.731", "5, 6", 11])
                self.assertTrue(out_xlsx.with_suffix(".json").is_file())
        finally:
            root.destroy()


if __name__ == "__main__":
    unittest.main()
