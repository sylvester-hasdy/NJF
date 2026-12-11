"""Unit tests for GUI Stop / cancellation logic in app_gui.py."""

from __future__ import annotations

import threading
import time
import tkinter as tk
import unittest

import app_gui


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


if __name__ == "__main__":
    unittest.main()
