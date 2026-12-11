#!/usr/bin/env python3
"""Aplikasi GUI (Form Login + 3 Modul: Cek SCHD_NO, Cek Status Kontrak & Cek Skip Angsuran) berbasis Tkinter & curl."""

from __future__ import annotations

import csv
import json
import queue
import threading
import tkinter as tk
from concurrent.futures import FIRST_COMPLETED, Future, ThreadPoolExecutor, wait
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText
from typing import Any, Callable, TypeVar

import openpyxl
from openpyxl.styles import Font

from app_version import APP_VERSION, VersionStatus, check_latest_version

from check_contract_status import (
    DEFAULT_FUNDING_API_URL,
    DEFAULT_INPUT_FILE as DEFAULT_STATUS_INPUT_FILE,
    DEFAULT_LOGIN_URL,
    STATUS_DETAIL_FIELDS,
    call_status_api_with_curl,
    find_status_columns,
    format_status_row_values,
    login_with_curl,
)
from check_contracts import (
    DEFAULT_API_URL,
    call_api_with_curl,
    determine_status,
    find_header_columns,
    load_dotenv,
    normalize_cell_value,
    resolve_curl_binary,
    tally_status,
)
from check_skip_paid import (
    DEFAULT_INPUT_FILE as DEFAULT_SKIP_INPUT_FILE,
    SkipBatch,
    summarize_result as summarize_skip_result,
    to_skip_output_dict,
)

T = TypeVar("T")


def execute_cancellable_tasks(
    items: list[str],
    workers: int,
    stop_event: threading.Event,
    task_fn: Callable[[str], T],
    on_result: Callable[[T, int, int], bool | None],
) -> tuple[list[T], bool]:
    """Jalankan task per item secara paralel dan hentikan segera bila stop_event diset."""
    if not items or stop_event.is_set():
        return [], stop_event.is_set()

    collected: list[T] = []
    total = len(items)
    done = 0
    stopped = False
    executor = ThreadPoolExecutor(max_workers=max(1, workers))
    pending: set[Future[T | None]] = set()

    def _guarded(item: str) -> T | None:
        if stop_event.is_set():
            return None
        return task_fn(item)

    completed_normally = False
    try:
        pending = {executor.submit(_guarded, item) for item in items}
        while pending:
            if stop_event.is_set():
                stopped = True
                break
            finished, pending = wait(pending, timeout=0.15, return_when=FIRST_COMPLETED)
            for fut in finished:
                res = fut.result()
                if res is None:
                    stopped = True
                    continue
                done += 1
                collected.append(res)
                should_abort = on_result(res, done, total)
                if should_abort or stop_event.is_set():
                    stopped = stop_event.is_set()
                    break
            if stopped:
                break
        else:
            completed_normally = True
    finally:
        if completed_normally and not stopped and not stop_event.is_set():
            executor.shutdown(wait=True)
        else:
            if stop_event.is_set():
                stopped = True
            for fut in pending:
                fut.cancel()
            executor.shutdown(wait=False, cancel_futures=True)

    return collected, stopped


class ContractCheckerApp:
    """GUI Desktop dengan Form Login dan 3 tab pengecekan kontrak via curl."""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title(f"Contract Checker Suite v{APP_VERSION} - Adira Joint Finance")
        self.root.geometry("820x640")
        self.root.minsize(720, 560)

        self.base_dir = Path(__file__).resolve().parent
        self.env_vars = load_dotenv(self.base_dir / ".env")
        self.curl_bin = resolve_curl_binary()

        self.access_token = ""
        self.logged_in_user = ""
        self.ui_queue: queue.Queue[tuple[str, object]] = queue.Queue()
        self.stop_event = threading.Event()
        self.is_running = False
        self.active_mode = ""
        self.version_text_var = tk.StringVar(value=f"Versi v{APP_VERSION} (belum dicek)")

        self.login_frame = ttk.Frame(self.root, padding=24)
        self.main_frame = ttk.Frame(self.root, padding=14)

        self._build_login_form()
        self._build_main_view()
        self._show_login()
        self.root.after(100, self._poll_queue)
        self.root.after(250, lambda: self._check_version_async(show_popup=False))

    def _build_login_form(self) -> None:
        card = ttk.LabelFrame(self.login_frame, text="Form Login Aplikasi", padding=20)
        card.place(relx=0.5, rely=0.45, anchor="center", width=460)

        ttk.Label(
            card,
            text="Masuk menggunakan akun Adira Joint Finance",
            font=("Segoe UI", 10, "bold"),
        ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 12))

        ttk.Label(card, text="URL Login:").grid(row=1, column=0, sticky="w", pady=4)
        self.login_url_var = tk.StringVar(value=self.env_vars.get("API_LOGIN_URL", DEFAULT_LOGIN_URL))
        ttk.Entry(card, textvariable=self.login_url_var, width=42).grid(row=1, column=1, sticky="ew", pady=4)

        ttk.Label(card, text="Username:").grid(row=2, column=0, sticky="w", pady=4)
        self.username_var = tk.StringVar(value=self.env_vars.get("API_USERNAME", ""))
        ttk.Entry(card, textvariable=self.username_var, width=42).grid(row=2, column=1, sticky="ew", pady=4)

        ttk.Label(card, text="Password:").grid(row=3, column=0, sticky="w", pady=4)
        self.password_var = tk.StringVar(value=self.env_vars.get("API_PASSWORD", ""))
        self.password_entry = ttk.Entry(card, textvariable=self.password_var, show="*", width=42)
        self.password_entry.grid(row=3, column=1, sticky="ew", pady=4)
        self.password_entry.bind("<Return>", lambda _e: self._on_login_click())

        self.show_pw_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            card,
            text="Tampilkan password",
            variable=self.show_pw_var,
            command=self._toggle_password,
        ).grid(row=4, column=1, sticky="w", pady=(2, 8))

        self.login_status_var = tk.StringVar(value="")
        ttk.Label(card, textvariable=self.login_status_var, foreground="#b00020", wraplength=380).grid(
            row=5, column=0, columnspan=2, sticky="w", pady=(0, 8)
        )

        self.login_btn = ttk.Button(card, text="Login", command=self._on_login_click)
        self.login_btn.grid(row=6, column=0, columnspan=2, sticky="ew", ipady=4)

        ver_row = ttk.Frame(card)
        ver_row.grid(row=7, column=0, columnspan=2, sticky="ew", pady=(10, 0))
        self.login_version_lbl = ttk.Label(ver_row, textvariable=self.version_text_var, foreground="#555555")
        self.login_version_lbl.pack(side="left")
        self.login_check_ver_btn = ttk.Button(
            ver_row, text="Cek Versi", command=lambda: self._check_version_async(show_popup=True)
        )
        self.login_check_ver_btn.pack(side="right")

        card.columnconfigure(1, weight=1)

    def _build_main_view(self) -> None:
        header = ttk.Frame(self.main_frame)
        header.pack(fill="x", pady=(0, 8))

        self.user_banner_var = tk.StringVar(value="")
        ttk.Label(header, textvariable=self.user_banner_var, font=("Segoe UI", 10, "bold")).pack(side="left")
        ttk.Button(header, text="Logout", command=self._on_logout).pack(side="right")
        self.main_check_ver_btn = ttk.Button(
            header, text="Cek Versi", command=lambda: self._check_version_async(show_popup=True)
        )
        self.main_check_ver_btn.pack(side="right", padx=(0, 6))
        self.main_version_lbl = ttk.Label(header, textvariable=self.version_text_var, foreground="#555555")
        self.main_version_lbl.pack(side="right", padx=(0, 8))

        self.notebook = ttk.Notebook(self.main_frame)
        self.notebook.pack(fill="both", expand=True)

        self.schd_tab = ttk.Frame(self.notebook, padding=10)
        self.status_tab = ttk.Frame(self.notebook, padding=10)
        self.skip_tab = ttk.Frame(self.notebook, padding=10)
        self.notebook.add(self.schd_tab, text="1. Cek Kontrak SCHD_NO (double)")
        self.notebook.add(self.status_tab, text="2. Cek Status Kontrak (5 Kolom + JSON)")
        self.notebook.add(self.skip_tab, text="3. Cek Skip Angsuran")

        self._build_schd_tab()
        self._build_status_tab()
        self._build_skip_tab()

    def _build_schd_tab(self) -> None:
        form = ttk.LabelFrame(self.schd_tab, text="Pengaturan File & API (Cek SCHD_NO)", padding=10)
        form.pack(fill="x", pady=(0, 8))

        default_input = str(self.base_dir / "input_contracts.xlsx")
        default_output = str(self.base_dir / "input_contracts_result.xlsx")

        self.schd_input_var = tk.StringVar(value=default_input)
        self.schd_output_var = tk.StringVar(value=default_output)
        self.schd_api_url_var = tk.StringVar(value=self.env_vars.get("API_URL", DEFAULT_API_URL))
        self.schd_workers_var = tk.IntVar(value=5)
        self.schd_limit_var = tk.IntVar(value=0)

        self._build_file_fields(
            parent=form,
            input_var=self.schd_input_var,
            output_var=self.schd_output_var,
            api_url_var=self.schd_api_url_var,
            workers_var=self.schd_workers_var,
            limit_var=self.schd_limit_var,
            default_suffix="_result",
        )

        actions = ttk.Frame(self.schd_tab)
        actions.pack(fill="x", pady=(0, 6))
        self.schd_run_btn = ttk.Button(
            actions, text="Jalankan Cek Kontrak SCHD_NO", command=self._on_run_schd_click
        )
        self.schd_run_btn.pack(side="left", ipady=4)

        self.schd_stop_btn = ttk.Button(
            actions, text="Stop", command=self._on_stop_click, state="disabled"
        )
        self.schd_stop_btn.pack(side="left", padx=(6, 0), ipady=4)

        self.schd_progress_var = tk.DoubleVar(value=0.0)
        ttk.Progressbar(actions, variable=self.schd_progress_var, maximum=100).pack(
            side="left", fill="x", expand=True, padx=(12, 0)
        )

        self.schd_summary_var = tk.StringVar(value="Siap dijalankan.")
        ttk.Label(self.schd_tab, textvariable=self.schd_summary_var, font=("Segoe UI", 9, "bold")).pack(
            anchor="w", pady=(0, 4)
        )

        self.schd_log_box = ScrolledText(self.schd_tab, height=15, state="disabled", font=("Consolas", 9))
        self.schd_log_box.pack(fill="both", expand=True)

    def _build_status_tab(self) -> None:
        quick_frame = ttk.LabelFrame(self.status_tab, text="Cek Cepat CONT_NO (Balikan JSON)", padding=10)
        quick_frame.pack(fill="x", pady=(0, 8))

        ttk.Label(quick_frame, text="CONT_NO (pisahkan koma/baris baru):").grid(row=0, column=0, sticky="w", pady=2)
        self.quick_cont_var = tk.StringVar(value="041126111927")
        quick_entry = ttk.Entry(quick_frame, textvariable=self.quick_cont_var)
        quick_entry.grid(row=0, column=1, sticky="ew", padx=6, pady=2)
        quick_entry.bind("<Return>", lambda _e: self._on_run_quick_status_click())

        self.quick_run_btn = ttk.Button(
            quick_frame, text="Cek JSON", command=self._on_run_quick_status_click
        )
        self.quick_run_btn.grid(row=0, column=2, pady=2)
        self.quick_stop_btn = ttk.Button(
            quick_frame, text="Stop", command=self._on_stop_click, state="disabled"
        )
        self.quick_stop_btn.grid(row=0, column=3, padx=(6, 0), pady=2)
        quick_frame.columnconfigure(1, weight=1)

        batch_frame = ttk.LabelFrame(
            self.status_tab,
            text="Cek Batch Excel / CSV (Status Kontrak, Status Pinjaman, Sisa Hutang, Sisa Tenor, Tanggal PPD)",
            padding=10,
        )
        batch_frame.pack(fill="x", pady=(0, 8))

        default_input_path = self.base_dir / DEFAULT_STATUS_INPUT_FILE
        default_input = str(default_input_path)
        default_output = str(
            default_input_path.with_name(f"{default_input_path.stem}_status_result{default_input_path.suffix}")
        )

        self.status_input_var = tk.StringVar(value=default_input)
        self.status_output_var = tk.StringVar(value=default_output)
        self.status_api_url_var = tk.StringVar(value=self.env_vars.get("API_URL", DEFAULT_API_URL))
        self.status_workers_var = tk.IntVar(value=5)
        self.status_limit_var = tk.IntVar(value=0)

        self._build_file_fields(
            parent=batch_frame,
            input_var=self.status_input_var,
            output_var=self.status_output_var,
            api_url_var=self.status_api_url_var,
            workers_var=self.status_workers_var,
            limit_var=self.status_limit_var,
            default_suffix="_status_result",
        )

        actions = ttk.Frame(self.status_tab)
        actions.pack(fill="x", pady=(0, 6))
        self.status_run_btn = ttk.Button(
            actions, text="Jalankan Cek Status Kontrak (Batch)", command=self._on_run_batch_status_click
        )
        self.status_run_btn.pack(side="left", ipady=4)

        self.status_stop_btn = ttk.Button(
            actions, text="Stop", command=self._on_stop_click, state="disabled"
        )
        self.status_stop_btn.pack(side="left", padx=(6, 0), ipady=4)

        self.status_progress_var = tk.DoubleVar(value=0.0)
        ttk.Progressbar(actions, variable=self.status_progress_var, maximum=100).pack(
            side="left", fill="x", expand=True, padx=(12, 0)
        )

        self.status_summary_var = tk.StringVar(value="Siap dijalankan.")
        ttk.Label(self.status_tab, textvariable=self.status_summary_var, font=("Segoe UI", 9, "bold")).pack(
            anchor="w", pady=(0, 4)
        )

        self.status_log_box = ScrolledText(self.status_tab, height=12, state="disabled", font=("Consolas", 9))
        self.status_log_box.pack(fill="both", expand=True)

    def _build_skip_tab(self) -> None:
        form = ttk.LabelFrame(
            self.skip_tab,
            text="Cek Skip Angsuran (CONT_NO -> Status, OS Pembiayaan, Angsuran ke Skip, Angsuran Terakhir)",
            padding=10,
        )
        form.pack(fill="x", pady=(0, 8))

        default_input_path = self.base_dir / DEFAULT_SKIP_INPUT_FILE
        default_output_path = default_input_path.with_name(
            f"{default_input_path.stem}_skip_result{default_input_path.suffix}"
        )

        self.skip_input_var = tk.StringVar(value=str(default_input_path))
        self.skip_output_var = tk.StringVar(value=str(default_output_path))
        self.skip_api_url_var = tk.StringVar(value=self.env_vars.get("API_URL", DEFAULT_API_URL))
        self.skip_workers_var = tk.IntVar(value=5)
        self.skip_limit_var = tk.IntVar(value=0)

        self._build_file_fields(
            parent=form,
            input_var=self.skip_input_var,
            output_var=self.skip_output_var,
            api_url_var=self.skip_api_url_var,
            workers_var=self.skip_workers_var,
            limit_var=self.skip_limit_var,
            default_suffix="_skip_result",
        )

        ttk.Label(
            self.skip_tab,
            text=(
                "Skip = angsuran belum terbayar padahal angsuran setelahnya sudah terbayar. "
                "Kontrak isFunding=true otomatis memakai endpoint Funding (kolom OS Pembiayaan terisi)."
            ),
            foreground="#555555",
            wraplength=760,
            justify="left",
        ).pack(anchor="w", pady=(0, 6))

        actions = ttk.Frame(self.skip_tab)
        actions.pack(fill="x", pady=(0, 6))
        self.skip_run_btn = ttk.Button(
            actions, text="Jalankan Cek Skip Angsuran", command=self._on_run_skip_click
        )
        self.skip_run_btn.pack(side="left", ipady=4)

        self.skip_stop_btn = ttk.Button(
            actions, text="Stop", command=self._on_stop_click, state="disabled"
        )
        self.skip_stop_btn.pack(side="left", padx=(6, 0), ipady=4)

        self.skip_progress_var = tk.DoubleVar(value=0.0)
        ttk.Progressbar(actions, variable=self.skip_progress_var, maximum=100).pack(
            side="left", fill="x", expand=True, padx=(12, 0)
        )

        self.skip_summary_var = tk.StringVar(value="Siap dijalankan.")
        ttk.Label(self.skip_tab, textvariable=self.skip_summary_var, font=("Segoe UI", 9, "bold")).pack(
            anchor="w", pady=(0, 4)
        )

        self.skip_log_box = ScrolledText(self.skip_tab, height=12, state="disabled", font=("Consolas", 9))
        self.skip_log_box.pack(fill="both", expand=True)

    def _build_file_fields(
        self,
        parent: ttk.LabelFrame,
        input_var: tk.StringVar,
        output_var: tk.StringVar,
        api_url_var: tk.StringVar,
        workers_var: tk.IntVar,
        limit_var: tk.IntVar,
        default_suffix: str,
    ) -> None:
        ttk.Label(parent, text="File Input (.xlsx/.csv):").grid(row=0, column=0, sticky="w", pady=3)
        ttk.Entry(parent, textvariable=input_var).grid(row=0, column=1, sticky="ew", padx=6, pady=3)
        ttk.Button(
            parent,
            text="Pilih...",
            command=lambda: self._browse_input(input_var, output_var, default_suffix),
        ).grid(row=0, column=2, pady=3)

        ttk.Label(parent, text="File Output:").grid(row=1, column=0, sticky="w", pady=3)
        ttk.Entry(parent, textvariable=output_var).grid(row=1, column=1, sticky="ew", padx=6, pady=3)
        ttk.Button(
            parent,
            text="Pilih...",
            command=lambda: self._browse_output(output_var),
        ).grid(row=1, column=2, pady=3)

        ttk.Label(parent, text="URL Detail API:").grid(row=2, column=0, sticky="w", pady=3)
        ttk.Entry(parent, textvariable=api_url_var).grid(row=2, column=1, columnspan=2, sticky="ew", padx=6, pady=3)

        opts = ttk.Frame(parent)
        opts.grid(row=3, column=0, columnspan=3, sticky="w", pady=(4, 0))
        ttk.Label(opts, text="Workers:").pack(side="left")
        ttk.Spinbox(opts, from_=1, to=20, textvariable=workers_var, width=5).pack(side="left", padx=(4, 16))
        ttk.Label(opts, text="Limit baris (0 = semua):").pack(side="left")
        ttk.Spinbox(opts, from_=0, to=100000, textvariable=limit_var, width=8).pack(side="left", padx=(4, 0))

        parent.columnconfigure(1, weight=1)

    def _toggle_password(self) -> None:
        self.password_entry.configure(show="" if self.show_pw_var.get() else "*")

    def _show_login(self) -> None:
        self.main_frame.pack_forget()
        self.login_frame.pack(fill="both", expand=True)

    def _show_main(self) -> None:
        self.login_frame.pack_forget()
        self.main_frame.pack(fill="both", expand=True)

    @staticmethod
    def _clear_log(box: ScrolledText) -> None:
        box.configure(state="normal")
        box.delete("1.0", "end")
        box.configure(state="disabled")

    @staticmethod
    def _append_log(box: ScrolledText, text: str) -> None:
        box.configure(state="normal")
        box.insert("end", text + "\n")
        box.see("end")
        box.configure(state="disabled")

    def _browse_input(self, input_var: tk.StringVar, output_var: tk.StringVar, default_suffix: str) -> None:
        path = filedialog.askopenfilename(
            title="Pilih File Excel atau CSV",
            filetypes=[("Excel / CSV", "*.xlsx *.xlsm *.csv"), ("All files", "*.*")],
        )
        if path:
            input_var.set(path)
            p = Path(path)
            output_var.set(str(p.with_name(f"{p.stem}{default_suffix}{p.suffix}")))

    def _browse_output(self, output_var: tk.StringVar) -> None:
        path = filedialog.asksaveasfilename(
            title="Simpan Hasil Sebagai",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx"), ("CSV", "*.csv")],
        )
        if path:
            output_var.set(path)

    def _set_busy(self, busy: bool, mode: str = "") -> None:
        self.is_running = busy
        self.active_mode = mode if busy else ""
        run_state = "disabled" if busy else "normal"
        self.schd_run_btn.configure(state=run_state)
        self.quick_run_btn.configure(state=run_state)
        self.status_run_btn.configure(state=run_state)
        self.skip_run_btn.configure(state=run_state)
        self.schd_stop_btn.configure(state="normal" if busy and mode == "schd" else "disabled")
        self.quick_stop_btn.configure(state="normal" if busy and mode == "quick" else "disabled")
        self.status_stop_btn.configure(state="normal" if busy and mode == "batch_status" else "disabled")
        self.skip_stop_btn.configure(state="normal" if busy and mode == "skip" else "disabled")

    def _on_stop_click(self) -> None:
        if not self.is_running:
            return
        self.stop_event.set()
        self.schd_stop_btn.configure(state="disabled")
        self.quick_stop_btn.configure(state="disabled")
        self.status_stop_btn.configure(state="disabled")
        self.skip_stop_btn.configure(state="disabled")
        if self.active_mode == "schd":
            self.schd_summary_var.set("Menghentikan proses...")
            self._append_log(self.schd_log_box, "[STOP] Permintaan berhenti dikirim, menghentikan pengiriman JSON...")
        elif self.active_mode == "skip":
            self.skip_summary_var.set("Menghentikan proses...")
            self._append_log(self.skip_log_box, "[STOP] Permintaan berhenti dikirim, menghentikan pengiriman JSON...")
        else:
            self.status_summary_var.set("Menghentikan proses...")
            self._append_log(self.status_log_box, "[STOP] Permintaan berhenti dikirim, menghentikan pengiriman JSON...")

    def _validate_batch_paths(self, input_str: str, output_str: str) -> tuple[Path, Path] | None:
        input_path = Path(input_str.strip())
        output_path = Path(output_str.strip())
        if not input_path.is_file():
            messagebox.showerror("Error", f"File input tidak ditemukan:\n{input_path}")
            return None
        if input_path.suffix.lower() not in (".xlsx", ".xlsm", ".csv"):
            messagebox.showerror("Error", "Format file harus .xlsx, .xlsm, atau .csv.")
            return None
        return input_path, output_path

    def _check_version_async(self, show_popup: bool = False) -> None:
        self.version_text_var.set(f"v{APP_VERSION} — memeriksa versi terbaru...")
        self.login_check_ver_btn.configure(state="disabled")
        self.main_check_ver_btn.configure(state="disabled")

        def _worker() -> None:
            ver_status = check_latest_version(repo_dir=self.base_dir)
            self.ui_queue.put(("version_checked", (ver_status, show_popup)))

        threading.Thread(target=_worker, daemon=True).start()

    def _apply_version_status(self, ver_status: VersionStatus, show_popup: bool) -> None:
        self.login_check_ver_btn.configure(state="normal")
        self.main_check_ver_btn.configure(state="normal")

        color = "#555555"
        if ver_status.status == "up_to_date":
            color = "#1b5e20"
            label_text = f"v{ver_status.local_version} (Versi terbaru)"
        elif ver_status.status == "outdated":
            color = "#b00020"
            target = ver_status.remote_version or ver_status.remote_commit
            label_text = f"v{ver_status.local_version} -> Update tersedia ({target})"
        elif ver_status.status == "ahead":
            color = "#0d47a1"
            label_text = f"v{ver_status.local_version} (Lokal lebih baru)"
        else:
            label_text = f"v{ver_status.local_version} (Offline/tidak dicek)"

        self.version_text_var.set(label_text)
        self.login_version_lbl.configure(foreground=color)
        self.main_version_lbl.configure(foreground=color)

        if show_popup:
            if ver_status.status == "outdated":
                messagebox.showwarning("Update Tersedia", ver_status.message)
            elif ver_status.status == "unknown":
                messagebox.showinfo("Cek Versi", ver_status.message)
            else:
                messagebox.showinfo("Versi Aplikasi", ver_status.message)

    def _on_login_click(self) -> None:
        username = self.username_var.get().strip()
        password = self.password_var.get()
        login_url = self.login_url_var.get().strip()
        if not username or not password:
            self.login_status_var.set("Username dan password wajib diisi.")
            return

        self.login_btn.configure(state="disabled")
        self.login_status_var.set("Sedang menghubungi server login...")

        def _worker() -> None:
            ok, token, _parsed, err = login_with_curl(
                username=username,
                password=password,
                curl_bin=self.curl_bin,
                login_url=login_url,
            )
            self.ui_queue.put(("login_done", (ok, token, username, err)))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_logout(self) -> None:
        if self.is_running:
            messagebox.showwarning("Proses Berjalan", "Tunggu proses pengecekan selesai terlebih dahulu.")
            return
        self.access_token = ""
        self.logged_in_user = ""
        self.login_status_var.set("")
        self._show_login()

    def _on_run_schd_click(self) -> None:
        if self.is_running:
            return
        paths = self._validate_batch_paths(self.schd_input_var.get(), self.schd_output_var.get())
        if not paths:
            return
        input_path, output_path = paths

        self.stop_event.clear()
        self._set_busy(True, mode="schd")
        self.schd_progress_var.set(0.0)
        self.schd_summary_var.set("Memulai pengecekan SCHD_NO...")
        self._clear_log(self.schd_log_box)

        api_url = self.schd_api_url_var.get().strip()
        workers = max(1, int(self.schd_workers_var.get()))
        limit = max(0, int(self.schd_limit_var.get()))

        threading.Thread(
            target=self._run_schd_worker,
            args=(input_path, output_path, api_url, workers, limit),
            daemon=True,
        ).start()

    def _on_run_quick_status_click(self) -> None:
        if self.is_running:
            return
        raw_text = self.quick_cont_var.get()
        cont_nos = list(dict.fromkeys(part.strip() for part in raw_text.replace("\n", ",").split(",") if part.strip()))
        if not cont_nos:
            messagebox.showwarning("Input Kosong", "Masukkan minimal satu CONT_NO.")
            return

        self.stop_event.clear()
        self._set_busy(True, mode="quick")
        self.status_progress_var.set(0.0)
        self.status_summary_var.set(f"Mengecek {len(cont_nos)} CONT_NO...")
        self._clear_log(self.status_log_box)

        api_url = self.status_api_url_var.get().strip()
        workers = max(1, int(self.status_workers_var.get()))

        threading.Thread(
            target=self._run_quick_status_worker,
            args=(cont_nos, api_url, workers),
            daemon=True,
        ).start()

    def _on_run_batch_status_click(self) -> None:
        if self.is_running:
            return
        paths = self._validate_batch_paths(self.status_input_var.get(), self.status_output_var.get())
        if not paths:
            return
        input_path, output_path = paths

        self.stop_event.clear()
        self._set_busy(True, mode="batch_status")
        self.status_progress_var.set(0.0)
        self.status_summary_var.set("Memulai pengecekan Status Kontrak & Pinjaman...")
        self._clear_log(self.status_log_box)

        api_url = self.status_api_url_var.get().strip()
        workers = max(1, int(self.status_workers_var.get()))
        limit = max(0, int(self.status_limit_var.get()))

        threading.Thread(
            target=self._run_batch_status_worker,
            args=(input_path, output_path, api_url, workers, limit),
            daemon=True,
        ).start()

    def _on_run_skip_click(self) -> None:
        if self.is_running:
            return
        paths = self._validate_batch_paths(self.skip_input_var.get(), self.skip_output_var.get())
        if not paths:
            return
        input_path, output_path = paths

        self.stop_event.clear()
        self._set_busy(True, mode="skip")
        self.skip_progress_var.set(0.0)
        self.skip_summary_var.set("Memulai pengecekan Skip Angsuran...")
        self._clear_log(self.skip_log_box)

        api_url = self.skip_api_url_var.get().strip()
        workers = max(1, int(self.skip_workers_var.get()))
        limit = max(0, int(self.skip_limit_var.get()))

        threading.Thread(
            target=self._run_skip_worker,
            args=(input_path, output_path, api_url, workers, limit),
            daemon=True,
        ).start()

    def _run_schd_worker(
        self,
        input_path: Path,
        output_path: Path,
        api_url: str,
        workers: int,
        limit: int,
    ) -> None:
        try:
            is_csv = input_path.suffix.lower() == ".csv"
            if is_csv:
                with input_path.open("r", encoding="utf-8-sig", newline="") as f:
                    csv_rows = list(csv.reader(f))
                headers = csv_rows[0]
                cont_idx, schd_idx, status_idx = find_header_columns(headers)
                if status_idx is None:
                    headers.append("STATUS")
                    status_idx = len(headers) - 1
                target_rows: list[tuple[int, str, str]] = []
                for idx in range(1, len(csv_rows)):
                    row = csv_rows[idx]
                    while len(row) <= status_idx:
                        row.append("")
                    cont_no = row[cont_idx].strip() if cont_idx < len(row) else ""
                    schd_no = row[schd_idx].strip() if schd_idx < len(row) else ""
                    if not cont_no:
                        continue
                    target_rows.append((idx, cont_no, schd_no))
                    if limit and len(target_rows) >= limit:
                        break
            else:
                wb = openpyxl.load_workbook(input_path)
                ws = wb.active
                headers = [normalize_cell_value(ws.cell(row=1, column=c).value) for c in range(1, ws.max_column + 1)]
                cont_idx, schd_idx, status_idx = find_header_columns(headers)
                if status_idx is None:
                    status_col = ws.max_column + 1
                    ws.cell(row=1, column=status_col, value="STATUS").font = Font(bold=True)
                else:
                    status_col = status_idx + 1
                target_rows = []
                for row_num in range(2, ws.max_row + 1):
                    cont_no = normalize_cell_value(ws.cell(row=row_num, column=cont_idx + 1).value)
                    schd_no = normalize_cell_value(ws.cell(row=row_num, column=schd_idx + 1).value)
                    if not cont_no:
                        continue
                    target_rows.append((row_num, cont_no, schd_no))
                    if limit and len(target_rows) >= limit:
                        break

            unique_cont_nos = list(dict.fromkeys(cont_no for _, cont_no, _ in target_rows))
            total_unique = len(unique_cont_nos)
            self.ui_queue.put(("schd_log", f"Memproses {len(target_rows)} baris ({total_unique} CONT_NO unik)..."))

            results: dict[str, Any] = {}
            funding_url = self.env_vars.get("API_FUNDING_URL", DEFAULT_FUNDING_API_URL)

            def _on_schd_result(res: Any, done: int, total_items: int) -> bool:
                results[res.cont_no] = res
                pct = (done / total_items * 100.0) if total_items else 100.0
                kind_tag = "[Funding] " if res.is_funding is True else ("[JF] " if res.is_funding is False else "")
                state = f"{kind_tag}OK ({len(res.installment_numbers)} installment)" if res.ok else res.error
                self.ui_queue.put(("schd_progress", (pct, f"[{done}/{total_items}] {res.cont_no} -> {state}")))
                if res.http_code in (401, 403):
                    raise PermissionError(f"Sesi/token ditolak server ({res.error}). Silakan login ulang.")
                return False

            _, stopped = execute_cancellable_tasks(
                items=unique_cont_nos,
                workers=workers,
                stop_event=self.stop_event,
                task_fn=lambda cont_no: call_api_with_curl(
                    cont_no=cont_no,
                    curl_bin=self.curl_bin,
                    api_url=api_url,
                    token=self.access_token,
                    funding_url=funding_url,
                ),
                on_result=_on_schd_result,
            )

            stats = {"total": len(target_rows), "processed": 0, "double": 0, "tidak di temukan": 0, "error": 0}
            for row_id, cont_no, schd_no in target_rows:
                if cont_no not in results:
                    continue
                status = determine_status(schd_no, results[cont_no])
                stats["processed"] += 1
                tally_status(status, stats)
                if is_csv:
                    csv_rows[row_id][status_idx] = status
                else:
                    ws.cell(row=row_id, column=status_col, value=status)

            saved_path = ""
            if stats["processed"] > 0:
                if is_csv:
                    with output_path.open("w", encoding="utf-8", newline="") as f:
                        csv.writer(f).writerows(csv_rows)
                else:
                    wb.save(output_path)
                saved_path = str(output_path)

            self.ui_queue.put(("schd_done", (True, (stats, stopped), saved_path)))
        except Exception as exc:
            self.ui_queue.put(("schd_done", (False, str(exc), "")))

    def _fetch_status_batch(self, unique_cont_nos: list[str], api_url: str, workers: int) -> tuple[dict[str, Any], bool]:
        results: dict[str, Any] = {}
        funding_url = self.env_vars.get("API_FUNDING_URL", DEFAULT_FUNDING_API_URL)

        def _on_status_result(res: Any, done: int, total_items: int) -> bool:
            results[res.cont_no] = res
            pct = (done / total_items * 100.0) if total_items else 100.0
            kind_tag = f"[{res.contract_type}] " if res.contract_type else ""
            state = (kind_tag + " | ".join(res.fields[f] for f in STATUS_DETAIL_FIELDS)) if res.ok else res.error
            self.ui_queue.put(("status_progress", (pct, f"[{done}/{total_items}] {res.cont_no} -> {state}")))
            if res.http_code in (401, 403):
                raise PermissionError(f"Sesi/token ditolak server ({res.error}). Silakan login ulang.")
            return False

        _, stopped = execute_cancellable_tasks(
            items=unique_cont_nos,
            workers=workers,
            stop_event=self.stop_event,
            task_fn=lambda cont_no: call_status_api_with_curl(
                cont_no=cont_no,
                curl_bin=self.curl_bin,
                api_url=api_url,
                token=self.access_token,
                funding_url=funding_url,
            ),
            on_result=_on_status_result,
        )
        return results, stopped

    def _run_quick_status_worker(self, cont_nos: list[str], api_url: str, workers: int) -> None:
        try:
            self.ui_queue.put(("status_log", f"Mengecek {len(cont_nos)} CONT_NO..."))
            results, stopped = self._fetch_status_batch(cont_nos, api_url, workers)
            checked = [c for c in cont_nos if c in results]
            output_list = [results[c].to_output_dict() for c in checked]
            payload_out: Any = output_list[0] if len(output_list) == 1 else output_list
            json_text = json.dumps(payload_out, indent=2, ensure_ascii=False) if output_list else ""
            sukses = sum(1 for c in checked if results[c].ok)
            error_count = len(checked) - sukses
            info = {"total": len(cont_nos), "processed": len(checked), "sukses": sukses, "error": error_count, "stopped": stopped}
            self.ui_queue.put(("quick_status_done", (True, info, json_text)))
        except Exception as exc:
            self.ui_queue.put(("quick_status_done", (False, str(exc), "")))

    def _run_batch_status_worker(
        self,
        input_path: Path,
        output_path: Path,
        api_url: str,
        workers: int,
        limit: int,
    ) -> None:
        try:
            is_csv = input_path.suffix.lower() == ".csv"
            if is_csv:
                with input_path.open("r", encoding="utf-8-sig", newline="") as f:
                    csv_rows = list(csv.reader(f))
                headers = csv_rows[0]
                cont_idx, existing_cols = find_status_columns(headers)
                target_cols: dict[str, int] = {}
                for field in STATUS_DETAIL_FIELDS:
                    col_idx = existing_cols[field]
                    if col_idx is None:
                        headers.append(field)
                        target_cols[field] = len(headers) - 1
                    else:
                        target_cols[field] = col_idx
                max_needed = max(target_cols.values())
                target_rows: list[tuple[int, str]] = []
                for idx in range(1, len(csv_rows)):
                    row = csv_rows[idx]
                    while len(row) <= max_needed:
                        row.append("")
                    cont_no = row[cont_idx].strip() if cont_idx < len(row) else ""
                    if not cont_no:
                        continue
                    target_rows.append((idx, cont_no))
                    if limit and len(target_rows) >= limit:
                        break
            else:
                wb = openpyxl.load_workbook(input_path)
                ws = wb.active
                headers = [normalize_cell_value(ws.cell(row=1, column=c).value) for c in range(1, ws.max_column + 1)]
                cont_idx, existing_cols = find_status_columns(headers)
                next_col = ws.max_column + 1
                target_cols = {}
                for field in STATUS_DETAIL_FIELDS:
                    col_idx = existing_cols[field]
                    if col_idx is None:
                        target_cols[field] = next_col
                        ws.cell(row=1, column=next_col, value=field).font = Font(bold=True)
                        next_col += 1
                    else:
                        target_cols[field] = col_idx + 1
                target_rows = []
                for row_num in range(2, ws.max_row + 1):
                    cont_no = normalize_cell_value(ws.cell(row=row_num, column=cont_idx + 1).value)
                    if not cont_no:
                        continue
                    target_rows.append((row_num, cont_no))
                    if limit and len(target_rows) >= limit:
                        break

            unique_cont_nos = list(dict.fromkeys(cont_no for _, cont_no in target_rows))
            self.ui_queue.put(("status_log", f"Memproses {len(target_rows)} baris ({len(unique_cont_nos)} CONT_NO unik)..."))
            results, stopped = self._fetch_status_batch(unique_cont_nos, api_url, workers)

            stats = {"total": len(target_rows), "processed": 0, "sukses": 0, "error": 0, "stopped": stopped}
            processed_rows: list[tuple[int, str]] = []
            for row_id, cont_no in target_rows:
                if cont_no not in results:
                    continue
                res = results[cont_no]
                row_values = format_status_row_values(res)
                stats["processed"] += 1
                stats["sukses" if res.ok else "error"] += 1
                processed_rows.append((row_id, cont_no))
                if is_csv:
                    for field, col_idx in target_cols.items():
                        csv_rows[row_id][col_idx] = row_values[field]
                else:
                    for field, col_num in target_cols.items():
                        ws.cell(row=row_id, column=col_num, value=row_values[field])

            out_info = ""
            if processed_rows:
                if is_csv:
                    with output_path.open("w", encoding="utf-8", newline="") as f:
                        csv.writer(f).writerows(csv_rows)
                else:
                    wb.save(output_path)

                json_path = output_path.with_suffix(".json")
                json_payload = [results[cont_no].to_output_dict() for _, cont_no in processed_rows]
                json_path.write_text(json.dumps(json_payload, indent=2, ensure_ascii=False), encoding="utf-8")
                out_info = f"{output_path}\nJSON: {json_path}"

            self.ui_queue.put(("batch_status_done", (True, stats, out_info)))
        except Exception as exc:
            self.ui_queue.put(("batch_status_done", (False, str(exc), "")))

    def _fetch_skip_batch(self, unique_cont_nos: list[str], api_url: str, workers: int) -> tuple[dict[str, Any], bool]:
        results: dict[str, Any] = {}
        funding_url = self.env_vars.get("API_FUNDING_URL", DEFAULT_FUNDING_API_URL)

        def _on_skip_result(res: Any, done: int, total_items: int) -> bool:
            results[res.cont_no] = res
            pct = (done / total_items * 100.0) if total_items else 100.0
            self.ui_queue.put(
                ("skip_progress", (pct, f"[{done}/{total_items}] {res.cont_no} -> {summarize_skip_result(res)}"))
            )
            if res.http_code in (401, 403):
                raise PermissionError(f"Sesi/token ditolak server ({res.error}). Silakan login ulang.")
            return False

        _, stopped = execute_cancellable_tasks(
            items=unique_cont_nos,
            workers=workers,
            stop_event=self.stop_event,
            task_fn=lambda cont_no: call_status_api_with_curl(
                cont_no=cont_no,
                curl_bin=self.curl_bin,
                api_url=api_url,
                token=self.access_token,
                funding_url=funding_url,
            ),
            on_result=_on_skip_result,
        )
        return results, stopped

    def _run_skip_worker(
        self,
        input_path: Path,
        output_path: Path,
        api_url: str,
        workers: int,
        limit: int,
    ) -> None:
        try:
            batch = SkipBatch(input_path, limit=limit)
            unique_cont_nos = batch.unique_cont_nos
            self.ui_queue.put(
                ("skip_log", f"Memproses {len(batch.target_rows)} baris ({len(unique_cont_nos)} CONT_NO unik)...")
            )
            results, stopped = self._fetch_skip_batch(unique_cont_nos, api_url, workers)

            stats, processed_rows = batch.apply(results)
            stats["stopped"] = stopped

            out_info = ""
            if processed_rows:
                batch.save(output_path)
                json_path = output_path.with_suffix(".json")
                json_payload = [to_skip_output_dict(results[cont_no]) for _, cont_no in processed_rows]
                json_path.write_text(json.dumps(json_payload, indent=2, ensure_ascii=False), encoding="utf-8")
                out_info = f"{output_path}\nJSON: {json_path}"

            self.ui_queue.put(("skip_done", (True, stats, out_info)))
        except Exception as exc:
            self.ui_queue.put(("skip_done", (False, str(exc), "")))

    def _poll_queue(self) -> None:
        while True:
            try:
                event, payload = self.ui_queue.get_nowait()
            except queue.Empty:
                break

            if event == "login_done":
                ok, token, username, err = payload  # type: ignore[misc]
                self.login_btn.configure(state="normal")
                if ok:
                    self.access_token = token
                    self.logged_in_user = username
                    self.login_status_var.set("")
                    self.user_banner_var.set(f"Login sebagai: {username} (Token aktif)")
                    self._show_main()
                else:
                    self.login_status_var.set(f"Login gagal: {err}")
            elif event == "schd_log":
                self._append_log(self.schd_log_box, str(payload))
            elif event == "schd_progress":
                pct, msg = payload  # type: ignore[misc]
                self.schd_progress_var.set(pct)
                self._append_log(self.schd_log_box, msg)
            elif event == "schd_done":
                self._set_busy(False)
                success, info, out_file = payload  # type: ignore[misc]
                if success:
                    stats, stopped = info  # type: ignore[misc]
                    prefix = "Dihentikan!" if stopped else "Selesai!"
                    summary = (
                        f"{prefix} Diproses: {stats['processed']}/{stats['total']} | double: {stats['double']} | "
                        f"tidak di temukan: {stats['tidak di temukan']} | error: {stats['error']}"
                    )
                    self.schd_summary_var.set(summary)
                    out_note = f"\nOutput: {out_file}" if out_file else "\nTidak ada file disimpan."
                    self._append_log(self.schd_log_box, f"\n{summary}{out_note}")
                    msg_body = f"{summary}\n\nFile disimpan ke:\n{out_file}" if out_file else summary
                    messagebox.showinfo("Dihentikan" if stopped else "Selesai", msg_body)
                else:
                    self.schd_summary_var.set(f"Gagal: {info}")
                    self._append_log(self.schd_log_box, f"\n[ERROR] {info}")
                    messagebox.showerror("Error", str(info))
            elif event == "status_log":
                self._append_log(self.status_log_box, str(payload))
            elif event == "status_progress":
                pct, msg = payload  # type: ignore[misc]
                self.status_progress_var.set(pct)
                self._append_log(self.status_log_box, msg)
            elif event == "quick_status_done":
                self._set_busy(False)
                success, info, json_text = payload  # type: ignore[misc]
                if success:
                    stopped = info.get("stopped", False)
                    prefix = "Dihentikan!" if stopped else "Selesai!"
                    summary = (
                        f"{prefix} Diproses: {info['processed']}/{info['total']} | "
                        f"Sukses: {info['sukses']} | Error: {info['error']}"
                    )
                    self.status_summary_var.set(summary)
                    if json_text:
                        self._append_log(self.status_log_box, f"\n--- Hasil JSON ---\n{json_text}")
                    else:
                        self._append_log(self.status_log_box, f"\n{summary}")
                else:
                    self.status_summary_var.set(f"Gagal: {info}")
                    self._append_log(self.status_log_box, f"\n[ERROR] {info}")
                    messagebox.showerror("Error", str(info))
            elif event == "skip_log":
                self._append_log(self.skip_log_box, str(payload))
            elif event == "skip_progress":
                pct, msg = payload  # type: ignore[misc]
                self.skip_progress_var.set(pct)
                self._append_log(self.skip_log_box, msg)
            elif event == "skip_done":
                self._set_busy(False)
                success, info, out_info = payload  # type: ignore[misc]
                if success:
                    stopped = info.get("stopped", False)
                    prefix = "Dihentikan!" if stopped else "Selesai!"
                    summary = (
                        f"{prefix} Diproses: {info['processed']}/{info['total']} | "
                        f"Skip Angsuran: {info['skip']} | Sukses: {info['sukses']} | Error: {info['error']}"
                    )
                    self.skip_summary_var.set(summary)
                    out_note = f"\nOutput: {out_info}" if out_info else "\nTidak ada file disimpan."
                    self._append_log(self.skip_log_box, f"\n{summary}{out_note}")
                    msg_body = f"{summary}\n\nFile disimpan ke:\n{out_info}" if out_info else summary
                    messagebox.showinfo("Dihentikan" if stopped else "Selesai", msg_body)
                else:
                    self.skip_summary_var.set(f"Gagal: {info}")
                    self._append_log(self.skip_log_box, f"\n[ERROR] {info}")
                    messagebox.showerror("Error", str(info))
            elif event == "version_checked":
                ver_status, show_popup = payload  # type: ignore[misc]
                self._apply_version_status(ver_status, show_popup)
            elif event == "batch_status_done":
                self._set_busy(False)
                success, info, out_info = payload  # type: ignore[misc]
                if success:
                    stopped = info.get("stopped", False)
                    prefix = "Dihentikan!" if stopped else "Selesai!"
                    summary = (
                        f"{prefix} Diproses: {info['processed']}/{info['total']} | "
                        f"Sukses: {info['sukses']} | Error: {info['error']}"
                    )
                    self.status_summary_var.set(summary)
                    out_note = f"\nOutput: {out_info}" if out_info else "\nTidak ada file disimpan."
                    self._append_log(self.status_log_box, f"\n{summary}{out_note}")
                    msg_body = f"{summary}\n\nFile disimpan ke:\n{out_info}" if out_info else summary
                    messagebox.showinfo("Dihentikan" if stopped else "Selesai", msg_body)
                else:
                    self.status_summary_var.set(f"Gagal: {info}")
                    self._append_log(self.status_log_box, f"\n[ERROR] {info}")
                    messagebox.showerror("Error", str(info))
            elif event == "version_checked":
                ver_status, show_popup = payload  # type: ignore[misc]
                self._apply_version_status(ver_status, show_popup)

        self.root.after(100, self._poll_queue)


def main() -> None:
    root = tk.Tk()
    ContractCheckerApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
