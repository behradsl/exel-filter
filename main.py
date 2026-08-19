#!/usr/bin/env python3
"""Fill ProductionOrderOperationID into a Rahkaran primitive-confirmation Excel."""

from __future__ import annotations

import json
import os
import re
import sys
import threading
import traceback
from copy import copy
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
import tkinter as tk

import openpyxl
from openpyxl.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

import pyodbc


LOOKUP_SQL = """
SELECT poo.ProductionOrderOperationID
FROM PAC3.ProductionOrder po
INNER JOIN PAC3.ProductionOrderSequence pos
    ON pos.ProductionOrderRef = po.ProductionOrderID
INNER JOIN PAC3.ProductionOrderOperation poo
    ON poo.ProductionOrderSequenceRef = pos.ProductionOrderSequenceID
INNER JOIN MMG3.WorkCenter w
    ON w.WorkCenterID = poo.WorkCenterRef
WHERE po.Number = ?
  AND w.Number = ?
  AND poo.Rank = ?
"""

PREFERRED_DRIVERS = [
    "ODBC Driver 18 for SQL Server",
    "ODBC Driver 17 for SQL Server",
    "ODBC Driver 13 for SQL Server",
    "SQL Server Native Client 11.0",
    "SQL Server",
]

OUTPUT_HEADERS = [
    "مدت زمان عملیات(دقیقه)",
    "مقدار سالم",
    "مقدار ضایعات",
    "مقدار دوباره کاری",
    "سفارش تولید (شماره)",
    "مرکز کاری (شماره)",
    "کالا (کد)",
    "تاریخ",
    "عملیات سفارش ساخت (شناسه)",
]

COL_DURATION = "مدت زمان عملیات(دقیقه)"
COL_GOOD = "مقدار سالم"
COL_SCRAP = "مقدار ضایعات"
COL_REWORK = "مقدار دوباره کاری"
COL_PO = "سفارش تولید (شماره)"
COL_WC = "مرکز کاری (شماره)"
COL_PART = "کالا (کد)"
COL_DATE = "تاریخ"
COL_OP_NO = "عملیات سفارش ساخت (شماره)"
COL_OP_ID = "عملیات سفارش ساخت (شناسه)"
COL_OP_TITLE = "عملیات سفارش ساخت (عنوان)"


def app_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def config_path() -> Path:
    return app_dir() / "config.json"


def load_config() -> dict:
    path = config_path()
    if not path.exists():
        cfg = default_config()
        save_config(cfg)
        return cfg
    with path.open(encoding="utf-8") as f:
        data = json.load(f)
    merged = default_config()
    merged.update({k: v for k, v in data.items() if k in merged})
    return merged


def default_config() -> dict:
    return {
        "server": "SERVER_NAME",
        "database": "DATABASE_NAME",
        "trusted_connection": True,
        "username": "",
        "password": "",
        "odbc_driver": "",
        "encrypt": False,
    }


def save_config(cfg: dict) -> None:
    with config_path().open("w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)
        f.write("\n")


def pick_driver(configured: str) -> str:
    available = list(pyodbc.drivers())
    if configured and configured in available:
        return configured
    for name in PREFERRED_DRIVERS:
        if name in available:
            return name
    sql_like = [d for d in available if "SQL Server" in d]
    if sql_like:
        return sql_like[0]
    raise RuntimeError(
        "No SQL Server ODBC driver was found. Install "
        "'ODBC Driver 17 for SQL Server' (or 18), then retry.\n"
        f"Installed drivers: {available or '(none)'}"
    )


def build_conn_str(cfg: dict) -> str:
    driver = pick_driver(str(cfg.get("odbc_driver") or "").strip())
    server = str(cfg.get("server") or "").strip()
    database = str(cfg.get("database") or "").strip()
    if not server or server == "SERVER_NAME":
        raise RuntimeError("Set 'server' in config.json (next to the exe).")
    if not database or database == "DATABASE_NAME":
        raise RuntimeError("Set 'database' in config.json (next to the exe).")

    parts = [
        f"DRIVER={{{driver}}}",
        f"SERVER={server}",
        f"DATABASE={database}",
    ]
    if cfg.get("trusted_connection", True):
        parts.append("Trusted_Connection=yes")
    else:
        user = str(cfg.get("username") or "").strip()
        password = str(cfg.get("password") or "")
        if not user:
            raise RuntimeError("SQL auth is on, but username is empty.")
        parts.append(f"UID={user}")
        parts.append(f"PWD={password}")
    parts.append("Encrypt=yes" if cfg.get("encrypt") else "Encrypt=no")
    return ";".join(parts) + ";"


def connect_db(cfg: dict):
    return pyodbc.connect(build_conn_str(cfg))


def normalize_header(value) -> str:
    if value is None:
        return ""
    text = str(value).replace("\u200c", "").replace("\xa0", " ")
    text = re.sub(r"\s+", " ", text).strip()
    return text


def header_map(headers: list[str]) -> dict[str, int]:
    mapping: dict[str, int] = {}
    for idx, raw in enumerate(headers):
        name = normalize_header(raw)
        if not name:
            continue
        mapping[name] = idx
        if "سفارش تولید" in name and "شماره" in name:
            mapping[COL_PO] = idx
        elif "مرکز کاری" in name:
            mapping[COL_WC] = idx
        elif "کالا" in name:
            mapping[COL_PART] = idx
        elif name == "تاریخ" or name.startswith("تاریخ"):
            if COL_DATE not in mapping:
                mapping[COL_DATE] = idx
        elif "مدت زمان" in name:
            mapping[COL_DURATION] = idx
        elif name == COL_GOOD or "مقدار سالم" in name:
            mapping[COL_GOOD] = idx
        elif "ضایعات" in name:
            mapping[COL_SCRAP] = idx
        elif "دوباره" in name:
            mapping[COL_REWORK] = idx
        elif "عملیات سفارش ساخت" in name:
            if "شناسه" in name:
                mapping[COL_OP_ID] = idx
            elif "شماره" in name or "رتبه" in name.lower() or "rank" in name.lower():
                mapping[COL_OP_NO] = idx
            elif "عنوان" in name:
                mapping[COL_OP_TITLE] = idx
            else:
                mapping.setdefault(COL_OP_NO, idx)
    return mapping


def cell_value(row: tuple, mapping: dict[str, int], key: str):
    idx = mapping.get(key)
    if idx is None or idx >= len(row):
        return None
    return row[idx]


def to_number(value):
    if value is None or value == "":
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        if value.is_integer():
            return int(value)
        return value
    text = str(value).strip().replace(",", "")
    if not text:
        return None
    try:
        number = float(text)
    except ValueError:
        return text
    if number.is_integer():
        return int(number)
    return number


def default_output_path(input_path: Path) -> Path:
    name = input_path.name
    match = re.search(r"\((\d+)\)\s*\.xlsx$", name, flags=re.IGNORECASE)
    if match:
        current = match.group(1)
        if current == "3":
            replaced = re.sub(r"\(3\)\s*\.xlsx$", "(5).xlsx", name, flags=re.IGNORECASE)
            return input_path.with_name(replaced)
    return input_path.with_name(f"{input_path.stem} - خروجی.xlsx")


def lookup_poo_id(cursor, po_number, wc_number, rank, cache: dict):
    key = (po_number, wc_number, rank)
    if key in cache:
        return cache[key]
    cursor.execute(LOOKUP_SQL, (po_number, wc_number, rank))
    rows = cursor.fetchall()
    if not rows:
        cache[key] = (None, 0)
        return cache[key]
    cache[key] = (rows[0][0], len(rows))
    return cache[key]


def copy_cell_style(source, target) -> None:
    if source.has_style:
        target.font = copy(source.font)
        target.border = copy(source.border)
        target.fill = copy(source.fill)
        target.number_format = source.number_format
        target.protection = copy(source.protection)
        target.alignment = copy(source.alignment)


def process_workbook(input_path: Path, output_path: Path, cfg: dict, log) -> tuple[int, int]:
    wb = openpyxl.load_workbook(input_path)
    ws = wb.active
    headers = [normalize_header(c.value) for c in next(ws.iter_rows(min_row=1, max_row=1))]
    mapping = header_map(headers)

    missing = [name for name in (COL_PO, COL_WC, COL_OP_NO) if name not in mapping]
    if missing:
        raise RuntimeError(
            "Required columns were not found in the first sheet:\n- "
            + "\n- ".join(missing)
        )

    rank_key = COL_OP_NO
    log(f"Using Rank from column: {rank_key}")

    out = Workbook()
    out_ws: Worksheet = out.active
    out_ws.title = ws.title or "sheet1"
    for col_idx, title in enumerate(OUTPUT_HEADERS, start=1):
        out_ws.cell(1, col_idx, title)
        src = ws.cell(1, col_idx)
        copy_cell_style(src, out_ws.cell(1, col_idx))

    for col_idx, col_dim in ws.column_dimensions.items():
        out_ws.column_dimensions[col_idx].width = col_dim.width

    conn = connect_db(cfg)
    found = 0
    missing_count = 0
    try:
        cursor = conn.cursor()
        cache: dict = {}
        out_row = 2
        for row_idx, row in enumerate(
            ws.iter_rows(min_row=2, values_only=True), start=2
        ):
            if row is None or all(v is None or str(v).strip() == "" for v in row):
                continue
            po_number = to_number(cell_value(row, mapping, COL_PO))
            wc_number = to_number(cell_value(row, mapping, COL_WC))
            rank = to_number(cell_value(row, mapping, rank_key))

            values_by_header = {
                COL_DURATION: cell_value(row, mapping, COL_DURATION),
                COL_GOOD: cell_value(row, mapping, COL_GOOD),
                COL_SCRAP: cell_value(row, mapping, COL_SCRAP),
                COL_REWORK: cell_value(row, mapping, COL_REWORK),
                COL_PO: cell_value(row, mapping, COL_PO),
                COL_WC: cell_value(row, mapping, COL_WC),
                COL_PART: cell_value(row, mapping, COL_PART),
                COL_DATE: cell_value(row, mapping, COL_DATE),
            }

            poo_id = None
            if po_number is None or wc_number is None or rank is None:
                log(
                    f"Row {row_idx}: skipped (missing "
                    f"po={po_number}, workcenter={wc_number}, rank={rank})"
                )
                missing_count += 1
            else:
                poo_id, match_count = lookup_poo_id(
                    cursor, po_number, wc_number, rank, cache
                )
                if poo_id is None:
                    missing_count += 1
                    log(
                        f"Row {row_idx}: no POO for po={po_number}, "
                        f"workcenter={wc_number}, rank={rank}"
                    )
                else:
                    found += 1
                    extra = ""
                    if match_count > 1:
                        extra = f" (warning: {match_count} matches, first ID used)"
                    log(
                        f"Row {row_idx}: po={po_number}, workcenter={wc_number}, "
                        f"rank={rank} -> poo={poo_id}{extra}"
                    )

            for col_idx, title in enumerate(OUTPUT_HEADERS, start=1):
                value = poo_id if title == COL_OP_ID else values_by_header.get(title)
                cell = out_ws.cell(out_row, col_idx, value)
                src = ws.cell(row_idx, col_idx)
                copy_cell_style(src, cell)
            out_row += 1
    finally:
        conn.close()

    output_path.parent.mkdir(parents=True, exist_ok=True)
    out.save(output_path)
    return found, missing_count


class App(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("سند عملکرد اولیه — پر کردن شناسه عملیات")
        self.geometry("820x620")
        self.minsize(720, 520)

        self.cfg = load_config()
        self.input_var = tk.StringVar()
        self.output_var = tk.StringVar()
        self.status_var = tk.StringVar(value=self._config_status())
        self.busy = False

        self._build_ui()

    def _config_status(self) -> str:
        server = self.cfg.get("server") or "?"
        database = self.cfg.get("database") or "?"
        auth = "Windows" if self.cfg.get("trusted_connection", True) else "SQL"
        return f"DB: {server} / {database}  ({auth} auth)   config: {config_path()}"

    def _build_ui(self) -> None:
        pad = {"padx": 12, "pady": 6}
        root = ttk.Frame(self, padding=12)
        root.pack(fill="both", expand=True)

        ttk.Label(
            root,
            text="Select the source Excel (سند عملکرد اولیه 3). The app looks up "
            "ProductionOrderOperationID and writes the destination Excel (5).",
            wraplength=760,
        ).pack(anchor="w", **pad)

        in_row = ttk.Frame(root)
        in_row.pack(fill="x", **pad)
        ttk.Label(in_row, text="Input Excel", width=14).pack(side="left")
        ttk.Entry(in_row, textvariable=self.input_var).pack(
            side="left", fill="x", expand=True, padx=6
        )
        ttk.Button(in_row, text="Browse...", command=self.browse_input).pack(side="left")

        out_row = ttk.Frame(root)
        out_row.pack(fill="x", **pad)
        ttk.Label(out_row, text="Output Excel", width=14).pack(side="left")
        ttk.Entry(out_row, textvariable=self.output_var).pack(
            side="left", fill="x", expand=True, padx=6
        )
        ttk.Button(out_row, text="Browse...", command=self.browse_output).pack(
            side="left"
        )

        btn_row = ttk.Frame(root)
        btn_row.pack(fill="x", **pad)
        ttk.Button(btn_row, text="Settings / config.json", command=self.open_settings).pack(
            side="left"
        )
        ttk.Button(btn_row, text="Test connection", command=self.test_connection).pack(
            side="left", padx=8
        )
        self.run_btn = ttk.Button(
            btn_row, text="Generate output Excel", command=self.start_run
        )
        self.run_btn.pack(side="right")

        ttk.Label(root, textvariable=self.status_var, wraplength=760).pack(
            anchor="w", **pad
        )

        ttk.Label(root, text="Log").pack(anchor="w", padx=12)
        self.log_text = tk.Text(root, height=18, wrap="word")
        self.log_text.pack(fill="both", expand=True, padx=12, pady=(0, 8))

        self.log(
            "Lookup: po.Number = سفارش تولید (شماره), "
            "w.Number = مرکز کاری (شماره), poo.Rank = عملیات سفارش ساخت (شماره).\n"
            "Output last column: عملیات سفارش ساخت (شناسه) = ProductionOrderOperationID."
        )

    def log(self, message: str) -> None:
        self.log_text.insert("end", message.rstrip() + "\n")
        self.log_text.see("end")
        self.update_idletasks()

    def browse_input(self) -> None:
        path = filedialog.askopenfilename(
            title="Select source Excel",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
        )
        if not path:
            return
        self.input_var.set(path)
        if not self.output_var.get().strip():
            self.output_var.set(str(default_output_path(Path(path))))

    def browse_output(self) -> None:
        initial = self.output_var.get().strip()
        path = filedialog.asksaveasfilename(
            title="Save output Excel",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            initialfile=Path(initial).name if initial else "سند عملکرد اولیه (5).xlsx",
        )
        if path:
            self.output_var.set(path)

    def open_settings(self) -> None:
        SettingsDialog(self)

    def test_connection(self) -> None:
        try:
            conn = connect_db(self.cfg)
            conn.close()
        except Exception as exc:
            messagebox.showerror("Connection failed", str(exc))
            self.log(f"Connection failed: {exc}")
            return
        messagebox.showinfo("Connection OK", "Connected to SQL Server successfully.")
        self.log("Connection test succeeded.")

    def start_run(self) -> None:
        if self.busy:
            return
        input_path = Path(self.input_var.get().strip())
        output_path = Path(self.output_var.get().strip())
        if not input_path.is_file():
            messagebox.showerror("Missing input", "Select a valid source Excel file.")
            return
        if not output_path.parent.exists():
            messagebox.showerror("Missing output folder", "Select a valid output path.")
            return
        if input_path.resolve() == output_path.resolve():
            messagebox.showerror(
                "Same file",
                "Input and output cannot be the same file. Choose another output path.",
            )
            return

        self.busy = True
        self.run_btn.configure(state="disabled")
        self.log(f"Reading: {input_path}")
        self.log(f"Writing: {output_path}")

        def worker():
            try:
                found, missing = process_workbook(
                    input_path, output_path, self.cfg, lambda m: self.after(0, self.log, m)
                )
            except Exception as exc:
                err = "".join(traceback.format_exception_only(type(exc), exc)).strip()
                self.after(0, self._run_failed, err)
                return
            self.after(0, self._run_ok, output_path, found, missing)

        threading.Thread(target=worker, daemon=True).start()

    def _run_ok(self, output_path: Path, found: int, missing: int) -> None:
        self.busy = False
        self.run_btn.configure(state="normal")
        self.log(f"Done. IDs found: {found}, missing: {missing}")
        self.log(f"Saved: {output_path}")
        messagebox.showinfo(
            "Finished",
            f"Saved:\n{output_path}\n\nIDs found: {found}\nMissing: {missing}",
        )
        try:
            os.startfile(output_path)  # type: ignore[attr-defined]
        except OSError:
            pass

    def _run_failed(self, err: str) -> None:
        self.busy = False
        self.run_btn.configure(state="normal")
        self.log(f"ERROR: {err}")
        messagebox.showerror("Failed", err)


class SettingsDialog(tk.Toplevel):
    def __init__(self, app: App) -> None:
        super().__init__(app)
        self.app = app
        self.title("Database settings")
        self.resizable(False, False)
        self.transient(app)
        self.grab_set()

        cfg = app.cfg
        self.server_var = tk.StringVar(value=str(cfg.get("server") or ""))
        self.database_var = tk.StringVar(value=str(cfg.get("database") or ""))
        self.user_var = tk.StringVar(value=str(cfg.get("username") or ""))
        self.password_var = tk.StringVar(value=str(cfg.get("password") or ""))
        self.driver_var = tk.StringVar(value=str(cfg.get("odbc_driver") or ""))
        self.trusted_var = tk.BooleanVar(value=bool(cfg.get("trusted_connection", True)))
        self.encrypt_var = tk.BooleanVar(value=bool(cfg.get("encrypt", False)))

        frm = ttk.Frame(self, padding=12)
        frm.pack(fill="both", expand=True)

        def add_row(label, var, show=None):
            row = ttk.Frame(frm)
            row.pack(fill="x", pady=4)
            ttk.Label(row, text=label, width=18).pack(side="left")
            ttk.Entry(row, textvariable=var, width=42, show=show).pack(
                side="left", fill="x", expand=True
            )

        add_row("Server", self.server_var)
        add_row("Database", self.database_var)
        add_row("ODBC driver", self.driver_var)
        add_row("SQL username", self.user_var)
        add_row("SQL password", self.password_var, show="*")
        ttk.Checkbutton(
            frm, text="Windows authentication", variable=self.trusted_var
        ).pack(anchor="w", pady=4)
        ttk.Checkbutton(frm, text="Encrypt", variable=self.encrypt_var).pack(
            anchor="w", pady=4
        )
        ttk.Label(
            frm,
            text="Leave ODBC driver empty to auto-detect. "
            f"Settings file: {config_path()}",
            wraplength=420,
        ).pack(anchor="w", pady=8)

        btns = ttk.Frame(frm)
        btns.pack(fill="x", pady=8)
        ttk.Button(btns, text="Save", command=self.save).pack(side="right")
        ttk.Button(btns, text="Cancel", command=self.destroy).pack(side="right", padx=8)

    def save(self) -> None:
        cfg = {
            "server": self.server_var.get().strip(),
            "database": self.database_var.get().strip(),
            "trusted_connection": bool(self.trusted_var.get()),
            "username": self.user_var.get().strip(),
            "password": self.password_var.get(),
            "odbc_driver": self.driver_var.get().strip(),
            "encrypt": bool(self.encrypt_var.get()),
        }
        save_config(cfg)
        self.app.cfg = cfg
        self.app.status_var.set(self.app._config_status())
        self.app.log(f"Saved config: {config_path()}")
        self.destroy()


def main() -> int:
    app = App()
    args = [a for a in sys.argv[1:] if not a.startswith("-")]
    if args:
        input_path = Path(args[0])
        app.input_var.set(str(input_path))
        if len(args) > 1:
            app.output_var.set(args[1])
        elif input_path.exists():
            app.output_var.set(str(default_output_path(input_path)))
    app.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
