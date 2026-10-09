"""Small desktop interface for importing and browsing Materials_Master.xlsx."""

from __future__ import annotations

import os
import threading
import tkinter as tk
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Callable
from urllib.parse import quote, urlencode, urlunsplit

import psycopg
from psycopg import sql
from psycopg.conninfo import conninfo_to_dict

from import_materials_master import (
    ImportKeyIssue,
    ImportKeyResolutionError,
    TABLES,
    ensure_material_family_constraints,
    ensure_material_process_lookup,
    ensure_measurement_constraints,
    ensure_process_scope_constraints,
    run_import,
)
from import_job import (
    CALCULATED_JOB_TABLES,
    JOB_SOURCE_TABLES,
    create_blank_job_workbook,
    delete_job,
    export_job_workbook,
    find_job_schema,
    ensure_spec_material_foreign_key,
    import_job_workbook,
    list_jobs,
    recalculate_job_outputs,
    replace_bluebeam_takeoff_from_csv,
)
from pivot_views import (
    build_material_groups,
    build_time_groups,
    material_investigation_filters,
    material_list_to_rtf,
    time_investigation_filters,
)


TEMPLATES_DIRECTORY = Path(
    r"G:\.shortcut-targets-by-id\1KtSLzAIIm2L8j4qOCWBYGeOvenfntvnY"
    r"\Estimating & Pre-construction\01 - Preconstruction\Templates"
)
DEFAULT_WORKBOOK = TEMPLATES_DIRECTORY / "Materials_Master.xlsx"
SCHEMA_NAME = "materials_master"
MAX_DISPLAY_ROWS = 1000
LOCAL_APP_DATA = Path(
    os.environ.get(
        "LOCALAPPDATA",
        str(Path.home() / "AppData" / "Local"),
    )
)
# TODO: Replace this plain-text file with secure credential storage.
CONNECTION_URL_FILE = LOCAL_APP_DATA / "TakeoffHelper" / "postgres_url"


# Display labels keep database table names readable in the Materials Master tabs.
TABLE_TITLES = {
    "material_families": "Material Families",
    "materials": "Materials",
    "stock_sizes": "Stock Sizes",
    "processes": "Processes",
    "material_process_lookup": "Material and Process Keys",
    "uses": "Uses",
    "fasteners": "Fasteners",
    "measurements": "Measurements",
    "substrates": "Substrates",
    "scopes_and_codes": "Scopes and Codes",
    "data_validations": "Data Validations",
    "defined_names": "Defined Names",
    "sheet_imports": "Import History",
}

# These mappings identify related tables used by the row editors.
ForeignKeyReference = tuple[str, str] | tuple[str, str, str]

FOREIGN_KEY_COLUMNS = {
    "spec_material": {
        "material": (SCHEMA_NAME, "materials", "material"),
    },
    "materials": {
        "material_family": (SCHEMA_NAME, "material_families", "material_family"),
    },
    "processes": {
        "measured": (SCHEMA_NAME, "measurements", "measurement"),
        "buyout_metric": (SCHEMA_NAME, "measurements", "measurement"),
        "code": ("scopes_and_codes", "scope"),
    },
    "uses": {
        "process": ("processes", "process"),
        "material": (SCHEMA_NAME, "material_process_lookup", "name"),
        "metric": (SCHEMA_NAME, "measurements", "measurement"),
    },
    "fasteners": {
        "from_substrate": ("substrates", "substrate"),
        "to_substrate": ("substrates", "substrate"),
    },
}
ALL_MATERIAL_FAMILIES = "All families"
UNASSIGNED_MATERIAL_FAMILY = "(No family)"
SUPP_PROCESS_FOREIGN_KEYS: dict[str, ForeignKeyReference] = {
    "measured": (SCHEMA_NAME, "measurements", "measurement"),
    "buyout_metric": (SCHEMA_NAME, "measurements", "measurement"),
}
SUPP_USE_FOREIGN_KEYS: dict[str, ForeignKeyReference] = {
    "matl": ("material_process_lookup", "name"),
    "metric": (SCHEMA_NAME, "measurements", "measurement"),
}


def _use_foreign_keys(
    schema_name: str, uses_table: str, process_table: str
) -> dict[str, ForeignKeyReference]:
    if schema_name == SCHEMA_NAME:
        return FOREIGN_KEY_COLUMNS.get(uses_table, {})
    return {
        "process": (process_table, "process"),
        **SUPP_USE_FOREIGN_KEYS,
    }


def _uses_table_for_process(process_table: str) -> str:
    return {
        "processes": "uses",
        "supp_processes": "supp_uses",
    }[process_table]


# Job tab labels include both imported source tables and calculated outputs.
JOB_TABLE_TITLES = {
    "bluebeam_takeoff": "BlueBeam Takeoff",
    "supp_processes": "SuppProcesses",
    "supp_uses": "SuppUses",
    "spec_material": "SpecMaterial",
    "material_takeoff": "Material List",
    "time_calculator": "Time Calculator",
    "bt_estimate": "Costs List",
}
NEW_JOB_OPTION = "+ New Job..."
IMPORT_MATERIAL_MASTER_LABEL = "Load Material Master from Workbook..."


class MaterialsMasterApp:
    # Initialize the main window, menus, job tabs, and saved connection state.
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Takeoff Helper - Materials Master")
        self.root.geometry("1100x700")
        self.dsn: str | None = os.environ.get("DATABASE_URL")
        if not self.dsn:
            try:
                if CONNECTION_URL_FILE.is_file():
                    self.dsn = (
                        CONNECTION_URL_FILE.read_text(encoding="utf-8").strip()
                        or None
                    )
            except OSError as exc:
                messagebox.showerror(
                    "Could not read PostgreSQL connection",
                    f"The saved connection URL could not be read:\n\n{exc}",
                    parent=self.root,
                )

        self.menu = tk.Menu(root)
        self.job_menu = tk.Menu(self.menu, tearoff=False)
        self.job_menu.add_command(
            label="Import Job Spreadsheet", command=self.start_job_import
        )
        self.job_menu.add_command(
            label="Export Job Spreadsheet", command=self.start_job_export
        )
        self.menu.add_cascade(label="Job", menu=self.job_menu)
        self.data_menu = tk.Menu(self.menu, tearoff=False)
        self.data_menu.add_command(
            label=IMPORT_MATERIAL_MASTER_LABEL, command=self.start_import
        )
        self.data_menu.add_command(
            label="Change PostgreSQL URL", command=self.change_connection
        )
        self.menu.add_cascade(label="Master", menu=self.data_menu)
        root.config(menu=self.menu)

        self.notebook = ttk.Notebook(root)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=8, pady=(8, 4))
        self.job_page = ttk.Frame(self.notebook)
        self.notebook.add(self.job_page, text="Job")
        self.job_schemas: dict[str, str] = {}
        self._active_job_name: str | None = None
        self._job_context_menu: tk.Menu | None = None
        self._new_job_in_progress = False
        self._bluebeam_import_in_progress = False
        self._job_export_in_progress = False
        self._pending_import_request = False
        self._build_job_tab()

        self.status = tk.StringVar(
            value=(
                "Set the PostgreSQL connection to check for Materials Master data, "
                "or import a job spreadsheet from the Job tab."
            )
        )
        ttk.Label(root, textvariable=self.status, anchor=tk.W).pack(
            fill=tk.X, padx=10, pady=(2, 8)
        )
        if self.dsn:
            self._start_database_check(self.dsn)

    # Build the job selector, import control, and nested table notebook.
    def _build_job_tab(self) -> None:
        controls = ttk.Frame(self.job_page, padding=8)
        controls.pack(fill=tk.X)
        ttk.Label(controls, text="Job:").pack(side=tk.LEFT, padx=(0, 6))
        self.job_selection = tk.StringVar()
        self.job_selector = ttk.Combobox(
            controls,
            textvariable=self.job_selection,
            values=(NEW_JOB_OPTION,),
            state="readonly",
            width=36,
        )
        self.job_selector.pack(side=tk.LEFT, padx=(0, 12))
        self.job_selector.bind(
            "<<ComboboxSelected>>", self._job_selection_changed
        )
        self.job_selector.bind("<Button-3>", self._job_selector_context_menu)
        self.job_import_button = ttk.Button(
            controls,
            text="Import Job Spreadsheet",
            command=self.start_job_import,
        )
        self.job_import_button.pack(side=tk.LEFT)

        self.job_tables_notebook = ttk.Notebook(self.job_page)
        self.job_tables_notebook.pack(fill=tk.BOTH, expand=True, padx=8, pady=(0, 8))
        placeholder = ttk.Label(
            self.job_tables_notebook,
            text="Import a job spreadsheet or select a previously uploaded job.",
            anchor=tk.CENTER,
        )
        self.job_tables_notebook.add(placeholder, text="Job")

    # Choose a workbook and start its import after checking replacement intent.
    def start_job_import(self) -> None:
        selected_path = filedialog.askopenfilename(
            parent=self.root,
            title="Select job spreadsheet",
            filetypes=(
                ("Excel workbooks", "*.xlsx *.xlsm"),
            ),
        )
        if not selected_path:
            return
        if not self.dsn:
            self.change_connection()
            self.status.set(
                "Set the PostgreSQL connection, then select the job spreadsheet again."
            )
            return
        workbook_path = Path(selected_path)
        try:
            existing_schema = find_job_schema(self.dsn, workbook_path.stem.strip())
        except Exception as exc:
            messagebox.showerror(
                "Could not check uploaded jobs",
                str(exc),
                parent=self.root,
            )
            return

        replace_existing = False
        if existing_schema:
            replace_existing = messagebox.askyesno(
                "Replace existing job?",
                f"A job named {workbook_path.stem!r} already exists. "
                "Replace its uploaded data?",
                parent=self.root,
            )
            if not replace_existing:
                return

        self.job_import_button.configure(state=tk.DISABLED)
        self.status.set(f"Importing job {workbook_path.stem}...")
        thread = threading.Thread(
            target=self._job_import_worker,
            args=(workbook_path, self.dsn, replace_existing),
            daemon=True,
        )
        thread.start()

    # Export the selected job's importable data to a new workbook.
    def start_job_export(self) -> None:
        job_name = self.job_selection.get()
        schema_name = self.job_schemas.get(job_name)
        if not schema_name:
            messagebox.showerror(
                "No job selected",
                "Select a saved job before exporting its spreadsheet.",
                parent=self.root,
            )
            return
        if not self.dsn:
            messagebox.showerror(
                "PostgreSQL connection required",
                "Set the PostgreSQL connection before exporting a job.",
                parent=self.root,
            )
            return
        if self._job_export_in_progress:
            return

        selected_path = filedialog.asksaveasfilename(
            parent=self.root,
            title="Export job spreadsheet",
            initialdir=str(TEMPLATES_DIRECTORY),
            initialfile=f"{job_name}.xlsx",
            defaultextension=".xlsx",
            filetypes=(("Excel workbooks", "*.xlsx"),),
        )
        if not selected_path:
            return

        workbook_path = Path(selected_path)
        self._job_export_in_progress = True
        self.job_menu.entryconfigure(
            "Export Job Spreadsheet", state=tk.DISABLED
        )
        self.status.set(f"Exporting job {job_name}...")
        thread = threading.Thread(
            target=self._job_export_worker,
            args=(workbook_path, job_name, schema_name, self.dsn),
            daemon=True,
        )
        thread.start()

    # Write the workbook away from the UI thread and report completion to Tk.
    def _job_export_worker(
        self,
        workbook_path: Path,
        job_name: str,
        schema_name: str,
        dsn: str,
    ) -> None:
        try:
            export_job_workbook(workbook_path, dsn, schema_name)
        except Exception as exc:
            self.root.after(
                0, self._job_export_completed, job_name, workbook_path, str(exc)
            )
        else:
            self.root.after(
                0, self._job_export_completed, job_name, workbook_path, None
            )

    # Restore the menu and report whether the workbook was written.
    def _job_export_completed(
        self,
        job_name: str,
        workbook_path: Path,
        error: str | None,
    ) -> None:
        self._job_export_in_progress = False
        self.job_menu.entryconfigure(
            "Export Job Spreadsheet", state=tk.NORMAL
        )
        if error:
            self.status.set(f"Could not export job {job_name}.")
            messagebox.showerror(
                "Job export failed", error, parent=self.root
            )
            return
        self.status.set(f"Exported job {job_name} to {workbook_path}.")
        messagebox.showinfo(
            "Job export complete",
            f"Exported the job spreadsheet to:\n\n{workbook_path}",
            parent=self.root,
        )

    # Ask where to save a blank job workbook and import it as the active job.
    def start_new_job(self) -> None:
        if self._new_job_in_progress:
            return
        if not self.dsn:
            self.change_connection()
            if not self.dsn:
                return

        selected_path = filedialog.asksaveasfilename(
            parent=self.root,
            title="Create a new job workbook",
            initialdir=str(TEMPLATES_DIRECTORY),
            initialfile="New Job.xlsx",
            defaultextension=".xlsx",
            filetypes=(("Excel workbooks", "*.xlsx"),),
        )
        if not selected_path:
            return

        workbook_path = Path(selected_path)
        job_name = workbook_path.stem.strip()
        if not job_name:
            messagebox.showerror(
                "Invalid job name",
                "Enter a filename for the new job workbook.",
                parent=self.root,
            )
            return
        try:
            existing_schema = find_job_schema(self.dsn, job_name)
        except Exception as exc:
            messagebox.showerror(
                "Could not check uploaded jobs",
                str(exc),
                parent=self.root,
            )
            return
        if existing_schema:
            messagebox.showerror(
                "Job already exists",
                f"A job named {job_name!r} is already uploaded. Choose a "
                "different filename.",
                parent=self.root,
            )
            return

        self._new_job_in_progress = True
        self.job_selector.configure(state=tk.DISABLED)
        self.job_import_button.configure(state=tk.DISABLED)
        self.status.set(f"Creating job {job_name}...")
        thread = threading.Thread(
            target=self._new_job_worker,
            args=(workbook_path, self.dsn),
            daemon=True,
        )
        thread.start()

    # Save the empty workbook, import it, and fetch updated saved jobs.
    def _new_job_worker(self, workbook_path: Path, dsn: str) -> None:
        job_name = ""
        schema_name = ""
        try:
            create_blank_job_workbook(workbook_path)
            job_name, schema_name = import_job_workbook(workbook_path, dsn)
        except Exception as exc:
            self.root.after(
                0,
                self._new_job_completed,
                workbook_path,
                "",
                "",
                [],
                str(exc),
            )
            return

        try:
            jobs = list_jobs(dsn)
        except Exception as exc:
            self.root.after(
                0,
                self._new_job_completed,
                workbook_path,
                job_name,
                schema_name,
                [(job_name, schema_name)],
                f"The job was created, but the saved-job list could not be "
                f"refreshed:\n{exc}",
            )
            return
        self.root.after(
            0,
            self._new_job_completed,
            workbook_path,
            job_name,
            schema_name,
            jobs,
            None,
        )

    # Restore controls, select the new job, and report any creation failure.
    def _new_job_completed(
        self,
        workbook_path: Path,
        job_name: str,
        schema_name: str,
        jobs: list[tuple[str, str]],
        error: str | None,
    ) -> None:
        self._new_job_in_progress = False
        self.job_selector.configure(state="readonly")
        self.job_import_button.configure(state=tk.NORMAL)
        if error and not job_name:
            self.job_selection.set(self._active_job_name or "")
            message = error
            if workbook_path.is_file():
                message += (
                    f"\n\nThe blank workbook was saved at:\n{workbook_path}"
                )
            self.status.set("New job creation failed.")
            messagebox.showerror(
                "Could not create new job",
                message,
                parent=self.root,
            )
            return

        self._set_job_list(jobs, selected_job=job_name)
        self.job_selection.set(job_name)
        self._active_job_name = job_name
        try:
            self._show_job_tables(job_name, schema_name)
        except Exception as exc:
            detail = str(exc)
            if error:
                detail = f"{error}\n\n{detail}"
            self.status.set(f"Created {job_name}, but its tabs could not load.")
            messagebox.showerror(
                "Job created; could not load tabs",
                detail,
                parent=self.root,
            )
            return
        if error:
            self.status.set(
                f"Created {job_name}, but the saved-job list did not refresh."
            )
            messagebox.showwarning(
                "Job created; list refresh failed",
                error,
                parent=self.root,
            )
        else:
            self.status.set(f"Created new blank job {job_name}.")

    # Import a job workbook off the UI thread and report completion to Tk.
    def _job_import_worker(
        self,
        workbook_path: Path,
        dsn: str,
        replace_existing: bool,
        key_repairs: dict[tuple[str, str, int], str] | None = None,
    ) -> None:
        try:
            job_name, schema_name = import_job_workbook(
                workbook_path,
                dsn,
                replace_existing=replace_existing,
                key_repairs=key_repairs,
            )
        except ImportKeyResolutionError as exc:
            self.root.after(
                0,
                self._resolve_job_import_keys,
                workbook_path,
                dsn,
                replace_existing,
                exc.issues,
                key_repairs or {},
            )
            return
        except Exception as exc:
            self.root.after(
                0,
                self._job_import_completed,
                "",
                "",
                [],
                str(exc),
            )
            return

        try:
            jobs = list_jobs(dsn)
        except Exception as exc:
            self.root.after(
                0,
                self._job_import_completed,
                job_name,
                schema_name,
                [(job_name, schema_name)],
                f"The job was imported, but the saved-job list could not be refreshed:\n{exc}",
            )
            return
        self.root.after(
            0,
            self._job_import_completed,
            job_name,
            schema_name,
            jobs,
            None,
        )

    # Restore the import control and show the result of the background import.
    def _job_import_completed(
        self,
        job_name: str,
        schema_name: str,
        jobs: list[tuple[str, str]],
        error: str | None,
    ) -> None:
        self.job_import_button.configure(state=tk.NORMAL)
        if error:
            if not job_name:
                self.status.set("Job import failed.")
                messagebox.showerror("Job import failed", error, parent=self.root)
                return
            self._set_job_list(jobs, selected_job=job_name)
            try:
                self._show_job_tables(job_name, schema_name)
            except Exception as exc:
                error = f"{error}\n\nThe imported tables could not be displayed:\n{exc}"
            self.status.set(f"Imported job {job_name}, but the job list did not refresh.")
            messagebox.showwarning(
                "Job imported; refresh failed",
                error,
                parent=self.root,
            )
            return

        self._set_job_list(jobs)
        self.job_selection.set(job_name)
        self._active_job_name = job_name
        self._show_job_tables(job_name, schema_name)
        self.status.set(f"Imported job {job_name}.")

    # Populate the selector and retain the schema associated with each job.
    def _set_job_list(
        self,
        jobs: list[tuple[str, str]],
        selected_job: str | None = None,
    ) -> None:
        self.job_schemas = {name: schema for name, schema in jobs}
        self.job_selector.configure(
            values=(*self.job_schemas, NEW_JOB_OPTION)
        )
        if selected_job and selected_job in self.job_schemas:
            self.job_selection.set(selected_job)
            self._active_job_name = selected_job
        elif self.job_selection.get() not in self.job_schemas:
            self.job_selection.set("")
            self._active_job_name = None

    # Load the selected job's tables and report any database or display errors.
    def _job_selection_changed(self, _event: tk.Event) -> None:
        job_name = self.job_selection.get()
        if job_name == NEW_JOB_OPTION:
            self.job_selection.set(self._active_job_name or "")
            self.start_new_job()
            return
        schema_name = self.job_schemas.get(job_name)
        if not schema_name or not self.dsn:
            return
        try:
            self._show_job_tables(job_name, schema_name)
        except Exception as exc:
            self.status.set(f"Could not load job {job_name}.")
            messagebox.showerror(
                "Could not load job",
                str(exc),
                parent=self.root,
            )
        else:
            self._active_job_name = job_name
            self.status.set(f"Loaded job {job_name}.")

    # Show job actions for a saved job selected in the dropdown.
    def _job_selector_context_menu(self, event: tk.Event) -> str:
        job_name = self.job_selection.get()
        if job_name not in self.job_schemas:
            return "break"

        if self._job_context_menu is not None:
            self._job_context_menu.destroy()
        menu = tk.Menu(self.root, tearoff=False)
        self._job_context_menu = menu
        menu.add_command(
            label="Delete Job...",
            command=lambda: self._confirm_delete_job(job_name),
        )
        menu.tk_popup(event.x_root, event.y_root)
        return "break"

    # Ask for explicit confirmation before removing a job and its whole schema.
    def _confirm_delete_job(self, job_name: str) -> None:
        if not self.dsn or job_name not in self.job_schemas:
            return

        dialog = tk.Toplevel(self.root)
        dialog.title("Delete Job")
        dialog.transient(self.root)
        dialog.grab_set()
        ttk.Label(
            dialog,
            text=(
                f"Are you sure you want to delete {job_name!r} and all of its "
                "data from the database?"
            ),
            wraplength=380,
            justify=tk.LEFT,
        ).pack(fill=tk.X, padx=16, pady=(16, 12))
        buttons = ttk.Frame(dialog)
        buttons.pack(fill=tk.X, padx=12, pady=(0, 12))
        ttk.Button(buttons, text="Cancel", command=dialog.destroy).pack(
            side=tk.RIGHT, padx=(6, 0)
        )

        def confirm() -> None:
            dialog.destroy()
            self.job_selector.configure(state=tk.DISABLED)
            self.job_import_button.configure(state=tk.DISABLED)
            self.status.set(f"Deleting job {job_name} and its schema...")
            thread = threading.Thread(
                target=self._delete_job_worker,
                args=(job_name, self.dsn),
                daemon=True,
            )
            thread.start()

        ttk.Button(buttons, text="Delete", command=confirm).pack(side=tk.RIGHT)
        dialog.bind("<Escape>", lambda _event: dialog.destroy())
        dialog.columnconfigure(0, weight=1)

    # Delete the registered job schema off the UI thread and refresh saved jobs.
    def _delete_job_worker(self, job_name: str, dsn: str) -> None:
        try:
            delete_job(dsn, job_name)
        except Exception as exc:
            self.root.after(
                0,
                self._delete_job_completed,
                job_name,
                None,
                False,
                str(exc),
            )
            return
        try:
            jobs = list_jobs(dsn)
        except Exception as exc:
            self.root.after(
                0,
                self._delete_job_completed,
                job_name,
                None,
                True,
                str(exc),
            )
            return
        self.root.after(
            0,
            self._delete_job_completed,
            job_name,
            jobs,
            True,
            None,
        )

    # Update the dropdown and clear the deleted job's views after completion.
    def _delete_job_completed(
        self,
        job_name: str,
        jobs: list[tuple[str, str]] | None,
        deleted: bool,
        error: str | None,
    ) -> None:
        self.job_selector.configure(state="readonly")
        self.job_import_button.configure(state=tk.NORMAL)
        if not deleted:
            self.status.set(f"Could not delete job {job_name}.")
            messagebox.showerror(
                "Could not delete job",
                error or "The job could not be deleted.",
                parent=self.root,
            )
            return

        was_active = self._active_job_name == job_name
        if jobs is not None:
            selected_job = self.job_selection.get()
            self._set_job_list(
                jobs,
                selected_job=(
                    None if selected_job == job_name else selected_job
                ),
            )
        else:
            self.job_schemas.pop(job_name, None)
            self.job_selector.configure(
                values=(*self.job_schemas, NEW_JOB_OPTION)
            )
            if self.job_selection.get() == job_name:
                self.job_selection.set("")
            if was_active:
                self._active_job_name = None

        if was_active:
            self._clear_job_tables()
        if error:
            self.status.set(
                f"Deleted job {job_name}, but could not refresh the saved-job list."
            )
            messagebox.showwarning(
                "Job deleted; list refresh failed",
                f"The job schema was deleted, but the saved-job list could not "
                f"be refreshed:\n\n{error}",
                parent=self.root,
            )
        else:
            self.status.set(f"Deleted job {job_name} and its schema.")

    # Rebuild the selected job's source and calculated tabs from its schema.
    def _show_job_tables(self, job_name: str, schema_name: str) -> None:
        with psycopg.connect(self.dsn or "") as connection:
            available_tables = {
                row[0]
                for row in connection.execute(
                    "SELECT table_name FROM information_schema.tables "
                    "WHERE table_schema = %s AND table_type = 'BASE TABLE'",
                    (schema_name,),
                ).fetchall()
            }
            if "spec_material" in available_tables:
                ensure_spec_material_foreign_key(connection, schema_name)
            outputs_available = recalculate_job_outputs(connection, schema_name)
        for tab_id in self.job_tables_notebook.tabs():
            self.job_tables_notebook.forget(tab_id)
            self.job_tables_notebook.nametowidget(tab_id).destroy()
        for table_name, title in JOB_TABLE_TITLES.items():
            is_calculated = table_name in CALCULATED_JOB_TABLES
            if table_name not in available_tables and not is_calculated:
                continue
            page = ttk.Frame(self.job_tables_notebook)
            self.job_tables_notebook.add(page, text=title)
            if table_name == "bluebeam_takeoff":
                actions = ttk.Frame(page, padding=(6, 6, 6, 2))
                actions.pack(fill=tk.X)
                self._bluebeam_import_button = ttk.Button(
                    actions,
                    text="Load Bluebeam CSV...",
                    state=(
                        tk.DISABLED
                        if self._bluebeam_import_in_progress
                        else tk.NORMAL
                    ),
                    command=lambda name=job_name, schema=schema_name: (
                        self.start_bluebeam_csv_import(name, schema)
                    ),
                )
                self._bluebeam_import_button.pack(side=tk.LEFT)
                self._populate_table_page(
                    page,
                    self.dsn or "",
                    table_name,
                    schema_name=schema_name,
                    table_title=title,
                    primary_key="source_row",
                    editable=False,
                )
            elif is_calculated and table_name in available_tables:
                if table_name == "material_takeoff":
                    self._populate_material_list_page(
                        page, self.dsn or "", schema_name
                    )
                elif table_name == "time_calculator":
                    self._populate_time_calculator_page(
                        page, self.dsn or "", schema_name
                    )
                else:
                    self._populate_table_page(
                        page,
                        self.dsn or "",
                        table_name,
                        schema_name=schema_name,
                        table_title=title,
                        primary_key="source_row",
                        editable=False,
                    )
            elif is_calculated:
                ttk.Label(
                    page,
                    text=(
                        "These calculated results are not available for this "
                        "saved job. Re-import the job spreadsheet and replace "
                        "the existing job to include its Regions and "
                        "SpecMaterial data."
                    ),
                    anchor=tk.CENTER,
                    wraplength=700,
                ).pack(fill=tk.BOTH, expand=True, padx=24, pady=24)
            elif table_name == "spec_material":
                self._populate_table_page(
                    page,
                    self.dsn or "",
                    table_name,
                    schema_name=schema_name,
                    table_title=title,
                    primary_key="source_row",
                    on_saved=lambda: self._refresh_job_calculated_tabs(
                        schema_name
                    ),
                )
            elif table_name == "supp_processes":
                self._populate_process_page(
                    page,
                    self.dsn or "",
                    schema_name,
                    "supp_processes",
                    title,
                )
            else:
                self._populate_table_page(
                    page,
                    self.dsn or "",
                    table_name,
                    schema_name=schema_name,
                    table_title=title,
                    primary_key="source_row",
                    foreign_keys=(
                        {
                            "process": ("supp_processes", "process"),
                            **SUPP_USE_FOREIGN_KEYS,
                        }
                        if table_name == "supp_uses"
                        else {}
                    ),
                    on_saved=(
                        lambda: self._refresh_job_calculated_tabs(schema_name)
                    )
                    if table_name in JOB_SOURCE_TABLES
                    or table_name == "spec_material"
                    else None,
                )
        self.notebook.tab(self.job_page, text=job_name)
        if not outputs_available:
            self.status.set(
                f"Loaded {job_name}. Re-import it to generate the calculated lists."
            )

    # Select a CSV and confirm replacement before starting its import.
    def start_bluebeam_csv_import(
        self,
        job_name: str,
        schema_name: str,
    ) -> None:
        selected_path = filedialog.askopenfilename(
            parent=self.root,
            title="Select Bluebeam Takeoff CSV",
            filetypes=(("CSV files", "*.csv"),),
        )
        if not selected_path:
            return
        if not self.dsn:
            messagebox.showerror(
                "PostgreSQL connection required",
                "Set the PostgreSQL connection before loading a Bluebeam CSV.",
                parent=self.root,
            )
            return
        if not messagebox.askyesno(
            "Replace BlueBeam Takeoff?",
            f"Loading this CSV will replace all existing BlueBeam Takeoff rows "
            f"for {job_name!r}. Continue?",
            parent=self.root,
        ):
            return

        self._bluebeam_import_in_progress = True
        self._bluebeam_import_button.configure(state=tk.DISABLED)
        self.status.set(f"Loading Bluebeam CSV for {job_name}...")
        thread = threading.Thread(
            target=self._bluebeam_csv_import_worker,
            args=(Path(selected_path), job_name, schema_name, self.dsn),
            daemon=True,
        )
        thread.start()

    # Replace takeoff data and recalculate outputs without blocking Tk.
    def _bluebeam_csv_import_worker(
        self,
        csv_path: Path,
        job_name: str,
        schema_name: str,
        dsn: str,
    ) -> None:
        try:
            row_count = replace_bluebeam_takeoff_from_csv(
                csv_path,
                dsn,
                schema_name,
            )
        except Exception as exc:
            self.root.after(
                0,
                self._bluebeam_csv_import_completed,
                job_name,
                schema_name,
                None,
                str(exc),
            )
            return
        self.root.after(
            0,
            self._bluebeam_csv_import_completed,
            job_name,
            schema_name,
            row_count,
            None,
        )

    # Restore the import button, report failures, and refresh successful results.
    def _bluebeam_csv_import_completed(
        self,
        job_name: str,
        schema_name: str,
        row_count: int | None,
        error: str | None,
    ) -> None:
        self._bluebeam_import_in_progress = False
        button = getattr(self, "_bluebeam_import_button", None)
        if button is not None:
            try:
                button.configure(state=tk.NORMAL)
            except tk.TclError:
                self._bluebeam_import_button = None
        if error:
            self.status.set(f"Could not load Bluebeam CSV for {job_name}.")
            messagebox.showerror(
                "Bluebeam CSV import failed",
                error,
                parent=self.root,
            )
            return

        if self.job_schemas.get(self.job_selection.get()) == schema_name:
            try:
                self._show_job_tables(job_name, schema_name)
            except Exception as exc:
                self.status.set(
                    f"Bluebeam CSV loaded, but {job_name} could not be refreshed."
                )
                messagebox.showerror(
                    "CSV loaded; refresh failed",
                    str(exc),
                    parent=self.root,
                )
                return
        self.status.set(
            f"Loaded {row_count} Bluebeam CSV rows for {job_name} and refreshed "
            "the calculated tabs."
        )

    # Refresh calculated job pages after an editable source table changes.
    def _refresh_job_calculated_tabs(self, schema_name: str) -> None:
        for table_name, title in CALCULATED_JOB_TABLES.items():
            for tab_id in self.job_tables_notebook.tabs():
                if self.job_tables_notebook.tab(tab_id, "text") != title:
                    continue
                page = self.job_tables_notebook.nametowidget(tab_id)
                for child in page.winfo_children():
                    child.destroy()
                if table_name == "material_takeoff":
                    self._populate_material_list_page(
                        page, self.dsn or "", schema_name
                    )
                elif table_name == "time_calculator":
                    self._populate_time_calculator_page(
                        page, self.dsn or "", schema_name
                    )
                else:
                    self._populate_table_page(
                        page,
                        self.dsn or "",
                        table_name,
                        schema_name=schema_name,
                        table_title=title,
                        primary_key="source_row",
                        editable=False,
                    )
                break

    # Create a styled tree widget with pivot grouping and total-row tags.
    def _build_pivot_tree(
        self,
        page: ttk.Frame,
        columns: tuple[str, ...],
        headings: tuple[str, ...],
        widths: tuple[int, ...],
    ) -> ttk.Treeview:
        style = ttk.Style(self.root)
        style.configure("Pivot.Treeview", rowheight=24)
        style.configure(
            "Pivot.Treeview.Heading",
            font=("Segoe UI", 9, "bold"),
            padding=(6, 5),
        )
        container = ttk.Frame(page)
        container.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)
        tree = ttk.Treeview(
            container,
            columns=columns,
            show="tree headings",
            style="Pivot.Treeview",
        )
        tree.heading("#0", text="Row Labels", anchor=tk.W)
        tree.column("#0", width=430, minwidth=220, stretch=True, anchor=tk.W)
        for column, heading, width in zip(columns, headings, widths):
            tree.heading(column, text=heading, anchor=tk.E)
            tree.column(
                column,
                width=width,
                minwidth=100,
                stretch=False,
                anchor=tk.E,
            )
        vertical = ttk.Scrollbar(
            container, orient=tk.VERTICAL, command=tree.yview
        )
        horizontal = ttk.Scrollbar(
            container, orient=tk.HORIZONTAL, command=tree.xview
        )
        tree.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
        tree.grid(row=0, column=0, sticky="nsew")
        vertical.grid(row=0, column=1, sticky="ns")
        horizontal.grid(row=1, column=0, sticky="ew")
        container.rowconfigure(0, weight=1)
        container.columnconfigure(0, weight=1)
        tree.tag_configure("pivot_group", font=("Segoe UI", 9, "bold"))
        tree.tag_configure("pivot_total", font=("Segoe UI", 9, "bold"))
        return tree

    # Attach a context menu that investigates the selected pivot's source rows.
    def _bind_investigation_menu(
        self,
        tree: ttk.Treeview,
        dsn: str,
        schema_name: str,
        table_name: str,
        filters_by_item: dict[
            str, tuple[str, tuple[tuple[str, object | None], ...]]
        ],
    ) -> None:
        # Identify the clicked pivot item and expose its matching investigation.
        def show_menu(event: tk.Event) -> None:
            item_id = tree.identify_row(event.y)
            if not item_id or item_id not in filters_by_item:
                return
            tree.selection_set(item_id)
            description, filters = filters_by_item[item_id]
            menu = tk.Menu(tree, tearoff=False)
            menu.add_command(
                label="Investigate",
                command=lambda: self._show_investigation_dialog(
                    dsn,
                    schema_name,
                    table_name,
                    filters,
                    description,
                ),
            )
            try:
                menu.tk_popup(event.x_root, event.y_root)
            finally:
                menu.grab_release()

        tree.bind("<Button-3>", show_menu)

    # Query and display the uncompressed source rows behind a pivot value.
    def _show_investigation_dialog(
        self,
        dsn: str,
        schema_name: str,
        table_name: str,
        filters: tuple[tuple[str, object | None], ...],
        description: str,
    ) -> None:
        conditions = []
        parameters: list[object] = []
        for column, value in filters:
            if value is None:
                conditions.append(
                    sql.SQL("{} IS NULL").format(sql.Identifier(column))
                )
            else:
                conditions.append(
                    sql.SQL("{} = %s").format(sql.Identifier(column))
                )
                parameters.append(value)
        where_clause = (
            sql.SQL(" WHERE ") + sql.SQL(" AND ").join(conditions)
            if conditions
            else sql.SQL("")
        )
        try:
            with psycopg.connect(dsn) as connection:
                cursor = connection.execute(
                    sql.SQL("SELECT * FROM {}.{}{} ORDER BY {}").format(
                        sql.Identifier(schema_name),
                        sql.Identifier(table_name),
                        where_clause,
                        sql.Identifier("source_row"),
                    ),
                    parameters,
                )
                column_names = [
                    column_description.name
                    for column_description in cursor.description
                ]
                rows = cursor.fetchall()
        except Exception as exc:
            messagebox.showerror(
                "Could not investigate rows",
                str(exc),
                parent=self.root,
            )
            return

        dialog = tk.Toplevel(self.root)
        dialog.title(f"Investigate: {description}")
        dialog.transient(self.root)
        dialog.geometry("1200x650")
        ttk.Label(
            dialog,
            text=f"{len(rows):,} source row(s) contributing to {description}",
            anchor=tk.W,
        ).pack(fill=tk.X, padx=10, pady=(10, 4))
        container = ttk.Frame(dialog, padding=(8, 4, 8, 8))
        container.pack(fill=tk.BOTH, expand=True)
        tree = ttk.Treeview(
            container,
            columns=column_names,
            show="headings",
        )
        vertical = ttk.Scrollbar(
            container, orient=tk.VERTICAL, command=tree.yview
        )
        horizontal = ttk.Scrollbar(
            container, orient=tk.HORIZONTAL, command=tree.xview
        )
        tree.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
        tree.grid(row=0, column=0, sticky="nsew")
        vertical.grid(row=0, column=1, sticky="ns")
        horizontal.grid(row=1, column=0, sticky="ew")
        container.rowconfigure(0, weight=1)
        container.columnconfigure(0, weight=1)
        for column_name in column_names:
            tree.heading(
                column_name,
                text=column_name.replace("_", " ").title(),
                anchor=tk.W,
            )
            tree.column(column_name, width=150, minwidth=90, stretch=True)
        for row in rows:
            tree.insert(
                "",
                tk.END,
                values=tuple("" if value is None else str(value) for value in row),
            )

    # Render material quantities with region filtering and expandable groups.
    def _populate_material_list_page(
        self,
        page: ttk.Frame,
        dsn: str,
        schema_name: str,
    ) -> None:
        with psycopg.connect(dsn) as connection:
            cursor = connection.execute(
                sql.SQL(
                    "SELECT {}, {}, {}, {}, {} "
                    "FROM {}.{} ORDER BY source_row"
                ).format(
                    *(
                        sql.Identifier(column)
                        for column in (
                            "_1_1_region",
                            "allprocesses_code",
                            "to_name",
                            "materials1_desc",
                            "to_quantity",
                        )
                    ),
                    sql.Identifier(schema_name),
                    sql.Identifier("material_takeoff"),
                )
            )
            rows = cursor.fetchall()

        regions = sorted(
            {row[0] for row in rows if row[0] is not None},
            key=str.casefold,
        )
        codes = sorted(
            {row[1] for row in rows if row[1]},
            key=str.casefold,
        )
        controls = ttk.Frame(page, padding=(8, 8, 8, 0))
        controls.pack(fill=tk.X)
        ttk.Label(controls, text="1.1.Region:").pack(side=tk.LEFT, padx=(0, 6))
        selection = tk.StringVar(value="(All)")
        selector = ttk.Combobox(
            controls,
            textvariable=selection,
            values=(
                "(All)",
                *regions,
                *(("(blank)",) if any(row[0] is None for row in rows) else ()),
            ),
            state="readonly",
            width=30,
        )
        selector.pack(side=tk.LEFT)
        ttk.Label(controls, text="Code:").pack(side=tk.LEFT, padx=(12, 6))
        code_selection = tk.StringVar(value="(All)")
        code_selector = ttk.Combobox(
            controls,
            textvariable=code_selection,
            values=(
                "(All)",
                *codes,
                *(("(blank)",) if any(not row[1] for row in rows) else ()),
            ),
            state="readonly",
            width=24,
        )
        code_selector.pack(side=tk.LEFT)
        tree = self._build_pivot_tree(
            page,
            ("unit", "quantity"),
            ("Unit", "Sum of to.Quantity"),
            (115, 160),
        )
        investigation_items: dict[
            str, tuple[str, tuple[tuple[str, object | None], ...]]
        ] = {}

        def export_material_list() -> None:
            selected_path = filedialog.asksaveasfilename(
                parent=self.root,
                title="Export Material List",
                defaultextension=".rtf",
                filetypes=(("Rich Text Format", "*.rtf"),),
            )
            if not selected_path:
                return
            export_rows: list[tuple[int, str, str, str, bool]] = []
            for item_id in tree.get_children(""):
                label = str(tree.item(item_id, "text"))
                values = tree.item(item_id, "values")
                is_total = "pivot_total" in tree.item(item_id, "tags")
                export_rows.append(
                    (
                        0,
                        label,
                        str(values[0]) if is_total and values else "",
                        str(values[1]) if len(values) > 1 else "",
                        True,
                    )
                )
                if not is_total and tree.item(item_id, "open"):
                    for child_id in tree.get_children(item_id):
                        child_values = tree.item(child_id, "values")
                        export_rows.append(
                            (
                                1,
                                str(tree.item(child_id, "text")),
                                str(child_values[0]) if child_values else "",
                                str(child_values[1]) if len(child_values) > 1 else "",
                                False,
                            )
                        )
            title = "Material List"
            if selection.get() != "(All)":
                title += f" - Region: {selection.get()}"
            if code_selection.get() != "(All)":
                title += f" - Code: {code_selection.get()}"
            try:
                Path(selected_path).write_text(
                    material_list_to_rtf(title, export_rows),
                    encoding="ascii",
                )
            except OSError as exc:
                messagebox.showerror(
                    "Could not export Material List",
                    str(exc),
                    parent=self.root,
                )
                return
            self.status.set(f"Exported Material List to {selected_path}.")

        ttk.Button(
            controls,
            text="Export...",
            command=export_material_list,
        ).pack(side=tk.RIGHT)

        # Rebuild grouped rows and investigation filters for the current region.
        def refresh(_event: tk.Event | None = None) -> None:
            for item in tree.get_children():
                tree.delete(item)
            investigation_items.clear()
            selected_region = selection.get()
            selected_code = code_selection.get()
            groups, grand_total = build_material_groups(
                rows, selected_region, selected_code
            )
            base_filters = material_investigation_filters(
                selected_region,
                selected_code=selected_code,
            )
            for category, items in groups:
                parent = tree.insert(
                    "",
                    tk.END,
                    text=category,
                    tags=("pivot_group",),
                    open=True,
                )
                investigation_items[parent] = (
                    category,
                    material_investigation_filters(selected_region, category),
                )
                for name, unit, quantity in items:
                    item = tree.insert(
                        parent,
                        tk.END,
                        text=name,
                        values=(unit, f"{quantity:,.0f}"),
                    )
                    investigation_items[item] = (
                        f"{category} / {name}",
                        material_investigation_filters(
                            selected_region,
                            category,
                            name,
                            unit,
                        ),
                    )
            total = tree.insert(
                "",
                tk.END,
                text="Grand Total",
                values=("", f"{grand_total:,.0f}"),
                tags=("pivot_total",),
            )
            investigation_items[total] = ("Material List Grand Total", base_filters)

        selector.bind("<<ComboboxSelected>>", refresh, add="+")
        code_selector.bind("<<ComboboxSelected>>", refresh, add="+")
        self._bind_investigation_menu(
            tree,
            dsn,
            schema_name,
            "material_takeoff",
            investigation_items,
        )
        refresh()

    # Render calculated area and hours grouped by region and process.
    def _populate_time_calculator_page(
        self,
        page: ttk.Frame,
        dsn: str,
        schema_name: str,
    ) -> None:
        with psycopg.connect(dsn) as connection:
            cursor = connection.execute(
                sql.SQL(
                    "SELECT {}, {}, {}, {} "
                    "FROM {}.{} ORDER BY source_row"
                ).format(
                    *(
                        sql.Identifier(column)
                        for column in (
                            "_1_1_1_region",
                            "code",
                            "counttheseareas",
                            "hours",
                        )
                    ),
                    sql.Identifier(schema_name),
                    sql.Identifier("time_calculator"),
                )
            )
            rows = cursor.fetchall()

        tree = self._build_pivot_tree(
            page,
            ("area", "hours"),
            ("Sum of CountTheseAreas", "Sum of Hours"),
            (190, 150),
        )
        investigation_items: dict[
            str, tuple[str, tuple[tuple[str, object | None], ...]]
        ] = {}
        groups, grand_area, grand_hours = build_time_groups(rows)
        for region, region_area, region_hours, codes in groups:
            parent = tree.insert(
                "",
                tk.END,
                text=region,
                values=(f"{region_area:,.1f}", f"{region_hours:,.2f}"),
                tags=("pivot_group",),
                open=True,
            )
            investigation_items[parent] = (
                region,
                time_investigation_filters(region),
            )
            for code, code_area, code_hours in codes:
                item = tree.insert(
                    parent,
                    tk.END,
                    text=code,
                    values=(f"{code_area:,.1f}", f"{code_hours:,.2f}"),
                )
                investigation_items[item] = (
                    f"{region} / {code}",
                    time_investigation_filters(region, code),
                )
        total = tree.insert(
            "",
            tk.END,
            text="Grand Total",
            values=(f"{grand_area:,.1f}", f"{grand_hours:,.2f}"),
            tags=("pivot_total",),
        )
        investigation_items[total] = (
            "Time Calculator Grand Total",
            (),
        )
        self._bind_investigation_menu(
            tree,
            dsn,
            schema_name,
            "time_calculator",
            investigation_items,
        )

    # Remove job-specific tabs when the user returns to the Materials Master.
    def _clear_job_tables(self) -> None:
        for tab_id in self.job_tables_notebook.tabs():
            self.job_tables_notebook.forget(tab_id)
            self.job_tables_notebook.nametowidget(tab_id).destroy()
        placeholder = ttk.Label(
            self.job_tables_notebook,
            text="Import a job spreadsheet or select a previously uploaded job.",
            anchor=tk.CENTER,
        )
        self.job_tables_notebook.add(placeholder, text="Job")
        self.notebook.tab(self.job_page, text="Job")

    # Refresh the saved-job list asynchronously after a connection change.
    def _refresh_job_list(self, dsn: str) -> None:
        thread = threading.Thread(
            target=self._refresh_job_list_worker,
            args=(dsn,),
            daemon=True,
        )
        thread.start()

    # Fetch saved jobs off the UI thread and schedule their list update.
    def _refresh_job_list_worker(self, dsn: str) -> None:
        try:
            jobs = list_jobs(dsn)
        except Exception as exc:
            self.root.after(0, self._job_list_refreshed, dsn, [], str(exc))
        else:
            self.root.after(0, self._job_list_refreshed, dsn, jobs, None)

    # Apply the fetched jobs and keep the current selection where possible.
    def _job_list_refreshed(
        self,
        dsn: str,
        jobs: list[tuple[str, str]],
        error: str | None,
    ) -> None:
        if dsn != self.dsn:
            return
        if error:
            self.status.set("Could not load the saved-job list.")
            messagebox.showerror(
                "Could not load jobs",
                error,
                parent=self.root,
            )
            return

        selected_job = self.job_selection.get()
        self._set_job_list(jobs, selected_job=selected_job)
        schema_name = self.job_schemas.get(selected_job)
        if schema_name:
            try:
                self._show_job_tables(selected_job, schema_name)
            except Exception as exc:
                self.status.set(f"Could not load job {selected_job}.")
                messagebox.showerror(
                    "Could not load job",
                    str(exc),
                    parent=self.root,
                )
        elif self.notebook.tab(self.job_page, "text") != "Job":
            self._clear_job_tables()

    # Choose a Materials Master workbook and confirm that its schema is replaced.
    def start_import(self) -> None:
        if not self.dsn:
            self._pending_import_request = True
            self.change_connection()
            if not self.dsn:
                self._pending_import_request = False
            return

        initial_path = DEFAULT_WORKBOOK if DEFAULT_WORKBOOK.is_file() else None
        selected_path = filedialog.askopenfilename(
            parent=self.root,
            title="Select Materials_Master.xlsx",
            initialdir=str(
                initial_path.parent if initial_path else TEMPLATES_DIRECTORY
            ),
            initialfile=initial_path.name if initial_path else "Materials_Master.xlsx",
            filetypes=(
                ("Excel workbooks", "*.xlsx"),
                ("All files", "*.*"),
            ),
        )
        if not selected_path:
            return

        if not messagebox.askyesno(
            "Import Material Master",
            "This import replaces data in the materials_master schema if it "
            "already exists. Continue?",
            parent=self.root,
        ):
            return

        dsn = self.dsn
        self.data_menu.entryconfigure(
            IMPORT_MATERIAL_MASTER_LABEL, state=tk.DISABLED
        )
        self.status.set(f"Importing {Path(selected_path).name}...")
        thread = threading.Thread(
            target=self._import_worker,
            args=(Path(selected_path), dsn),
            daemon=True,
        )
        thread.start()

    # Start the database check without blocking the interface.
    def _start_database_check(self, dsn: str) -> None:
        self.status.set("Checking PostgreSQL for existing Materials Master data...")
        self.data_menu.entryconfigure(
            IMPORT_MATERIAL_MASTER_LABEL, state=tk.DISABLED
        )
        thread = threading.Thread(
            target=self._startup_check_worker,
            args=(dsn,),
            daemon=True,
        )
        thread.start()

    # Check database readiness and saved jobs without blocking the interface.
    def _startup_check_worker(self, dsn: str) -> None:
        try:
            with psycopg.connect(dsn) as connection:
                cursor = connection.execute(
                    "SELECT table_name FROM information_schema.tables "
                    "WHERE table_schema = %s AND table_type = 'BASE TABLE'",
                    (SCHEMA_NAME,),
                )
                available_tables = {row[0] for row in cursor.fetchall()}
            key_issues: tuple[ImportKeyIssue, ...] = ()
            migration_error = None
            if {"materials", "processes", "uses"}.issubset(available_tables):
                try:
                    with psycopg.connect(dsn) as connection:
                        ensure_material_process_lookup(connection, SCHEMA_NAME)
                        ensure_material_family_constraints(connection, SCHEMA_NAME)
                except ImportKeyResolutionError as exc:
                    key_issues = exc.issues
                except Exception as exc:
                    migration_error = str(exc)
                with psycopg.connect(dsn) as connection:
                    available_tables = {
                        row[0]
                        for row in connection.execute(
                            "SELECT table_name FROM information_schema.tables "
                            "WHERE table_schema = %s AND table_type = 'BASE TABLE'",
                            (SCHEMA_NAME,),
                        ).fetchall()
                    }
            has_required_tables = set(TABLES).issubset(available_tables)
            if has_required_tables:
                try:
                    with psycopg.connect(dsn) as connection:
                        ensure_process_scope_constraints(connection, SCHEMA_NAME)
                        ensure_measurement_constraints(connection, SCHEMA_NAME)
                        ensure_material_process_lookup(connection, SCHEMA_NAME)
                        ensure_material_family_constraints(connection, SCHEMA_NAME)
                except ImportKeyResolutionError as exc:
                    key_issues = exc.issues
                except Exception as exc:
                    migration_error = str(exc)
            jobs = list_jobs(dsn)
            self.root.after(
                0,
                self._startup_check_completed,
                dsn,
                has_required_tables,
                jobs,
                None,
                migration_error,
                key_issues,
            )
        except Exception as exc:
            self.root.after(
                0, self._startup_check_completed, dsn, False, [], str(exc), None
            )

    # Enable importing and show existing Materials Master data when available.
    def _startup_check_completed(
        self,
        dsn: str,
        has_required_tables: bool,
        jobs: list[tuple[str, str]],
        error: str | None,
        migration_error: str | None,
        key_issues: tuple[ImportKeyIssue, ...] = (),
    ) -> None:
        self.data_menu.entryconfigure(IMPORT_MATERIAL_MASTER_LABEL, state=tk.NORMAL)
        self._set_job_list(jobs)
        if error:
            self._pending_import_request = False
            self.status.set("Could not check for existing Materials Master data.")
            messagebox.showerror(
                "PostgreSQL connection failed",
                f"The saved PostgreSQL connection could not be used:\n\n{error}",
                parent=self.root,
            )
            return
        if self._pending_import_request:
            self._pending_import_request = False
            self.start_import()
            return
        if not has_required_tables:
            self.status.set(
                f"No complete {SCHEMA_NAME} schema was found. "
                "Select a Materials Master workbook to load it."
            )
            self.start_import()
            return

        try:
            self._show_tables(dsn)
        except Exception as exc:
            self.status.set("Connected, but the existing tables could not be loaded.")
            messagebox.showerror(
                "Could not load existing tables",
                f"The {SCHEMA_NAME} schema was found, but its tables could not "
                f"be displayed:\n\n{exc}",
                parent=self.root,
            )
        else:
            if migration_error:
                self.status.set(
                    "Connected, but Process Code relationship migration failed."
                )
                messagebox.showerror(
                    "Process Code relationship needs attention",
                    "The tables loaded, but Code could not be linked to Scopes and "
                    f"Codes:\n\n{migration_error}",
                    parent=self.root,
                )
            elif key_issues:
                repairs = self._prompt_for_import_key_repairs(key_issues)
                if repairs is None:
                    self.status.set(
                        "Materials Master references need correction before "
                        "database constraints can be applied."
                    )
                    return
                try:
                    with psycopg.connect(dsn) as connection:
                        for (table, column, source_row), replacement in repairs.items():
                            connection.execute(
                                sql.SQL(
                                    "UPDATE {}.{} SET {} = %s WHERE source_row = %s"
                                ).format(
                                    sql.Identifier(SCHEMA_NAME),
                                    sql.Identifier(table),
                                    sql.Identifier(column),
                                ),
                                (replacement, source_row),
                            )
                        ensure_material_process_lookup(connection, SCHEMA_NAME)
                        ensure_measurement_constraints(connection, SCHEMA_NAME)
                except Exception as exc:
                    self.status.set("Could not repair Materials Master references.")
                    messagebox.showerror(
                        "Could not repair imported keys",
                        str(exc),
                        parent=self.root,
                    )
                    return
                self._start_database_check(dsn)
            else:
                self.status.set(f"Connected to existing {SCHEMA_NAME} data.")

    # Collect PostgreSQL settings, validate them, and save the connection URL.
    def change_connection(self) -> None:
        connection_options: dict[str, str] = {}
        if self.dsn:
            try:
                connection_options = conninfo_to_dict(self.dsn)
            except psycopg.ProgrammingError as exc:
                messagebox.showerror(
                    "Could not read PostgreSQL URL",
                    f"The current connection settings could not be parsed:\n\n{exc}",
                    parent=self.root,
                )
                return

        dialog = tk.Toplevel(self.root)
        dialog.title("PostgreSQL Connection")
        dialog.transient(self.root)
        dialog.grab_set()
        form = ttk.Frame(dialog, padding=12)
        form.pack(fill=tk.BOTH, expand=True)

        field_names = (
            ("host", "Host"),
            ("port", "Port"),
            ("dbname", "Database"),
            ("user", "User"),
            ("password", "Password"),
            ("sslmode", "SSL mode"),
        )
        variables: dict[str, tk.StringVar] = {}
        for row_index, (key, label) in enumerate(field_names):
            ttk.Label(form, text=label).grid(
                row=row_index, column=0, sticky=tk.W, padx=(0, 12), pady=4
            )
            variable = tk.StringVar(value=connection_options.get(key, ""))
            variables[key] = variable
            ttk.Entry(
                form,
                textvariable=variable,
                show="*" if key == "password" else "",
            ).grid(row=row_index, column=1, sticky=tk.EW, pady=4)
        ttk.Label(
            form,
            text="Saved locally as a PostgreSQL URL in plain text.",
        ).grid(
            row=len(field_names), column=0, columnspan=2, sticky=tk.W, pady=(8, 0)
        )
        form.columnconfigure(1, weight=1)

        # Validate the entered fields and persist a standards-compliant URL.
        def save() -> None:
            values = {
                key: variable.get()
                if key == "password"
                else variable.get().strip()
                for key, variable in variables.items()
            }
            if not values["password"]:
                values.pop("password")
            if values["port"] and not values["port"].isdecimal():
                messagebox.showerror(
                    "Invalid PostgreSQL port",
                    "Port must contain only digits.",
                    parent=dialog,
                )
                return

            preserved_options = {
                key: value
                for key, value in connection_options.items()
                if key not in variables
            }
            query_options = {
                **preserved_options,
                **({"sslmode": values["sslmode"]} if values["sslmode"] else {}),
            }
            user_info = ""
            if values["user"] or "password" in values:
                user_info = quote(values["user"], safe="")
                if "password" in values:
                    user_info += f":{quote(values['password'], safe='')}"
                user_info += "@"

            host = values["host"]
            if ":" in host and not host.startswith("["):
                host = f"[{host}]"
            netloc = f"{user_info}{host}"
            if values["port"]:
                netloc += f":{values['port']}"
            connection_url = urlunsplit(
                (
                    "postgresql",
                    netloc,
                    f"/{quote(values['dbname'], safe='')}",
                    urlencode(query_options),
                    "",
                )
            )
            try:
                conninfo_to_dict(connection_url)
            except psycopg.ProgrammingError as exc:
                messagebox.showerror(
                    "Invalid PostgreSQL URL",
                    f"The connection fields did not produce a valid URL:\n\n{exc}",
                    parent=dialog,
                )
                return

            try:
                CONNECTION_URL_FILE.parent.mkdir(parents=True, exist_ok=True)
                CONNECTION_URL_FILE.write_text(connection_url, encoding="utf-8")
            except OSError as exc:
                messagebox.showerror(
                    "Could not save PostgreSQL connection",
                    f"The connection URL could not be saved locally:\n\n{exc}",
                    parent=dialog,
                )
                return

            self.dsn = connection_url
            dialog.destroy()
            self._set_job_list([])
            self.job_selection.set("")
            self._clear_job_tables()
            self._start_database_check(connection_url)

        buttons = ttk.Frame(form)
        buttons.grid(
            row=len(field_names) + 1,
            column=0,
            columnspan=2,
            sticky=tk.E,
            pady=(12, 0),
        )
        ttk.Button(buttons, text="Cancel", command=dialog.destroy).pack(
            side=tk.RIGHT, padx=(6, 0)
        )
        ttk.Button(buttons, text="Save", command=save).pack(side=tk.RIGHT)
        dialog.bind("<Return>", lambda _event: save())
        dialog.columnconfigure(0, weight=1)

    # Run the Materials Master database import on a worker thread.
    def _import_worker(
        self,
        workbook_path: Path,
        dsn: str,
        key_repairs: dict[tuple[str, str, int], str] | None = None,
    ) -> None:
        try:
            counts = run_import(
                workbook_path,
                dsn,
                SCHEMA_NAME,
                replace_data=True,
                key_repairs=key_repairs,
            )
            self.root.after(0, self._import_succeeded, dsn, counts)
        except ImportKeyResolutionError as exc:
            self.root.after(
                0,
                self._resolve_material_import_keys,
                workbook_path,
                dsn,
                exc.issues,
                key_repairs or {},
            )
        except Exception as exc:
            self.root.after(0, self._import_failed, str(exc))

    # Display all unresolved references, then collect their replacement keys.
    def _prompt_for_import_key_repairs(
        self, issues: tuple[ImportKeyIssue, ...]
    ) -> dict[tuple[str, str, int], str] | None:
        if not issues:
            return {}

        dialog = tk.Toplevel(self.root)
        dialog.title("Resolve imported key values")
        dialog.transient(self.root)
        dialog.grab_set()
        dialog.geometry("640x440")
        body = ttk.Frame(dialog, padding=12)
        body.pack(fill=tk.BOTH, expand=True)
        ttk.Label(
            body,
            text=f"{len(issues)} imported value(s) do not match an available key:",
            anchor=tk.W,
        ).pack(fill=tk.X)
        error_list = tk.Listbox(body, height=min(8, len(issues)), exportselection=False)
        error_list.pack(fill=tk.BOTH, expand=True, pady=(6, 10))
        for issue in issues:
            error_list.insert(
                tk.END,
                f"{issue.table}.{issue.column}, row {issue.source_row}: "
                f"{issue.value!r}",
            )

        current_label = ttk.Label(body, anchor=tk.W, wraplength=600)
        current_label.pack(fill=tk.X)
        selected_value = tk.StringVar()
        value_picker = ttk.Combobox(
            body,
            textvariable=selected_value,
            state="readonly",
        )
        value_picker.pack(fill=tk.X, pady=(6, 10))
        button_row = ttk.Frame(body)
        button_row.pack(fill=tk.X)
        repairs: dict[tuple[str, str, int], str] = {}
        index = 0
        result: dict[tuple[str, str, int], str] | None = None
        next_button: ttk.Button

        def show_issue(new_index: int) -> None:
            nonlocal index
            index = new_index
            issue = issues[index]
            current_label.configure(
                text=(
                    f"Issue {index + 1} of {len(issues)}: "
                    f"{issue.table}.{issue.column}, row {issue.source_row} "
                    f"contains {issue.value!r}. "
                    + (
                        "No valid keys are available; add a key value first."
                        if not issue.options
                        else "Select the correct key:"
                    )
                )
            )
            value_picker.configure(values=issue.options)
            value_picker.configure(state="readonly" if issue.options else "disabled")
            selected_value.set(
                repairs.get(
                    (issue.table, issue.column, issue.source_row),
                    "",
                )
            )
            next_button.configure(
                text="Apply" if index + 1 == len(issues) else "Next"
            )
            error_list.selection_clear(0, tk.END)
            error_list.selection_set(index)
            error_list.see(index)

        def save_current() -> bool:
            issue = issues[index]
            if not issue.options:
                return True
            value = selected_value.get()
            if value not in issue.options:
                messagebox.showerror(
                    "Select a key value",
                    "Choose one of the available values before continuing.",
                    parent=dialog,
                )
                return False
            repairs[(issue.table, issue.column, issue.source_row)] = value
            return True

        def previous() -> None:
            if save_current() and index > 0:
                show_issue(index - 1)

        def next_or_apply() -> None:
            nonlocal result
            if not save_current():
                return
            if index + 1 < len(issues):
                show_issue(index + 1)
                return
            if any(not issue.options for issue in issues):
                messagebox.showerror(
                    "Keys need attention",
                    "Add the missing key values shown above, then retry the import.",
                    parent=dialog,
                )
                return
            result = repairs.copy()
            dialog.destroy()

        def cancel() -> None:
            dialog.destroy()

        ttk.Button(button_row, text="Cancel", command=cancel).pack(side=tk.RIGHT)
        next_button = ttk.Button(
            button_row,
            text="Apply",
            command=next_or_apply,
        )
        next_button.pack(side=tk.RIGHT, padx=(0, 6))
        ttk.Button(button_row, text="Previous", command=previous).pack(
            side=tk.LEFT
        )
        show_issue(0)
        self.root.wait_window(dialog)
        return result

    def _resolve_material_import_keys(
        self,
        workbook_path: Path,
        dsn: str,
        issues: tuple[ImportKeyIssue, ...],
        previous_repairs: dict[tuple[str, str, int], str],
    ) -> None:
        repairs = self._prompt_for_import_key_repairs(issues)
        if repairs is None:
            self._import_failed("The key corrections were cancelled.")
            return
        self.status.set(f"Re-importing {workbook_path.name} with corrected keys...")
        combined_repairs = {**previous_repairs, **repairs}
        thread = threading.Thread(
            target=self._import_worker,
            args=(workbook_path, dsn, combined_repairs),
            daemon=True,
        )
        thread.start()

    def _resolve_job_import_keys(
        self,
        workbook_path: Path,
        dsn: str,
        replace_existing: bool,
        issues: tuple[ImportKeyIssue, ...],
        previous_repairs: dict[tuple[str, str, int], str],
    ) -> None:
        repairs = self._prompt_for_import_key_repairs(issues)
        if repairs is None:
            self._job_import_completed(
                "",
                "",
                [],
                "The key corrections were cancelled.",
            )
            return
        master_repairs = {
            key: value for key, value in repairs.items() if key[0] in TABLES
        }
        job_repairs = {
            key: value for key, value in repairs.items() if key[0] not in TABLES
        }
        if master_repairs:
            try:
                with psycopg.connect(dsn) as connection:
                    for (table, column, source_row), replacement in master_repairs.items():
                        connection.execute(
                            sql.SQL(
                                "UPDATE {}.{} SET {} = %s WHERE source_row = %s"
                            ).format(
                                sql.Identifier(SCHEMA_NAME),
                                sql.Identifier(table),
                                sql.Identifier(column),
                            ),
                            (replacement, source_row),
                        )
            except Exception as exc:
                self._job_import_completed(
                    "",
                    "",
                    [],
                    f"Could not repair Materials Master references:\n{exc}",
                )
                return
        combined_repairs = {**previous_repairs, **job_repairs}
        self.status.set(f"Importing {workbook_path.name} with corrected keys...")
        thread = threading.Thread(
            target=self._job_import_worker,
            args=(workbook_path, dsn, replace_existing, combined_repairs),
            daemon=True,
        )
        thread.start()

    # Update the interface after a successful master-data import.
    def _import_succeeded(self, dsn: str, counts: dict[str, int]) -> None:
        try:
            self._show_tables(dsn)
        except Exception as exc:
            self.status.set("Import completed, but the table view could not be loaded.")
            messagebox.showerror(
                "Import completed; display failed",
                f"The workbook was imported, but the tables could not be displayed:\n\n{exc}",
                parent=self.root,
            )
        else:
            total = sum(counts.get(sheet, 0) for sheet in counts)
            self.status.set(
                f"Import complete. {total} workbook and metadata rows loaded "
                f"into PostgreSQL schema {SCHEMA_NAME}."
            )
        finally:
            self.data_menu.entryconfigure(IMPORT_MATERIAL_MASTER_LABEL, state=tk.NORMAL)

    # Restore controls and report a failed master-data import.
    def _import_failed(self, error: str) -> None:
        self.data_menu.entryconfigure(IMPORT_MATERIAL_MASTER_LABEL, state=tk.NORMAL)
        self.status.set("Import failed.")
        messagebox.showerror("Import failed", error, parent=self.root)

    # Recreate the Materials Master pages for the available database tables.
    def _show_tables(self, dsn: str) -> None:
        existing = [
            tab_id
            for tab_id in self.notebook.tabs()
            if self.notebook.tab(tab_id, "text") == "Universal"
        ]
        for tab_id in existing:
            self.notebook.forget(tab_id)

        universal = ttk.Notebook(self.notebook)
        for table_name in TABLES:
            title = TABLE_TITLES[table_name]
            page = ttk.Frame(universal)
            universal.add(page, text=title)
            if table_name == "processes":
                self._populate_process_page(
                    page, dsn, SCHEMA_NAME, "processes", title
                )
            elif table_name == "material_families":
                self._populate_table_page(
                    page,
                    dsn,
                    table_name,
                    table_title=title,
                    primary_key="material_family",
                )
            elif table_name == "material_process_lookup":
                self._populate_table_page(
                    page,
                    dsn,
                    table_name,
                    table_title=title,
                    primary_key="name",
                    editable=False,
                )
            else:
                self._populate_table_page(page, dsn, table_name)

        costs_page = ttk.Frame(universal)
        universal.add(costs_page, text="Costs")
        ttk.Label(
            costs_page,
            text="The workbook's Costs sheet is empty and has no defined columns.",
            anchor=tk.CENTER,
        ).pack(fill=tk.BOTH, expand=True, padx=16, pady=16)

        self.notebook.insert(0, universal, text="Universal")
        self.notebook.select(universal)

    # Display processes with their related uses and row-level edit actions.
    def _populate_process_page(
        self,
        page: ttk.Frame,
        dsn: str,
        schema_name: str,
        process_table: str,
        table_title: str,
    ) -> None:
        uses_table = _uses_table_for_process(process_table)
        with psycopg.connect(dsn) as connection:
            cursor = connection.execute(
                sql.SQL("SELECT * FROM {}.{} ORDER BY {} LIMIT %s").format(
                    sql.Identifier(schema_name),
                    sql.Identifier(process_table),
                    sql.Identifier("process"),
                ),
                (MAX_DISPLAY_ROWS + 1,),
            )
            column_names = [description.name for description in cursor.description]
            rows = cursor.fetchall()
            type_cursor = connection.execute(
                "SELECT column_name, data_type FROM information_schema.columns "
                "WHERE table_schema = %s AND table_name = %s",
                (schema_name, process_table),
            )
            column_types = dict(type_cursor.fetchall())

        truncated = len(rows) > MAX_DISPLAY_ROWS
        rows = rows[:MAX_DISPLAY_ROWS]
        container = ttk.Frame(page)
        container.pack(fill=tk.BOTH, expand=True)
        tree = ttk.Treeview(container, columns=column_names, show="headings")
        vertical = ttk.Scrollbar(container, orient=tk.VERTICAL, command=tree.yview)
        horizontal = ttk.Scrollbar(container, orient=tk.HORIZONTAL, command=tree.xview)
        tree.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
        tree.grid(row=0, column=0, sticky="nsew")
        vertical.grid(row=0, column=1, sticky="ns")
        horizontal.grid(row=1, column=0, sticky="ew")
        container.rowconfigure(0, weight=1)
        container.columnconfigure(0, weight=1)

        for name in column_names:
            tree.heading(name, text=name.replace("_", " ").title())
            tree.column(name, width=150, minwidth=80, stretch=True)
        for row in rows:
            tree.insert(
                "",
                tk.END,
                values=tuple("" if value is None else str(value) for value in row),
            )

        actions = ttk.Frame(page)
        actions.pack(fill=tk.X, padx=6, pady=4)
        ttk.Label(
            actions,
            text="Double-click a process or select it and choose Edit Process.",
            anchor=tk.W,
        ).pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Button(
            actions,
            text="Edit Process",
            command=lambda: self._open_process_editor(
                tree,
                dsn,
                schema_name,
                process_table,
                uses_table,
                table_title,
                column_names,
                column_types,
            ),
        ).pack(side=tk.RIGHT)
        tree.bind(
            "<ButtonRelease-1>",
            lambda event: self._open_process_editor_at_event(
                event,
                tree,
                dsn,
                schema_name,
                process_table,
                uses_table,
                table_title,
                column_names,
                column_types,
            ),
        )
        tree.bind(
            "<Double-1>",
            lambda event: self._new_process_at_event(
                event,
                tree,
                dsn,
                schema_name,
                process_table,
                table_title,
                column_names,
                column_types,
            ),
        )
        caption = f"{len(rows)} process(es)"
        if truncated:
            caption += f" shown (display limit: {MAX_DISPLAY_ROWS})"
        ttk.Label(page, text=caption, anchor=tk.W).pack(fill=tk.X, padx=6, pady=4)

    # Open the process editor for the row clicked in the process table.
    def _open_process_editor_at_event(
        self,
        event: tk.Event,
        tree: ttk.Treeview,
        dsn: str,
        schema_name: str,
        process_table: str,
        uses_table: str,
        table_title: str,
        column_names: list[str],
        column_types: dict[str, str],
    ) -> None:
        if tree.identify_region(event.x, event.y) != "cell":
            return
        item_id = tree.identify_row(event.y)
        if item_id:
            tree.selection_set(item_id)
            self._open_process_editor(
                tree,
                dsn,
                schema_name,
                process_table,
                uses_table,
                table_title,
                column_names,
                column_types,
            )

    # Open the create form only when a process-list double-click hits empty space.
    def _new_process_at_event(
        self,
        event: tk.Event,
        tree: ttk.Treeview,
        dsn: str,
        schema_name: str,
        process_table: str,
        table_title: str,
        column_names: list[str],
        column_types: dict[str, str],
    ) -> None:
        if tree.identify_region(event.x, event.y) in {"heading", "separator"}:
            return
        if tree.identify_row(event.y):
            return
        self._open_new_process_dialog(
            tree,
            dsn,
            schema_name,
            process_table,
            table_title,
            column_names,
            column_types,
        )

    # Create a process row and refresh the current process list.
    def _open_new_process_dialog(
        self,
        tree: ttk.Treeview,
        dsn: str,
        schema_name: str,
        process_table: str,
        table_title: str,
        column_names: list[str],
        column_types: dict[str, str],
    ) -> None:
        scope_labels: tuple[str, ...] = ("",)
        scope_values: dict[str, str] = {}
        if "code" in column_names:
            try:
                scope_labels, scope_values = self._load_scope_choices(dsn)
            except Exception as exc:
                messagebox.showerror(
                    "Could not load Scopes and Codes",
                    str(exc),
                    parent=self.root,
                )
                return
        process_foreign_keys = (
            FOREIGN_KEY_COLUMNS["processes"]
            if process_table == "processes"
            else SUPP_PROCESS_FOREIGN_KEYS
        )
        try:
            process_foreign_key_options = self._load_foreign_key_options(
                dsn,
                schema_name,
                {
                    name: reference
                    for name, reference in process_foreign_keys.items()
                    if name != "code"
                },
                {name: "" for name in process_foreign_keys if name != "code"},
            )
        except Exception as exc:
            messagebox.showerror(
                "Could not load Measurement options",
                str(exc),
                parent=self.root,
            )
            return

        dialog = tk.Toplevel(self.root)
        dialog.title(f"New {table_title} Process")
        dialog.transient(self.root)
        dialog.grab_set()
        form = ttk.Frame(dialog, padding=12)
        form.pack(fill=tk.BOTH, expand=True)

        insert_columns = [name for name in column_names if name != "source_row"]
        variables: dict[str, tk.StringVar] = {}
        for row_index, column_name in enumerate(insert_columns):
            ttk.Label(
                form,
                text=column_name.replace("_", " ").title(),
            ).grid(row=row_index, column=0, sticky=tk.W, padx=(0, 12), pady=4)
            variable = tk.StringVar()
            variables[column_name] = variable
            if column_name == "code":
                ttk.Combobox(
                    form,
                    textvariable=variable,
                    values=scope_labels,
                    state="readonly",
                ).grid(row=row_index, column=1, sticky=tk.EW, pady=4)
            elif column_name in process_foreign_key_options:
                ttk.Combobox(
                    form,
                    textvariable=variable,
                    values=process_foreign_key_options[column_name],
                    state="readonly",
                ).grid(row=row_index, column=1, sticky=tk.EW, pady=4)
            else:
                ttk.Entry(form, textvariable=variable).grid(
                    row=row_index, column=1, sticky=tk.EW, pady=4
                )
        form.columnconfigure(1, weight=1)

        def save_process() -> None:
            try:
                values = {
                    name: self._convert_edit_value(
                        (
                            scope_values.get(variable.get(), variable.get()) or None
                            if name == "code"
                            else variable.get() or None
                        ),
                        column_types.get(name, "text"),
                    )
                    for name, variable in variables.items()
                }
                process_name = values.get("process")
                if not process_name:
                    raise ValueError("Process cannot be blank.")
                with psycopg.connect(dsn) as connection:
                    exists = connection.execute(
                        sql.SQL("SELECT EXISTS (SELECT 1 FROM {}.{} WHERE {} = %s)")
                        .format(
                            sql.Identifier(schema_name),
                            sql.Identifier(process_table),
                            sql.Identifier("process"),
                        ),
                        (process_name,),
                    ).fetchone()[0]
                    if exists:
                        raise ValueError(
                            f"Process {process_name!r} already exists."
                        )
                    next_source_row = connection.execute(
                        sql.SQL("SELECT COALESCE(MAX({}), 0) + 1 FROM {}.{}").format(
                            sql.Identifier("source_row"),
                            sql.Identifier(schema_name),
                            sql.Identifier(process_table),
                        )
                    ).fetchone()[0]
                    connection.execute(
                        sql.SQL("INSERT INTO {}.{} ({}) VALUES ({})").format(
                            sql.Identifier(schema_name),
                            sql.Identifier(process_table),
                            sql.SQL(", ").join(
                                sql.Identifier(name)
                                for name in ("source_row", *insert_columns)
                            ),
                            sql.SQL(", ").join(
                                sql.Placeholder()
                                for _ in range(len(insert_columns) + 1)
                            ),
                        ),
                        (
                            next_source_row,
                            *(values[name] for name in insert_columns),
                        ),
                    )
                    if (
                        schema_name != SCHEMA_NAME
                        and process_table == "supp_processes"
                    ):
                        recalculate_job_outputs(connection, schema_name)
                self._reload_process_list(
                    tree, dsn, schema_name, process_table, column_names
                )
                if (
                    schema_name != SCHEMA_NAME
                    and process_table == "supp_processes"
                ):
                    self._refresh_job_calculated_tabs(schema_name)
                self.status.set(f"Added process {process_name}.")
                dialog.destroy()
            except Exception as exc:
                messagebox.showerror(
                    "Could not add process",
                    str(exc),
                    parent=dialog,
                )

        buttons = ttk.Frame(form)
        buttons.grid(
            row=row_index,
            column=0,
            columnspan=2,
            sticky=tk.E,
            pady=(12, 0),
        )
        ttk.Button(buttons, text="Cancel", command=dialog.destroy).pack(
            side=tk.RIGHT, padx=(6, 0)
        )
        ttk.Button(buttons, text="Add Process", command=save_process).pack(
            side=tk.RIGHT
        )
        dialog.bind("<Return>", lambda _event: save_process())
        dialog.columnconfigure(0, weight=1)

    # Edit a process and manage the uses that belong to it.
    def _open_process_editor(
        self,
        process_tree: ttk.Treeview,
        dsn: str,
        schema_name: str,
        process_table: str,
        uses_table: str,
        table_title: str,
        process_columns: list[str],
        process_types: dict[str, str],
    ) -> None:
        selected = process_tree.selection()
        if not selected:
            messagebox.showinfo(
                "Select a process",
                "Select a process before opening its editor.",
                parent=self.root,
            )
            return

        original_values = dict(
            zip(process_columns, process_tree.item(selected[0], "values"))
        )
        process_key = original_values["process"]
        process_identity_column = (
            "source_row" if "source_row" in process_columns else "process"
        )
        identity_value = original_values[process_identity_column]
        uses_foreign_keys = (
            {
                "process": (process_table, "process"),
                **SUPP_USE_FOREIGN_KEYS,
            }
            if process_table != "processes"
            else FOREIGN_KEY_COLUMNS["uses"]
        )
        process_foreign_keys = (
            FOREIGN_KEY_COLUMNS["processes"]
            if process_table == "processes"
            else SUPP_PROCESS_FOREIGN_KEYS
        )
        scope_labels: tuple[str, ...] = ("",)
        scope_values: dict[str, str] = {}
        try:
            if "code" in process_columns:
                scope_labels, scope_values = self._load_scope_choices(
                    dsn, original_values.get("code", "")
                )
            process_foreign_key_options = self._load_foreign_key_options(
                dsn,
                schema_name,
                {
                    name: reference
                    for name, reference in process_foreign_keys.items()
                    if name != "code"
                },
                original_values,
            )
            with psycopg.connect(dsn) as connection:
                uses_cursor = connection.execute(
                    sql.SQL("SELECT * FROM {}.{} WHERE {} = %s ORDER BY {}").format(
                        sql.Identifier(schema_name),
                        sql.Identifier(uses_table),
                        sql.Identifier("process"),
                        sql.Identifier("source_row"),
                    ),
                    (process_key,),
                )
                uses_columns = [description.name for description in uses_cursor.description]
                uses_rows = uses_cursor.fetchall()
                type_cursor = connection.execute(
                    "SELECT column_name, data_type FROM information_schema.columns "
                    "WHERE table_schema = %s AND table_name = %s",
                    (schema_name, uses_table),
                )
                uses_types = dict(type_cursor.fetchall())
        except Exception as exc:
            messagebox.showerror(
                "Could not load process uses",
                str(exc),
                parent=self.root,
            )
            return

        dialog = tk.Toplevel(self.root)
        dialog.title(f"{table_title}: {process_key}")
        dialog.transient(self.root)
        dialog.grab_set()
        dialog.geometry("900x620")
        body = ttk.Frame(dialog, padding=12)
        body.pack(fill=tk.BOTH, expand=True)
        buttons = ttk.Frame(body)
        buttons.pack(fill=tk.X, pady=(0, 10))
        ttk.Button(buttons, text="Close", command=dialog.destroy).pack(
            side=tk.RIGHT, padx=(6, 0)
        )
        ttk.Button(
            buttons,
            text="Save Process",
            command=lambda: save_process(),
        ).pack(side=tk.RIGHT)
        dialog.bind("<Control-Return>", lambda _event: save_process())

        process_frame = ttk.LabelFrame(body, text="Process Properties", padding=8)
        process_frame.pack(fill=tk.X)
        variables: dict[str, tk.StringVar] = {}
        editable_columns = [
            name for name in process_columns if name != "source_row"
        ]
        for row_index, column_name in enumerate(editable_columns):
            ttk.Label(
                process_frame,
                text=column_name.replace("_", " ").title(),
            ).grid(row=row_index, column=0, sticky=tk.W, padx=(0, 12), pady=3)
            current_value = original_values[column_name]
            if column_name == "code":
                current_value = next(
                    (
                        label
                        for label, scope in scope_values.items()
                        if scope == current_value
                    ),
                    current_value,
                )
            variable = tk.StringVar(value=current_value)
            variables[column_name] = variable
            if column_name == "code":
                ttk.Combobox(
                    process_frame,
                    textvariable=variable,
                    values=scope_labels,
                    state="readonly",
                ).grid(row=row_index, column=1, sticky=tk.EW, pady=3)
            elif column_name in process_foreign_key_options:
                ttk.Combobox(
                    process_frame,
                    textvariable=variable,
                    values=process_foreign_key_options[column_name],
                    state="readonly",
                ).grid(row=row_index, column=1, sticky=tk.EW, pady=3)
            else:
                ttk.Entry(process_frame, textvariable=variable).grid(
                    row=row_index, column=1, sticky=tk.EW, pady=3
                )
        process_frame.columnconfigure(1, weight=1)

        uses_frame = ttk.LabelFrame(body, text="Related Uses", padding=8)
        uses_frame.pack(fill=tk.BOTH, expand=True, pady=(10, 0))
        uses_tree = ttk.Treeview(
            uses_frame,
            columns=(*uses_columns, "_remove"),
            show="headings",
        )
        uses_vertical = ttk.Scrollbar(
            uses_frame, orient=tk.VERTICAL, command=uses_tree.yview
        )
        uses_horizontal = ttk.Scrollbar(
            uses_frame, orient=tk.HORIZONTAL, command=uses_tree.xview
        )
        uses_tree.configure(
            yscrollcommand=uses_vertical.set,
            xscrollcommand=uses_horizontal.set,
        )
        uses_tree.grid(row=0, column=0, sticky="nsew")
        uses_vertical.grid(row=0, column=1, sticky="ns")
        uses_horizontal.grid(row=1, column=0, sticky="ew")
        uses_frame.rowconfigure(0, weight=1)
        uses_frame.columnconfigure(0, weight=1)
        for name in uses_columns:
            uses_tree.heading(name, text=name.replace("_", " ").title())
            uses_tree.column(name, width=140, minwidth=80, stretch=True)
        uses_tree.heading("_remove", text="")
        uses_tree.column("_remove", width=34, minwidth=34, stretch=False, anchor=tk.CENTER)
        pending_removals: set[str] = set()
        pending_label = ttk.Label(uses_frame, text="")
        pending_label.grid(row=3, column=0, sticky=tk.W, pady=(4, 0))

        # Keep the pending removal count visible before changes are saved.
        def update_pending_label() -> None:
            count = len(pending_removals)
            pending_label.configure(
                text=(
                    f"{count} use removal(s) pending; save the process to apply."
                    if count
                    else ""
                )
            )

        for row in uses_rows:
            uses_tree.insert(
                "",
                tk.END,
                values=(
                    *(("" if value is None else str(value)) for value in row),
                    "⊖",
                ),
            )

        # Reload related uses while hiding removals that are not yet saved.
        def refresh_uses() -> None:
            for item_id in uses_tree.get_children():
                uses_tree.delete(item_id)
            with psycopg.connect(dsn) as connection:
                cursor = connection.execute(
                    sql.SQL("SELECT * FROM {}.{} WHERE {} = %s ORDER BY {}").format(
                        sql.Identifier(schema_name),
                        sql.Identifier(uses_table),
                        sql.Identifier("process"),
                        sql.Identifier("source_row"),
                    ),
                    (variables["process"].get(),),
                )
                for row in cursor.fetchall():
                    source_row = str(row[uses_columns.index("source_row")])
                    if source_row in pending_removals:
                        continue
                    uses_tree.insert(
                        "",
                        tk.END,
                        values=(
                            *(("" if value is None else str(value)) for value in row),
                            "⊖",
                        ),
                    )

        # Refresh the uses and, for jobs, the calculated output pages.
        def refresh_job_uses() -> None:
            refresh_uses()
            if schema_name != SCHEMA_NAME:
                self._refresh_job_calculated_tabs(schema_name)

        # Open a form to add a related use to the current process.
        def add_use() -> None:
            self._open_new_use_dialog(
                dsn,
                schema_name,
                uses_table,
                uses_columns,
                uses_types,
                uses_foreign_keys,
                parent=dialog,
                fixed_process=variables["process"].get(),
                on_saved=refresh_job_uses,
            )

        # Mark a related use for deletion when its remove control is clicked.
        def remove_use(event: tk.Event) -> str | None:
            if uses_tree.identify_column(event.x) != f"#{len(uses_columns) + 1}":
                return None
            item_id = uses_tree.identify_row(event.y)
            if not item_id:
                return "break"
            row_values = uses_tree.item(item_id, "values")
            source_row = row_values[uses_columns.index("source_row")]
            if not messagebox.askyesno(
                "Remove Use",
                "Remove this use from the selected process?",
                parent=dialog,
            ):
                return "break"
            pending_removals.add(str(source_row))
            uses_tree.delete(item_id)
            update_pending_label()
            self.status.set("Use removal is pending; save the process to apply it.")
            return "break"

        uses_tree.bind("<Button-1>", remove_use, add=True)

        # Open the editor for the selected related use.
        def edit_selected_use(event: tk.Event | None = None) -> None:
            if event is not None:
                use_item = uses_tree.identify_row(event.y)
                region = uses_tree.identify_region(event.x, event.y)
                if not use_item and region in {"cell", "nothing"}:
                    add_use()
                    return
                if not use_item or region in {"heading", "separator"}:
                    return
                uses_tree.selection_set(use_item)
            self._edit_selected_row(
                uses_tree,
                dsn,
                uses_table,
                uses_columns,
                schema_name,
                "Uses",
                "source_row",
                uses_foreign_keys,
                uses_types,
                parent=dialog,
                on_saved=refresh_job_uses,
            )

        ttk.Button(
            uses_frame,
            text="Edit Selected Use",
            command=edit_selected_use,
        ).grid(row=2, column=0, sticky=tk.E, pady=(6, 0))
        ttk.Button(
            uses_frame,
            text="+",
            width=3,
            command=add_use,
        ).grid(row=2, column=0, sticky=tk.W, pady=(6, 0))
        uses_tree.bind("<Double-1>", edit_selected_use)

        # Save process edits and apply pending related-use removals together.
        def save_process() -> None:
            new_values: dict[str, object | None] = {}
            try:
                for name, variable in variables.items():
                    raw_value = variable.get() or None
                    if name == "code" and raw_value is not None:
                        raw_value = scope_values.get(raw_value, raw_value)
                    new_values[name] = self._convert_edit_value(
                        raw_value, process_types.get(name, "text")
                    )
                if not new_values.get("process"):
                    raise ValueError("Process cannot be blank.")
                new_process = str(new_values["process"])
                original_process = process_key
                with psycopg.connect(dsn) as connection:
                    if process_table == "processes" and new_process != original_process:
                        connection.execute(
                            sql.SQL("UPDATE {}.{} SET process = %s WHERE process = %s").format(
                                sql.Identifier(schema_name),
                                sql.Identifier(uses_table),
                            ),
                            (new_process, original_process),
                        )
                    assignments = sql.SQL(", ").join(
                        sql.SQL("{} = %s").format(sql.Identifier(name))
                        for name in editable_columns
                    )
                    result = connection.execute(
                        sql.SQL("UPDATE {}.{} SET {} WHERE {} = %s").format(
                            sql.Identifier(schema_name),
                            sql.Identifier(process_table),
                            assignments,
                            sql.Identifier(process_identity_column),
                        ),
                        (
                            *(new_values[name] for name in editable_columns),
                            self._convert_edit_value(
                                identity_value,
                                process_types.get(process_identity_column, "text"),
                            ),
                        ),
                    )
                    if result.rowcount != 1:
                        raise RuntimeError(
                            "The selected process no longer exists or is not unique."
                        )
                    for source_row in pending_removals:
                        delete_result = connection.execute(
                            sql.SQL(
                                "DELETE FROM {}.{} WHERE {} = %s AND {} = %s"
                            ).format(
                                sql.Identifier(schema_name),
                                sql.Identifier(uses_table),
                                sql.Identifier("source_row"),
                                sql.Identifier("process"),
                            ),
                            (
                                self._convert_edit_value(
                                    source_row,
                                    uses_types.get("source_row", "bigint"),
                                ),
                                new_process,
                            ),
                        )
                        if delete_result.rowcount != 1:
                            raise RuntimeError(
                                "A use marked for removal no longer exists for "
                                "this process. No changes were saved."
                            )
                    if (
                        schema_name != SCHEMA_NAME
                        and process_table == "supp_processes"
                    ):
                        recalculate_job_outputs(connection, schema_name)
                self._reload_process_list(
                    process_tree,
                    dsn,
                    schema_name,
                    process_table,
                    process_columns,
                )
                if new_process != original_process:
                    refresh_uses()
                if pending_removals:
                    self._reload_uses_table(
                        dsn,
                        schema_name,
                        uses_table,
                        process_table,
                    )
                if (
                    schema_name != SCHEMA_NAME
                    and process_table == "supp_processes"
                ):
                    self._refresh_job_calculated_tabs(schema_name)
            except Exception as exc:
                messagebox.showerror(
                    "Could not update process",
                    str(exc),
                    parent=dialog,
                )
                return

            dialog.title(f"{table_title}: {new_process}")
            self.status.set(f"Updated process {new_process} and its related uses.")
            dialog.destroy()

    # Reload the process tree after its records or related uses have changed.
    def _reload_process_list(
        self,
        tree: ttk.Treeview,
        dsn: str,
        schema_name: str,
        process_table: str,
        column_names: list[str],
    ) -> None:
        with psycopg.connect(dsn) as connection:
            cursor = connection.execute(
                sql.SQL("SELECT {} FROM {}.{} ORDER BY {} LIMIT %s").format(
                    sql.SQL(", ").join(
                        sql.Identifier(name) for name in column_names
                    ),
                    sql.Identifier(schema_name),
                    sql.Identifier(process_table),
                    sql.Identifier("process"),
                ),
                (MAX_DISPLAY_ROWS,),
            )
            rows = cursor.fetchall()
        for item_id in tree.get_children():
            tree.delete(item_id)
        for row in rows:
            tree.insert(
                "",
                tk.END,
                values=tuple("" if value is None else str(value) for value in row),
            )

    # Reload the Materials Master uses table after edits.
    def _reload_uses_table(
        self,
        dsn: str,
        schema_name: str,
        uses_table: str,
        process_table: str,
    ) -> None:
        if schema_name == SCHEMA_NAME:
            for outer_tab in self.notebook.tabs():
                if self.notebook.tab(outer_tab, "text") != "Universal":
                    continue
                universal = self.notebook.nametowidget(outer_tab)
                if not isinstance(universal, ttk.Notebook):
                    return
                title = TABLE_TITLES[uses_table]
                for inner_tab in universal.tabs():
                    if universal.tab(inner_tab, "text") != title:
                        continue
                    page = universal.nametowidget(inner_tab)
                    for child in page.winfo_children():
                        child.destroy()
                    self._populate_table_page(
                        page,
                        dsn,
                        uses_table,
                        schema_name=schema_name,
                        table_title=title,
                        primary_key="source_row",
                        foreign_keys=_use_foreign_keys(
                            schema_name,
                            uses_table,
                            (
                                "processes"
                                if uses_table == "uses"
                                else "supp_processes"
                            ),
                        ),
                    )
                    return
            return

        title = JOB_TABLE_TITLES[uses_table]
        for tab_id in self.job_tables_notebook.tabs():
            if self.job_tables_notebook.tab(tab_id, "text") != title:
                continue
            page = self.job_tables_notebook.nametowidget(tab_id)
            for child in page.winfo_children():
                child.destroy()
            self._populate_table_page(
                page,
                dsn,
                uses_table,
                schema_name=schema_name,
                table_title=title,
                primary_key="source_row",
                foreign_keys=_use_foreign_keys(
                    schema_name, uses_table, process_table
                ),
            )
            return

    # Add a specification mapping and refresh the table and calculated results.
    def _open_new_spec_material_dialog(
        self,
        tree: ttk.Treeview,
        dsn: str,
        schema_name: str,
        column_names: list[str],
        column_types: dict[str, str],
        caption: ttk.Label,
        on_saved: Callable[[], None] | None,
    ) -> None:
        insert_columns = [name for name in column_names if name != "source_row"]
        material_reference = FOREIGN_KEY_COLUMNS["spec_material"]["material"]
        try:
            material_families, material_choices = (
                self._load_material_selection_options(
                    dsn,
                    schema_name,
                    material_reference,
                )
            )
        except Exception as exc:
            messagebox.showerror(
                "Could not load Master Materials",
                str(exc),
                parent=self.root,
            )
            return

        dialog = tk.Toplevel(self.root)
        dialog.title("Add SpecMaterial Row")
        dialog.transient(self.root)
        dialog.grab_set()
        form = ttk.Frame(dialog, padding=12)
        form.pack(fill=tk.BOTH, expand=True)

        variables: dict[str, tk.StringVar] = {}
        row_index = 0
        for column_name in insert_columns:
            ttk.Label(
                form,
                text=column_name.replace("_", " ").title(),
            ).grid(row=row_index, column=0, sticky=tk.W, padx=(0, 12), pady=4)
            variable = tk.StringVar()
            variables[column_name] = variable
            if self._is_material_reference(column_name, material_reference):
                self._build_material_selector(
                    form,
                    row_index,
                    variable,
                    material_families,
                    material_choices,
                )
                row_index += 2
            else:
                ttk.Entry(form, textvariable=variable).grid(
                    row=row_index, column=1, sticky=tk.EW, pady=4
                )
                row_index += 1
        form.columnconfigure(1, weight=1)

        def save() -> None:
            try:
                values = {
                    name: self._convert_edit_value(
                        variable.get() or None,
                        column_types.get(name, "text"),
                    )
                    for name, variable in variables.items()
                }
                with psycopg.connect(dsn) as connection:
                    connection.execute(
                        sql.SQL("LOCK TABLE {}.{} IN EXCLUSIVE MODE").format(
                            sql.Identifier(schema_name),
                            sql.Identifier("spec_material"),
                        )
                    )
                    connection.execute(
                        sql.SQL(
                            "INSERT INTO {}.{} ({}) "
                            "SELECT COALESCE(MAX({}), 0) + 1, {} FROM {}.{}"
                        ).format(
                            sql.Identifier(schema_name),
                            sql.Identifier("spec_material"),
                            sql.SQL(", ").join(
                                sql.Identifier(name)
                                for name in ("source_row", *insert_columns)
                            ),
                            sql.Identifier("source_row"),
                            sql.SQL(", ").join(
                                sql.Placeholder() for _ in insert_columns
                            ),
                            sql.Identifier(schema_name),
                            sql.Identifier("spec_material"),
                        ),
                        tuple(values[name] for name in insert_columns),
                    )
                    recalculate_job_outputs(connection, schema_name)
            except Exception as exc:
                messagebox.showerror(
                    "Could not add SpecMaterial row",
                    str(exc),
                    parent=dialog,
                )
                return

            dialog.destroy()
            self.status.set("Added a row to SpecMaterial.")
            self._reload_spec_material_table(
                tree,
                dsn,
                schema_name,
                column_names,
                caption,
                on_saved,
            )

        buttons = ttk.Frame(form)
        buttons.grid(
            row=row_index,
            column=0,
            columnspan=2,
            sticky=tk.E,
            pady=(12, 0),
        )
        ttk.Button(buttons, text="Cancel", command=dialog.destroy).pack(
            side=tk.RIGHT, padx=(6, 0)
        )
        ttk.Button(buttons, text="Save", command=save).pack(side=tk.RIGHT)
        dialog.bind("<Return>", lambda _event: save())
        dialog.columnconfigure(0, weight=1)

    # Remove the selected specification mapping after explicit confirmation.
    def _delete_selected_spec_material_row(
        self,
        tree: ttk.Treeview,
        dsn: str,
        schema_name: str,
        column_names: list[str],
        column_types: dict[str, str],
        caption: ttk.Label,
        on_saved: Callable[[], None] | None,
    ) -> None:
        selection = tree.selection()
        if not selection:
            messagebox.showinfo(
                "Select a row",
                "Select a SpecMaterial row before removing it.",
                parent=self.root,
            )
            return

        item_id = selection[0]
        original_values = dict(zip(column_names, tree.item(item_id, "values")))
        if not messagebox.askyesno(
            "Remove SpecMaterial Row?",
            "Remove the selected material specification mapping?",
            parent=self.root,
        ):
            return

        try:
            source_row = self._convert_edit_value(
                original_values["source_row"],
                column_types.get("source_row", "bigint"),
            )
            with psycopg.connect(dsn) as connection:
                result = connection.execute(
                    sql.SQL(
                        "DELETE FROM {}.{} WHERE {} = %s"
                    ).format(
                        sql.Identifier(schema_name),
                        sql.Identifier("spec_material"),
                        sql.Identifier("source_row"),
                    ),
                    (source_row,),
                )
                if result.rowcount != 1:
                    raise RuntimeError(
                        "The selected row no longer exists or is not unique."
                    )
                recalculate_job_outputs(connection, schema_name)
        except Exception as exc:
            messagebox.showerror(
                "Could not remove SpecMaterial row",
                str(exc),
                parent=self.root,
            )
            return

        self.status.set("Removed a row from SpecMaterial.")
        self._reload_spec_material_table(
            tree,
            dsn,
            schema_name,
            column_names,
            caption,
            on_saved,
        )

    # Reload edited mappings and their row count after a successful change.
    def _reload_spec_material_table(
        self,
        tree: ttk.Treeview,
        dsn: str,
        schema_name: str,
        column_names: list[str],
        caption: ttk.Label,
        on_saved: Callable[[], None] | None,
    ) -> None:
        try:
            with psycopg.connect(dsn) as connection:
                cursor = connection.execute(
                    sql.SQL("SELECT {} FROM {}.{} ORDER BY {} LIMIT %s").format(
                        sql.SQL(", ").join(
                            sql.Identifier(name) for name in column_names
                        ),
                        sql.Identifier(schema_name),
                        sql.Identifier("spec_material"),
                        sql.Identifier("source_row"),
                    ),
                    (MAX_DISPLAY_ROWS + 1,),
                )
                rows = cursor.fetchall()
            truncated = len(rows) > MAX_DISPLAY_ROWS
            rows = rows[:MAX_DISPLAY_ROWS]
            for item_id in tree.get_children():
                tree.delete(item_id)
            for row in rows:
                tree.insert(
                    "",
                    tk.END,
                    values=tuple(
                        "" if value is None else str(value) for value in row
                    ),
                )
            caption_text = f"{len(rows)} row(s)"
            if truncated:
                caption_text += f" shown (display limit: {MAX_DISPLAY_ROWS})"
            caption.configure(text=caption_text)
            if on_saved is not None:
                on_saved()
        except Exception as exc:
            self.status.set(
                "SpecMaterial change saved, but the table or calculated tabs "
                "could not be refreshed."
            )
            messagebox.showwarning(
                "SpecMaterial saved; refresh failed",
                "The change was saved, but the table or calculated tabs could "
                f"not be refreshed:\n\n{exc}",
                parent=self.root,
            )

    # Query a database table and render it with optional row editing actions.
    def _populate_table_page(
        self,
        page: ttk.Frame,
        dsn: str,
        table_name: str,
        schema_name: str = SCHEMA_NAME,
        table_title: str | None = None,
        primary_key: str | None = None,
        foreign_keys: dict[str, ForeignKeyReference] | None = None,
        editable: bool = True,
        on_saved: Callable[[], None] | None = None,
    ) -> None:
        with psycopg.connect(dsn) as connection:
            query = sql.SQL("SELECT * FROM {}.{}").format(
                sql.Identifier(schema_name),
                sql.Identifier(table_name),
            )
            if table_name == "materials" and schema_name == SCHEMA_NAME:
                query += sql.SQL(" ORDER BY {}").format(
                    sql.Identifier("source_row")
                )
            elif table_name == "material_families" and schema_name == SCHEMA_NAME:
                query += sql.SQL(" ORDER BY {}").format(
                    sql.Identifier("source_row")
                )
            query += sql.SQL(" LIMIT %s")
            cursor = connection.execute(query, (MAX_DISPLAY_ROWS + 1,))
            column_names = [description.name for description in cursor.description]
            rows = cursor.fetchall()
            type_cursor = connection.execute(
                "SELECT column_name, data_type FROM information_schema.columns "
                "WHERE table_schema = %s AND table_name = %s",
                (schema_name, table_name),
            )
            column_types = dict(type_cursor.fetchall())

        truncated = len(rows) > MAX_DISPLAY_ROWS
        rows = rows[:MAX_DISPLAY_ROWS]

        container = ttk.Frame(page)
        container.pack(fill=tk.BOTH, expand=True)
        tree = ttk.Treeview(
            container,
            columns=column_names,
            show="headings",
        )
        vertical = ttk.Scrollbar(container, orient=tk.VERTICAL, command=tree.yview)
        horizontal = ttk.Scrollbar(
            container, orient=tk.HORIZONTAL, command=tree.xview
        )
        tree.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
        tree.grid(row=0, column=0, sticky="nsew")
        vertical.grid(row=0, column=1, sticky="ns")
        horizontal.grid(row=1, column=0, sticky="ew")
        container.rowconfigure(0, weight=1)
        container.columnconfigure(0, weight=1)

        for name in column_names:
            tree.heading(name, text=name.replace("_", " ").title())
            tree.column(name, width=150, minwidth=80, stretch=True)
        for row in rows:
            tree.insert(
                "",
                tk.END,
                values=tuple("" if value is None else str(value) for value in row),
            )

        if editable:
            actions = ttk.Frame(page)
            actions.pack(fill=tk.X, padx=6, pady=4)
            ttk.Label(
                actions,
                text="Double-click a row or select it and choose Edit Selected Row.",
                anchor=tk.W,
            ).pack(side=tk.LEFT, fill=tk.X, expand=True)
            ttk.Button(
                actions,
                text="Edit Selected Row",
                command=lambda: self._edit_selected_row(
                    tree,
                    dsn,
                    table_name,
                    column_names,
                    schema_name,
                    table_title,
                    primary_key,
                    foreign_keys,
                    column_types,
                    on_saved=on_saved,
                ),
            ).pack(side=tk.RIGHT)
            if table_name == "spec_material" and schema_name != SCHEMA_NAME:
                ttk.Button(
                    actions,
                    text="Remove Selected Row",
                    command=lambda: self._delete_selected_spec_material_row(
                        tree,
                        dsn,
                        schema_name,
                        column_names,
                        column_types,
                        caption_label,
                        on_saved,
                    ),
                ).pack(side=tk.RIGHT, padx=(0, 6))
                ttk.Button(
                    actions,
                    text="Add Specification",
                    command=lambda: self._open_new_spec_material_dialog(
                        tree,
                        dsn,
                        schema_name,
                        column_names,
                        column_types,
                        caption_label,
                        on_saved,
                    ),
                ).pack(side=tk.RIGHT, padx=(0, 6))
            if table_name == "materials" and schema_name == SCHEMA_NAME:
                tree.bind(
                    "<Button-3>",
                    lambda event: self._material_context_menu(
                        event,
                        tree,
                        dsn,
                        schema_name,
                        table_title or TABLE_TITLES[table_name],
                        column_names,
                        column_types,
                    ),
                )
            if table_name in {"uses", "supp_uses"}:
                tree.bind(
                    "<Double-1>",
                    lambda event: self._use_table_at_event(
                        event,
                        tree,
                        dsn,
                        table_name,
                        column_names,
                        schema_name,
                        table_title,
                        primary_key,
                        foreign_keys,
                        column_types,
                    ),
                )
            else:
                tree.bind(
                    "<Double-1>",
                    lambda event: self._edit_row_at_event(
                        event,
                        tree,
                        dsn,
                        table_name,
                        column_names,
                        schema_name,
                        table_title,
                        primary_key,
                        foreign_keys,
                        column_types,
                        on_saved=on_saved,
                    ),
                )
        elif table_name == "bluebeam_takeoff" and (
            "process" in column_names or "region" in column_names
        ):
            tree.bind(
                "<Double-1>",
                lambda event: self._bluebeam_takeoff_at_event(
                    event,
                    tree,
                    dsn,
                    schema_name,
                    table_title or JOB_TABLE_TITLES[table_name],
                    column_names,
                ),
            )

        caption = f"{len(rows)} row(s)"
        if truncated:
            caption += f" shown (display limit: {MAX_DISPLAY_ROWS})"
        if not editable:
            caption += " - calculated, read-only"
        caption_label = ttk.Label(page, text=caption, anchor=tk.W)
        caption_label.pack(fill=tk.X, padx=6, pady=4)

    # Route BlueBeam Region and Process cell double-clicks to their dialogs.
    def _bluebeam_takeoff_at_event(
        self,
        event: tk.Event,
        tree: ttk.Treeview,
        dsn: str,
        schema_name: str,
        job_name: str,
        column_names: list[str],
    ) -> None:
        if tree.identify_region(event.x, event.y) != "cell":
            return
        clicked_column = tree.identify_column(event.x)
        if not clicked_column.startswith("#"):
            return
        try:
            column_index = int(clicked_column[1:]) - 1
        except ValueError:
            return
        if column_index < 0 or column_index >= len(column_names):
            return
        clicked_name = column_names[column_index]
        if clicked_name == "process":
            self._bluebeam_process_at_event(
                event, tree, dsn, schema_name, job_name, column_names
            )
        elif clicked_name == "region":
            self._bluebeam_region_at_event(
                event, tree, dsn, schema_name, job_name, column_names
            )

    # Show material-specific actions for the right-clicked source row.
    def _material_context_menu(
        self,
        event: tk.Event,
        tree: ttk.Treeview,
        dsn: str,
        schema_name: str,
        table_title: str,
        column_names: list[str],
        column_types: dict[str, str],
    ) -> str:
        item_id = tree.identify_row(event.y)
        if not item_id:
            return "break"

        tree.selection_set(item_id)
        menu = tk.Menu(tree, tearoff=False)
        menu.add_command(
            label="Edit Material",
            command=lambda: self._edit_selected_row(
                tree,
                dsn,
                "materials",
                column_names,
                schema_name,
                table_title,
                "material",
                FOREIGN_KEY_COLUMNS["materials"],
                column_types,
                on_saved=lambda: self._reload_material_table(
                    tree, dsn, schema_name, column_names
                ),
            ),
        )
        menu.add_command(
            label="Add New Material (at end)",
            command=lambda: self._open_new_material_dialog(
                tree,
                dsn,
                schema_name,
                column_names,
                column_types,
            ),
        )
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()
        return "break"

    def _reload_material_table(
        self,
        tree: ttk.Treeview,
        dsn: str,
        schema_name: str,
        column_names: list[str],
    ) -> None:
        with psycopg.connect(dsn) as connection:
            cursor = connection.execute(
                sql.SQL("SELECT {} FROM {}.{} ORDER BY {} LIMIT %s").format(
                    sql.SQL(", ").join(
                        sql.Identifier(name) for name in column_names
                    ),
                    sql.Identifier(schema_name),
                    sql.Identifier("materials"),
                    sql.Identifier("source_row"),
                ),
                (MAX_DISPLAY_ROWS,),
            )
            rows = cursor.fetchall()
        for item_id in tree.get_children():
            tree.delete(item_id)
        for row in rows:
            tree.insert(
                "",
                tk.END,
                values=tuple("" if value is None else str(value) for value in row),
            )

    def _open_new_material_dialog(
        self,
        tree: ttk.Treeview,
        dsn: str,
        schema_name: str,
        column_names: list[str],
        column_types: dict[str, str],
    ) -> None:
        insert_columns = [name for name in column_names if name != "source_row"]
        material_family_options: tuple[str, ...] = ("",)
        if "material_family" in insert_columns:
            try:
                material_family_options = self._load_foreign_key_options(
                    dsn,
                    schema_name,
                    FOREIGN_KEY_COLUMNS["materials"],
                    {"material_family": ""},
                )["material_family"]
            except Exception as exc:
                messagebox.showerror(
                    "Could not load material families",
                    str(exc),
                    parent=self.root,
                )
                return

        dialog = tk.Toplevel(self.root)
        dialog.title("Add Material")
        dialog.transient(self.root)
        dialog.grab_set()
        form = ttk.Frame(dialog, padding=12)
        form.pack(fill=tk.BOTH, expand=True)

        variables: dict[str, tk.StringVar] = {}
        for row_index, column_name in enumerate(insert_columns):
            ttk.Label(
                form,
                text=column_name.replace("_", " ").title(),
            ).grid(row=row_index, column=0, sticky=tk.W, padx=(0, 12), pady=4)
            variable = tk.StringVar()
            variables[column_name] = variable
            if column_name == "material_family":
                ttk.Combobox(
                    form,
                    textvariable=variable,
                    values=material_family_options,
                    state="readonly",
                ).grid(row=row_index, column=1, sticky=tk.EW, pady=4)
            else:
                ttk.Entry(form, textvariable=variable).grid(
                    row=row_index, column=1, sticky=tk.EW, pady=4
                )
        form.columnconfigure(1, weight=1)

        def save_material() -> None:
            try:
                values = {
                    name: self._convert_edit_value(
                        variable.get() or None,
                        column_types.get(name, "text"),
                    )
                    for name, variable in variables.items()
                }
                if not values.get("material"):
                    raise ValueError("Material cannot be blank.")
                with psycopg.connect(dsn) as connection:
                    exists = connection.execute(
                        sql.SQL(
                            "SELECT EXISTS (SELECT 1 FROM {}.{} WHERE {} = %s)"
                        ).format(
                            sql.Identifier(schema_name),
                            sql.Identifier("materials"),
                            sql.Identifier("material"),
                        ),
                        (values["material"],),
                    ).fetchone()[0]
                    if exists:
                        raise ValueError(
                            f"Material {values['material']!r} already exists."
                        )
                    # TODO: Add a material_family column to organize materials.
                    connection.execute(
                        sql.SQL(
                            "INSERT INTO {}.{} ({}) "
                            "SELECT COALESCE(MAX({}), 0) + 1, {} "
                            "FROM {}.{}"
                        ).format(
                            sql.Identifier(schema_name),
                            sql.Identifier("materials"),
                            sql.SQL(", ").join(
                                sql.Identifier(name)
                                for name in ("source_row", *insert_columns)
                            ),
                            sql.Identifier("source_row"),
                            sql.SQL(", ").join(
                                sql.Placeholder()
                                for _ in insert_columns
                            ),
                            sql.Identifier(schema_name),
                            sql.Identifier("materials"),
                        ),
                        tuple(values[name] for name in insert_columns),
                    )
                    ensure_material_process_lookup(connection, schema_name)
                self._reload_material_table(
                    tree, dsn, schema_name, column_names
                )
                self.status.set(f"Added material {values['material']}.")
                dialog.destroy()
            except Exception as exc:
                messagebox.showerror(
                    "Could not add material",
                    str(exc),
                    parent=dialog,
                )

        buttons = ttk.Frame(form)
        buttons.grid(
            row=len(insert_columns),
            column=0,
            columnspan=2,
            sticky=tk.E,
            pady=(12, 0),
        )
        ttk.Button(buttons, text="Cancel", command=dialog.destroy).pack(
            side=tk.RIGHT, padx=(6, 0)
        )
        ttk.Button(buttons, text="Add Material", command=save_material).pack(
            side=tk.RIGHT
        )
        dialog.bind("<Return>", lambda _event: save_material())
        dialog.columnconfigure(0, weight=1)

    # Route a double-click to the editor for that table row.
    def _edit_row_at_event(
        self,
        event: tk.Event,
        tree: ttk.Treeview,
        dsn: str,
        table_name: str,
        column_names: list[str],
        schema_name: str,
        table_title: str | None,
        primary_key: str | None,
        foreign_keys: dict[str, ForeignKeyReference] | None,
        column_types: dict[str, str],
        parent: tk.Misc | None = None,
        on_saved: Callable[[], None] | None = None,
    ) -> None:
        if tree.identify_region(event.x, event.y) != "cell":
            return
        item_id = tree.identify_row(event.y)
        if item_id:
            tree.selection_set(item_id)
            self._edit_selected_row(
                tree,
                dsn,
                table_name,
                column_names,
                schema_name,
                table_title,
                primary_key,
                foreign_keys,
                column_types,
                parent,
                on_saved,
            )

    # Offer to seed SuppProcesses from the takeoff's Process values.
    def _bluebeam_process_at_event(
        self,
        event: tk.Event,
        tree: ttk.Treeview,
        dsn: str,
        schema_name: str,
        job_name: str,
        column_names: list[str],
    ) -> None:
        if tree.identify_region(event.x, event.y) != "cell":
            return
        clicked_column = tree.identify_column(event.x)
        if not clicked_column.startswith("#"):
            return
        try:
            column_index = int(clicked_column[1:]) - 1
        except ValueError:
            return
        if (
            column_index < 0
            or column_index >= len(column_names)
            or column_names[column_index] != "process"
        ):
            return

        try:
            with psycopg.connect(dsn) as connection:
                existing_processes = connection.execute(
                    sql.SQL("SELECT {} FROM {}.{}").format(
                        sql.Identifier("process"),
                        sql.Identifier(schema_name),
                        sql.Identifier("supp_processes"),
                    )
                ).fetchall()
                has_processes = any(
                    row[0] is not None and str(row[0]).strip()
                    for row in existing_processes
                )
                if has_processes:
                    return
                source_values = connection.execute(
                    sql.SQL("SELECT {} FROM {}.{}").format(
                        sql.Identifier("process"),
                        sql.Identifier(schema_name),
                        sql.Identifier("bluebeam_takeoff"),
                    )
                ).fetchall()
        except Exception as exc:
            self.status.set(f"Could not read Process values for {job_name}.")
            messagebox.showerror(
                "Could not read process list",
                str(exc),
                parent=self.root,
            )
            return

        process_names = sorted(
            {
                str(row[0])
                for row in source_values
                if row[0] is not None and str(row[0]).strip()
            },
            key=str.casefold,
        )
        self._open_populate_process_list_dialog(
            dsn,
            schema_name,
            job_name,
            process_names,
        )

    # Offer to add takeoff Region values missing from the job's Regions table.
    def _bluebeam_region_at_event(
        self,
        event: tk.Event,
        tree: ttk.Treeview,
        dsn: str,
        schema_name: str,
        job_name: str,
        column_names: list[str],
    ) -> None:
        if tree.identify_region(event.x, event.y) != "cell":
            return
        clicked_column = tree.identify_column(event.x)
        if not clicked_column.startswith("#"):
            return
        try:
            column_index = int(clicked_column[1:]) - 1
        except ValueError:
            return
        if (
            column_index < 0
            or column_index >= len(column_names)
            or column_names[column_index] != "region"
        ):
            return

        try:
            with psycopg.connect(dsn) as connection:
                source_values = connection.execute(
                    sql.SQL("SELECT {} FROM {}.{}").format(
                        sql.Identifier("region"),
                        sql.Identifier(schema_name),
                        sql.Identifier("bluebeam_takeoff"),
                    )
                ).fetchall()
                existing_values = connection.execute(
                    sql.SQL("SELECT {} FROM {}.{}").format(
                        sql.Identifier("region"),
                        sql.Identifier(schema_name),
                        sql.Identifier("regions"),
                    )
                ).fetchall()
        except Exception as exc:
            self.status.set(f"Could not read Region values for {job_name}.")
            messagebox.showerror(
                "Could not read regions",
                str(exc),
                parent=self.root,
            )
            return

        region_names = sorted(
            {
                str(row[0])
                for row in source_values
                if row[0] is not None and str(row[0]).strip()
            },
            key=str.casefold,
        )
        existing_regions = {
            str(row[0])
            for row in existing_values
            if row[0] is not None and str(row[0]).strip()
        }
        self._open_populate_regions_dialog(
            dsn,
            schema_name,
            job_name,
            region_names,
            existing_regions,
        )

    # Display source regions and mark entries already present in the Regions table.
    def _open_populate_regions_dialog(
        self,
        dsn: str,
        schema_name: str,
        job_name: str,
        region_names: list[str],
        existing_regions: set[str],
    ) -> None:
        dialog = tk.Toplevel(self.root)
        dialog.title("Populate Regions?")
        dialog.transient(self.root)
        dialog.grab_set()
        form = ttk.Frame(dialog, padding=12)
        form.pack(fill=tk.BOTH, expand=True)
        ttk.Label(
            form,
            text="Populate Regions?",
            anchor=tk.W,
        ).pack(fill=tk.X, pady=(0, 8))

        value_frame = ttk.Frame(form)
        value_frame.pack(fill=tk.BOTH, expand=True)
        tree = ttk.Treeview(
            value_frame,
            columns=("region",),
            show="headings",
            height=min(max(len(region_names), 1), 12),
        )
        tree.heading("region", text="Region", anchor=tk.W)
        tree.column("region", width=300, minwidth=180, stretch=True)
        tree.tag_configure("existing_region", font=("Segoe UI", 9, "italic"))
        scrollbar = ttk.Scrollbar(
            value_frame,
            orient=tk.VERTICAL,
            command=tree.yview,
        )
        tree.configure(yscrollcommand=scrollbar.set)
        tree.grid(row=0, column=0, sticky="nsew")
        scrollbar.grid(row=0, column=1, sticky="ns")
        value_frame.rowconfigure(0, weight=1)
        value_frame.columnconfigure(0, weight=1)

        for name in region_names:
            tree.insert(
                "",
                tk.END,
                values=(name,),
                tags=("existing_region",) if name in existing_regions else (),
            )
        if existing_regions.intersection(region_names):
            ttk.Label(
                form,
                text="I already exist",
                font=("Segoe UI", 9, "italic"),
                anchor=tk.W,
            ).pack(fill=tk.X, pady=(6, 0))
        if not region_names:
            ttk.Label(
                form,
                text="No nonblank Region values found.",
                anchor=tk.W,
            ).pack(fill=tk.X, pady=(6, 0))

        def accept() -> None:
            new_regions = [
                name for name in region_names if name not in existing_regions
            ]
            if not new_regions:
                dialog.destroy()
                return
            try:
                with psycopg.connect(dsn) as connection:
                    connection.execute(
                        sql.SQL(
                            "LOCK TABLE {}.{} IN SHARE ROW EXCLUSIVE MODE"
                        ).format(
                            sql.Identifier(schema_name),
                            sql.Identifier("regions"),
                        )
                    )
                    latest_regions = {
                        str(row[0])
                        for row in connection.execute(
                            sql.SQL("SELECT {} FROM {}.{}").format(
                                sql.Identifier("region"),
                                sql.Identifier(schema_name),
                                sql.Identifier("regions"),
                            )
                        ).fetchall()
                        if row[0] is not None and str(row[0]).strip()
                    }
                    new_regions = [
                        name for name in new_regions if name not in latest_regions
                    ]
                    if new_regions:
                        next_source_row = connection.execute(
                            sql.SQL(
                                "SELECT COALESCE(MAX({}), 0) + 1 FROM {}.{}"
                            ).format(
                                sql.Identifier("source_row"),
                                sql.Identifier(schema_name),
                                sql.Identifier("regions"),
                            )
                        ).fetchone()[0]
                        statement = sql.SQL(
                            "INSERT INTO {}.{} ({}, {}, {}) "
                            "VALUES (%s, %s, %s)"
                        ).format(
                            sql.Identifier(schema_name),
                            sql.Identifier("regions"),
                            sql.Identifier("source_row"),
                            sql.Identifier("region"),
                            sql.Identifier("superregion"),
                        )
                        with connection.cursor() as cursor:
                            cursor.executemany(
                                statement,
                                (
                                    (source_row, name, None)
                                    for source_row, name in enumerate(
                                        new_regions,
                                        start=next_source_row,
                                    )
                                ),
                            )
            except Exception as exc:
                messagebox.showerror(
                    "Could not populate regions",
                    str(exc),
                    parent=dialog,
                )
                return

            dialog.destroy()
            try:
                self._show_job_tables(job_name, schema_name)
            except Exception as exc:
                self.status.set(
                    f"Populated regions for {job_name}, but could not refresh it."
                )
                messagebox.showerror(
                    "Regions populated; refresh failed",
                    str(exc),
                    parent=self.root,
                )
                return
            self.status.set(
                f"Added {len(new_regions)} regions for {job_name}."
            )

        buttons = ttk.Frame(form)
        buttons.pack(fill=tk.X, pady=(12, 0))
        ttk.Button(buttons, text="Cancel", command=dialog.destroy).pack(
            side=tk.RIGHT, padx=(6, 0)
        )
        ttk.Button(
            buttons,
            text="Accept",
            command=accept,
            state=(
                tk.NORMAL
                if any(name not in existing_regions for name in region_names)
                else tk.DISABLED
            ),
        ).pack(side=tk.RIGHT)
        dialog.bind("<Return>", lambda _event: accept())
        dialog.columnconfigure(0, weight=1)

    # Confirm and insert distinct process names with other properties left empty.
    def _open_populate_process_list_dialog(
        self,
        dsn: str,
        schema_name: str,
        job_name: str,
        process_names: list[str],
    ) -> None:
        dialog = tk.Toplevel(self.root)
        dialog.title("Populate Process List?")
        dialog.transient(self.root)
        dialog.grab_set()
        form = ttk.Frame(dialog, padding=12)
        form.pack(fill=tk.BOTH, expand=True)
        ttk.Label(
            form,
            text="Create SuppProcesses rows for these BlueBeam Process values?",
            anchor=tk.W,
        ).pack(fill=tk.X, pady=(0, 8))
        value_frame = ttk.Frame(form)
        value_frame.pack(fill=tk.BOTH, expand=True)
        values = tk.Listbox(
            value_frame,
            height=min(max(len(process_names), 1), 12),
        )
        scrollbar = ttk.Scrollbar(
            value_frame,
            orient=tk.VERTICAL,
            command=values.yview,
        )
        values.configure(yscrollcommand=scrollbar.set)
        values.grid(row=0, column=0, sticky="nsew")
        scrollbar.grid(row=0, column=1, sticky="ns")
        value_frame.rowconfigure(0, weight=1)
        value_frame.columnconfigure(0, weight=1)
        for process_name in process_names:
            values.insert(tk.END, process_name)
        if not process_names:
            values.insert(tk.END, "(No nonblank Process values found)")
            values.configure(state=tk.DISABLED)

        def accept() -> None:
            if not process_names:
                return
            try:
                with psycopg.connect(dsn) as connection:
                    connection.execute(
                        sql.SQL(
                            "LOCK TABLE {}.{} IN SHARE ROW EXCLUSIVE MODE"
                        ).format(
                            sql.Identifier(schema_name),
                            sql.Identifier("supp_processes"),
                        )
                    )
                    existing_processes = connection.execute(
                        sql.SQL("SELECT {} FROM {}.{}").format(
                            sql.Identifier("process"),
                            sql.Identifier(schema_name),
                            sql.Identifier("supp_processes"),
                        )
                    ).fetchall()
                    has_processes = any(
                        row[0] is not None and str(row[0]).strip()
                        for row in existing_processes
                    )
                    if has_processes:
                        raise ValueError(
                            "SuppProcesses is no longer empty. Reload the job "
                            "before populating its process list."
                        )
                    next_source_row = connection.execute(
                        sql.SQL(
                            "SELECT COALESCE(MAX({}), 0) + 1 FROM {}.{}"
                        ).format(
                            sql.Identifier("source_row"),
                            sql.Identifier(schema_name),
                            sql.Identifier("supp_processes"),
                        )
                    ).fetchone()[0]
                    statement = sql.SQL(
                        "INSERT INTO {}.{} ({}, {}) VALUES (%s, %s)"
                    ).format(
                        sql.Identifier(schema_name),
                        sql.Identifier("supp_processes"),
                        sql.Identifier("source_row"),
                        sql.Identifier("process"),
                    )
                    with connection.cursor() as cursor:
                        cursor.executemany(
                            statement,
                            enumerate(process_names, start=next_source_row),
                        )
            except Exception as exc:
                messagebox.showerror(
                    "Could not populate process list",
                    str(exc),
                    parent=dialog,
                )
                return

            dialog.destroy()
            try:
                self._show_job_tables(job_name, schema_name)
            except Exception as exc:
                self.status.set(
                    f"Populated processes for {job_name}, but could not refresh it."
                )
                messagebox.showerror(
                    "Processes populated; refresh failed",
                    str(exc),
                    parent=self.root,
                )
                return
            self.status.set(
                f"Populated {len(process_names)} processes for {job_name}."
            )

        buttons = ttk.Frame(form)
        buttons.pack(fill=tk.X, pady=(12, 0))
        ttk.Button(buttons, text="Cancel", command=dialog.destroy).pack(
            side=tk.RIGHT, padx=(6, 0)
        )
        ttk.Button(
            buttons,
            text="Accept",
            command=accept,
            state=tk.NORMAL if process_names else tk.DISABLED,
        ).pack(side=tk.RIGHT)
        dialog.bind("<Return>", lambda _event: accept())
        dialog.columnconfigure(0, weight=1)

    # Edit a clicked use or open the shared add-use form in empty list space.
    def _use_table_at_event(
        self,
        event: tk.Event,
        tree: ttk.Treeview,
        dsn: str,
        table_name: str,
        column_names: list[str],
        schema_name: str,
        table_title: str | None,
        primary_key: str | None,
        foreign_keys: dict[str, ForeignKeyReference] | None,
        column_types: dict[str, str],
    ) -> None:
        region = tree.identify_region(event.x, event.y)
        if region in {"heading", "separator"}:
            return
        item_id = tree.identify_row(event.y)
        if item_id:
            tree.selection_set(item_id)
            self._edit_selected_row(
                tree,
                dsn,
                table_name,
                column_names,
                schema_name,
                table_title,
                primary_key,
                foreign_keys,
                column_types,
            )
            return
        if region not in {"cell", "nothing"}:
            return
        self._open_new_use_dialog(
            dsn,
            schema_name,
            table_name,
            column_names,
            column_types,
            foreign_keys
            or _use_foreign_keys(
                schema_name,
                table_name,
                "processes" if table_name == "uses" else "supp_processes",
            ),
            on_saved=lambda: self._reload_uses_table(
                dsn, schema_name, table_name,
                "processes" if table_name == "uses" else "supp_processes",
            ),
        )

    # Create and save a use row for either use list or a process editor.
    def _open_new_use_dialog(
        self,
        dsn: str,
        schema_name: str,
        uses_table: str,
        uses_columns: list[str],
        uses_types: dict[str, str],
        uses_foreign_keys: dict[str, ForeignKeyReference],
        parent: tk.Misc | None = None,
        fixed_process: str | None = None,
        on_saved: Callable[[], None] | None = None,
    ) -> None:
        dialog_parent = parent or self.root
        current_values = {
            name: fixed_process if name == "process" and fixed_process else ""
            for name in uses_foreign_keys
        }
        try:
            if (
                schema_name != SCHEMA_NAME
                and uses_table == "supp_uses"
                and "matl" in uses_foreign_keys
            ):
                self._sync_job_material_lookup(dsn, schema_name)
            options = self._load_foreign_key_options(
                dsn,
                schema_name,
                uses_foreign_keys,
                current_values,
            )
            material_options = {
                name: self._load_material_selection_options(
                    dsn,
                    schema_name,
                    reference,
                )
                for name, reference in uses_foreign_keys.items()
                if self._is_material_reference(name, reference)
            }
        except Exception as exc:
            messagebox.showerror(
                "Could not load use options",
                str(exc),
                parent=dialog_parent,
            )
            return

        dialog = tk.Toplevel(dialog_parent)
        dialog.title("Add Use")
        dialog.transient(dialog_parent)
        dialog.grab_set()
        form = ttk.Frame(dialog, padding=12)
        form.pack(fill=tk.BOTH, expand=True)
        insert_columns = [name for name in uses_columns if name != "source_row"]
        variables: dict[str, tk.StringVar] = {}
        row_index = 0
        for column_name in insert_columns:
            ttk.Label(
                form,
                text=column_name.replace("_", " ").title(),
            ).grid(row=row_index, column=0, sticky=tk.W, padx=(0, 12), pady=4)
            initial_value = (
                fixed_process if column_name == "process" and fixed_process else ""
            )
            variable = tk.StringVar(value=initial_value)
            variables[column_name] = variable
            if column_name in material_options:
                families, choices_by_family = material_options[column_name]
                self._build_material_selector(
                    form,
                    row_index,
                    variable,
                    families,
                    choices_by_family,
                )
                row_index += 2
            elif column_name in options:
                widget: tk.Widget = ttk.Combobox(
                    form,
                    textvariable=variable,
                    values=options[column_name],
                    state="readonly",
                )
                if column_name == "process" and fixed_process is not None:
                    widget.configure(state="disabled")
                widget.grid(row=row_index, column=1, sticky=tk.EW, pady=4)
                row_index += 1
            else:
                widget = ttk.Entry(form, textvariable=variable)
                widget.grid(row=row_index, column=1, sticky=tk.EW, pady=4)
                row_index += 1
        form.columnconfigure(1, weight=1)

        def save_use() -> None:
            try:
                values = {
                    name: self._convert_edit_value(
                        variable.get() or None,
                        uses_types.get(name, "text"),
                    )
                    for name, variable in variables.items()
                }
                if fixed_process is not None and "process" in values:
                    values["process"] = fixed_process
                insert_columns_local = [
                    name for name in uses_columns if name != "source_row"
                ]
                with psycopg.connect(dsn) as connection:
                    next_source_row = connection.execute(
                        sql.SQL("SELECT COALESCE(MAX({}), 0) + 1 FROM {}.{}").format(
                            sql.Identifier("source_row"),
                            sql.Identifier(schema_name),
                            sql.Identifier(uses_table),
                        )
                    ).fetchone()[0]
                    connection.execute(
                        sql.SQL("INSERT INTO {}.{} ({}) VALUES ({})").format(
                            sql.Identifier(schema_name),
                            sql.Identifier(uses_table),
                            sql.SQL(", ").join(
                                sql.Identifier(name)
                                for name in ("source_row", *insert_columns_local)
                            ),
                            sql.SQL(", ").join(
                                sql.Placeholder()
                                for _ in range(len(insert_columns_local) + 1)
                            ),
                        ),
                        (
                            next_source_row,
                            *(values[name] for name in insert_columns_local),
                        ),
                    )
                    if schema_name != SCHEMA_NAME and uses_table == "supp_uses":
                        recalculate_job_outputs(connection, schema_name)
                if on_saved is not None:
                    on_saved()
                self.status.set(
                    "Added use"
                    + (
                        f" to process {values['process']}."
                        if values.get("process")
                        else "."
                    )
                )
                dialog.destroy()
            except Exception as exc:
                messagebox.showerror(
                    "Could not add use",
                    str(exc),
                    parent=dialog,
                )

        buttons = ttk.Frame(form)
        buttons.grid(
            row=row_index,
            column=0,
            columnspan=2,
            sticky=tk.E,
            pady=(12, 0),
        )
        ttk.Button(buttons, text="Cancel", command=dialog.destroy).pack(
            side=tk.RIGHT, padx=(6, 0)
        )
        ttk.Button(buttons, text="Add Use", command=save_use).pack(side=tk.RIGHT)
        dialog.bind("<Return>", lambda _event: save_use())
        dialog.columnconfigure(0, weight=1)

    def _sync_job_material_lookup(self, dsn: str, schema_name: str) -> None:
        with psycopg.connect(dsn) as connection:
            conflicting_name = connection.execute(
                sql.SQL(
                    "SELECT master.material "
                    "FROM {}.materials AS master "
                    "JOIN {}.material_process_lookup AS job_key "
                    "ON job_key.name = master.material "
                    "WHERE master.material IS NOT NULL "
                    "AND job_key.table_name <> 'materials' "
                    "LIMIT 1"
                ).format(
                    sql.Identifier(SCHEMA_NAME),
                    sql.Identifier(schema_name),
                )
            ).fetchone()
            if conflicting_name:
                raise ValueError(
                    f"Material {conflicting_name[0]!r} conflicts with an "
                    "existing process key in this job."
                )
            connection.execute(
                sql.SQL(
                    "INSERT INTO {}.material_process_lookup AS job_key "
                    "(name, table_name) "
                    "SELECT material, 'materials' "
                    "FROM {}.materials WHERE material IS NOT NULL "
                    "ON CONFLICT (name) DO UPDATE SET "
                    "table_name = EXCLUDED.table_name "
                    "WHERE job_key.table_name = 'materials'"
                ).format(
                    sql.Identifier(schema_name),
                    sql.Identifier(SCHEMA_NAME),
                )
            )

    # Display and save edits for the selected row in a database table.
    def _edit_selected_row(
        self,
        tree: ttk.Treeview,
        dsn: str,
        table_name: str,
        column_names: list[str],
        schema_name: str,
        table_title: str | None,
        primary_key: str | None,
        foreign_keys: dict[str, ForeignKeyReference] | None,
        column_types: dict[str, str],
        parent: tk.Misc | None = None,
        on_saved: Callable[[], None] | None = None,
    ) -> None:
        selection = tree.selection()
        if not selection:
            messagebox.showinfo(
                "Select a row",
                "Select a table row before editing.",
                parent=self.root,
            )
            return

        item_id = selection[0]
        original_values = dict(zip(column_names, tree.item(item_id, "values")))
        if primary_key is None:
            primary_keys = [
                name
                for name, definition in TABLES[table_name]
                if "PRIMARY KEY" in definition.upper()
            ]
            if len(primary_keys) != 1:
                messagebox.showerror(
                    "Cannot edit row",
                    f"Table {table_name!r} does not have exactly one primary key.",
                    parent=self.root,
                )
                return
            primary_key = primary_keys[0]

        row_foreign_keys = (
            foreign_keys
            if foreign_keys is not None
            else FOREIGN_KEY_COLUMNS.get(table_name, {})
        )
        try:
            foreign_key_options = self._load_foreign_key_options(
                dsn,
                schema_name,
                row_foreign_keys,
                original_values,
            )
            material_options = {
                name: self._load_material_selection_options(
                    dsn,
                    schema_name,
                    reference,
                    original_values[name],
                )
                for name, reference in row_foreign_keys.items()
                if self._is_material_reference(name, reference)
            }
        except Exception as exc:
            messagebox.showerror(
                "Could not load edit options",
                str(exc),
                parent=self.root,
            )
            return

        dialog_parent = parent or self.root
        dialog = tk.Toplevel(dialog_parent)
        title = table_title or TABLE_TITLES.get(table_name, table_name)
        dialog.title(f"Edit {title} row")
        dialog.transient(dialog_parent)
        dialog.grab_set()
        form = ttk.Frame(dialog, padding=12)
        form.pack(fill=tk.BOTH, expand=True)

        variables: dict[str, tk.StringVar] = {}
        row_index = 0
        for column_name in column_names:
            ttk.Label(
                form,
                text=column_name.replace("_", " ").title(),
            ).grid(row=row_index, column=0, sticky=tk.W, padx=(0, 12), pady=4)
            variable = tk.StringVar(value=original_values[column_name])
            variables[column_name] = variable
            options = foreign_key_options.get(column_name)
            if column_name in material_options:
                families, choices_by_family = material_options[column_name]
                self._build_material_selector(
                    form,
                    row_index,
                    variable,
                    families,
                    choices_by_family,
                )
                row_index += 2
            elif options is not None:
                widget: tk.Widget = ttk.Combobox(
                    form,
                    textvariable=variable,
                    values=options,
                    state="readonly",
                )
                widget.grid(row=row_index, column=1, sticky=tk.EW, pady=4)
                row_index += 1
            else:
                widget = ttk.Entry(form, textvariable=variable)
                widget.grid(row=row_index, column=1, sticky=tk.EW, pady=4)
                row_index += 1
        form.columnconfigure(1, weight=1)

        # Validate edited values, update the row, and notify the owning page.
        def save() -> None:
            try:
                new_values = {
                    name: self._convert_edit_value(
                        variable.get() or None,
                        column_types.get(name, "text"),
                    )
                    for name, variable in variables.items()
                }
                original_key = self._convert_edit_value(
                    original_values[primary_key],
                    column_types.get(primary_key, "text"),
                )
                with psycopg.connect(dsn) as connection:
                    assignments = sql.SQL(", ").join(
                        sql.SQL("{} = %s").format(sql.Identifier(name))
                        for name in column_names
                    )
                    result = connection.execute(
                        sql.SQL("UPDATE {}.{} SET {} WHERE {} = %s").format(
                            sql.Identifier(schema_name),
                            sql.Identifier(table_name),
                            assignments,
                            sql.Identifier(primary_key),
                        ),
                        (
                            *(new_values[name] for name in column_names),
                            original_key,
                        ),
                    )
                    if result.rowcount != 1:
                        raise RuntimeError(
                            "The selected row no longer exists or is not unique."
                        )
                    if (
                        schema_name == SCHEMA_NAME
                        and table_name == "materials"
                    ):
                        ensure_material_process_lookup(connection, schema_name)
                        old_material = original_values["material"]
                        new_material = new_values["material"]
                        if old_material != new_material:
                            connection.execute(
                                sql.SQL(
                                    "UPDATE {}.uses SET material = %s "
                                    "WHERE material = %s"
                                ).format(sql.Identifier(schema_name)),
                                (new_material, old_material),
                            )
                            connection.execute(
                                sql.SQL(
                                    "DELETE FROM {}.material_process_lookup "
                                    "WHERE name = %s AND table_name = 'materials' "
                                    "AND NOT EXISTS (SELECT 1 FROM {}.materials "
                                    "WHERE material = %s) "
                                    "AND NOT EXISTS (SELECT 1 FROM {}.processes "
                                    "WHERE process = %s)"
                                ).format(
                                    sql.Identifier(schema_name),
                                    sql.Identifier(schema_name),
                                    sql.Identifier(schema_name),
                                ),
                                (
                                    old_material,
                                    old_material,
                                    old_material,
                                ),
                            )
                    if (
                        schema_name != SCHEMA_NAME
                        and (
                            table_name in JOB_SOURCE_TABLES
                            or table_name == "spec_material"
                        )
                    ):
                        recalculate_job_outputs(connection, schema_name)
                    cursor = connection.execute(
                        sql.SQL("SELECT {} FROM {}.{} WHERE {} = %s").format(
                            sql.SQL(", ").join(
                                sql.Identifier(name) for name in column_names
                            ),
                            sql.Identifier(schema_name),
                            sql.Identifier(table_name),
                            sql.Identifier(primary_key),
                        ),
                        (new_values[primary_key],),
                    )
                    updated_values = cursor.fetchone()
                    if updated_values is None:
                        raise RuntimeError("The updated row could not be reloaded.")
            except Exception as exc:
                messagebox.showerror(
                    "Could not update row",
                    str(exc),
                    parent=dialog,
                )
                return

            tree.item(
                item_id,
                values=tuple(
                    "" if value is None else str(value) for value in updated_values
                ),
            )
            self.status.set(f"Updated a row in {title}.")
            if on_saved is not None:
                on_saved()
            dialog.destroy()

        buttons = ttk.Frame(form)
        buttons.grid(
            row=row_index,
            column=0,
            columnspan=2,
            sticky=tk.E,
            pady=(12, 0),
        )
        ttk.Button(buttons, text="Cancel", command=dialog.destroy).pack(
            side=tk.RIGHT, padx=(6, 0)
        )
        ttk.Button(buttons, text="Save", command=save).pack(side=tk.RIGHT)
        dialog.bind("<Return>", lambda _event: save())
        dialog.columnconfigure(0, weight=1)

    # Load family-filtered options for a Master Materials or mixed material key.
    def _load_material_selection_options(
        self,
        dsn: str,
        schema_name: str,
        reference: ForeignKeyReference,
        current_value: str = "",
    ) -> tuple[tuple[str, ...], dict[str, tuple[str, ...]]]:
        if len(reference) == 2:
            referenced_schema = schema_name
            referenced_table = reference[0]
        else:
            referenced_schema = reference[0]
            referenced_table = reference[1]

        with psycopg.connect(dsn) as connection:
            family_rows = connection.execute(
                sql.SQL("SELECT {} FROM {}.{} ORDER BY {}").format(
                    sql.Identifier("material_family"),
                    sql.Identifier(SCHEMA_NAME),
                    sql.Identifier("material_families"),
                    sql.Identifier("material_family"),
                )
            ).fetchall()
            material_rows = connection.execute(
                sql.SQL("SELECT {}, {} FROM {}.{} ORDER BY {}").format(
                    sql.Identifier("material"),
                    sql.Identifier("material_family"),
                    sql.Identifier(SCHEMA_NAME),
                    sql.Identifier("materials"),
                    sql.Identifier("material"),
                )
            ).fetchall()

            if referenced_table == "materials":
                selections = [
                    (str(material), "materials", family)
                    for material, family in material_rows
                    if material is not None
                ]
            elif referenced_table == "material_process_lookup":
                lookup_rows = connection.execute(
                    sql.SQL("SELECT {}, {} FROM {}.{} ORDER BY {}").format(
                        sql.Identifier("name"),
                        sql.Identifier("table_name"),
                        sql.Identifier(referenced_schema),
                        sql.Identifier(referenced_table),
                        sql.Identifier("name"),
                    )
                ).fetchall()
                material_families = {
                    str(material): family for material, family in material_rows
                    if material is not None
                }
                selections = [
                    (
                        str(name),
                        str(table_name),
                        material_families.get(str(name))
                        if table_name == "materials"
                        else None,
                    )
                    for name, table_name in lookup_rows
                    if name is not None
                ]
            else:
                raise ValueError(
                    f"Unsupported material selection table {referenced_table!r}."
                )

        family_names = tuple(
            str(row[0]) for row in family_rows if row[0] is not None
        )
        has_unassigned = any(
            selection[1] == "materials" and selection[2] is None
            for selection in selections
        )
        families = (
            ALL_MATERIAL_FAMILIES,
            *family_names,
            *((UNASSIGNED_MATERIAL_FAMILY,) if has_unassigned else ()),
        )

        choices_by_family: dict[str, tuple[str, ...]] = {}
        for selected_family in families:
            choices = []
            for name, table_name, material_family in selections:
                if table_name != "materials":
                    choices.append(name)
                elif selected_family == ALL_MATERIAL_FAMILIES:
                    choices.append(name)
                elif selected_family == UNASSIGNED_MATERIAL_FAMILY:
                    if material_family is None:
                        choices.append(name)
                elif material_family == selected_family:
                    choices.append(name)
            choices.sort(key=str.casefold)
            if (
                selected_family == ALL_MATERIAL_FAMILIES
                and current_value
                and current_value not in choices
            ):
                choices.append(current_value)
            choices_by_family[selected_family] = ("", *choices)
        return families, choices_by_family

    # Build the family filter and linked material dropdown for one form field.
    def _build_material_selector(
        self,
        parent: tk.Misc,
        row_index: int,
        variable: tk.StringVar,
        families: tuple[str, ...],
        choices_by_family: dict[str, tuple[str, ...]],
    ) -> None:
        selector = ttk.Frame(parent)
        selector.grid(row=row_index, column=1, sticky=tk.EW, pady=4)
        family_selection = tk.StringVar(value=ALL_MATERIAL_FAMILIES)
        ttk.Label(selector, text="Filter by family:").grid(
            row=0, column=0, sticky=tk.W, padx=(0, 6)
        )
        family_selector = ttk.Combobox(
            selector,
            textvariable=family_selection,
            values=families,
            state="readonly",
        )
        family_selector.grid(row=0, column=1, sticky=tk.EW)
        material_selector = ttk.Combobox(
            selector,
            textvariable=variable,
            values=choices_by_family[ALL_MATERIAL_FAMILIES],
            state="readonly",
        )
        material_selector.grid(
            row=1, column=0, columnspan=2, sticky=tk.EW, pady=(4, 0)
        )
        selector.columnconfigure(1, weight=1)

        def filter_materials(_event: tk.Event | None = None) -> None:
            values = choices_by_family[family_selection.get()]
            material_selector.configure(values=values)
            if variable.get() not in values:
                variable.set("")

        family_selector.bind("<<ComboboxSelected>>", filter_materials)

    @staticmethod
    def _is_material_reference(
        column_name: str,
        reference: ForeignKeyReference | None,
    ) -> bool:
        if column_name not in {"material", "matl"} or reference is None:
            return False
        table_name = reference[0] if len(reference) == 2 else reference[1]
        return table_name in {"materials", "material_process_lookup"}

    # Return available values for a column backed by a foreign-key relation.
    def _load_foreign_key_options(
        self,
        dsn: str,
        schema_name: str,
        foreign_keys: dict[str, ForeignKeyReference],
        current_values: dict[str, str],
    ) -> dict[str, tuple[str, ...]]:
        options_by_column: dict[str, tuple[str, ...]] = {}
        if not foreign_keys:
            return options_by_column

        with psycopg.connect(dsn) as connection:
            for column_name, reference in foreign_keys.items():
                if len(reference) == 2:
                    referenced_schema = schema_name
                    referenced_table, referenced_column = reference
                else:
                    referenced_schema, referenced_table, referenced_column = reference
                cursor = connection.execute(
                    sql.SQL("SELECT DISTINCT {} FROM {}.{} ORDER BY {}").format(
                        sql.Identifier(referenced_column),
                        sql.Identifier(referenced_schema),
                        sql.Identifier(referenced_table),
                        sql.Identifier(referenced_column),
                    )
                )
                choices = [
                    str(row[0]) for row in cursor.fetchall() if row[0] is not None
                ]
                current_value = current_values[column_name]
                if current_value and current_value not in choices:
                    choices.append(current_value)
                options_by_column[column_name] = ("", *choices)
        return options_by_column

    def _load_scope_choices(
        self,
        dsn: str,
        current_value: str = "",
    ) -> tuple[tuple[str, ...], dict[str, str]]:
        with psycopg.connect(dsn) as connection:
            rows = connection.execute(
                sql.SQL(
                    "SELECT {}, {} FROM {}.{} ORDER BY {}"
                ).format(
                    sql.Identifier("scope"),
                    sql.Identifier("description"),
                    sql.Identifier(SCHEMA_NAME),
                    sql.Identifier("scopes_and_codes"),
                    sql.Identifier("description"),
                )
            ).fetchall()

        labels_by_scope: dict[str, str] = {}
        for scope, description in rows:
            if scope is None:
                continue
            scope_value = str(scope)
            description_text = str(description).strip() if description else ""
            label = (
                f"{description_text} ({scope_value})"
                if description_text
                else scope_value
            )
            labels_by_scope[scope_value] = label

        labels_by_choice = {
            label: scope for scope, label in labels_by_scope.items()
        }
        if current_value and current_value not in labels_by_scope:
            label = f"{current_value} (not in Scopes and Codes)"
            labels_by_choice[label] = current_value
        return ("", *labels_by_choice), labels_by_choice

    @staticmethod
    # Convert edited text into the Python value expected by the database type.
    def _convert_edit_value(value: str | None, data_type: str) -> object | None:
        if value is None:
            return None
        if data_type in {"smallint", "integer", "bigint"}:
            return int(value)
        if data_type == "numeric":
            try:
                return Decimal(value)
            except InvalidOperation as exc:
                raise ValueError(f"{value!r} is not a valid number.") from exc
        if data_type == "boolean":
            normalized = value.casefold()
            if normalized in {"true", "t", "1", "yes"}:
                return True
            if normalized in {"false", "f", "0", "no"}:
                return False
            raise ValueError(f"{value!r} is not a valid boolean.")
        if data_type == "date":
            return date.fromisoformat(value)
        if data_type.startswith("timestamp"):
            return datetime.fromisoformat(value)
        return value


    # Start the desktop application and enter Tk's event loop.
def main() -> None:
    root = tk.Tk()
    MaterialsMasterApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
