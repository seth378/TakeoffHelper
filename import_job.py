"""Import job workbooks into job-specific PostgreSQL schemas."""

from __future__ import annotations

import csv
import re
import uuid
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Mapping

import psycopg
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import range_boundaries
from openpyxl.worksheet.table import Table
from psycopg import sql

from job_calculations import calculate_job_outputs
from import_materials_master import (
    ImportKeyIssue,
    ImportKeyResolutionError,
    ensure_material_family_constraints,
    ensure_material_process_lookup,
    ensure_measurement_constraints,
    ensure_process_scope_constraints,
)


JOB_REGISTRY_SCHEMA = "takeoff_helper"
JOB_REGISTRY_TABLE = "jobs"
MATERIALS_MASTER_SCHEMA = "materials_master"
JOB_SHEETS = {
    "bluebeam_takeoff": ("BlueBeam Takeoff",),
    "supp_processes": ("SuppProcesses", "SuppProcess"),
    "supp_uses": ("SuppUses",),
}
JOB_WORKBOOK_SHEET_NAMES = {
    "bluebeam_takeoff": "BlueBeam Takeoff",
    "supp_processes": "SuppProcess",
    "supp_uses": "SuppUses",
}
CALCULATED_JOB_TABLES = {
    "material_takeoff": "Material List",
    "time_calculator": "Time Calculator",
    "bt_estimate": "Costs List",
}
JOB_SOURCE_TABLES = ("bluebeam_takeoff", "supp_processes", "supp_uses")
JOB_SUPPORT_TABLES = {
    "regions": "Regions",
    "spec_material": "SpecMaterial",
}
MASTER_TABLE_COLUMNS = {
    "materials": (
        "material",
        "multiplier",
        "description",
        "name",
        "properties",
        "cost_per_measure",
        "material_family",
        "material_family", # TODO: should there be two?
    ),
    "processes": (
        "process",
        "price_per_meas",
        "code",
        "buyout_metric",
        "measure_per_hour",
        "area_count",
    ),
    "material_process_lookup": ("name", "table_name"),
    "uses": ("process", "material", "multiplier", "metric"),
    "stock_sizes": ("stock_stud_length",),
    "scopes_and_codes": (
        "scope",
        "markup_type_material",
        "markup_material",
        "budget_code_material",
        "markup_type_labor",
        "markup_labor",
        "budget_code_labor",
        "budget_code_supervision",
    ),
}
MASTER_MEASUREMENT_COLUMNS = {
    "supp_processes": ("measured", "buyout_metric"),
    "supp_uses": ("metric",),
}
MASTER_SCOPE_COLUMNS = {"supp_processes": ("code",)}
MASTER_MATERIAL_PROCESS_COLUMNS = {"supp_uses": ("matl",)}


@dataclass(frozen=True)
class JobTable:
    name: str
    columns: tuple[str, ...]
    rows: tuple[tuple[Any, ...], ...]
    column_types: tuple[str, ...]


def _column_name(header: Any) -> str:
    if header is None:
        raise ValueError("Job sheet headers cannot be blank.")
    normalized = re.sub(r"[^a-z0-9]+", "_", str(header).strip().casefold()).strip("_")
    if not normalized:
        raise ValueError(f"Unsupported job sheet header: {header!r}")
    if normalized[0].isdigit():
        normalized = f"_{normalized}"
    if normalized == "buyoutmetric":
        normalized = "buyout_metric"
    return normalized


def _column_type(values: tuple[Any, ...]) -> str:
    non_null = tuple(value for value in values if value is not None)
    if not non_null:
        return "TEXT"
    if all(isinstance(value, bool) for value in non_null):
        return "BOOLEAN"
    if all(
        isinstance(value, (int, float, Decimal)) and not isinstance(value, bool)
        for value in non_null
    ):
        return "NUMERIC"
    if all(isinstance(value, datetime) for value in non_null):
        return "TIMESTAMP"
    if all(
        isinstance(value, date) and not isinstance(value, datetime)
        for value in non_null
    ):
        return "DATE"
    return "TEXT"


def read_job_workbook(workbook_path: Path) -> tuple[JobTable, ...]:
    workbook = load_workbook(workbook_path, read_only=True, data_only=True)
    try:
        sheets_by_name = {
            sheet.title.casefold(): sheet for sheet in workbook.worksheets
        }
        tables: list[JobTable] = []
        for table_name, candidates in JOB_SHEETS.items():
            worksheet = next(
                (
                    sheets_by_name[candidate.casefold()]
                    for candidate in candidates
                    if candidate.casefold() in sheets_by_name
                ),
                None,
            )
            if worksheet is None:
                expected = " or ".join(repr(candidate) for candidate in candidates)
                raise ValueError(
                    f"Workbook is missing the required {expected} sheet."
                )

            values = worksheet.iter_rows(values_only=True)
            headers = next(values, None)
            if headers is None or not any(header is not None for header in headers):
                raise ValueError(
                    f"Sheet {worksheet.title!r} must have a header row."
                )
            columns = tuple(_column_name(header) for header in headers)
            if "source_row" in columns:
                raise ValueError(
                    f"Sheet {worksheet.title!r} cannot use the reserved "
                    "'source_row' column name."
                )
            if len(set(columns)) != len(columns):
                raise ValueError(
                    f"Sheet {worksheet.title!r} has duplicate normalized column names."
                )

            rows: list[tuple[Any, ...]] = []
            for excel_row_number, row in enumerate(values, start=2):
                normalized_row = tuple(
                    None
                    if value is None or (isinstance(value, str) and not value.strip())
                    else value
                    for value in row[: len(columns)]
                )
                normalized_row += (None,) * (len(columns) - len(normalized_row))
                if table_name in {"supp_processes", "supp_uses"}:
                    if "process" not in columns:
                        raise ValueError(
                            f"Sheet {worksheet.title!r} must contain a Process column."
                        )
                    process_index = columns.index("process")
                    if normalized_row[process_index] is not None:
                        normalized_row = (
                            *normalized_row[:process_index],
                            str(normalized_row[process_index]),
                            *normalized_row[process_index + 1 :],
                        )
                if table_name == "supp_processes":
                    if "code" not in columns:
                        raise ValueError(
                            f"Sheet {worksheet.title!r} must contain a Code column."
                        )
                    code_index = columns.index("code")
                    if normalized_row[code_index] is not None:
                        normalized_row = (
                            *normalized_row[:code_index],
                            str(normalized_row[code_index]),
                            *normalized_row[code_index + 1 :],
                        )
                rows.append((excel_row_number, *normalized_row))

            column_types = list(
                _column_type(tuple(row[index + 1] for row in rows))
                for index in range(len(columns))
            )
            if table_name in {"supp_processes", "supp_uses"}:
                column_types[columns.index("process")] = "TEXT"
            if table_name == "supp_processes":
                column_types[columns.index("code")] = "TEXT"
            for column_name in MASTER_MEASUREMENT_COLUMNS.get(table_name, ()):
                if column_name in columns:
                    column_types[columns.index(column_name)] = "TEXT"
            tables.append(
                JobTable(
                    name=table_name,
                    columns=columns,
                    rows=tuple(rows),
                    column_types=tuple(column_types),
                )
            )
        return tuple(tables)
    finally:
        workbook.close()


def create_blank_job_workbook(workbook_path: Path) -> None:
    """Create a valid job workbook with headers and empty source/support tables."""
    workbook = Workbook()
    bluebeam_sheet = workbook.active
    bluebeam_sheet.title = "BlueBeam Takeoff"
    source_headers = {
        "BlueBeam Takeoff": (
            "Subject",
            "Length",
            "Area",
            "Region",
            "Space",
            "Process",
            "Measurement",
            "Depth",
            "Wall Area",
        ),
        "SuppProcess": (
            "Process",
            "Description",
            "Measured",
            "Price/Meas",
            "Code",
            "Buyout Metric",
            "Measure/Hour",
            "AreaCount",
            "Number desc",
        ),
        "SuppUses": ("Use", "Process", "Matl", "Mult", "Metric"),
    }
    for sheet_name, headers in source_headers.items():
        worksheet = (
            bluebeam_sheet
            if sheet_name == "BlueBeam Takeoff"
            else workbook.create_sheet(sheet_name)
        )
        worksheet.append(headers)

    for sheet_name, table_name, headers in (
        ("Regions", "Regions", ("Region", "SuperRegion")),
        ("SpecMaterial", "SpecMaterial", ("Material", "Specification")),
    ):
        worksheet = workbook.create_sheet(sheet_name)
        worksheet.append(headers)
        last_column = get_column_letter(len(headers))
        worksheet.add_table(
            Table(displayName=table_name, ref=f"A1:{last_column}1")
        )

    workbook.save(workbook_path)
    workbook.close()


def export_job_workbook(
    workbook_path: Path, dsn: str, schema_name: str
) -> None:
    """Export a job's importable tables to a workbook accepted by the importer."""
    workbook = Workbook()
    workbook.remove(workbook.active)
    try:
        with psycopg.connect(dsn) as connection:
            for table_name in (*JOB_SOURCE_TABLES, *JOB_SUPPORT_TABLES):
                cursor = connection.execute(
                    sql.SQL("SELECT * FROM {}.{} ORDER BY {}").format(
                        sql.Identifier(schema_name),
                        sql.Identifier(table_name),
                        sql.Identifier("source_row"),
                    )
                )
                database_columns = tuple(
                    description.name for description in cursor.description
                )
                if "source_row" not in database_columns:
                    raise ValueError(
                        f"Job table {table_name!r} has no source_row column."
                    )
                source_row_index = database_columns.index("source_row")
                columns = tuple(
                    column
                    for column in database_columns
                    if column != "source_row"
                )
                if not columns:
                    raise ValueError(
                        f"Job table {table_name!r} has no exportable columns."
                    )
                rows = tuple(
                    tuple(
                        value
                        for index, value in enumerate(row)
                        if index != source_row_index
                    )
                    for row in cursor.fetchall()
                )
                if table_name in JOB_SOURCE_TABLES:
                    worksheet = workbook.create_sheet(
                        JOB_WORKBOOK_SHEET_NAMES[table_name]
                    )
                    worksheet.append(columns)
                    for row in rows:
                        worksheet.append(row)
                else:
                    table_name_in_workbook = JOB_SUPPORT_TABLES[table_name]
                    worksheet = workbook.create_sheet(table_name_in_workbook)
                    worksheet.append(columns)
                    for row in rows:
                        worksheet.append(row)
                    last_column = get_column_letter(len(columns))
                    last_row = max(1, len(rows) + 1)
                    worksheet.add_table(
                        Table(
                            displayName=table_name_in_workbook,
                            ref=f"A1:{last_column}{last_row}",
                        )
                    )
        workbook.save(workbook_path)
    finally:
        workbook.close()


def read_job_support_tables(workbook_path: Path) -> tuple[JobTable, ...]:
    workbook = load_workbook(workbook_path, data_only=True)
    try:
        tables_by_name = {
            table.name.casefold(): (worksheet, table)
            for worksheet in workbook.worksheets
            for table in worksheet.tables.values()
        }
        tables: list[JobTable] = []
        for table_name, source_name in JOB_SUPPORT_TABLES.items():
            found = tables_by_name.get(source_name.casefold())
            if found is None:
                raise ValueError(
                    f"Workbook is missing the required {source_name!r} table."
                )
            worksheet, table = found
            min_column, min_row, max_column, max_row = range_boundaries(table.ref)
            source_rows = worksheet.iter_rows(
                min_row=min_row,
                max_row=max_row,
                min_col=min_column,
                max_col=max_column,
                values_only=True,
            )
            headers = next(source_rows, None)
            if headers is None:
                raise ValueError(f"Table {table.name!r} must have a header row.")
            columns = tuple(_column_name(header) for header in headers)
            if len(set(columns)) != len(columns):
                raise ValueError(
                    f"Table {table.name!r} has duplicate normalized column names."
                )

            rows: list[tuple[Any, ...]] = []
            for excel_row_number, row in enumerate(source_rows, start=min_row + 1):
                normalized_row = tuple(
                    None
                    if value is None or (isinstance(value, str) and not value.strip())
                    else value
                    for value in row
                )
                if any(value is not None for value in normalized_row):
                    rows.append((excel_row_number, *normalized_row))
            column_types = tuple(
                _column_type(tuple(row[index + 1] for row in rows))
                for index in range(len(columns))
            )
            tables.append(
                JobTable(
                    name=table_name,
                    columns=columns,
                    rows=tuple(rows),
                    column_types=column_types,
                )
            )
        _validate_support_tables(tables)
        return tuple(tables)
    finally:
        workbook.close()


def _validate_support_tables(tables: list[JobTable]) -> None:
    regions = next(table for table in tables if table.name == "regions")
    specifications = next(table for table in tables if table.name == "spec_material")
    if not {"region", "superregion"}.issubset(regions.columns):
        raise ValueError(
            "The Regions table must contain Region and SuperRegion columns."
        )
    if not {"material", "specification"}.issubset(specifications.columns):
        raise ValueError(
            "The SpecMaterial table must contain Material and Specification columns."
        )


def _validate_process_relationship(tables: list[JobTable]) -> None:
    processes = next(table for table in tables if table.name == "supp_processes")
    uses = next(table for table in tables if table.name == "supp_uses")
    if "process" not in processes.columns or "process" not in uses.columns:
        raise ValueError(
            "SuppProcesses and SuppUses must both contain a Process column."
        )

    process_index = processes.columns.index("process") + 1
    uses_process_index = uses.columns.index("process") + 1
    process_names = [
        row[process_index] for row in processes.rows if row[process_index] is not None
    ]
    if len(process_names) != len(set(process_names)):
        raise ValueError("SuppProcesses contains duplicate nonblank Process values.")

    known_processes = set(process_names)
    issues = [
        ImportKeyIssue(
            uses.name,
            "process",
            int(row[0]),
            str(row[uses_process_index]),
            tuple(sorted(known_processes)),
        )
        for row in uses.rows
        if row[uses_process_index] is not None
        and row[uses_process_index] not in known_processes
    ]
    if issues:
        raise ImportKeyResolutionError(tuple(issues))


def _job_material_process_lookup(
    tables: list[JobTable],
    master_items: tuple[tuple[str, str], ...],
) -> JobTable:
    processes = next(table for table in tables if table.name == "supp_processes")
    process_index = processes.columns.index("process") + 1
    items = list(master_items)
    items.extend(
        (str(row[process_index]), "supp_processes")
        for row in processes.rows
        if row[process_index] is not None
    )
    seen: dict[str, str] = {}
    duplicates = []
    for name, table_name in items:
        existing_table = seen.get(name)
        if existing_table is not None:
            duplicates.append((name, existing_table, table_name))
        else:
            seen[name] = table_name
    if duplicates:
        name, first_table, second_table = duplicates[0]
        raise ValueError(
            f"The value {name!r} appears in both {first_table} and {second_table}; "
            "Uses.Material must identify exactly one source table."
        )

    return JobTable(
        name="material_process_lookup",
        columns=("name", "table_name"),
        rows=tuple(items),
        column_types=("TEXT", "TEXT"),
    )


def _resolve_measurement_references(
    tables: list[JobTable],
    measurements: tuple[str, ...],
    scopes: tuple[str, ...],
    key_repairs: Mapping[tuple[str, str, int], str] | None = None,
    material_processes: tuple[tuple[str, str], ...] = (),
) -> None:
    issues: list[ImportKeyIssue] = []
    repaired_tables: list[JobTable] = []
    for table in tables:
        reference_columns = {
            **dict.fromkeys(
                MASTER_MEASUREMENT_COLUMNS.get(table.name, ()), measurements
            ),
            **dict.fromkeys(MASTER_SCOPE_COLUMNS.get(table.name, ()), scopes),
        }
        if table.name == "supp_uses":
            process_table = next(
                candidate for candidate in tables
                if candidate.name == "supp_processes"
            )
            process_index = process_table.columns.index("process") + 1
            process_options = tuple(
                sorted(
                    str(row[process_index])
                    for row in process_table.rows
                    if row[process_index] is not None
                )
            )
            reference_columns["process"] = process_options
            reference_columns["matl"] = tuple(
                sorted(
                    {
                        item[0]
                        for item in material_processes
                    }
                    | {
                        str(row[process_index])
                        for row in process_table.rows
                        if row[process_index] is not None
                    }
                )
            )
        if not reference_columns:
            repaired_tables.append(table)
            continue
        rows = []
        for row in table.rows:
            mutable_row = list(row)
            source_row = int(row[0])
            for column_name, options in reference_columns.items():
                if column_name not in table.columns:
                    continue
                column_index = table.columns.index(column_name) + 1
                value = mutable_row[column_index]
                repair_key = (table.name, column_name, source_row)
                replacement = (key_repairs or {}).get(repair_key)
                if replacement is not None:
                    if replacement not in options:
                        raise ValueError(
                            f"Replacement {replacement!r} is not a valid key for "
                            f"{table.name}.{column_name}."
                        )
                    mutable_row[column_index] = replacement
                elif value is not None and value not in options:
                    issues.append(
                        ImportKeyIssue(
                            table.name,
                            column_name,
                            source_row,
                            str(value),
                            options,
                        )
                    )
            rows.append(tuple(mutable_row))
        repaired_tables.append(
            JobTable(
                name=table.name,
                columns=table.columns,
                rows=tuple(rows),
                column_types=table.column_types,
            )
        )
    if issues:
        raise ImportKeyResolutionError(tuple(issues))
    tables[:] = repaired_tables
    _validate_process_relationship(tables)


def _ensure_registry(connection: psycopg.Connection[Any]) -> None:
    connection.execute(
        sql.SQL("CREATE SCHEMA IF NOT EXISTS {}").format(
            sql.Identifier(JOB_REGISTRY_SCHEMA)
        )
    )
    connection.execute(
        sql.SQL(
            "CREATE TABLE IF NOT EXISTS {}.{} ("
            "job_name TEXT PRIMARY KEY, "
            "schema_name TEXT NOT NULL UNIQUE, "
            "source_file TEXT NOT NULL, "
            "imported_at TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP)"
        ).format(
            sql.Identifier(JOB_REGISTRY_SCHEMA),
            sql.Identifier(JOB_REGISTRY_TABLE),
        )
    )


def list_jobs(dsn: str) -> list[tuple[str, str]]:
    with psycopg.connect(dsn) as connection:
        registry_exists = connection.execute(
            "SELECT to_regclass(%s)",
            (f"{JOB_REGISTRY_SCHEMA}.{JOB_REGISTRY_TABLE}",),
        ).fetchone()[0]
        if registry_exists is None:
            return []
        cursor = connection.execute(
            sql.SQL("SELECT job_name, schema_name FROM {}.{} ORDER BY job_name").format(
                sql.Identifier(JOB_REGISTRY_SCHEMA),
                sql.Identifier(JOB_REGISTRY_TABLE),
            )
        )
        return list(cursor.fetchall())


def find_job_schema(dsn: str, job_name: str) -> str | None:
    with psycopg.connect(dsn) as connection:
        registry_exists = connection.execute(
            "SELECT to_regclass(%s)",
            (f"{JOB_REGISTRY_SCHEMA}.{JOB_REGISTRY_TABLE}",),
        ).fetchone()[0]
        if registry_exists is None:
            return None
        row = connection.execute(
            sql.SQL("SELECT schema_name FROM {}.{} WHERE job_name = %s").format(
                sql.Identifier(JOB_REGISTRY_SCHEMA),
                sql.Identifier(JOB_REGISTRY_TABLE),
            ),
            (job_name,),
        ).fetchone()
        return row[0] if row else None


def delete_job(dsn: str, job_name: str) -> None:
    """Delete a registered job and its schema."""
    with psycopg.connect(dsn) as connection:
        row = connection.execute(
            sql.SQL("SELECT schema_name FROM {}.{} WHERE job_name = %s FOR UPDATE").format(
                sql.Identifier(JOB_REGISTRY_SCHEMA),
                sql.Identifier(JOB_REGISTRY_TABLE),
            ),
            (job_name,),
        ).fetchone()
        if row is None:
            raise ValueError(f"Job {job_name!r} is no longer in the saved-job list.")

        connection.execute(
            sql.SQL("DROP SCHEMA {} CASCADE").format(sql.Identifier(row[0]))
        )
        connection.execute(
            sql.SQL("DELETE FROM {}.{} WHERE job_name = %s").format(
                sql.Identifier(JOB_REGISTRY_SCHEMA),
                sql.Identifier(JOB_REGISTRY_TABLE),
            ),
            (job_name,),
        )


def _new_schema_name(job_name: str) -> str:
    slug = re.sub(r"[^a-z0-9]+", "_", job_name.casefold()).strip("_")[:30]
    return f"job_{slug or 'data'}_{uuid.uuid4().hex[:8]}"


def _database_value(value: Any, column_type: str) -> Any:
    if value is None:
        return None
    if column_type == "TEXT":
        return str(value)
    return value


def _create_job_table(
    connection: psycopg.Connection[Any],
    schema_name: str,
    table: JobTable,
) -> None:
    if not re.match(r"^[a-z_]", table.name):
        raise ValueError(
            f"Job table names must begin with a lowercase letter or underscore: "
            f"{table.name!r}"
        )
    has_source_row = table.name != "material_process_lookup"
    definitions = []
    if has_source_row:
        definitions.append(
            sql.SQL("{} BIGINT PRIMARY KEY").format(sql.Identifier("source_row"))
        )
    definitions.extend(
        sql.SQL("{} {}").format(sql.Identifier(column), sql.SQL(column_type))
        for column, column_type in zip(table.columns, table.column_types)
    )
    if table.name == "supp_processes":
        definitions.append(
            sql.SQL("UNIQUE ({})").format(sql.Identifier("process"))
        )
        if "code" in table.columns:
            definitions.append(
                sql.SQL("FOREIGN KEY ({}) REFERENCES {}.{} ({})").format(
                    sql.Identifier("code"),
                    sql.Identifier(MATERIALS_MASTER_SCHEMA),
                    sql.Identifier("scopes_and_codes"),
                    sql.Identifier("scope"),
                )
            )
        for column_name in MASTER_MEASUREMENT_COLUMNS["supp_processes"]:
            if column_name in table.columns:
                definitions.append(
                    sql.SQL(
                        "FOREIGN KEY ({}) REFERENCES {}.{} ({}) "
                        "ON UPDATE CASCADE"
                    ).format(
                        sql.Identifier(column_name),
                        sql.Identifier(MATERIALS_MASTER_SCHEMA),
                        sql.Identifier("measurements"),
                        sql.Identifier("measurement"),
                    )
                )
    if table.name == "spec_material":
        if "material" not in table.columns:
            raise ValueError(
                "The SpecMaterial table must contain a Material column."
            )
        definitions.append(
            sql.SQL(
                "FOREIGN KEY ({}) REFERENCES {}.{} ({}) ON UPDATE CASCADE"
            ).format(
                sql.Identifier("material"),
                sql.Identifier(MATERIALS_MASTER_SCHEMA),
                sql.Identifier("materials"),
                sql.Identifier("material"),
            )
        )
    if table.name == "material_process_lookup":
        definitions.append(sql.SQL("UNIQUE ({})").format(sql.Identifier("name")))
    if table.name == "supp_uses":
        definitions.append(
            sql.SQL(
                "FOREIGN KEY ({}) REFERENCES {}.{} ({}) ON UPDATE CASCADE"
            ).format(
                sql.Identifier("process"),
                sql.Identifier(schema_name),
                sql.Identifier("supp_processes"),
                sql.Identifier("process"),
            )
        )
        if "metric" in table.columns:
            definitions.append(
                sql.SQL(
                    "FOREIGN KEY ({}) REFERENCES {}.{} ({}) "
                    "ON UPDATE CASCADE"
                ).format(
                    sql.Identifier("metric"),
                    sql.Identifier(MATERIALS_MASTER_SCHEMA),
                    sql.Identifier("measurements"),
                    sql.Identifier("measurement"),
                )
            )
        if "matl" in table.columns:
            definitions.append(
                sql.SQL(
                    "FOREIGN KEY ({}) REFERENCES {}.{} ({}) "
                    "ON UPDATE CASCADE"
                ).format(
                    sql.Identifier("matl"),
                    sql.Identifier(schema_name),
                    sql.Identifier("material_process_lookup"),
                    sql.Identifier("name"),
                )
            )

    connection.execute(
        sql.SQL("CREATE TABLE {}.{} ({})").format(
            sql.Identifier(schema_name),
            sql.Identifier(table.name),
            sql.SQL(", ").join(definitions),
        )
    )
    if not table.rows:
        return

    insert_columns = (
        ("source_row",) if has_source_row else ()
    ) + table.columns
    statement = sql.SQL("INSERT INTO {}.{} ({}) VALUES ({})").format(
        sql.Identifier(schema_name),
        sql.Identifier(table.name),
        sql.SQL(", ").join(sql.Identifier(column) for column in insert_columns),
        sql.SQL(", ").join(sql.Placeholder() for _ in insert_columns),
    )
    if has_source_row:
        parameters = [
            (
                row[0],
                *(
                    _database_value(value, table.column_types[index])
                    for index, value in enumerate(row[1:])
                ),
            )
            for row in table.rows
        ]
    else:
        parameters = [
            tuple(
                _database_value(value, table.column_types[index])
                for index, value in enumerate(row)
            )
            for row in table.rows
        ]
    with connection.cursor() as cursor:
        cursor.executemany(statement, parameters)


def ensure_spec_material_foreign_key(
    connection: psycopg.Connection[Any],
    schema_name: str,
) -> None:
    """Add the Master Materials reference to an existing job SpecMaterial table."""
    exists = connection.execute(
        "SELECT EXISTS ("
        "SELECT 1 FROM information_schema.table_constraints "
        "WHERE constraint_schema = %s AND table_name = %s "
        "AND constraint_name = %s AND constraint_type = 'FOREIGN KEY'"
        ")",
        (schema_name, "spec_material", "spec_material_material_fkey"),
    ).fetchone()[0]
    if exists:
        return

    connection.execute(
        sql.SQL(
            "ALTER TABLE {}.{} ADD CONSTRAINT {} "
            "FOREIGN KEY ({}) REFERENCES {}.{} ({}) ON UPDATE CASCADE"
        ).format(
            sql.Identifier(schema_name),
            sql.Identifier("spec_material"),
            sql.Identifier("spec_material_material_fkey"),
            sql.Identifier("material"),
            sql.Identifier(MATERIALS_MASTER_SCHEMA),
            sql.Identifier("materials"),
            sql.Identifier("material"),
        )
    )


def _fetch_records(
    connection: psycopg.Connection[Any],
    schema_name: str,
    table_name: str,
) -> list[dict[str, Any]]:
    cursor = connection.execute(
        sql.SQL("SELECT * FROM {}.{} ORDER BY {}").format(
            sql.Identifier(schema_name),
            sql.Identifier(table_name),
            sql.Identifier("source_row"),
        )
    )
    column_names = [description.name for description in cursor.description]
    return [
        dict(zip(column_names, row))
        for row in cursor.fetchall()
    ]


def _load_master_tables(
    connection: psycopg.Connection[Any],
) -> dict[str, list[dict[str, Any]]]:
    ensure_material_process_lookup(connection, MATERIALS_MASTER_SCHEMA)
    missing_tables = [
        table_name
        for table_name in MASTER_TABLE_COLUMNS
        if connection.execute(
            "SELECT to_regclass(%s)",
            (f"{MATERIALS_MASTER_SCHEMA}.{table_name}",),
        ).fetchone()[0]
        is None
    ]
    if missing_tables:
        missing = ", ".join(missing_tables)
        raise ValueError(
            "Generating job takeoff outputs requires the complete Materials "
            f"Master data. Missing tables: {missing}. Import Materials_Master.xlsx "
            "from the Data menu, then import the job again."
        )

    master_tables: dict[str, list[dict[str, Any]]] = {}
    for table_name, columns in MASTER_TABLE_COLUMNS.items():
        cursor = connection.execute(
            sql.SQL("SELECT {} FROM {}.{} ORDER BY {}").format(
                sql.SQL(", ").join(sql.Identifier(column) for column in columns),
                sql.Identifier(MATERIALS_MASTER_SCHEMA),
                sql.Identifier(table_name),
                sql.Identifier("source_row"),
            )
        )
        master_tables[table_name] = [
            dict(zip(columns, row)) for row in cursor.fetchall()
        ]
    return master_tables


def _job_table_from_records(
    table_name: str,
    columns: tuple[str, ...],
    records: list[dict[str, Any]],
) -> JobTable:
    normalized_columns = tuple(_column_name(column) for column in columns)
    rows = tuple(
        (
            source_row,
            *(record.get(column) for column in columns),
        )
        for source_row, record in enumerate(records, start=1)
    )
    column_types = tuple(
        _column_type(tuple(row[index + 1] for row in rows))
        for index in range(len(columns))
    )
    return JobTable(
        name=table_name,
        columns=normalized_columns,
        rows=rows,
        column_types=column_types,
    )


def _csv_value(value: str | None, column_type: str, row_number: int, column: str) -> Any:
    normalized = value.strip() if value is not None else ""
    if not normalized:
        return None
    if column_type in {"smallint", "integer", "bigint"}:
        try:
            return int(normalized)
        except ValueError as exc:
            raise ValueError(
                f"Expected an integer in CSV row {row_number}, column {column}; "
                f"found {value!r}."
            ) from exc
    if column_type == "numeric":
        try:
            return Decimal(normalized)
        except InvalidOperation as exc:
            raise ValueError(
                f"Expected a number in CSV row {row_number}, column {column}; "
                f"found {value!r}."
            ) from exc
    if column_type == "boolean":
        lowered = normalized.casefold()
        if lowered in {"true", "t", "1", "yes"}:
            return True
        if lowered in {"false", "f", "0", "no"}:
            return False
        raise ValueError(
            f"Expected a boolean in CSV row {row_number}, column {column}; "
            f"found {value!r}."
        )
    return normalized


def read_bluebeam_csv(
    csv_path: Path,
    columns: tuple[str, ...],
    column_types: Mapping[str, str],
) -> tuple[tuple[Any, ...], ...]:
    """Read Bluebeam CSV rows mapped to an existing job takeoff table."""
    try:
        with csv_path.open("r", encoding="utf-8-sig", newline="") as source:
            reader = csv.DictReader(source)
            if not reader.fieldnames:
                raise ValueError("The Bluebeam CSV must contain a header row.")
            normalized_headers = tuple(
                _column_name(header) for header in reader.fieldnames
            )
            if len(set(normalized_headers)) != len(normalized_headers):
                raise ValueError(
                    "The Bluebeam CSV contains duplicate normalized column names."
                )
            source_header_by_column = dict(zip(normalized_headers, reader.fieldnames))
            for column, legacy_header in (
                ("region", "layer"),
                ("process", "label"),
            ):
                    if (
                        column not in source_header_by_column
                        and legacy_header in source_header_by_column
                    ):
                        source_header_by_column[column] = source_header_by_column[
                            legacy_header
                        ]
            missing_columns = set(columns) - set(source_header_by_column)
            if missing_columns:
                raise ValueError(
                    "The Bluebeam CSV is missing required columns: "
                    + ", ".join(sorted(missing_columns))
                )
            result: list[tuple[Any, ...]] = []
            for row_number, row in enumerate(reader, start=2):
                values = tuple(
                    _csv_value(
                        row.get(source_header_by_column[column]),
                        column_types[column],
                        row_number,
                        column,
                    )
                    for column in columns
                )
                if any(value is not None for value in values):
                    result.append((row_number, *values))
            return tuple(result)
    except UnicodeDecodeError as exc:
        raise ValueError(
            "The Bluebeam CSV must be saved as UTF-8 or UTF-8 with BOM."
        ) from exc


def replace_bluebeam_takeoff_from_csv(
    csv_path: Path,
    dsn: str,
    schema_name: str,
) -> int:
    """Replace a job's Bluebeam takeoff rows and recalculate its derived tables."""
    with psycopg.connect(dsn) as connection:
        existing_columns = {
            row[0]
            for row in connection.execute(
                "SELECT column_name FROM information_schema.columns "
                "WHERE table_schema = %s AND table_name = %s",
                (schema_name, "bluebeam_takeoff"),
            ).fetchall()
        }
        for old_name, new_name in (("layer", "region"), ("label", "process")):
            if old_name in existing_columns:
                if new_name in existing_columns:
                    raise ValueError(
                        f"The BlueBeam Takeoff table contains both {old_name!r} "
                        f"and {new_name!r} columns."
                    )
                connection.execute(
                    sql.SQL("ALTER TABLE {}.{} RENAME COLUMN {} TO {}").format(
                        sql.Identifier(schema_name),
                        sql.Identifier("bluebeam_takeoff"),
                        sql.Identifier(old_name),
                        sql.Identifier(new_name),
                    )
                )
                existing_columns.remove(old_name)
                existing_columns.add(new_name)

        cursor = connection.execute(
            "SELECT column_name, data_type FROM information_schema.columns "
            "WHERE table_schema = %s AND table_name = %s "
            "AND column_name <> %s ORDER BY ordinal_position",
            (schema_name, "bluebeam_takeoff", "source_row"),
        )
        column_types = dict(cursor.fetchall())
        if not column_types:
            raise ValueError(
                f"The selected job has no BlueBeam Takeoff table in "
                f"schema {schema_name!r}."
            )
        columns = tuple(column_types)
        rows = read_bluebeam_csv(csv_path, columns, column_types)
        connection.execute(
            sql.SQL("DELETE FROM {}.{}").format(
                sql.Identifier(schema_name),
                sql.Identifier("bluebeam_takeoff"),
            )
        )
        if rows:
            insert_columns = ("source_row", *columns)
            statement = sql.SQL("INSERT INTO {}.{} ({}) VALUES ({})").format(
                sql.Identifier(schema_name),
                sql.Identifier("bluebeam_takeoff"),
                sql.SQL(", ").join(
                    sql.Identifier(column) for column in insert_columns
                ),
                sql.SQL(", ").join(
                    sql.Placeholder() for _ in insert_columns
                ),
            )
            with connection.cursor() as insert_cursor:
                insert_cursor.executemany(statement, rows)
        recalculate_job_outputs(connection, schema_name)
    return len(rows)


def recalculate_job_outputs(
    connection: psycopg.Connection[Any],
    schema_name: str,
) -> bool:
    available_tables = {
        row[0]
        for row in connection.execute(
            "SELECT table_name FROM information_schema.tables "
            "WHERE table_schema = %s AND table_type = 'BASE TABLE'",
            (schema_name,),
        ).fetchall()
    }
    required_tables = {*JOB_SOURCE_TABLES, *JOB_SUPPORT_TABLES}
    if not required_tables.issubset(available_tables):
        return False

    master_tables = _load_master_tables(connection)
    source_tables = {
        table_name: _fetch_records(connection, schema_name, table_name)
        for table_name in required_tables
    }
    calculated_tables = calculate_job_outputs(
        bluebeam_rows=source_tables["bluebeam_takeoff"],
        supp_processes=source_tables["supp_processes"],
        supp_uses=source_tables["supp_uses"],
        regions=source_tables["regions"],
        specifications=source_tables["spec_material"],
        master_tables=master_tables,
    )
    for table_name, (columns, records) in calculated_tables.items():
        connection.execute(
            sql.SQL("DROP TABLE IF EXISTS {}.{}").format(
                sql.Identifier(schema_name),
                sql.Identifier(table_name),
            )
        )
        _create_job_table(
            connection,
            schema_name,
            _job_table_from_records(table_name, columns, records),
        )
    return True


def import_job_workbook(
    workbook_path: Path,
    dsn: str,
    replace_existing: bool = False,
    key_repairs: Mapping[tuple[str, str, int], str] | None = None,
) -> tuple[str, str]:
    job_name = workbook_path.stem.strip()
    if not job_name:
        raise ValueError("The job workbook must have a filename.")
    tables = [
        *read_job_workbook(workbook_path),
        *read_job_support_tables(workbook_path),
    ]

    with psycopg.connect(dsn) as connection:
        ensure_process_scope_constraints(connection, MATERIALS_MASTER_SCHEMA)
        ensure_material_process_lookup(connection, MATERIALS_MASTER_SCHEMA)
        ensure_measurement_constraints(connection, MATERIALS_MASTER_SCHEMA)
        ensure_material_family_constraints(connection, MATERIALS_MASTER_SCHEMA)
        measurement_options = tuple(
            row[0]
            for row in connection.execute(
                sql.SQL(
                    "SELECT measurement FROM {}.measurements "
                    "WHERE measurement IS NOT NULL ORDER BY measurement"
                ).format(sql.Identifier(MATERIALS_MASTER_SCHEMA))
            ).fetchall()
        )
        scope_options = tuple(
            row[0]
            for row in connection.execute(
            sql.SQL(
                "SELECT scope FROM {}.scopes_and_codes "
                "WHERE scope IS NOT NULL ORDER BY scope"
            ).format(sql.Identifier(MATERIALS_MASTER_SCHEMA))
            ).fetchall()
        )
        material_processes = tuple(
            connection.execute(
                sql.SQL(
                    "SELECT name, table_name FROM {}.material_process_lookup "
                    "ORDER BY name"
                ).format(sql.Identifier(MATERIALS_MASTER_SCHEMA))
            ).fetchall()
        )
        local_lookup = _job_material_process_lookup(tables, material_processes)
        supp_uses_index = next(
            index for index, table in enumerate(tables)
            if table.name == "supp_uses"
        )
        tables.insert(supp_uses_index, local_lookup)
        _resolve_measurement_references(
            tables,
            measurement_options,
            scope_options,
            key_repairs,
            material_processes,
        )
        _ensure_registry(connection)
        existing = connection.execute(
            sql.SQL(
                "SELECT schema_name FROM {}.{} WHERE job_name = %s FOR UPDATE"
            ).format(
                sql.Identifier(JOB_REGISTRY_SCHEMA),
                sql.Identifier(JOB_REGISTRY_TABLE),
            ),
            (job_name,),
        ).fetchone()
        if existing and not replace_existing:
            raise ValueError(f"A job named {job_name!r} is already uploaded.")

        if existing:
            schema_name = existing[0]
            connection.execute(
                sql.SQL("DROP SCHEMA {} CASCADE").format(sql.Identifier(schema_name))
            )
        else:
            schema_name = _new_schema_name(job_name)

        connection.execute(
            sql.SQL("CREATE SCHEMA {}").format(sql.Identifier(schema_name))
        )
        for table in tables:
            _create_job_table(connection, schema_name, table)
        recalculate_job_outputs(connection, schema_name)

        connection.execute(
            sql.SQL(
                "INSERT INTO {}.{} (job_name, schema_name, source_file, imported_at) "
                "VALUES (%s, %s, %s, CURRENT_TIMESTAMP) "
                "ON CONFLICT (job_name) DO UPDATE SET "
                "schema_name = EXCLUDED.schema_name, "
                "source_file = EXCLUDED.source_file, "
                "imported_at = EXCLUDED.imported_at"
            ).format(
                sql.Identifier(JOB_REGISTRY_SCHEMA),
                sql.Identifier(JOB_REGISTRY_TABLE),
            ),
            (job_name, schema_name, workbook_path.name),
        )
    return job_name, schema_name
