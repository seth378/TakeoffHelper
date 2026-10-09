"""Create a PostgreSQL schema and import Materials_Master.xlsx."""

from __future__ import annotations

import argparse
import os
import sys
from dataclasses import dataclass
from datetime import datetime, timezone
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Mapping

import psycopg
from openpyxl import load_workbook
from psycopg import sql


@dataclass(frozen=True)
class ImportKeyIssue:
    table: str
    column: str
    source_row: int
    value: str
    options: tuple[str, ...]


class ImportKeyResolutionError(ValueError):
    def __init__(self, issues: tuple[ImportKeyIssue, ...]) -> None:
        self.issues = issues
        super().__init__(
            f"{len(issues)} imported value(s) do not match their referenced keys."
        )


TABLES: dict[str, tuple[tuple[str, str], ...]] = {
    "material_families": (
        ("source_row", "INTEGER"),
        ("material_family", "TEXT PRIMARY KEY"),
    ),
    "materials": (
        ("source_row", "INTEGER"),
        ("material", "TEXT PRIMARY KEY"), # this was a change. Initially source_row was primary. Currently in the db, current_row is primary and material is unique.
        ("multiplier", "NUMERIC"),
        ("description", "TEXT"),
        ("name", "TEXT"),
        ("properties", "TEXT"),
        ("cost_per_measure", "NUMERIC"),
        ("submittal_link", "TEXT"),
        ("material_family", "TEXT"),
    ),
    "stock_sizes": (
        ("source_row", "INTEGER PRIMARY KEY"),
        ("stock_stud_length", "NUMERIC"),
    ),
    "processes": (
        ("source_row", "INTEGER"),
        ("process", "TEXT PRIMARY KEY"),
        ("measured", "TEXT"),
        ("price_per_meas", "NUMERIC"),
        ("code", "TEXT"),
        ("buyout_metric", "TEXT"),
        ("measure_per_hour", "NUMERIC"),
        ("area_count", "NUMERIC"),
        ("lengths", "TEXT"),
        ("defined", "TEXT"),
        ("uses", "TEXT"),
    ),
    "material_process_lookup": (
        ("source_row", "INTEGER"),
        ("name", "TEXT PRIMARY KEY"),
        ("table_name", "TEXT NOT NULL"),
    ),
    "uses": (
        ("source_row", "INTEGER PRIMARY KEY"),
        ("use_name", "TEXT"),
        ("process", "TEXT"),
        ("material", "TEXT"),
        ("multiplier", "NUMERIC"),
        ("metric", "TEXT"),
    ),
    "fasteners": (
        ("source_row", "INTEGER PRIMARY KEY"),
        ("fastener", "TEXT"),
        ("from_substrate", "TEXT"),
        ("to_substrate", "TEXT"),
    ),
    "measurements": (
        ("source_row", "INTEGER"),
        ("measurement", "TEXT PRIMARY KEY"),
    ),
    "substrates": (
        ("source_row", "INTEGER PRIMARY KEY"),
        ("substrate", "TEXT"),
    ),
    "scopes_and_codes": (
        ("source_row", "INTEGER"),
        ("scope", "TEXT PRIMARY KEY"),
        ("code", "TEXT"),
        ("description", "TEXT"),
        ("markup_type_material", "TEXT"),
        ("markup_material", "NUMERIC"),
        ("budget_code_material", "TEXT"),
        ("markup_type_labor", "TEXT"),
        ("markup_labor", "NUMERIC"),
        ("budget_code_labor", "TEXT"),
        ("budget_code_supervision", "TEXT"),
    ),
    "data_validations": (
        ("source_row", "INTEGER PRIMARY KEY"),
        ("sheet_name", "TEXT NOT NULL"),
        ("cell_range", "TEXT NOT NULL"),
        ("validation_type", "TEXT"),
        ("operator", "TEXT"),
        ("formula1", "TEXT"),
        ("formula2", "TEXT"),
        ("allow_blank", "BOOLEAN"),
    ),
    "defined_names": (
        ("name", "TEXT PRIMARY KEY"),
        ("definition", "TEXT"),
        ("is_broken", "BOOLEAN NOT NULL"),
    ),
    "sheet_imports": (
        ("sheet_name", "TEXT PRIMARY KEY"),
        ("source_file", "TEXT NOT NULL"),
        ("imported_rows", "INTEGER NOT NULL"),
        ("imported_at", "TIMESTAMPTZ NOT NULL"),
    ),
}

NUMERIC_COLUMNS = {
    "multiplier",
    "cost_per_measure",
    "stock_stud_length",
    "price_per_meas",
    "measure_per_hour",
    "area_count",
    "markup_material",
    "markup_labor",
}

SHEET_IMPORTS: tuple[tuple[str, str, tuple[str, ...]], ...] = (
    ("MaterialFamilies", "material_families", ("material_family",)),
    (
        "Scopes and Codes",
        "scopes_and_codes",
        tuple(column for column, _ in TABLES["scopes_and_codes"][1:]),
    ),
    (
        "Materials",
        "materials",
        (
            "material",
            "multiplier",
            "description",
            "name",
            "properties",
            "cost_per_measure",
            "submittal_link",
            "material_family",
        ),
    ),
    ("StockSizes", "stock_sizes", ("stock_stud_length",)),
    ("Meas", "measurements", ("measurement",)),
    (
        "Processes",
        "processes",
        (
            "process",
            "measured",
            "price_per_meas",
            "code",
            "buyout_metric",
            "measure_per_hour",
            "area_count",
            "lengths",
            "defined",
            "uses",
        ),
    ),
    ("Uses", "uses", ("use_name", "process", "material", "multiplier", "metric")),
    (
        "Fasteners",
        "fasteners",
        ("fastener", "from_substrate", "to_substrate"),
    ),
)

MASTER_IMPORT_REFERENCES = {
    ("materials", "material_family"): ("MaterialFamilies", 0),
    ("processes", "code"): ("Scopes and Codes", 0),
    ("processes", "measured"): ("Meas", 0),
    ("processes", "buyout_metric"): ("Meas", 0),
    ("uses", "process"): ("Processes", 0),
    ("uses", "material"): ("Materials and Processes", 0),
    ("uses", "metric"): ("Meas", 0),
    ("fasteners", "from_substrate"): ("Fasteners", 10),
    ("fasteners", "to_substrate"): ("Fasteners", 10),
}

HEADER_NAMES = {
    "material_families": ("MaterialFamily",),
    "materials": (
        "Material",
        "Multiplier",
        "Desc",
        "Name",
        "Properties",
        "Cost/Measure",
        "SubmittalLink",
        "MaterialFamily",
    ),
    "stock_sizes": ("StockStudLength",),
    "processes": (
        "Process",
        "Measured",
        "Price/Meas",
        "Code",
        "BuyoutMetric",
        "Measure/Hour",
        "AreaCount",
        "Lengths",
        "defined",
        "Uses",
    ),
    "uses": ("Use", "Process", "Matl", "Mult", "Metric"),
    "fasteners": ("Fastener", "From", "To"),
    "measurements": ("Measurement",),
    "material_process_lookup": ("Name", "Table Name"),
    "scopes_and_codes": (
        "Scope",
        "Code",
        "Desc",
        "MarkupType.Material",
        "Markup.Material",
        "BTCode.Material",
        "MarkupType.Labor",
        "Markup.Labor",
        "BTCode.Labor",
        "BTCode.Supervision",
    ),
}


def normalize_value(value: Any, column: str, row_number: int) -> Any:
    if value is None:
        return None
    if isinstance(value, str) and not value.strip():
        return None
    if column in NUMERIC_COLUMNS:
        try:
            return Decimal(str(value))
        except (InvalidOperation, ValueError) as exc:
            raise ValueError(
                f"Expected a number in row {row_number}, column {column}; "
                f"found {value!r}"
            ) from exc
    return str(value)


def create_schema(connection: psycopg.Connection[Any], schema_name: str) -> None:
    connection.execute(
        sql.SQL("CREATE SCHEMA IF NOT EXISTS {}").format(sql.Identifier(schema_name))
    )
    for table_name, columns in TABLES.items():
        column_definitions = sql.SQL(", ").join(
            sql.SQL("{} {}").format(sql.Identifier(column), sql.SQL(column_type))
            for column, column_type in columns
        )
        connection.execute(
            sql.SQL("CREATE TABLE IF NOT EXISTS {}.{} ({})").format(
                sql.Identifier(schema_name),
                sql.Identifier(table_name),
                column_definitions,
            )
        )


def ensure_material_family_schema(
    connection: psycopg.Connection[Any], schema_name: str
) -> None:
    connection.execute(
        sql.SQL(
            "CREATE TABLE IF NOT EXISTS {}.material_families ("
            "source_row INTEGER, material_family TEXT PRIMARY KEY)"
        ).format(sql.Identifier(schema_name))
    )
    connection.execute(
        sql.SQL(
            "ALTER TABLE {}.materials "
            "ADD COLUMN IF NOT EXISTS material_family TEXT"
        ).format(sql.Identifier(schema_name))
    )


def ensure_material_family_constraints(
    connection: psycopg.Connection[Any], schema_name: str
) -> None:
    ensure_material_family_schema(connection, schema_name)
    family_options = tuple(
        row[0]
        for row in connection.execute(
            sql.SQL(
                "SELECT material_family FROM {}.material_families "
                "WHERE material_family IS NOT NULL ORDER BY material_family"
            ).format(sql.Identifier(schema_name))
        ).fetchall()
    )
    missing_references = connection.execute(
        sql.SQL(
            "SELECT source.source_row, source.material_family "
            "FROM {}.materials AS source "
            "WHERE source.material_family IS NOT NULL AND NOT EXISTS ("
            "SELECT 1 FROM {}.material_families AS target "
            "WHERE target.material_family = source.material_family)"
        ).format(sql.Identifier(schema_name), sql.Identifier(schema_name))
    ).fetchall()
    if missing_references:
        raise ImportKeyResolutionError(
            tuple(
                ImportKeyIssue(
                    "materials",
                    "material_family",
                    source_row,
                    value,
                    family_options,
                )
                for source_row, value in missing_references
            )
        )

    existing_foreign_key = connection.execute(
        "SELECT 1 FROM information_schema.table_constraints "
        "WHERE constraint_type = 'FOREIGN KEY' AND table_schema = %s "
        "AND table_name = 'materials' "
        "AND constraint_name = 'materials_material_family_fkey'",
        (schema_name,),
    ).fetchone()
    if existing_foreign_key is None:
        connection.execute(
            sql.SQL(
                "ALTER TABLE {}.materials ADD CONSTRAINT {} "
                "FOREIGN KEY (material_family) "
                "REFERENCES {}.material_families (material_family) "
                "ON UPDATE CASCADE"
            ).format(
                sql.Identifier(schema_name),
                sql.Identifier("materials_material_family_fkey"),
                sql.Identifier(schema_name),
            )
        )


def ensure_process_scope_constraints(
    connection: psycopg.Connection[Any], schema_name: str
) -> None:
    primary_key_columns = [
        row[0]
        for row in connection.execute(
            "SELECT kcu.column_name "
            "FROM information_schema.table_constraints AS tc "
            "JOIN information_schema.key_column_usage AS kcu "
            "ON tc.constraint_name = kcu.constraint_name "
            "AND tc.constraint_schema = kcu.constraint_schema "
            "AND tc.table_name = kcu.table_name "
            "WHERE tc.constraint_type = 'PRIMARY KEY' "
            "AND tc.table_schema = %s AND tc.table_name = 'scopes_and_codes' "
            "ORDER BY kcu.ordinal_position",
            (schema_name,),
        ).fetchall()
    ]
    if primary_key_columns != ["scope"]:
        invalid_scope = connection.execute(
            sql.SQL(
                "SELECT scope FROM {}.scopes_and_codes "
                "WHERE scope IS NULL OR btrim(scope) = '' LIMIT 1"
            ).format(sql.Identifier(schema_name))
        ).fetchone()
        duplicate_scope = connection.execute(
            sql.SQL(
                "SELECT scope FROM {}.scopes_and_codes "
                "GROUP BY scope HAVING COUNT(*) > 1 LIMIT 1"
            ).format(sql.Identifier(schema_name))
        ).fetchone()
        if invalid_scope:
            raise ValueError(
                f"{schema_name}.scopes_and_codes contains a blank Scope; "
                "Scope must be a nonblank unique key."
            )
        if duplicate_scope:
            raise ValueError(
                f"{schema_name}.scopes_and_codes contains duplicate Scope "
                f"{duplicate_scope[0]!r}; Scope must be unique."
            )

        if primary_key_columns:
            constraint = connection.execute(
                "SELECT tc.constraint_name "
                "FROM information_schema.table_constraints AS tc "
                "WHERE tc.constraint_type = 'PRIMARY KEY' "
                "AND tc.table_schema = %s AND tc.table_name = 'scopes_and_codes'",
                (schema_name,),
            ).fetchone()[0]
            connection.execute(
                sql.SQL("ALTER TABLE {}.{} DROP CONSTRAINT {}").format(
                    sql.Identifier(schema_name),
                    sql.Identifier("scopes_and_codes"),
                    sql.Identifier(constraint),
                )
            )
        connection.execute(
            sql.SQL(
                "ALTER TABLE {}.{} ADD CONSTRAINT {} PRIMARY KEY ({})"
            ).format(
                sql.Identifier(schema_name),
                sql.Identifier("scopes_and_codes"),
                sql.Identifier("scopes_and_codes_pkey"),
                sql.Identifier("scope"),
            )
        )

    existing_foreign_key = connection.execute(
        "SELECT 1 FROM information_schema.table_constraints "
        "WHERE constraint_type = 'FOREIGN KEY' AND table_schema = %s "
        "AND table_name = 'processes' AND constraint_name = %s",
        (schema_name, "processes_code_scopes_and_codes_fkey"),
    ).fetchone()
    if existing_foreign_key is None:
        connection.execute(
            sql.SQL(
                "ALTER TABLE {}.{} ADD CONSTRAINT {} "
                "FOREIGN KEY ({}) REFERENCES {}.{} ({})"
            ).format(
                sql.Identifier(schema_name),
                sql.Identifier("processes"),
                sql.Identifier("processes_code_scopes_and_codes_fkey"),
                sql.Identifier("code"),
                sql.Identifier(schema_name),
                sql.Identifier("scopes_and_codes"),
                sql.Identifier("scope"),
            )
        )


def ensure_material_process_lookup(
    connection: psycopg.Connection[Any], schema_name: str
) -> None:
    connection.execute(
        sql.SQL(
            "CREATE TABLE IF NOT EXISTS {}.material_process_lookup ("
            "source_row INTEGER, "
            "name TEXT PRIMARY KEY, "
            "table_name TEXT NOT NULL)"
        ).format(sql.Identifier(schema_name))
    )
    duplicate_name = connection.execute(
        sql.SQL(
            "SELECT name FROM ("
            "SELECT material AS name FROM {}.materials "
            "WHERE material IS NOT NULL "
            "UNION ALL "
            "SELECT process AS name FROM {}.processes "
            "WHERE process IS NOT NULL"
            ") AS available GROUP BY name HAVING COUNT(*) > 1 LIMIT 1"
        ).format(sql.Identifier(schema_name), sql.Identifier(schema_name))
    ).fetchone()
    if duplicate_name:
        raise ValueError(
            f"{schema_name} contains both a material and process named "
            f"{duplicate_name[0]!r}; Uses.Material must identify exactly one "
            "source table."
        )

    connection.execute(
        sql.SQL(
            "INSERT INTO {}.material_process_lookup (source_row, name, table_name) "
            "SELECT source_row, material, 'materials' FROM {}.materials "
            "WHERE material IS NOT NULL "
            "ON CONFLICT (name) DO UPDATE SET "
            "source_row = EXCLUDED.source_row, table_name = EXCLUDED.table_name"
        ).format(sql.Identifier(schema_name), sql.Identifier(schema_name))
    )
    connection.execute(
        sql.SQL(
            "INSERT INTO {}.material_process_lookup (source_row, name, table_name) "
            "SELECT source_row, process, 'processes' FROM {}.processes "
            "WHERE process IS NOT NULL "
            "ON CONFLICT (name) DO UPDATE SET "
            "source_row = EXCLUDED.source_row, table_name = EXCLUDED.table_name"
        ).format(sql.Identifier(schema_name), sql.Identifier(schema_name))
    )

    lookup_options = tuple(
        row[0]
        for row in connection.execute(
            sql.SQL(
                "SELECT name FROM {}.material_process_lookup ORDER BY name"
            ).format(sql.Identifier(schema_name))
        ).fetchall()
    )
    missing_uses = connection.execute(
        sql.SQL(
            "SELECT source.source_row, source.material FROM {}.uses AS source "
            "WHERE source.material IS NOT NULL AND NOT EXISTS ("
            "SELECT 1 FROM {}.material_process_lookup AS target "
            "WHERE target.name = source.material)"
        ).format(sql.Identifier(schema_name), sql.Identifier(schema_name))
    ).fetchall()
    if missing_uses:
        raise ImportKeyResolutionError(
            tuple(
                ImportKeyIssue(
                    "uses",
                    "material",
                    source_row,
                    value,
                    lookup_options,
                )
                for source_row, value in missing_uses
            )
        )

    existing_foreign_key = connection.execute(
        "SELECT 1 FROM information_schema.table_constraints "
        "WHERE constraint_type = 'FOREIGN KEY' AND table_schema = %s "
        "AND table_name = 'uses' "
        "AND constraint_name = 'uses_material_process_lookup_fkey'",
        (schema_name,),
    ).fetchone()
    if existing_foreign_key is None:
        connection.execute(
            sql.SQL(
                "ALTER TABLE {}.uses ADD CONSTRAINT {} "
                "FOREIGN KEY (material) REFERENCES {}.material_process_lookup (name)"
            ).format(
                sql.Identifier(schema_name),
                sql.Identifier("uses_material_process_lookup_fkey"),
                sql.Identifier(schema_name),
            )
        )


def ensure_measurement_constraints(
    connection: psycopg.Connection[Any], schema_name: str
) -> None:
    primary_key_columns = [
        row[0]
        for row in connection.execute(
            "SELECT kcu.column_name "
            "FROM information_schema.table_constraints AS tc "
            "JOIN information_schema.key_column_usage AS kcu "
            "ON tc.constraint_name = kcu.constraint_name "
            "AND tc.constraint_schema = kcu.constraint_schema "
            "AND tc.table_name = kcu.table_name "
            "WHERE tc.constraint_type = 'PRIMARY KEY' "
            "AND tc.table_schema = %s AND tc.table_name = 'measurements' "
            "ORDER BY kcu.ordinal_position",
            (schema_name,),
        ).fetchall()
    ]
    if primary_key_columns != ["measurement"]:
        invalid_measurement = connection.execute(
            sql.SQL(
                "SELECT measurement FROM {}.measurements "
                "WHERE measurement IS NULL OR btrim(measurement) = '' LIMIT 1"
            ).format(sql.Identifier(schema_name))
        ).fetchone()
        duplicate_measurement = connection.execute(
            sql.SQL(
                "SELECT measurement FROM {}.measurements "
                "GROUP BY measurement HAVING COUNT(*) > 1 LIMIT 1"
            ).format(sql.Identifier(schema_name))
        ).fetchone()
        if invalid_measurement:
            raise ValueError(
                f"{schema_name}.measurements contains a blank Measurement; "
                "Measurement must be a nonblank unique key."
            )
        if duplicate_measurement:
            raise ValueError(
                f"{schema_name}.measurements contains duplicate Measurement "
                f"{duplicate_measurement[0]!r}; Measurement must be unique."
            )

        if primary_key_columns:
            constraint = connection.execute(
                "SELECT tc.constraint_name "
                "FROM information_schema.table_constraints AS tc "
                "WHERE tc.constraint_type = 'PRIMARY KEY' "
                "AND tc.table_schema = %s AND tc.table_name = 'measurements'",
                (schema_name,),
            ).fetchone()[0]
            connection.execute(
                sql.SQL("ALTER TABLE {}.{} DROP CONSTRAINT {}").format(
                    sql.Identifier(schema_name),
                    sql.Identifier("measurements"),
                    sql.Identifier(constraint),
                )
            )
        connection.execute(
            sql.SQL(
                "ALTER TABLE {}.{} ADD CONSTRAINT {} PRIMARY KEY ({})"
            ).format(
                sql.Identifier(schema_name),
                sql.Identifier("measurements"),
                sql.Identifier("measurements_pkey"),
                sql.Identifier("measurement"),
            )
        )

    measurement_options = tuple(
        row[0]
        for row in connection.execute(
            sql.SQL(
                "SELECT measurement FROM {}.measurements "
                "WHERE measurement IS NOT NULL ORDER BY measurement"
            ).format(sql.Identifier(schema_name))
        ).fetchall()
    )
    foreign_keys = (
        ("processes", "measured", "processes_measured_measurements_fkey"),
        (
            "processes",
            "buyout_metric",
            "processes_buyout_metric_measurements_fkey",
        ),
        ("uses", "metric", "uses_metric_measurements_fkey"),
    )
    issues: list[ImportKeyIssue] = []
    for table_name, column_name, constraint_name in foreign_keys:
        missing_references = connection.execute(
            sql.SQL(
                "SELECT source.source_row, source.{} FROM {}.{} AS source "
                "WHERE source.{} IS NOT NULL AND NOT EXISTS ("
                "SELECT 1 FROM {}.measurements AS target "
                "WHERE target.measurement = source.{})"
            ).format(
                sql.Identifier(column_name),
                sql.Identifier(schema_name),
                sql.Identifier(table_name),
                sql.Identifier(column_name),
                sql.Identifier(schema_name),
                sql.Identifier(column_name),
            )
        ).fetchall()
        issues.extend(
            ImportKeyIssue(
                table_name,
                column_name,
                source_row,
                value,
                measurement_options,
            )
            for source_row, value in missing_references
        )

    if issues:
        raise ImportKeyResolutionError(tuple(issues))

    for table_name, column_name, constraint_name in foreign_keys:
        existing_foreign_key = connection.execute(
            "SELECT 1 FROM information_schema.table_constraints "
            "WHERE constraint_type = 'FOREIGN KEY' AND table_schema = %s "
            "AND table_name = %s AND constraint_name = %s",
            (schema_name, table_name, constraint_name),
        ).fetchone()
        if existing_foreign_key is None:
            connection.execute(
                sql.SQL(
                    "ALTER TABLE {}.{} ADD CONSTRAINT {} "
                    "FOREIGN KEY ({}) REFERENCES {}.{} ({}) ON UPDATE CASCADE"
                ).format(
                    sql.Identifier(schema_name),
                    sql.Identifier(table_name),
                    sql.Identifier(constraint_name),
                    sql.Identifier(column_name),
                    sql.Identifier(schema_name),
                    sql.Identifier("measurements"),
                    sql.Identifier("measurement"),
                )
            )


def import_sheet(
    connection: psycopg.Connection[Any],
    schema_name: str,
    workbook: Any,
    sheet_name: str,
    table_name: str,
    columns: tuple[str, ...],
    key_repairs: Mapping[tuple[str, str, int], str] | None = None,
) -> int:
    sheet = workbook[sheet_name]
    expected_headers = HEADER_NAMES[table_name]
    actual_headers = tuple(
        sheet.cell(row=1, column=index).value
        for index in range(1, len(expected_headers) + 1)
    )
    if actual_headers != expected_headers:
        raise ValueError(
            f"Unexpected headers on sheet {sheet_name!r}: {actual_headers!r}"
        )

    inserted = 0
    table_columns = ("source_row", *columns)
    statement = sql.SQL("INSERT INTO {}.{} ({}) VALUES ({})").format(
        sql.Identifier(schema_name),
        sql.Identifier(table_name),
        sql.SQL(", ").join(map(sql.Identifier, table_columns)),
        sql.SQL(", ").join(sql.Placeholder() for _ in table_columns),
    )

    for row_number in range(2, sheet.max_row + 1):
        values = list(
            normalize_value(
                sheet.cell(row=row_number, column=index).value,
                column,
                row_number,
            )
            for index, column in enumerate(columns, start=1)
        )
        for index, column in enumerate(columns):
            replacement = (key_repairs or {}).get(
                (table_name, column, row_number)
            )
            if replacement is not None:
                values[index] = replacement
        if all(value is None for value in values):
            continue
        connection.execute(statement, (row_number, *values))
        inserted += 1
    return inserted


def find_workbook_key_issues(
    workbook: Any,
    key_repairs: Mapping[tuple[str, str, int], str] | None = None,
) -> tuple[ImportKeyIssue, ...]:
    table_by_sheet = {
        sheet_name: (table_name, columns)
        for sheet_name, table_name, columns in SHEET_IMPORTS
    }
    target_values: dict[tuple[str, int], tuple[str, ...]] = {}
    for sheet_name, target_index in {
        (sheet_name, target_index)
        for sheet_name, target_index in MASTER_IMPORT_REFERENCES.values()
    }:
        source_columns = (
            (("Materials", 0), ("Processes", 0))
            if sheet_name == "Materials and Processes"
            else ((sheet_name, target_index),)
        )
        source_values: list[str] = []
        for source_sheet, source_index in source_columns:
            worksheet = workbook[source_sheet]
            source_values.extend(
                str(value).strip()
                for (value,) in worksheet.iter_rows(
                    min_row=2,
                    min_col=source_index + 1,
                    max_col=source_index + 1,
                    values_only=True,
                )
                if value is not None and str(value).strip()
            )
        duplicate = next(
            (name for name in source_values if source_values.count(name) > 1),
            None,
        )
        if duplicate is not None:
            raise ValueError(
                f"The Materials and Processes sheets both contain the name "
                f"{duplicate!r}. Uses.Material must identify exactly one "
                "source table."
            )
        values = set(source_values)
        target_values[(sheet_name, target_index)] = tuple(sorted(values))

    issues: list[ImportKeyIssue] = []
    for (table_name, column_name), (
        target_sheet,
        target_index,
    ) in MASTER_IMPORT_REFERENCES.items():
        sheet_name, columns = next(
            (
                source_sheet,
                source_columns,
            )
            for source_sheet, (source_table, source_columns) in table_by_sheet.items()
            if source_table == table_name
        )
        if column_name not in columns:
            continue
        column_index = columns.index(column_name)
        options = target_values[(target_sheet, target_index)]
        for source_row, row in enumerate(
            workbook[sheet_name].iter_rows(min_row=2, values_only=True),
            start=2,
        ):
            raw_value = row[column_index] if column_index < len(row) else None
            if raw_value is None or not str(raw_value).strip():
                continue
            value = str(raw_value).strip()
            repair_key = (table_name, column_name, source_row)
            replacement = (key_repairs or {}).get(repair_key)
            if replacement is not None:
                if replacement not in options:
                    raise ValueError(
                        f"Replacement {replacement!r} is not a valid key for "
                        f"{table_name}.{column_name}."
                    )
                continue
            if value not in options:
                issues.append(
                    ImportKeyIssue(
                        table_name,
                        column_name,
                        source_row,
                        value,
                        options,
                    )
                )
    return tuple(issues)


def import_substrates(
    connection: psycopg.Connection[Any], schema_name: str, workbook: Any
) -> int:
    sheet = workbook["Fasteners"]
    inserted = 0
    statement = sql.SQL(
        "INSERT INTO {}.substrates (source_row, substrate) VALUES (%s, %s)"
    ).format(sql.Identifier(schema_name))
    for row_number in range(2, sheet.max_row + 1):
        value = normalize_value(
            sheet.cell(row=row_number, column=11).value, "substrate", row_number
        )
        if value is not None:
            connection.execute(statement, (row_number, value))
            inserted += 1
    return inserted


def import_validations(
    connection: psycopg.Connection[Any], schema_name: str, workbook: Any
) -> int:
    inserted = 0
    statement = sql.SQL(
        "INSERT INTO {}.data_validations "
        "(source_row, sheet_name, cell_range, validation_type, operator, "
        "formula1, formula2, allow_blank) "
        "VALUES (%s, %s, %s, %s, %s, %s, %s, %s)"
    ).format(sql.Identifier(schema_name))
    row_number = 0
    for sheet in workbook.worksheets:
        for validation in sheet.data_validations.dataValidation:
            row_number += 1
            connection.execute(
                statement,
                (
                    row_number,
                    sheet.title,
                    str(validation.sqref),
                    validation.type,
                    validation.operator,
                    str(validation.formula1) if validation.formula1 is not None else None,
                    str(validation.formula2) if validation.formula2 is not None else None,
                    validation.allow_blank,
                ),
            )
            inserted += 1
    return inserted


def import_defined_names(
    connection: psycopg.Connection[Any], schema_name: str, workbook: Any
) -> int:
    statement = sql.SQL(
        "INSERT INTO {}.defined_names (name, definition, is_broken) "
        "VALUES (%s, %s, %s)"
    ).format(sql.Identifier(schema_name))
    names = workbook.defined_names.values()
    count = 0
    for defined_name in names:
        definition = defined_name.attr_text
        connection.execute(
            statement,
            (
                defined_name.name,
                definition,
                definition is not None and "#REF!" in definition,
            ),
        )
        count += 1
    return count


def assert_empty_or_replace(
    connection: psycopg.Connection[Any], schema_name: str, replace_data: bool
) -> tuple[tuple[str, str, str, str], ...]:
    tables = tuple(TABLES)
    if replace_data:
        external_foreign_keys = tuple(
            connection.execute(
                "SELECT child_ns.nspname, child_table.relname, constraint_row.conname, "
                "pg_get_constraintdef(constraint_row.oid) "
                "FROM pg_constraint AS constraint_row "
                "JOIN pg_class AS child_table "
                "ON child_table.oid = constraint_row.conrelid "
                "JOIN pg_namespace AS child_ns "
                "ON child_ns.oid = child_table.relnamespace "
                "JOIN pg_class AS parent_table "
                "ON parent_table.oid = constraint_row.confrelid "
                "JOIN pg_namespace AS parent_ns "
                "ON parent_ns.oid = parent_table.relnamespace "
                "WHERE constraint_row.contype = 'f' "
                "AND parent_ns.nspname = %s "
                "AND parent_table.relname = ANY(%s) "
                "AND NOT (child_ns.nspname = %s AND child_table.relname = ANY(%s))",
                (schema_name, list(tables), schema_name, list(tables)),
            ).fetchall()
        )
        for child_schema, child_table, constraint_name, _ in external_foreign_keys:
            connection.execute(
                sql.SQL("ALTER TABLE {}.{} DROP CONSTRAINT {}").format(
                    sql.Identifier(child_schema),
                    sql.Identifier(child_table),
                    sql.Identifier(constraint_name),
                )
            )
        connection.execute(
            sql.SQL("TRUNCATE TABLE {}").format(
                sql.SQL(", ").join(
                    sql.SQL("{}.{}").format(
                        sql.Identifier(schema_name), sql.Identifier(table_name)
                    )
                    for table_name in tables
                )
            )
        )
        return external_foreign_keys

    for table_name in tables:
        result = connection.execute(
            sql.SQL("SELECT EXISTS (SELECT 1 FROM {}.{} LIMIT 1)").format(
                sql.Identifier(schema_name), sql.Identifier(table_name)
            )
        ).fetchone()
        if result is not None and result[0]:
            raise ValueError(
                f"Table {schema_name}.{table_name} already contains data. "
                "Use --replace-data to replace imported workbook data."
            )
    return ()


def restore_foreign_keys(
    connection: psycopg.Connection[Any],
    foreign_keys: tuple[tuple[str, str, str, str], ...],
) -> None:
    for child_schema, child_table, constraint_name, definition in foreign_keys:
        connection.execute(
            sql.SQL("ALTER TABLE {}.{} ADD CONSTRAINT {} {}").format(
                sql.Identifier(child_schema),
                sql.Identifier(child_table),
                sql.Identifier(constraint_name),
                sql.SQL(definition),
            )
        )


def run_import(
    workbook_path: Path,
    dsn: str,
    schema_name: str,
    replace_data: bool,
    key_repairs: Mapping[tuple[str, str, int], str] | None = None,
) -> dict[str, int]:
    workbook = load_workbook(workbook_path, read_only=False, data_only=True)
    expected_sheets = {
        "Materials",
        "MaterialFamilies",
        "StockSizes",
        "Processes",
        "Uses",
        "Fasteners",
        "Meas",
        "Costs",
        "Scopes and Codes",
    }
    missing_sheets = expected_sheets.difference(workbook.sheetnames)
    if missing_sheets:
        workbook.close()
        raise ValueError(f"Workbook is missing sheets: {sorted(missing_sheets)!r}")

    counts: dict[str, int] = {}
    try:
        key_issues = find_workbook_key_issues(workbook, key_repairs)
        if key_issues:
            raise ImportKeyResolutionError(key_issues)
        with psycopg.connect(dsn) as connection:
            create_schema(connection, schema_name)
            ensure_material_family_schema(connection, schema_name)
            external_foreign_keys = assert_empty_or_replace(
                connection, schema_name, replace_data
            )
            ensure_process_scope_constraints(connection, schema_name)
            for sheet_name, table_name, columns in SHEET_IMPORTS:
                counts[sheet_name] = import_sheet(
                    connection,
                    schema_name,
                    workbook,
                    sheet_name,
                    table_name,
                    columns,
                    key_repairs,
                )
                if table_name == "processes":
                    ensure_material_process_lookup(connection, schema_name)
            ensure_measurement_constraints(connection, schema_name)
            ensure_material_process_lookup(connection, schema_name)
            ensure_material_family_constraints(connection, schema_name)
            restore_foreign_keys(connection, external_foreign_keys)
            counts["Substrates"] = import_substrates(connection, schema_name, workbook)
            counts["Data validations"] = import_validations(
                connection, schema_name, workbook
            )
            counts["Defined names"] = import_defined_names(
                connection, schema_name, workbook
            )

            now = datetime.now(timezone.utc)
            for sheet_name in workbook.sheetnames:
                connection.execute(
                    sql.SQL(
                        "INSERT INTO {}.sheet_imports "
                        "(sheet_name, source_file, imported_rows, imported_at) "
                        "VALUES (%s, %s, %s, %s)"
                    ).format(sql.Identifier(schema_name)),
                    (
                        sheet_name,
                        workbook_path.name,
                        counts.get(sheet_name, 0),
                        now,
                    ),
                )
    finally:
        workbook.close()
    return counts


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Initialize a PostgreSQL schema and import Materials_Master.xlsx."
    )
    parser.add_argument(
        "workbook",
        nargs="?",
        type=Path,
        help="Path to Materials_Master.xlsx (omit to open the Takeoff Helper app)",
    )
    parser.add_argument(
        "--dsn",
        default=os.environ.get("DATABASE_URL"),
        help="PostgreSQL connection string (defaults to DATABASE_URL).",
    )
    parser.add_argument(
        "--schema",
        default="materials_master",
        help="PostgreSQL schema name (default: materials_master).",
    )
    parser.add_argument(
        "--replace-data",
        action="store_true",
        help="Clear this import's tables before loading; use to refresh an existing import.",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    if args.workbook is None:
        if args.schema != "materials_master" or args.replace_data:
            print(
                "--schema and --replace-data require a workbook path.",
                file=sys.stderr,
            )
            return 2
        if args.dsn:
            os.environ["DATABASE_URL"] = args.dsn
        from materials_master_gui import main as run_app

        run_app()
        return 0
    if not args.dsn:
        print(
            "Provide --dsn or set the DATABASE_URL environment variable.",
            file=sys.stderr,
        )
        return 2
    if not args.workbook.is_file():
        print(f"Workbook not found: {args.workbook}", file=sys.stderr)
        return 2
    try:
        counts = run_import(args.workbook, args.dsn, args.schema, args.replace_data)
    except Exception as exc:
        print(f"Import failed: {exc}", file=sys.stderr)
        return 1
    for name, count in counts.items():
        print(f"{name}: imported {count} rows")
    print(f"PostgreSQL schema initialized and imported: {args.schema}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
