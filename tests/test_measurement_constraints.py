import unittest
from unittest.mock import MagicMock, Mock

from openpyxl import Workbook

from import_job import (
    JobTable,
    _create_job_table,
    _resolve_measurement_references,
    ensure_spec_material_foreign_key,
)
from import_materials_master import (
    ImportKeyResolutionError,
    assert_empty_or_replace,
    ensure_material_family_constraints,
    restore_foreign_keys,
    SHEET_IMPORTS,
    TABLES,
    find_workbook_key_issues,
)


class MeasurementConstraintTests(unittest.TestCase):
    def test_replace_temporarily_drops_external_foreign_keys_and_returns_them(self) -> None:
        connection = MagicMock()
        connection.execute.return_value.fetchall.return_value = [
            (
                "job_example",
                "supp_processes",
                "supp_processes_measured_fkey",
                'FOREIGN KEY (measured) REFERENCES materials_master.measurements(measurement) ON UPDATE CASCADE',
            )
        ]

        foreign_keys = assert_empty_or_replace(
            connection, "materials_master", replace_data=True
        )

        self.assertEqual(foreign_keys[0][0:3], (
            "job_example",
            "supp_processes",
            "supp_processes_measured_fkey",
        ))
        drop_statement = connection.execute.call_args_list[1].args[0].as_string()
        truncate_statement = connection.execute.call_args_list[2].args[0].as_string()
        self.assertEqual(
            drop_statement,
            'ALTER TABLE "job_example"."supp_processes" '
            'DROP CONSTRAINT "supp_processes_measured_fkey"',
        )
        self.assertTrue(truncate_statement.startswith("TRUNCATE TABLE "))
        self.assertNotIn("CASCADE", truncate_statement)

        restore_foreign_keys(connection, foreign_keys)

        restored_statement = connection.execute.call_args_list[3].args[0].as_string()
        self.assertIn(
            'ALTER TABLE "job_example"."supp_processes" ADD CONSTRAINT '
            '"supp_processes_measured_fkey" FOREIGN KEY (measured) '
            "REFERENCES materials_master.measurements(measurement) ON UPDATE CASCADE",
            restored_statement,
        )

    def test_measurement_is_the_measurements_table_primary_key(self) -> None:
        definitions = dict(TABLES["measurements"])

        self.assertEqual(definitions["measurement"], "TEXT PRIMARY KEY")
        self.assertEqual(definitions["source_row"], "INTEGER")

    def test_measurements_are_imported_before_process_and_use_rows(self) -> None:
        sheet_order = [sheet_name for sheet_name, _, _ in SHEET_IMPORTS]

        self.assertLess(sheet_order.index("Meas"), sheet_order.index("Processes"))
        self.assertLess(sheet_order.index("Meas"), sheet_order.index("Uses"))
        self.assertLess(
            sheet_order.index("MaterialFamilies"), sheet_order.index("Materials")
        )
        self.assertEqual(
            dict(TABLES["materials"])["material_family"],
            "TEXT",
        )
        self.assertEqual(
            dict(TABLES["material_families"])["material_family"],
            "TEXT PRIMARY KEY",
        )

    def test_master_workbook_key_errors_are_collected_before_import(self) -> None:
        workbook = Workbook()
        workbook.remove(workbook.active)
        sheets = {
            "Scopes and Codes": (
                ("Scope", "Code"),
                ("General", None),
            ),
            "Meas": (("Measurement",), ("LF",)),
            "Processes": (
                (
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
                ("Framing", "Unknown Measure", None, "Wrong Scope", "Wrong Metric"),
            ),
            "Uses": (
                ("Use", "Process", "Matl", "Mult", "Metric"),
                ("Use A", "Wrong Process", "Wrong Material", 1, "Wrong Metric"),
            ),
            "Materials": (
                (
                    "Material",
                    "Multiplier",
                    "Desc",
                    "Name",
                    "Properties",
                    "Cost/Measure",
                    "SubmittalLink",
                    "MaterialFamily",
                ),
                (
                    "Material A",
                    None,
                    None,
                    None,
                    None,
                    None,
                    None,
                    "Unknown Family",
                ),
            ),
            "MaterialFamilies": (
                ("MaterialFamily",),
                ("Framing Materials",),
            ),
            "Fasteners": (
                ("Fastener", "From", "To", None, None, None, None, None, None, None, "Substrate"),
                ("Fastener A", None, None, None, None, None, None, None, None, None, "Wood"),
            ),
        }
        for sheet_name, rows in sheets.items():
            worksheet = workbook.create_sheet(sheet_name)
            for row in rows:
                worksheet.append(row)

        issues = find_workbook_key_issues(workbook)
        repairs = {
            (issue.table, issue.column, issue.source_row): issue.options[0]
            for issue in issues
        }
        self.assertEqual(find_workbook_key_issues(workbook, repairs), ())
        workbook.close()

        self.assertEqual(
            {(issue.table, issue.column, issue.value) for issue in issues},
            {
                ("processes", "measured", "Unknown Measure"),
                ("processes", "code", "Wrong Scope"),
                ("processes", "buyout_metric", "Wrong Metric"),
                ("uses", "process", "Wrong Process"),
                ("uses", "material", "Wrong Material"),
                ("uses", "metric", "Wrong Metric"),
                ("materials", "material_family", "Unknown Family"),
            },
        )
        self.assertTrue(all(issue.options for issue in issues))

    def test_material_family_constraint_references_material_families(self) -> None:
        connection = MagicMock()
        connection.execute.side_effect = [
            Mock(),
            Mock(),
            Mock(fetchall=Mock(return_value=[("Framing Materials",)])),
            Mock(fetchall=Mock(return_value=[])),
            Mock(fetchone=Mock(return_value=None)),
            Mock(),
        ]

        ensure_material_family_constraints(connection, "materials_master")

        constraint_statement = connection.execute.call_args.args[0].as_string()
        self.assertIn("FOREIGN KEY (material_family)", constraint_statement)
        self.assertIn(
            '"materials_master".material_families (material_family)',
            constraint_statement,
        )

    def test_supplementary_process_columns_reference_master_measurements(self) -> None:
        connection = Mock()
        table = JobTable(
            name="supp_processes",
            columns=("process", "measured", "buyout_metric"),
            rows=(),
            column_types=("TEXT", "TEXT", "TEXT"),
        )

        _create_job_table(connection, "job_test", table)

        statement = connection.execute.call_args.args[0].as_string()
        self.assertIn(
            'FOREIGN KEY ("measured") REFERENCES '
            '"materials_master"."measurements" ("measurement")',
            statement,
        )
        self.assertIn(
            'FOREIGN KEY ("buyout_metric") REFERENCES '
            '"materials_master"."measurements" ("measurement")',
            statement,
        )

    def test_supplementary_use_metric_references_master_measurements(self) -> None:
        connection = Mock()
        table = JobTable(
            name="supp_uses",
            columns=("process", "matl", "metric"),
            rows=(),
            column_types=("TEXT", "TEXT", "TEXT"),
        )

        _create_job_table(connection, "job_test", table)

        statement = connection.execute.call_args.args[0].as_string()
        self.assertIn(
            'FOREIGN KEY ("matl") REFERENCES '
            '"job_test"."material_process_lookup" ("name")',
            statement,
        )
        self.assertIn(
            'FOREIGN KEY ("metric") REFERENCES '
            '"materials_master"."measurements" ("measurement")',
            statement,
        )

    def test_spec_material_references_master_materials(self) -> None:
        connection = Mock()
        table = JobTable(
            name="spec_material",
            columns=("material", "specification"),
            rows=(),
            column_types=("TEXT", "TEXT"),
        )

        _create_job_table(connection, "job_test", table)

        statement = connection.execute.call_args.args[0].as_string()
        self.assertIn(
            'FOREIGN KEY ("material") REFERENCES '
            '"materials_master"."materials" ("material") ON UPDATE CASCADE',
            statement,
        )

    def test_existing_spec_material_table_gets_master_materials_foreign_key(self) -> None:
        connection = Mock()
        connection.execute.return_value.fetchone.return_value = (False,)

        ensure_spec_material_foreign_key(connection, "job_test")

        self.assertEqual(connection.execute.call_count, 2)
        statement = connection.execute.call_args.args[0].as_string()
        self.assertIn('ALTER TABLE "job_test"."spec_material"', statement)
        self.assertIn(
            'FOREIGN KEY ("material") REFERENCES '
            '"materials_master"."materials" ("material") ON UPDATE CASCADE',
            statement,
        )

    def test_supplementary_use_material_accepts_master_and_job_process_keys(self) -> None:
        tables = [
            JobTable(
                name="supp_processes",
                columns=("process",),
                rows=((2, "JobProcess"),),
                column_types=("TEXT",),
            ),
            JobTable(
                name="supp_uses",
                columns=("process", "matl"),
                rows=(
                    (2, "JobProcess", "MasterProcess"),
                    (3, "JobProcess", "JobProcess"),
                ),
                column_types=("TEXT", "TEXT"),
            ),
        ]

        _resolve_measurement_references(
            tables,
            (),
            (),
            material_processes=(("MasterProcess", "processes"),),
        )

        self.assertEqual(
            tables[1].rows,
            (
                (2, "JobProcess", "MasterProcess"),
                (3, "JobProcess", "JobProcess"),
            ),
        )

    def test_combined_lookup_table_is_created_without_source_row(self) -> None:
        connection = Mock()
        cursor = Mock()
        connection.cursor.return_value = MagicMock()
        connection.cursor.return_value.__enter__.return_value = cursor
        table = JobTable(
            name="material_process_lookup",
            columns=("name", "table_name"),
            rows=(("Material A", "materials"),),
            column_types=("TEXT", "TEXT"),
        )

        _create_job_table(connection, "job_test", table)

        create_statement = connection.execute.call_args.args[0].as_string()
        insert_statement = cursor.executemany.call_args.args[0].as_string()
        self.assertNotIn('"source_row"', create_statement)
        self.assertIn('"name" TEXT', create_statement)
        self.assertIn('"table_name" TEXT', create_statement)
        self.assertNotIn('"source_row"', insert_statement)
        self.assertEqual(
            cursor.executemany.call_args.args[1],
            [("Material A", "materials")],
        )

    def test_job_import_collects_all_invalid_foreign_keys(self) -> None:
        tables = [
            JobTable(
                name="supp_processes",
                columns=("process", "measured", "buyout_metric", "code"),
                rows=((2, "Framing", "Unknown Measure", "Bad Metric", "Bad Scope"),),
                column_types=("TEXT", "TEXT", "TEXT", "TEXT"),
            ),
            JobTable(
                name="supp_uses",
                columns=("process", "metric"),
                rows=((2, "Missing Process", "Other Bad Metric"),),
                column_types=("TEXT", "TEXT"),
            ),
        ]

        with self.assertRaises(ImportKeyResolutionError) as raised:
            _resolve_measurement_references(
                tables,
                ("LF", "SF"),
                ("General",),
            )

        self.assertEqual(
            {
                (issue.table, issue.column, issue.source_row, issue.value)
                for issue in raised.exception.issues
            },
            {
                ("supp_processes", "measured", 2, "Unknown Measure"),
                ("supp_processes", "buyout_metric", 2, "Bad Metric"),
                ("supp_processes", "code", 2, "Bad Scope"),
                ("supp_uses", "metric", 2, "Other Bad Metric"),
                ("supp_uses", "process", 2, "Missing Process"),
            },
        )
        self.assertEqual(raised.exception.issues[0].options, ("LF", "SF"))

    def test_job_import_applies_selected_key_repairs(self) -> None:
        tables = [
            JobTable(
                name="supp_processes",
                columns=("process", "measured"),
                rows=((2, "Framing", "unknown"),),
                column_types=("TEXT", "TEXT"),
            ),
            JobTable(
                name="supp_uses",
                columns=("process", "metric"),
                rows=((2, "Missing Process", "other"),),
                column_types=("TEXT", "TEXT"),
            ),
        ]

        _resolve_measurement_references(
            tables,
            ("LF",),
            (),
            {
                ("supp_processes", "measured", 2): "LF",
                ("supp_uses", "process", 2): "Framing",
                ("supp_uses", "metric", 2): "LF",
            },
        )

        self.assertEqual(tables[0].rows[0], (2, "Framing", "LF"))
        self.assertEqual(tables[1].rows[0], (2, "Framing", "LF"))


if __name__ == "__main__":
    unittest.main()
