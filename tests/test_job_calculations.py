import unittest
from decimal import Decimal
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from unittest.mock import MagicMock, patch

from openpyxl import load_workbook

from import_job import (
    JobTable,
    _column_name,
    _job_material_process_lookup,
    create_blank_job_workbook,
    delete_job,
    export_job_workbook,
    read_bluebeam_csv,
    read_job_support_tables,
    read_job_workbook,
)
from job_calculations import calculate_job_outputs


class JobCalculationTests(unittest.TestCase):
    def test_combined_material_process_lookup_has_no_source_row(self) -> None:
        tables = [
            JobTable(
                name="supp_processes",
                columns=("process",),
                rows=((7, "Supplementary Process"),),
                column_types=("TEXT",),
            )
        ]

        lookup = _job_material_process_lookup(
            tables,
            (
                ("Material", "materials"),
                ("Master Process", "processes"),
            ),
        )

        self.assertEqual(lookup.columns, ("name", "table_name"))
        self.assertEqual(
            lookup.rows,
            (
                ("Material", "materials"),
                ("Master Process", "processes"),
                ("Supplementary Process", "supp_processes"),
            ),
        )

    def test_delete_job_drops_its_schema_and_registry_record(self) -> None:
        connection = MagicMock()
        connection.__enter__.return_value = connection
        connection.execute.return_value.fetchone.return_value = (
            "job_example_schema",
        )

        with patch("import_job.psycopg.connect", return_value=connection):
            delete_job("dsn", "Example Job")

        self.assertEqual(connection.execute.call_count, 3)
        self.assertEqual(
            connection.execute.call_args_list[0].args[1],
            ("Example Job",),
        )
        self.assertEqual(
            connection.execute.call_args_list[2].args[1],
            ("Example Job",),
        )

    def test_delete_job_refuses_unregistered_jobs(self) -> None:
        connection = MagicMock()
        connection.__enter__.return_value = connection
        connection.execute.return_value.fetchone.return_value = None

        with (
            patch("import_job.psycopg.connect", return_value=connection),
            self.assertRaisesRegex(ValueError, "no longer in the saved-job list"),
        ):
            delete_job("dsn", "Missing Job")

        connection.execute.assert_called_once()

    def test_blank_job_workbook_has_empty_required_sheets_and_tables(self) -> None:
        with TemporaryDirectory() as temporary_directory:
            workbook_path = Path(temporary_directory) / "New Job.xlsx"
            create_blank_job_workbook(workbook_path)

            source_tables = read_job_workbook(workbook_path)
            support_tables = read_job_support_tables(workbook_path)

        self.assertEqual(
            [table.name for table in source_tables],
            ["bluebeam_takeoff", "supp_processes", "supp_uses"],
        )
        self.assertEqual(
            source_tables[0].columns,
            (
                "subject",
                "length",
                "area",
                "region",
                "space",
                "process",
                "measurement",
                "depth",
                "wall_area",
            ),
        )
        self.assertEqual(
            source_tables[1].columns,
            (
                "process",
                "description",
                "measured",
                "price_meas",
                "code",
                "buyout_metric",
                "measure_hour",
                "areacount",
                "number_desc",
            ),
        )
        self.assertEqual(
            source_tables[2].columns,
            ("use", "process", "matl", "mult", "metric"),
        )
        self.assertEqual([table.rows for table in source_tables], [(), (), ()])
        self.assertEqual(
            {table.name: table.columns for table in support_tables},
            {
                "regions": ("region", "superregion"),
                "spec_material": ("material", "specification"),
            },
        )
        self.assertEqual([table.rows for table in support_tables], [(), ()])

    def test_exported_job_workbook_contains_importable_tables(self) -> None:
        database_tables = (
            (
                ("source_row", "subject", "length"),
                ((3, "Area Measurement", Decimal("12.5")),),
            ),
            (
                ("source_row", "process", "description", "code"),
                ((5, "Frame", "Wall framing", "Carpentry"),),
            ),
            (
                ("source_row", "use", "process", "matl", "mult", "metric"),
                ((6, "Studs", "Frame", "2x4", Decimal("2"), "Length"),),
            ),
            (
                ("source_row", "region", "superregion"),
                ((4, "North", "Building"),),
            ),
            (
                ("source_row", "material", "specification"),
                ((7, "2x4", "Section 06"),),
            ),
        )
        cursors = []
        for columns, rows in database_tables:
            cursor = MagicMock()
            cursor.description = [
                SimpleNamespace(name=column) for column in columns
            ]
            cursor.fetchall.return_value = rows
            cursors.append(cursor)
        connection = MagicMock()
        connection.__enter__.return_value = connection
        connection.execute.side_effect = cursors

        with TemporaryDirectory() as temporary_directory:
            workbook_path = Path(temporary_directory) / "Example Job.xlsx"
            with patch("import_job.psycopg.connect", return_value=connection):
                export_job_workbook(workbook_path, "dsn", "job_example")

            source_tables = read_job_workbook(workbook_path)
            support_tables = read_job_support_tables(workbook_path)
            workbook = load_workbook(workbook_path)
            support_table_names = {
                table.name
                for worksheet in workbook.worksheets
                for table in worksheet.tables.values()
            }
            workbook.close()

        self.assertEqual(connection.execute.call_count, 5)
        self.assertEqual(
            [table.name for table in source_tables],
            ["bluebeam_takeoff", "supp_processes", "supp_uses"],
        )
        self.assertEqual(
            source_tables[0].rows,
            ((2, "Area Measurement", Decimal("12.5")),),
        )
        self.assertEqual(
            source_tables[1].rows,
            ((2, "Frame", "Wall framing", "Carpentry"),),
        )
        self.assertEqual(
            source_tables[2].rows,
            ((2, "Studs", "Frame", "2x4", Decimal("2"), "Length"),),
        )
        self.assertEqual(
            {table.name: table.rows for table in support_tables},
            {
                "regions": ((2, "North", "Building"),),
                "spec_material": ((2, "2x4", "Section 06"),),
            },
        )
        self.assertEqual(support_table_names, {"Regions", "SpecMaterial"})

    def test_measurement_columns_in_job_tables_are_text(self) -> None:
        with TemporaryDirectory() as temporary_directory:
            workbook_path = Path(temporary_directory) / "Measurement Job.xlsx"
            create_blank_job_workbook(workbook_path)
            workbook = load_workbook(workbook_path)
            process_sheet = workbook["SuppProcess"]
            process_sheet.append(
                ("Framing", None, 1, None, None, 2, None, None, None)
            )
            uses_sheet = workbook["SuppUses"]
            uses_sheet.append(("Use A", "Framing", "Material A", 1, 3))
            workbook.save(workbook_path)
            workbook.close()

            source_tables = read_job_workbook(workbook_path)

        processes = next(
            table for table in source_tables if table.name == "supp_processes"
        )
        uses = next(table for table in source_tables if table.name == "supp_uses")
        self.assertEqual(
            processes.column_types[processes.columns.index("measured")], "TEXT"
        )
        self.assertEqual(
            processes.column_types[processes.columns.index("buyout_metric")], "TEXT"
        )
        self.assertEqual(uses.column_types[uses.columns.index("metric")], "TEXT")

    def test_numeric_headers_get_a_valid_leading_underscore(self) -> None:
        self.assertEqual(_column_name("1.1.Region"), "_1_1_region")
        self.assertEqual(_column_name("2nd Value"), "_2nd_value")

    def test_reads_bluebeam_csv_headers_and_values(self) -> None:
        columns = ("subject", "length", "wall_area")
        with TemporaryDirectory() as temporary_directory:
            csv_path = Path(temporary_directory) / "takeoff.csv"
            csv_path.write_text(
                "\ufeffSubject,Length,Wall Area\r\n"
                "Area Measurement,12.5,25\r\n",
                encoding="utf-8",
            )

            rows = read_bluebeam_csv(
                csv_path,
                columns,
                {"subject": "text", "length": "numeric", "wall_area": "numeric"},
            )

        self.assertEqual(rows, ((2, "Area Measurement", Decimal("12.5"), Decimal("25")),))

    def test_maps_bluebeam_layer_and_label_csv_headers_to_region_and_process(self) -> None:
        columns = ("region", "process")
        with TemporaryDirectory() as temporary_directory:
            csv_path = Path(temporary_directory) / "takeoff.csv"
            csv_path.write_text(
                "Layer,Label\nNorth,Framing\n",
                encoding="utf-8",
            )

            rows = read_bluebeam_csv(
                csv_path,
                columns,
                {"region": "text", "process": "text"},
            )

        self.assertEqual(rows, ((2, "North", "Framing"),))

    def test_bluebeam_csv_requires_all_existing_table_columns(self) -> None:
        with TemporaryDirectory() as temporary_directory:
            csv_path = Path(temporary_directory) / "takeoff.csv"
            csv_path.write_text("Subject,Length\nArea Measurement,12\n", encoding="utf-8")

            with self.assertRaisesRegex(ValueError, "wall_area"):
                read_bluebeam_csv(
                    csv_path,
                    ("subject", "length", "wall_area"),
                    {"subject": "text", "length": "numeric", "wall_area": "numeric"},
                )

    def test_bluebeam_csv_reports_invalid_numeric_values(self) -> None:
        with TemporaryDirectory() as temporary_directory:
            csv_path = Path(temporary_directory) / "takeoff.csv"
            csv_path.write_text("Subject,Length\nArea Measurement,many\n", encoding="utf-8")

            with self.assertRaisesRegex(ValueError, "row 2, column length"):
                read_bluebeam_csv(
                    csv_path,
                    ("subject", "length"),
                    {"subject": "text", "length": "numeric"},
                )

    def test_generates_material_time_and_bte_estimate_outputs(self) -> None:
        outputs = calculate_job_outputs(
            bluebeam_rows=[
                {
                    "subject": "Area Measurement",
                    "length": 10,
                    "area": 100,
                    "region": "A",
                    "process": "Frame",
                    "measurement": 100,
                    "depth": 8,
                    "wall_area": 100,
                }
            ],
            supp_processes=[],
            supp_uses=[],
            regions=[{"region": "A", "superregion": "North"}],
            specifications=[],
            master_tables={
                "processes": [
                    {
                        "process": "StudUse",
                        "price_per_meas": 3,
                        "code": "Wood",
                        "measure_per_hour": 5,
                        "area_count": 1,
                    }
                ],
                "material_process_lookup": [
                    {"name": "StudUse", "table_name": "processes"},
                    {"name": "2x4 stud", "table_name": "materials"},
                ],
                "uses": [
                    {
                        "process": "Frame",
                        "material": "StudUse",
                        "multiplier": 2,
                        "metric": "Length",
                    },
                    {
                        "process": "StudUse",
                        "material": "2x4 stud",
                        "multiplier": 1,
                        "metric": "Length+Height",
                    },
                ],
                "materials": [
                    {
                        "material": "2x4 stud",
                        "multiplier": 8,
                        "description": "Stud",
                        "name": "2x4",
                        "properties": "Length",
                        "cost_per_measure": 1,
                    }
                ],
                "stock_sizes": [{"stock_stud_length": 8}],
                "scopes_and_codes": [
                    {
                        "scope": "Wood",
                        "markup_type_material": "%",
                        "markup_material": 20,
                        "budget_code_material": "09220",
                        "markup_type_labor": "%",
                        "markup_labor": 25,
                        "budget_code_labor": "09210",
                        "budget_code_supervision": "01003",
                    }
                ],
            },
        )

        time_columns, time_rows = outputs["time_calculator"]
        self.assertIn("Hours", time_columns)
        self.assertEqual(len(time_rows), 1)
        self.assertEqual(time_rows[0]["CountTheseAreas"], 100)
        self.assertEqual(time_rows[0]["Hours"], 20)

        material_columns, material_rows = outputs["material_takeoff"]
        self.assertIn("to.Name", material_columns)
        self.assertEqual(len(material_rows), 1)
        self.assertEqual(material_rows[0]["to.QuantityInitial"], 20)
        self.assertEqual(material_rows[0]["to.Cost"], 160)
        self.assertEqual(material_rows[0]["to.Name"], "2x4 8 '")

        estimate_columns, estimate_rows = outputs["bt_estimate"]
        self.assertEqual(estimate_columns[0], "Title")
        self.assertEqual(len(estimate_rows), 3)
        self.assertEqual(
            {row["Cost Type"] for row in estimate_rows},
            {"Labor", "Material"},
        )
        self.assertIn(
            "1003 Project Supervision",
            {row["Cost Code"] for row in estimate_rows},
        )

    def test_zero_divisor_is_reported(self) -> None:
        with self.assertRaisesRegex(ValueError, "divide by zero"):
            calculate_job_outputs(
                bluebeam_rows=[
                    {
                        "subject": "Area Measurement",
                        "length": 10,
                        "area": 100,
                        "region": "A",
                        "process": "Frame",
                        "depth": 8,
                    }
                ],
                supp_processes=[],
                supp_uses=[],
                regions=[{"region": "A", "superregion": "North"}],
                specifications=[],
                master_tables={
                    "processes": [
                        {
                            "process": "Frame",
                            "price_per_meas": 3,
                            "code": "Wood",
                            "measure_per_hour": 0,
                            "area_count": 1,
                        }
                    ],
                    "material_process_lookup": [],
                    "uses": [],
                    "materials": [],
                    "stock_sizes": [{"stock_stud_length": 8}],
                    "scopes_and_codes": [],
                },
            )

    def test_supplementary_use_can_reference_master_and_supplementary_processes(
        self,
    ) -> None:
        shared_inputs = {
            "bluebeam_rows": [
                {
                    "subject": "Area Measurement",
                    "length": 10,
                    "area": 100,
                    "region": "A",
                    "process": "Wrapper",
                    "depth": 8,
                    "wall_area": 100,
                }
            ],
            "regions": [{"region": "A", "superregion": "North"}],
            "specifications": [],
            "master_tables": {
                "processes": [
                    {
                        "process": "MasterProcess",
                        "price_per_meas": 3,
                        "code": "Wood",
                        "measure_per_hour": 5,
                        "area_count": 1,
                    }
                ],
                "material_process_lookup": [
                    {"name": "MasterProcess", "table_name": "processes"},
                    {"name": "Material A", "table_name": "materials"},
                ],
                "uses": [
                    {
                        "process": "MasterProcess",
                        "material": "Material A",
                        "multiplier": 2,
                        "metric": "Length",
                    }
                ],
                "materials": [
                    {
                        "material": "Material A",
                        "multiplier": 1,
                        "description": "Material",
                        "name": "Material A",
                        "properties": "Length",
                        "cost_per_measure": 2,
                    }
                ],
                "stock_sizes": [{"stock_stud_length": 8}],
                "scopes_and_codes": [],
            },
        }

        for nested_process, expected_rows in (
            ("MasterProcess", [{"process": "Wrapper", "matl": "MasterProcess"}]),
            ("InnerSuppProcess", [
                {"process": "Wrapper", "matl": "InnerSuppProcess"},
                {"process": "InnerSuppProcess", "matl": "Material A"},
            ]),
        ):
            with self.subTest(nested_process=nested_process):
                supp_processes = [
                    {
                        "process": "Wrapper",
                        "price_meas": 1,
                        "code": "Wood",
                        "measure_hour": 1,
                        "areacount": 1,
                    }
                ]
                if nested_process == "InnerSuppProcess":
                    supp_processes.append(
                        {
                            "process": "InnerSuppProcess",
                            "price_meas": 1,
                            "code": "Wood",
                            "measure_hour": 1,
                            "areacount": 1,
                        }
                    )
                outputs = calculate_job_outputs(
                    supp_processes=supp_processes,
                    supp_uses=[
                        {
                            **use,
                            "mult": 1,
                            "metric": "Length",
                        }
                        for use in expected_rows
                    ],
                    **shared_inputs,
                )

                self.assertTrue(outputs["time_calculator"][1])
                self.assertTrue(outputs["material_takeoff"][1])


if __name__ == "__main__":
    unittest.main()
