import argparse
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock, Mock, patch

import import_materials_master
from materials_master_gui import MaterialsMasterApp, _uses_table_for_process


class ImporterEntryPointTests(unittest.TestCase):
    def test_running_importer_without_workbook_opens_application(self) -> None:
        arguments = argparse.Namespace(
            workbook=None,
            dsn=None,
            schema="materials_master",
            replace_data=False,
        )
        with (
            patch("import_materials_master.parse_args", return_value=arguments),
            patch("materials_master_gui.main") as run_app,
        ):
            result = import_materials_master.main()

        self.assertEqual(result, 0)
        run_app.assert_called_once_with()


class ListDoubleClickTests(unittest.TestCase):
    def setUp(self) -> None:
        self.app = object.__new__(MaterialsMasterApp)
        self.app._job_context_menu = None
        self.event = SimpleNamespace(x=12, y=20)

    def test_startup_requests_workbook_only_when_database_schema_is_missing(self) -> None:
        self.app.data_menu = Mock()
        self.app._set_job_list = Mock()
        self.app.start_import = Mock()
        self.app.status = Mock()
        self.app._show_tables = Mock()
        self.app._pending_import_request = False

        self.app._startup_check_completed("dsn", False, [], None, None)

        self.app.start_import.assert_called_once_with()
        self.app._show_tables.assert_not_called()

    def test_startup_uses_existing_database_without_requesting_workbook(self) -> None:
        self.app.data_menu = Mock()
        self.app._set_job_list = Mock()
        self.app.start_import = Mock()
        self.app.status = Mock()
        self.app._show_tables = Mock()
        self.app._pending_import_request = False

        self.app._startup_check_completed("dsn", True, [], None, None)

        self.app.start_import.assert_not_called()
        self.app._show_tables.assert_called_once_with("dsn")

    def test_export_job_starts_for_the_selected_saved_job(self) -> None:
        self.app.root = Mock()
        self.app.job_selection = Mock()
        self.app.job_selection.get.return_value = "Example Job"
        self.app.job_schemas = {"Example Job": "job_example"}
        self.app.dsn = "dsn"
        self.app._job_export_in_progress = False
        self.app.job_menu = Mock()
        self.app.status = Mock()
        thread = Mock()

        with (
            patch(
                "materials_master_gui.filedialog.asksaveasfilename",
                return_value="C:\\Exports\\Example Job.xlsx",
            ) as save_dialog,
            patch(
                "materials_master_gui.threading.Thread", return_value=thread
            ) as worker,
        ):
            self.app.start_job_export()

        self.assertEqual(
            save_dialog.call_args.kwargs["initialfile"], "Example Job.xlsx"
        )
        worker.assert_called_once_with(
            target=self.app._job_export_worker,
            args=(
                Path("C:\\Exports\\Example Job.xlsx"),
                "Example Job",
                "job_example",
                "dsn",
            ),
            daemon=True,
        )
        thread.start.assert_called_once()
        self.assertTrue(self.app._job_export_in_progress)

    def test_job_dropdown_context_menu_offers_delete_for_selected_job(self) -> None:
        menu = Mock()
        self.app.root = Mock()
        self.app.job_selection = Mock()
        self.app.job_selection.get.return_value = "Example Job"
        self.app.job_schemas = {"Example Job": "job_example"}
        self.app._confirm_delete_job = Mock()

        with patch("materials_master_gui.tk.Menu", return_value=menu):
            result = self.app._job_selector_context_menu(
                SimpleNamespace(x_root=30, y_root=40)
            )

        self.assertEqual(result, "break")
        menu.add_command.assert_called_once()
        options = menu.add_command.call_args.kwargs
        self.assertEqual(options["label"], "Delete Job...")
        options["command"]()
        self.app._confirm_delete_job.assert_called_once_with("Example Job")
        menu.tk_popup.assert_called_once_with(30, 40)
        menu.grab_release.assert_not_called()
        self.assertIs(self.app._job_context_menu, menu)

    def test_job_dropdown_context_menu_ignores_new_job_option(self) -> None:
        self.app.job_selection = Mock()
        self.app.job_selection.get.return_value = "+ New Job..."
        self.app.job_schemas = {}

        with patch("materials_master_gui.tk.Menu") as menu:
            result = self.app._job_selector_context_menu(
                SimpleNamespace(x_root=30, y_root=40)
            )

        self.assertEqual(result, "break")
        menu.assert_not_called()

    def test_material_context_menu_edits_or_adds_below_clicked_row(self) -> None:
        tree = Mock()
        tree.identify_row.return_value = "material-row"
        tree.item.return_value = ("8", "Existing material")
        self.app.root = Mock()
        self.app._edit_selected_row = Mock()
        self.app._open_new_material_dialog = Mock()
        menu = Mock()
        event = SimpleNamespace(x=12, y=20, x_root=112, y_root=220)

        with patch("materials_master_gui.tk.Menu", return_value=menu):
            result = self.app._material_context_menu(
                event,
                tree,
                "dsn",
                "materials_master",
                "Materials",
                ["source_row", "material"],
                {"source_row": "integer", "material": "text"},
            )

        self.assertEqual(result, "break")
        tree.selection_set.assert_called_once_with("material-row")
        self.assertEqual(
            [call.kwargs["label"] for call in menu.add_command.call_args_list],
            ["Edit Material", "Add New Material (at end)"],
        )
        menu.tk_popup.assert_called_once_with(112, 220)
        menu.add_command.call_args_list[0].kwargs["command"]()
        self.app._edit_selected_row.assert_called_once()
        self.assertEqual(
            self.app._edit_selected_row.call_args.args[2:7],
            (
                "materials",
                ["source_row", "material"],
                "materials_master",
                "Materials",
                "material",
            ),
        )
        menu.add_command.call_args_list[1].kwargs["command"]()
        self.app._open_new_material_dialog.assert_called_once_with(
            tree,
            "dsn",
            "materials_master",
            ["source_row", "material"],
            {"source_row": "integer", "material": "text"},
        )

    def test_new_material_is_inserted_at_end(self) -> None:
        class TextVariable:
            def __init__(self) -> None:
                self.value = ""

            def get(self) -> str:
                return self.value

        dialog = Mock()
        variables: dict[str, TextVariable] = {}
        buttons: list[dict[str, object]] = []
        connection = MagicMock()
        connection.__enter__.return_value = connection
        connection.execute.return_value.fetchone.return_value = (False,)

        def create_variable() -> TextVariable:
            variable = TextVariable()
            variables[f"variable-{len(variables)}"] = variable
            return variable

        def capture_button(_parent: object, **options: object) -> Mock:
            buttons.append(options)
            return Mock()

        self.app.root = Mock()
        self.app.status = Mock()
        self.app._reload_material_table = Mock()
        with (
            patch("materials_master_gui.tk.Toplevel", return_value=dialog),
            patch("materials_master_gui.tk.StringVar", side_effect=create_variable),
            patch("materials_master_gui.ttk.Frame", return_value=Mock()),
            patch("materials_master_gui.ttk.Label", return_value=Mock()),
            patch("materials_master_gui.ttk.Entry", return_value=Mock()),
            patch(
                "materials_master_gui.ttk.Button",
                side_effect=capture_button,
            ),
            patch("materials_master_gui.psycopg.connect", return_value=connection),
            patch("materials_master_gui.ensure_material_process_lookup"),
        ):
            self.app._open_new_material_dialog(
                Mock(),
                "dsn",
                "materials_master",
                ["source_row", "material", "description"],
                {
                    "source_row": "integer",
                    "material": "text",
                    "description": "text",
                },
            )
            variables["variable-0"].value = "New material"
            variables["variable-1"].value = "Description"
            next(button for button in buttons if button.get("text") == "Add Material")[
                "command"
            ]()

        self.assertEqual(
            connection.execute.call_args_list[0].args[1], ("New material",)
        )
        self.assertEqual(
            connection.execute.call_args_list[1].args[1],
            ("New material", "Description"),
        )
        self.assertEqual(connection.execute.call_count, 2)
        self.app._reload_material_table.assert_called_once()

    def test_new_spec_material_row_is_inserted_and_calculations_refresh(self) -> None:
        class TextVariable:
            def __init__(self) -> None:
                self.value = ""

            def get(self) -> str:
                return self.value

        dialog = Mock()
        variables: dict[str, TextVariable] = {}
        buttons: list[dict[str, object]] = []
        connection = MagicMock()
        connection.__enter__.return_value = connection

        def create_variable() -> TextVariable:
            variable = TextVariable()
            variables[f"variable-{len(variables)}"] = variable
            return variable

        def capture_button(_parent: object, **options: object) -> Mock:
            buttons.append(options)
            return Mock()

        self.app.root = Mock()
        self.app.status = Mock()
        self.app._reload_spec_material_table = Mock()
        self.app._load_material_selection_options = Mock(
            return_value=(
                ("All families", "Framing"),
                {
                    "All families": ("", "Stud"),
                    "Framing": ("", "Stud"),
                },
            )
        )
        self.app._build_material_selector = Mock()
        with (
            patch("materials_master_gui.tk.Toplevel", return_value=dialog),
            patch("materials_master_gui.tk.StringVar", side_effect=create_variable),
            patch("materials_master_gui.ttk.Frame", return_value=Mock()),
            patch("materials_master_gui.ttk.Label", return_value=Mock()),
            patch("materials_master_gui.ttk.Entry", return_value=Mock()),
            patch(
                "materials_master_gui.ttk.Button",
                side_effect=capture_button,
            ),
            patch("materials_master_gui.psycopg.connect", return_value=connection),
            patch("materials_master_gui.recalculate_job_outputs") as recalculate,
        ):
            self.app._open_new_spec_material_dialog(
                Mock(),
                "dsn",
                "job_example",
                ["source_row", "material", "specification"],
                {
                    "source_row": "bigint",
                    "material": "text",
                    "specification": "text",
                },
                Mock(),
                None,
            )
            variables["variable-0"].value = "Stud"
            variables["variable-1"].value = "Section 06"
            next(button for button in buttons if button.get("text") == "Save")[
                "command"
            ]()

        self.assertEqual(connection.execute.call_count, 2)
        self.assertEqual(
            connection.execute.call_args_list[1].args[1],
            ("Stud", "Section 06"),
        )
        self.app._load_material_selection_options.assert_called_once_with(
            "dsn",
            "job_example",
            (
                "materials_master",
                "materials",
                "material",
            ),
        )
        self.app._build_material_selector.assert_called_once()
        self.assertEqual(
            self.app._build_material_selector.call_args.args[4]["Framing"],
            ("", "Stud"),
        )
        recalculate.assert_called_once_with(connection, "job_example")
        self.app._reload_spec_material_table.assert_called_once()

    def test_selected_spec_material_row_can_be_removed(self) -> None:
        tree = Mock()
        tree.selection.return_value = ("row-42",)
        tree.item.return_value = ("42", "Stud", "Section 06")
        connection = MagicMock()
        connection.__enter__.return_value = connection
        connection.execute.return_value.rowcount = 1
        self.app.root = Mock()
        self.app.status = Mock()
        self.app._reload_spec_material_table = Mock()

        with (
            patch(
                "materials_master_gui.messagebox.askyesno",
                return_value=True,
            ),
            patch("materials_master_gui.psycopg.connect", return_value=connection),
            patch("materials_master_gui.recalculate_job_outputs") as recalculate,
        ):
            self.app._delete_selected_spec_material_row(
                tree,
                "dsn",
                "job_example",
                ["source_row", "material", "specification"],
                {
                    "source_row": "bigint",
                    "material": "text",
                    "specification": "text",
                },
                Mock(),
                None,
            )

        connection.execute.assert_called_once()
        self.assertEqual(connection.execute.call_args.args[1], (42,))
        recalculate.assert_called_once_with(connection, "job_example")
        self.app._reload_spec_material_table.assert_called_once()

    def test_new_material_duplicate_is_rejected_before_insert(self) -> None:
        class TextVariable:
            def __init__(self) -> None:
                self.value = ""

            def get(self) -> str:
                return self.value

        dialog = Mock()
        variables: dict[str, TextVariable] = {}
        buttons: list[dict[str, object]] = []
        connection = MagicMock()
        connection.__enter__.return_value = connection
        connection.execute.return_value.fetchone.return_value = (True,)

        def create_variable() -> TextVariable:
            variable = TextVariable()
            variables[f"variable-{len(variables)}"] = variable
            return variable

        def capture_button(_parent: object, **options: object) -> Mock:
            buttons.append(options)
            return Mock()

        self.app.root = Mock()
        self.app.status = Mock()
        self.app._reload_material_table = Mock()
        with (
            patch("materials_master_gui.tk.Toplevel", return_value=dialog),
            patch("materials_master_gui.tk.StringVar", side_effect=create_variable),
            patch("materials_master_gui.ttk.Frame", return_value=Mock()),
            patch("materials_master_gui.ttk.Label", return_value=Mock()),
            patch("materials_master_gui.ttk.Entry", return_value=Mock()),
            patch(
                "materials_master_gui.ttk.Button",
                side_effect=capture_button,
            ),
            patch("materials_master_gui.psycopg.connect", return_value=connection),
            patch("materials_master_gui.ensure_material_process_lookup"),
            patch("materials_master_gui.messagebox.showerror") as showerror,
        ):
            self.app._open_new_material_dialog(
                Mock(),
                "dsn",
                "materials_master",
                ["source_row", "material"],
                {"source_row": "integer", "material": "text"},
            )
            variables["variable-0"].value = "Existing material"
            next(button for button in buttons if button.get("text") == "Add Material")[
                "command"
            ]()

        showerror.assert_called_once_with(
            "Could not add material",
            "Material 'Existing material' already exists.",
            parent=dialog,
        )
        self.assertEqual(connection.execute.call_count, 1)
        self.app._reload_material_table.assert_not_called()

    def test_new_material_editor_uses_material_family_dropdown(self) -> None:
        dialog = Mock()
        self.app.root = Mock()
        self.app._load_foreign_key_options = Mock(
            return_value={"material_family": ("", "Framing Materials")}
        )
        combobox = Mock()
        combobox_constructor = Mock(return_value=combobox)

        with (
            patch("materials_master_gui.tk.Toplevel", return_value=dialog),
            patch("materials_master_gui.ttk.Frame", return_value=Mock()),
            patch("materials_master_gui.ttk.Label", return_value=Mock()),
            patch("materials_master_gui.tk.StringVar", return_value=Mock()),
            patch("materials_master_gui.ttk.Entry", return_value=Mock()),
            patch(
                "materials_master_gui.ttk.Combobox",
                side_effect=combobox_constructor,
            ),
            patch("materials_master_gui.ttk.Button", return_value=Mock()),
        ):
            self.app._open_new_material_dialog(
                Mock(),
                "dsn",
                "materials_master",
                ["source_row", "material", "material_family"],
                {
                    "source_row": "integer",
                    "material": "text",
                    "material_family": "text",
                },
            )

        self.app._load_foreign_key_options.assert_called_once_with(
            "dsn",
            "materials_master",
            {
                "material_family": (
                    "materials_master",
                    "material_families",
                    "material_family",
                )
            },
            {"material_family": ""},
        )
        self.assertEqual(
            combobox_constructor.call_args.kwargs["values"],
            ("", "Framing Materials"),
        )
        self.assertEqual(
            combobox_constructor.call_args.kwargs["state"], "readonly"
        )

    def test_add_use_syncs_job_materials_before_loading_dropdown_options(self) -> None:
        order: list[str] = []
        self.app.root = Mock()
        self.app._sync_job_material_lookup = Mock(
            side_effect=lambda *_args: order.append("sync")
        )
        self.app._load_foreign_key_options = Mock(
            side_effect=lambda *_args: (
                order.append("load"),
                {"matl": ("", "New material")},
            )[1]
        )
        self.app._load_material_selection_options = Mock(
            side_effect=lambda *_args: (
                order.append("family-options"),
                (
                    ("All families", "Framing"),
                    {
                        "All families": ("", "New material", "Process"),
                        "Framing": ("", "New material", "Process"),
                    },
                ),
            )[1]
        )
        self.app._build_material_selector = Mock()

        with (
            patch("materials_master_gui.tk.Toplevel", return_value=Mock()),
            patch("materials_master_gui.ttk.Frame", return_value=Mock()),
            patch("materials_master_gui.ttk.Label", return_value=Mock()),
            patch("materials_master_gui.tk.StringVar", return_value=Mock()),
            patch("materials_master_gui.ttk.Entry", return_value=Mock()),
            patch("materials_master_gui.ttk.Button", return_value=Mock()),
        ):
            self.app._open_new_use_dialog(
                "dsn",
                "job_test",
                "supp_uses",
                ["source_row", "matl"],
                {"source_row": "bigint", "matl": "text"},
                {"matl": ("material_process_lookup", "name")},
            )

        self.app._sync_job_material_lookup.assert_called_once_with(
            "dsn", "job_test"
        )
        self.assertEqual(order, ["sync", "load", "family-options"])
        self.app._build_material_selector.assert_called_once()
        self.assertIn(
            "Process",
            self.app._build_material_selector.call_args.args[4]["Framing"],
        )

    def test_material_selection_options_filter_materials_but_keep_processes(self) -> None:
        connection = MagicMock()
        connection.__enter__.return_value = connection
        results = [
            Mock(fetchall=Mock(return_value=[("Framing",), ("Metal",)])),
            Mock(
                fetchall=Mock(
                    return_value=[
                        ("2x4", "Framing"),
                        ("Sheet", "Metal"),
                        ("Legacy", None),
                    ]
                )
            ),
            Mock(
                fetchall=Mock(
                    return_value=[
                        ("2x4", "materials"),
                        ("Sheet", "materials"),
                        ("Legacy", "materials"),
                        ("Nails", "processes"),
                        ("Custom Process", "supp_processes"),
                    ]
                )
            ),
        ]
        connection.execute.side_effect = results

        with patch("materials_master_gui.psycopg.connect", return_value=connection):
            families, choices = self.app._load_material_selection_options(
                "dsn",
                "job_example",
                ("material_process_lookup", "name"),
            )

        self.assertEqual(
            families,
            (
                "All families",
                "Framing",
                "Metal",
                "(No family)",
            ),
        )
        self.assertEqual(
            set(choices["Framing"]),
            {"", "2x4", "Nails", "Custom Process"},
        )
        self.assertNotIn("Sheet", choices["Framing"])
        self.assertEqual(
            set(choices["Metal"]),
            {"", "Sheet", "Nails", "Custom Process"},
        )

    def test_spec_material_options_come_from_master_materials(self) -> None:
        connection = MagicMock()
        connection.__enter__.return_value = connection
        connection.execute.side_effect = [
            Mock(fetchall=Mock(return_value=[("Framing",)])),
            Mock(
                fetchall=Mock(
                    return_value=[
                        ("2x4", "Framing"),
                        ("2x6", "Framing"),
                    ]
                )
            ),
        ]

        with patch("materials_master_gui.psycopg.connect", return_value=connection):
            families, choices = self.app._load_material_selection_options(
                "dsn",
                "job_example",
                ("materials_master", "materials", "material"),
            )

        self.assertEqual(families, ("All families", "Framing"))
        self.assertEqual(choices["Framing"], ("", "2x4", "2x6"))

    def test_material_selector_updates_options_when_family_changes(self) -> None:
        class TextVariable:
            def __init__(self, value: str = "") -> None:
                self.value = value

            def get(self) -> str:
                return self.value

            def set(self, value: str) -> None:
                self.value = value

        family_variable = TextVariable()
        material_variable = TextVariable("2x4")
        family_combo = Mock()
        material_combo = Mock()
        comboboxes = [family_combo, material_combo]

        with (
            patch(
                "materials_master_gui.tk.StringVar",
                return_value=family_variable,
            ),
            patch("materials_master_gui.ttk.Frame", return_value=Mock()),
            patch("materials_master_gui.ttk.Label", return_value=Mock()),
            patch(
                "materials_master_gui.ttk.Combobox",
                side_effect=comboboxes,
            ),
        ):
            self.app._build_material_selector(
                Mock(),
                0,
                material_variable,
                ("All families", "Framing", "Metal"),
                {
                    "All families": ("", "2x4", "Sheet", "Nails"),
                    "Framing": ("", "2x4", "Nails"),
                    "Metal": ("", "Sheet", "Nails"),
                },
            )

        family_variable.set("Metal")
        callback = family_combo.bind.call_args.args[1]
        callback(None)

        material_combo.configure.assert_called_once_with(
            values=("", "Sheet", "Nails")
        )
        self.assertEqual(material_variable.get(), "")

    def test_empty_process_list_double_click_opens_new_process_form(self) -> None:
        tree = Mock()
        tree.identify_region.return_value = "nothing"
        tree.identify_row.return_value = ""
        self.app._open_new_process_dialog = Mock()

        self.app._new_process_at_event(
            self.event,
            tree,
            "dsn",
            "job_test",
            "supp_processes",
            "SuppProcesses",
            ["source_row", "process"],
            {"source_row": "bigint", "process": "text"},
        )

        self.app._open_new_process_dialog.assert_called_once()

    def test_process_row_double_click_does_not_open_new_process_form(self) -> None:
        tree = Mock()
        tree.identify_region.return_value = "cell"
        tree.identify_row.return_value = "item-1"
        self.app._open_new_process_dialog = Mock()

        self.app._new_process_at_event(
            self.event,
            tree,
            "dsn",
            "job_test",
            "supp_processes",
            "SuppProcesses",
            ["source_row", "process"],
            {"source_row": "bigint", "process": "text"},
        )

        self.app._open_new_process_dialog.assert_not_called()

    def test_process_list_refresh_displays_updated_supp_process_values(self) -> None:
        tree = Mock()
        tree.get_children.return_value = ("old-row",)
        connection = MagicMock()
        connection.__enter__.return_value = connection
        connection.execute.return_value.fetchall.return_value = [
            (4, "Updated Process", "Length", 2)
        ]

        with patch(
            "materials_master_gui.psycopg.connect",
            return_value=connection,
        ):
            self.app._reload_process_list(
                tree,
                "dsn",
                "job_test",
                "supp_processes",
                ["source_row", "process", "measured", "measure_per_hour"],
            )

        tree.delete.assert_called_once_with("old-row")
        tree.insert.assert_called_once_with(
            "",
            "end",
            values=("4", "Updated Process", "Length", "2"),
        )

    def test_saving_process_editor_updates_originating_supp_processes_table(self) -> None:
        class TextVariable:
            def __init__(self, value: str = "") -> None:
                self.value = value

            def get(self) -> str:
                return self.value

        dialog = Mock()
        process_tree = Mock()
        process_tree.selection.return_value = ("process-row",)
        process_tree.item.return_value = ("3", "Existing", "5")
        process_tree.get_children.return_value = ()
        uses_cursor = Mock(
            description=[
                SimpleNamespace(name="source_row"),
                SimpleNamespace(name="process"),
            ]
        )
        uses_cursor.fetchall.return_value = []
        type_cursor = Mock()
        type_cursor.fetchall.return_value = [
            ("source_row", "bigint"),
            ("process", "text"),
        ]
        refreshed_processes = Mock()
        refreshed_processes.fetchall.return_value = [(3, "Existing", "7.5")]
        connection = MagicMock()
        connection.__enter__.return_value = connection
        connection.execute.side_effect = [
            uses_cursor,
            type_cursor,
            Mock(rowcount=1),
            refreshed_processes,
        ]
        variables: list[TextVariable] = []
        buttons: list[dict[str, object]] = []

        def create_variable(value: str = "") -> TextVariable:
            variable = TextVariable(value)
            variables.append(variable)
            return variable

        def capture_button(_parent: object, **options: object) -> Mock:
            buttons.append(options)
            return Mock()

        self.app.root = Mock()
        self.app.status = Mock()
        self.app._load_foreign_key_options = Mock(return_value={})
        self.app._refresh_job_calculated_tabs = Mock()
        with (
            patch("materials_master_gui.tk.Toplevel", return_value=dialog),
            patch("materials_master_gui.tk.StringVar", side_effect=create_variable),
            patch("materials_master_gui.ttk.Frame", return_value=Mock()),
            patch("materials_master_gui.ttk.LabelFrame", return_value=Mock()),
            patch("materials_master_gui.ttk.Label", return_value=Mock()),
            patch("materials_master_gui.ttk.Treeview", return_value=Mock()),
            patch("materials_master_gui.ttk.Scrollbar", return_value=Mock()),
            patch("materials_master_gui.ttk.Entry", return_value=Mock()),
            patch(
                "materials_master_gui.ttk.Button",
                side_effect=capture_button,
            ),
            patch("materials_master_gui.psycopg.connect", return_value=connection),
            patch("materials_master_gui.recalculate_job_outputs"),
        ):
            self.app._open_process_editor(
                process_tree,
                "dsn",
                "job_test",
                "supp_processes",
                "supp_uses",
                "SuppProcesses",
                ["source_row", "process", "measure_per_hour"],
                {
                    "source_row": "bigint",
                    "process": "text",
                    "measure_per_hour": "numeric",
                },
            )
            variables[1].value = "7.5"
            save_button = next(
                button for button in buttons if button.get("text") == "Save Process"
            )
            save_button["command"]()

        update_query, update_values = connection.execute.call_args_list[2].args
        self.assertIn("Identifier('supp_processes')", repr(update_query))
        self.assertEqual(update_values, ("Existing", 7.5, 3))
        process_tree.insert.assert_called_once_with(
            "",
            "end",
            values=("3", "Existing", "7.5"),
        )

    def test_bluebeam_process_cell_opens_unique_process_list_when_empty(self) -> None:
        tree = Mock()
        tree.identify_region.return_value = "cell"
        tree.identify_column.return_value = "#2"
        connection = MagicMock()
        connection.__enter__.return_value = connection
        connection.execute.side_effect = [
            Mock(fetchall=Mock(return_value=[])),
            Mock(
                fetchall=Mock(
                    return_value=[
                        ("Framing",),
                        ("Drywall",),
                        ("Framing",),
                        (None,),
                    ]
                )
            ),
        ]
        self.app._open_populate_process_list_dialog = Mock()

        with patch(
            "materials_master_gui.psycopg.connect",
            return_value=connection,
        ):
            self.app._bluebeam_process_at_event(
                self.event,
                tree,
                "dsn",
                "job_test",
                "Example Job",
                ["source_row", "process", "region"],
            )

        self.app._open_populate_process_list_dialog.assert_called_once_with(
            "dsn",
            "job_test",
            "Example Job",
            ["Drywall", "Framing"],
        )

    def test_bluebeam_process_cell_ignores_blank_supp_process_rows(self) -> None:
        tree = Mock()
        tree.identify_region.return_value = "cell"
        tree.identify_column.return_value = "#2"
        connection = MagicMock()
        connection.__enter__.return_value = connection
        connection.execute.side_effect = [
            Mock(fetchall=Mock(return_value=[(None,), ("",), ("   ",)])),
            Mock(fetchall=Mock(return_value=[("Framing",)])),
        ]
        self.app._open_populate_process_list_dialog = Mock()

        with patch(
            "materials_master_gui.psycopg.connect",
            return_value=connection,
        ):
            self.app._bluebeam_process_at_event(
                self.event,
                tree,
                "dsn",
                "job_test",
                "Example Job",
                ["source_row", "process"],
            )

        self.app._open_populate_process_list_dialog.assert_called_once_with(
            "dsn",
            "job_test",
            "Example Job",
            ["Framing"],
        )

    def test_bluebeam_non_process_cell_does_not_open_process_list(self) -> None:
        tree = Mock()
        tree.identify_region.return_value = "cell"
        tree.identify_column.return_value = "#3"
        self.app._open_populate_process_list_dialog = Mock()

        self.app._bluebeam_process_at_event(
            self.event,
            tree,
            "dsn",
            "job_test",
            "Example Job",
            ["source_row", "process", "region"],
        )

        self.app._open_populate_process_list_dialog.assert_not_called()

    def test_bluebeam_process_cell_skips_populated_process_table(self) -> None:
        tree = Mock()
        tree.identify_region.return_value = "cell"
        tree.identify_column.return_value = "#2"
        connection = MagicMock()
        connection.__enter__.return_value = connection
        connection.execute.return_value.fetchall.return_value = [("Framing",)]
        self.app._open_populate_process_list_dialog = Mock()

        with patch(
            "materials_master_gui.psycopg.connect",
            return_value=connection,
        ):
            self.app._bluebeam_process_at_event(
                self.event,
                tree,
                "dsn",
                "job_test",
                "Example Job",
                ["source_row", "process"],
            )

        self.app._open_populate_process_list_dialog.assert_not_called()

    def test_bluebeam_region_cell_lists_unique_and_existing_regions(self) -> None:
        tree = Mock()
        tree.identify_region.return_value = "cell"
        tree.identify_column.return_value = "#3"
        connection = MagicMock()
        connection.__enter__.return_value = connection
        connection.execute.side_effect = [
            Mock(fetchall=Mock(return_value=[
                ("North",),
                ("South",),
                ("North",),
                (None,),
            ])),
            Mock(fetchall=Mock(return_value=[("North",), ("West",)])),
        ]
        self.app._open_populate_regions_dialog = Mock()

        with patch(
            "materials_master_gui.psycopg.connect",
            return_value=connection,
        ):
            self.app._bluebeam_takeoff_at_event(
                self.event,
                tree,
                "dsn",
                "job_test",
                "Example Job",
                ["source_row", "process", "region"],
            )

        self.app._open_populate_regions_dialog.assert_called_once_with(
            "dsn",
            "job_test",
            "Example Job",
            ["North", "South"],
            {"North", "West"},
        )

    def test_region_dialog_marks_existing_values_italic_and_inserts_only_new(self) -> None:
        dialog = MagicMock()
        tree = MagicMock()
        connection = MagicMock()
        connection.__enter__.return_value = connection
        connection.execute.side_effect = [
            Mock(),
            Mock(fetchall=Mock(return_value=[("North",)])),
            Mock(fetchone=Mock(return_value=(6,))),
        ]
        cursor = MagicMock()
        connection.cursor.return_value.__enter__.return_value = cursor
        buttons: list[dict[str, object]] = []
        labels: list[dict[str, object]] = []

        def capture_button(_parent: object, **options: object) -> Mock:
            buttons.append(options)
            return Mock()

        def capture_label(_parent: object, **options: object) -> Mock:
            labels.append(options)
            return Mock()

        self.app.root = Mock()
        self.app.status = Mock()
        self.app._show_job_tables = Mock()
        with (
            patch("materials_master_gui.tk.Toplevel", return_value=dialog),
            patch("materials_master_gui.ttk.Frame", return_value=MagicMock()),
            patch(
                "materials_master_gui.ttk.Label",
                side_effect=capture_label,
            ),
            patch("materials_master_gui.ttk.Treeview", return_value=tree),
            patch("materials_master_gui.ttk.Scrollbar", return_value=Mock()),
            patch(
                "materials_master_gui.ttk.Button",
                side_effect=capture_button,
            ),
            patch("materials_master_gui.psycopg.connect", return_value=connection),
        ):
            self.app._open_populate_regions_dialog(
                "dsn",
                "job_test",
                "Example Job",
                ["North", "South"],
                {"North"},
            )
            buttons[1]["command"]()

        self.assertEqual(
            tree.insert.call_args_list[0].kwargs["tags"],
            ("existing_region",),
        )
        self.assertEqual(tree.insert.call_args_list[1].kwargs["tags"], ())
        tree.tag_configure.assert_called_once_with(
            "existing_region",
            font=("Segoe UI", 9, "italic"),
        )
        note = next(label for label in labels if label.get("text") == "I already exist")
        self.assertEqual(note["font"], ("Segoe UI", 9, "italic"))
        self.assertEqual(
            list(cursor.executemany.call_args.args[1]),
            [(6, "South", None)],
        )
        self.app._show_job_tables.assert_called_once_with(
            "Example Job",
            "job_test",
        )

    def test_accepting_process_list_inserts_names_with_empty_properties(self) -> None:
        dialog = MagicMock()
        listbox = MagicMock()
        connection = MagicMock()
        connection.__enter__.return_value = connection
        connection.execute.side_effect = [
            Mock(),
            Mock(fetchall=Mock(return_value=[(None,), ("",)])),
            Mock(fetchone=Mock(return_value=(8,))),
        ]
        cursor = MagicMock()
        connection.cursor.return_value.__enter__.return_value = cursor
        buttons: list[dict[str, object]] = []

        def capture_button(_parent: object, **options: object) -> Mock:
            buttons.append(options)
            return Mock()

        self.app.root = Mock()
        self.app.status = Mock()
        self.app._show_job_tables = Mock()
        with (
            patch("materials_master_gui.tk.Toplevel", return_value=dialog),
            patch("materials_master_gui.ttk.Frame", return_value=MagicMock()),
            patch("materials_master_gui.ttk.Label", return_value=Mock()),
            patch("materials_master_gui.tk.Listbox", return_value=listbox),
            patch("materials_master_gui.ttk.Scrollbar", return_value=Mock()),
            patch(
                "materials_master_gui.ttk.Button",
                side_effect=capture_button,
            ),
            patch("materials_master_gui.psycopg.connect", return_value=connection),
        ):
            self.app._open_populate_process_list_dialog(
                "dsn",
                "job_test",
                "Example Job",
                ["Concrete", "Framing"],
            )
            buttons[1]["command"]()

        self.assertEqual(
            [call.args[1] for call in listbox.insert.call_args_list],
            ["Concrete", "Framing"],
        )
        self.assertEqual(
            list(cursor.executemany.call_args.args[1]),
            [(8, "Concrete"), (9, "Framing")],
        )
        self.app._show_job_tables.assert_called_once_with(
            "Example Job",
            "job_test",
        )

    def test_blank_use_list_double_click_opens_shared_add_form(self) -> None:
        tree = Mock()
        tree.identify_region.return_value = "nothing"
        tree.identify_row.return_value = ""
        self.app._open_new_use_dialog = Mock()
        self.app.root = Mock()

        self.app._use_table_at_event(
            self.event,
            tree,
            "dsn",
            "supp_uses",
            ["source_row", "process", "matl"],
            "job_test",
            "SuppUses",
            "source_row",
            {"process": ("supp_processes", "process")},
            {"source_row": "bigint", "process": "text", "matl": "text"},
        )

        self.app._open_new_use_dialog.assert_called_once()


class ProcessUsesTableTests(unittest.TestCase):
    def test_supplementary_processes_use_supplementary_uses_table(self) -> None:
        self.assertEqual(_uses_table_for_process("supp_processes"), "supp_uses")

    def test_master_processes_use_master_uses_table(self) -> None:
        self.assertEqual(_uses_table_for_process("processes"), "uses")


if __name__ == "__main__":
    unittest.main()
