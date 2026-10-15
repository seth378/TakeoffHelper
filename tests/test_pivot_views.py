import unittest

from pivot_views import (
    build_material_groups,
    build_time_groups,
    material_investigation_filters,
    material_list_to_rtf,
    time_investigation_filters,
)


class PivotViewTests(unittest.TestCase):
    def test_material_groups_sum_quantities_and_filter_by_region(self) -> None:
        rows = [
            ("North", "Drywall", "Board", "sheet", 4),
            ("South", "Drywall", "Board", "sheet", 3),
            ("North", "Framing", "Stud", "ea", 5),
        ]

        groups, total = build_material_groups(rows)

        self.assertEqual(total, 12)
        self.assertEqual(
            groups,
            [
                ("Drywall", [("Board", "sheet", 7.0)]),
                ("Framing", [("Stud", "ea", 5.0)]),
            ],
        )
        north_groups, north_total = build_material_groups(rows, "North")
        self.assertEqual(north_total, 9)
        self.assertEqual(
            north_groups,
            [
                ("Drywall", [("Board", "sheet", 4.0)]),
                ("Framing", [("Stud", "ea", 5.0)]),
            ],
        )
        code_groups, code_total = build_material_groups(
            rows,
            selected_code="Framing",
        )
        self.assertEqual(code_total, 5)
        self.assertEqual(
            code_groups,
            [("Framing", [("Stud", "ea", 5.0)])],
        )
        blank_code_groups, blank_code_total = build_material_groups(
            [
                ("North", None, "Unnamed code", "ea", 2),
                ("North", "", "Empty code", "ea", 3),
                ("North", "Framing", "Stud", "ea", 5),
            ],
            selected_code="(blank)",
        )
        self.assertEqual(blank_code_total, 5)
        self.assertEqual(
            blank_code_groups,
            [
                (
                    "(blank)",
                    [
                        ("Empty code", "ea", 3.0),
                        ("Unnamed code", "ea", 2.0),
                    ],
                )
            ],
        )

    def test_material_rtf_is_formatted_and_escapes_special_characters(self) -> None:
        rtf = material_list_to_rtf(
            "Materials {East}",
            [
                (0, "Framing", "", "", True),
                (1, "2x4 \\ Stud", "ea", "4", False),
                (0, "Grand Total", "", "4", True),
                (1, "Café", "ea", "1", False),
            ],
        )

        self.assertTrue(rtf.startswith("{\\rtf1\\ansi"))
        self.assertIn("Materials \\{East\\}", rtf)
        self.assertIn("2x4 \\\\ Stud", rtf)
        self.assertIn("\\li360", rtf)
        self.assertIn("\\cellx10000", rtf)
        self.assertIn("\\u233?", rtf)
        self.assertTrue(rtf.endswith("}"))

    def test_time_groups_include_region_and_grand_totals(self) -> None:
        groups, area, hours = build_time_groups(
            [
                ("North", "Framing", 12, 2.5),
                ("North", "Framing", 8, 1.5),
                ("North", "Drywall", 10, 2),
                ("South", "Framing", 4, 1),
            ]
        )

        self.assertEqual(area, 34)
        self.assertEqual(hours, 7)
        self.assertEqual(
            groups,
            [
                (
                    "North",
                    30,
                    6,
                    [("Drywall", 10, 2), ("Framing", 20, 4)],
                ),
                ("South", 4, 1, [("Framing", 4, 1)]),
            ],
        )

    def test_investigation_filters_follow_pivot_scope(self) -> None:
        self.assertEqual(
            material_investigation_filters("(All)", "Drywall", "Board", "sheet"),
            (
                ("allprocesses_code", "Drywall"),
                ("to_name", "Board"),
                ("materials1_desc", "sheet"),
            ),
        )
        self.assertEqual(
            material_investigation_filters("(blank)", "(blank)"),
            (("_1_1_region", None), ("allprocesses_code", None)),
        )
        self.assertEqual(
            material_investigation_filters("(All)", selected_code="Framing"),
            (("allprocesses_code", "Framing"),),
        )
        self.assertEqual(
            material_investigation_filters("(All)", selected_code="(blank)"),
            (("allprocesses_code", None),),
        )
        self.assertEqual(
            time_investigation_filters("North", "Framing"),
            (("_1_1_1_region", "North"), ("code", "Framing")),
        )
        self.assertEqual(
            time_investigation_filters("(blank)", "(blank)"),
            (("_1_1_1_region", None), ("code", None)),
        )


if __name__ == "__main__":
    unittest.main()
