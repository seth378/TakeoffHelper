"""Group calculated job rows into spreadsheet-style pivot summaries."""

from __future__ import annotations

from collections import defaultdict
from collections.abc import Sequence
from typing import Any


MaterialItem = tuple[str, str, float]
MaterialGroup = tuple[str, list[MaterialItem]]
TimeCodeGroup = tuple[str, float, float]
TimeRegionGroup = tuple[str, float, float, list[TimeCodeGroup]]


def build_material_groups(
    rows: Sequence[Sequence[Any]],
    selected_region: str = "(All)",
    selected_code: str = "(All)",
) -> tuple[list[MaterialGroup], float]:
    grouped: dict[str, dict[tuple[str, str], float]] = defaultdict(
        lambda: defaultdict(float)
    )
    for region, code, name, unit, quantity in rows:
        if not (
            selected_region == "(All)"
            or (region is None and selected_region == "(blank)")
            or region == selected_region
        ):
            continue
        category = code or "(blank)"
        if selected_code != "(All)" and category != selected_code:
            continue
        grouped[category][(name or "(blank)", unit or "")] += (
            float(quantity) if quantity is not None else 0.0
        )

    material_groups: list[MaterialGroup] = []
    grand_total = 0.0
    for category in sorted(grouped, key=str.casefold):
        items = [
            (name, unit, quantity)
            for (name, unit), quantity in sorted(
                grouped[category].items(),
                key=lambda item: (
                    item[0][0].casefold(),
                    item[0][1].casefold(),
                ),
            )
        ]
        material_groups.append((category, items))
        grand_total += sum(item[2] for item in items)
    return material_groups, grand_total


def material_list_to_rtf(
    title: str,
    rows: Sequence[tuple[int, str, str, str, bool]],
) -> str:
    def escape(value: str) -> str:
        escaped: list[str] = []
        for character in value:
            codepoint = ord(character)
            if character in {"\\", "{", "}"}:
                escaped.append("\\" + character)
            elif character == "\t":
                escaped.append("\\tab ")
            elif codepoint < 32 or codepoint > 126:
                encoded = character.encode("utf-16-le")
                for index in range(0, len(encoded), 2):
                    unit = int.from_bytes(encoded[index : index + 2], "little")
                    signed_unit = unit if unit < 0x8000 else unit - 0x10000
                    escaped.append(f"\\u{signed_unit}?")
            else:
                escaped.append(character)
        return "".join(escaped)

    def table_row(
        label: str,
        unit: str,
        quantity: str,
        *,
        bold: bool = False,
        indent: bool = False,
    ) -> str:
        emphasis = "\\b " if bold else ""
        ending = "\\b0 " if bold else ""
        indentation = "\\li360 " if indent else ""
        return (
            "\\trowd\\trgaph108\\trleft0"
            "\\cellx6500\\cellx8000\\cellx10000 "
            f"\\pard\\intbl {indentation}{emphasis}{escape(label)}{ending}\\cell "
            f"\\pard\\intbl {emphasis}{escape(unit)}{ending}\\cell "
            f"\\pard\\intbl\\qr {emphasis}{escape(quantity)}{ending}\\cell "
            "\\row\n"
        )

    output = [
        "{\\rtf1\\ansi\\deff0",
        "{\\fonttbl{\\f0 Segoe UI;}}",
        "\\f0\\fs30\\b ",
        escape(title),
        "\\b0\\fs20\\par\n",
        table_row("Material", "Unit", "Count", bold=True),
    ]
    output.extend(
        table_row(
            label,
            unit,
            quantity,
            bold=bold,
            indent=level > 0,
        )
        for level, label, unit, quantity, bold in rows
    )
    output.append("}")
    return "".join(output)


def build_time_groups(
    rows: Sequence[Sequence[Any]],
) -> tuple[list[TimeRegionGroup], float, float]:
    grouped: dict[str, dict[str, list[float]]] = defaultdict(
        lambda: defaultdict(lambda: [0.0, 0.0])
    )
    for region, code, area, hours in rows:
        totals = grouped[region or "(blank)"][code or "(blank)"]
        totals[0] += float(area) if area is not None else 0.0
        totals[1] += float(hours) if hours is not None else 0.0

    time_groups: list[TimeRegionGroup] = []
    grand_area = 0.0
    grand_hours = 0.0
    for region in sorted(grouped, key=str.casefold):
        codes = [
            (code, totals[0], totals[1])
            for code, totals in sorted(
                grouped[region].items(),
                key=lambda item: item[0].casefold(),
            )
        ]
        region_area = sum(code[1] for code in codes)
        region_hours = sum(code[2] for code in codes)
        time_groups.append((region, region_area, region_hours, codes))
        grand_area += region_area
        grand_hours += region_hours
    return time_groups, grand_area, grand_hours


def material_investigation_filters(
    selected_region: str,
    category: str | None = None,
    name: str | None = None,
    unit: str | None = None,
    selected_code: str = "(All)",
) -> tuple[tuple[str, Any], ...]:
    filters: list[tuple[str, Any]] = []
    if selected_region != "(All)":
        filters.append(
            ("_1_1_region", None if selected_region == "(blank)" else selected_region)
        )
    if category is not None:
        filters.append(
            ("allprocesses_code", None if category == "(blank)" else category)
        )
    if name is not None:
        filters.append(("to_name", None if name == "(blank)" else name))
    if unit is not None:
        filters.append(("materials1_desc", unit or None))
    if category is None and selected_code != "(All)":
        filters.append(
            ("allprocesses_code", None if selected_code == "(blank)" else selected_code)
        )
    return tuple(filters)


def time_investigation_filters(
    region: str | None = None,
    code: str | None = None,
) -> tuple[tuple[str, Any], ...]:
    filters: list[tuple[str, Any]] = []
    if region is not None:
        filters.append(
            ("_1_1_1_region", None if region == "(blank)" else region)
        )
    if code is not None:
        filters.append(("code", None if code == "(blank)" else code))
    return tuple(filters)
