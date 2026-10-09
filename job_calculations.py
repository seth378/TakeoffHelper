"""Recreate the job workbook's material, time, and Buildertrend queries."""

from __future__ import annotations

import math
from collections import defaultdict
from collections.abc import Iterable, Mapping, Sequence
from typing import Any


Record = Mapping[str, Any]

TIME_CALCULATOR_COLUMNS = (
    "1.1.1.Region",
    "1.1.1.Height",
    "1.1.1.Area",
    "1.1.1.Length",
    "1.1.1.Step",
    "1.1.Process",
    "1.1.2.Step",
    "1.2.Process",
    "Price/Meas",
    "Code",
    "Measure/Hour",
    "AreaCount",
    "AreaCountDivisor",
    "CountTheseAreas",
    "Hours",
    "BuyoutCalcHours",
    "Regions.SuperRegion",
    "Cost",
)

MATERIAL_TAKEOFF_COLUMNS = (
    "1.1.Region",
    "AllProcesses.Code",
    "m.Material",
    "m.Length",
    "to.QuantityInitial",
    "to.Cost",
    "to.Length",
    "to.Quantity",
    "Materials1.Desc",
    "Materials1.Name",
    "Material",
    "Specification",
    "to.Name",
)

BT_ESTIMATE_COLUMNS = (
    "Title",
    "Description",
    "Parent Group",
    "Parent Group Description",
    "Subgroup",
    "Subgroup Description",
    "Cost Code",
    "Quantity",
    "Unit",
    "Unit Cost",
    "Cost Type",
    "Total Cost",
    "Internal Notes",
    "Markup",
    "Markup Type",
    "Line Item Type",
    "Tax",
)

_BT_BLANK_COLUMNS = {
    "Description": None,
    "Parent Group Description": None,
    "Subgroup Description": None,
    "Total Cost": None,
    "Internal Notes": None,
    "Line Item Type": None,
    "Tax": None,
}


def calculate_job_outputs(
    bluebeam_rows: Sequence[Record],
    supp_processes: Sequence[Record],
    supp_uses: Sequence[Record],
    regions: Sequence[Record],
    specifications: Sequence[Record],
    master_tables: Mapping[str, Sequence[Record]],
) -> dict[str, tuple[tuple[str, ...], list[dict[str, Any]]]]:
    """Calculate the three output tables from the workbook's source tables."""
    steps, processes, uses, materials = _prepare_inputs(
        bluebeam_rows,
        supp_processes,
        supp_uses,
        master_tables,
    )
    time_rows = _time_calculator(steps, processes, uses, regions)
    material_rows = _material_takeoff(
        steps,
        processes,
        uses,
        materials,
        master_tables["stock_sizes"],
        specifications,
    )
    estimate_rows = _bt_estimate(
        time_rows,
        material_rows,
        regions,
        master_tables["scopes_and_codes"],
    )
    return {
        "time_calculator": (TIME_CALCULATOR_COLUMNS, time_rows),
        "material_takeoff": (MATERIAL_TAKEOFF_COLUMNS, material_rows),
        "bt_estimate": (BT_ESTIMATE_COLUMNS, estimate_rows),
    }


def _prepare_inputs(
    bluebeam_rows: Sequence[Record],
    supp_processes: Sequence[Record],
    supp_uses: Sequence[Record],
    master_tables: Mapping[str, Sequence[Record]],
) -> tuple[
    list[dict[str, Any]],
    dict[Any, list[dict[str, Any]]],
    dict[Any, list[dict[str, Any]]],
    dict[Any, dict[str, Any]],
]:
    master_processes = master_tables["processes"]
    master_uses = master_tables["uses"]
    master_materials = master_tables["materials"]
    material_process_tables = {
        row["name"]: row["table_name"]
        for row in master_tables["material_process_lookup"]
    }
    for source in supp_processes:
        process_name = source.get("process")
        if process_name is None:
            continue
        if process_name in material_process_tables:
            raise ValueError(
                f"The value {process_name!r} appears in both "
                f"{material_process_tables[process_name]} and supp_processes; "
                "Uses.Material must identify exactly one source table."
            )
        material_process_tables[process_name] = "supp_processes"

    processes_by_name: dict[Any, list[dict[str, Any]]] = defaultdict(list)
    for source in (*supp_processes, *master_processes):
        process = source.get("process")
        processes_by_name[process].append(
            {
                "process": process,
                "price_per_meas": _number(
                    source.get("price_per_meas", source.get("price_meas"))
                ),
                "code": source.get("code"),
                "buyout_metric": source.get("buyout_metric"),
                "measure_per_hour": _number(
                    source.get("measure_per_hour", source.get("measure_hour"))
                ),
                "area_count": _number(
                    source.get("area_count", source.get("areacount"))
                ),
            }
        )

    uses_by_process: dict[Any, list[dict[str, Any]]] = defaultdict(list)
    for source in master_uses:
        if _is_blank_use(source):
            continue
        uses_by_process[source.get("process")].append(
            {
                "process": source.get("process"),
                "matl": source.get("material"),
                "matl_table": material_process_tables.get(source.get("material")),
                "mult": _number(source.get("multiplier")),
                "metric": source.get("metric"),
            }
        )
    for source in supp_uses:
        if _is_blank_use(source):
            continue
        uses_by_process[source.get("process")].append(
            {
                "process": source.get("process"),
                "matl": source.get("matl"),
                "matl_table": material_process_tables.get(source.get("matl")),
                "mult": _number(source.get("mult")),
                "metric": source.get("metric"),
            }
        )

    materials_by_name = {
        source.get("material"): {
            "material": source.get("material"),
            "multiplier": _number(source.get("multiplier")),
            "description": source.get("description"),
            "name": source.get("name"),
            "properties": source.get("properties"),
            "cost_per_measure": _number(source.get("cost_per_measure")),
        }
        for source in master_materials
    }

    steps: list[dict[str, Any]] = []
    for source in bluebeam_rows:
        subject = source.get("subject")
        if subject == "Polylength Measurement":
            area = source.get("wall_area")
        elif subject == "Area Measurement":
            area = source.get("area")
        elif subject == "Count Measurement":
            area = source.get("depth")
        else:
            area = None
        length = (
            source.get("measurement")
            if subject == "Count Measurement"
            else source.get("length")
        )
        process = source.get("process", source.get("label"))
        steps.append(
            {
                "region": source.get("region", source.get("layer")),
                "subject": subject,
                "step": len(steps),
                "process": process,
                "length": _number(length),
                "height": _number(source.get("depth")),
                "area": _number(area),
                "process_matches": processes_by_name.get(process, [None]),
            }
        )
    return steps, processes_by_name, uses_by_process, materials_by_name


def _time_calculator(
    steps: Sequence[Record],
    processes: Mapping[Any, Sequence[Record]],
    uses: Mapping[Any, Sequence[Record]],
    regions: Sequence[Record],
) -> list[dict[str, Any]]:
    expanded: list[dict[str, Any]] = []
    for step in steps:
        first_uses = uses.get(step["process"], [None])
        for first_use in first_uses:
            indexed_step = len(expanded)
            nested_process = first_use.get("matl") if first_use else None
            second_uses = (
                uses.get(nested_process, [None])
                if first_use
                and first_use.get("matl_table") in {"processes", "supp_processes"}
                else [None]
            )
            for second_use in second_uses:
                process = (
                    second_use.get("process")
                    if second_use is not None
                    else None
                )
                if process is None:
                    process = step["process"]
                for process_info in processes.get(process, [None]):
                    expanded.append(
                        {
                            "region": step["region"],
                            "height": step["height"],
                            "area": step["area"],
                            "length": step["length"],
                            "step": step["step"],
                            "original_process": step["process"],
                            "indexed_step": indexed_step,
                            "process": process,
                            "price_per_meas": (
                                process_info.get("price_per_meas")
                                if process_info
                                else None
                            ),
                            "code": process_info.get("code") if process_info else None,
                            "measure_per_hour": (
                                process_info.get("measure_per_hour")
                                if process_info
                                else None
                            ),
                            "area_count": (
                                process_info.get("area_count")
                                if process_info
                                else None
                            ),
                        }
                    )

    divisors: dict[tuple[Any, Any, Any], int] = defaultdict(int)
    for row in expanded:
        key = (row["step"], row["process"], row["area_count"])
        divisors[key] += 1

    region_rows = _index_records(regions, "region")
    output: list[dict[str, Any]] = []
    for row in expanded:
        area_count = row["area_count"]
        divisor = divisors[(row["step"], row["process"], area_count)]
        count_areas = _divide(
            _multiply(row["area"], area_count),
            divisor,
            "TimeCalculator CountTheseAreas",
        )
        hours = _divide(
            count_areas,
            row["measure_per_hour"],
            f"TimeCalculator Hours for process {row['process']!r}",
        )
        cost = _multiply(row["price_per_meas"], row["measure_per_hour"], hours)
        time_output = {
            "1.1.1.Region": row["region"],
            "1.1.1.Height": row["height"],
            "1.1.1.Area": row["area"],
            "1.1.1.Length": row["length"],
            "1.1.1.Step": row["step"],
            "1.1.Process": row["original_process"],
            "1.1.2.Step": row["indexed_step"],
            "1.2.Process": row["process"],
            "Price/Meas": row["price_per_meas"],
            "Code": row["code"],
            "Measure/Hour": row["measure_per_hour"],
            "AreaCount": area_count,
            "AreaCountDivisor": divisor,
            "CountTheseAreas": count_areas,
            "Hours": hours,
            "BuyoutCalcHours": _multiply(count_areas, row["price_per_meas"]),
            "Cost": cost,
        }
        for region in _matches(region_rows, row["region"]):
            output.append(
                {
                    **time_output,
                    "Regions.SuperRegion": (
                        region.get("superregion") if region else None
                    ),
                }
            )
    return output


def _material_takeoff(
    steps: Sequence[Record],
    processes: Mapping[Any, Sequence[Record]],
    uses: Mapping[Any, Sequence[Record]],
    materials: Mapping[Any, Record],
    stock_sizes: Sequence[Record],
    specifications: Sequence[Record],
) -> list[dict[str, Any]]:
    grouped: dict[tuple[Any, Any, Any, Any], dict[str, Any]] = {}
    for step in steps:
        first_uses = uses.get(step["process"], [None])
        for first_use in first_uses:
            first_material = first_use.get("matl") if first_use else None
            second_uses = (
                uses.get(first_material, [None])
                if first_use
                and first_use.get("matl_table") in {"processes", "supp_processes"}
                else [None]
            )
            for second_use in second_uses:
                second_material = second_use.get("matl") if second_use else None
                material_name = (
                    second_material
                    if second_material is not None
                    else first_material
                )
                if material_name not in materials:
                    continue

                use_multiplier = (
                    first_use.get("mult") if first_use is not None else None
                )
                if second_use is not None and second_use.get("mult") is not None:
                    use_multiplier = _multiply(
                        second_use.get("mult"), use_multiplier
                    )
                use_metric = (
                    second_use.get("metric")
                    if second_use is not None
                    and second_use.get("metric") is not None
                    else first_use.get("metric") if first_use is not None else None
                )
                material = materials[material_name]
                material_length = _material_length(material, use_metric, step)
                quantity = _material_quantity(
                    material,
                    use_multiplier,
                    use_metric,
                    step,
                )
                cost = _multiply(material.get("cost_per_measure"), quantity)
                if material_length is not None:
                    cost = _multiply(cost, material_length)

                process_name = (
                    first_material
                    if second_material is not None
                    else step["process"]
                )
                for process in processes.get(process_name, [None]):
                    code = process.get("code") if process else None
                    key = (
                        step["region"],
                        code,
                        material_name,
                        material_length,
                    )
                    aggregate = grouped.setdefault(
                        key,
                        {"quantities": [], "costs": []},
                    )
                    aggregate["quantities"].append(quantity)
                    aggregate["costs"].append(cost)

    stock_lengths = [
        _number(row.get("stock_stud_length")) for row in stock_sizes
    ]
    material_specs = _index_records(specifications, "material")
    output: list[dict[str, Any]] = []
    for (region, code, material_name, material_length), aggregate in grouped.items():
        initial_quantity = _sum(aggregate["quantities"])
        total_cost = _sum(aggregate["costs"])
        takeoff_length = _takeoff_length(material_length, stock_lengths)
        quantity = _takeoff_quantity(
            initial_quantity,
            takeoff_length,
            material_length,
        )
        if quantity is not None:
            quantity = math.ceil(quantity)
        material = materials[material_name]
        for specification in _matches(material_specs, material_name):
            specification_name = (
                specification.get("specification") if specification else None
            )
            name = _takeoff_name(
                specification_name,
                material.get("name"),
                material_name,
                takeoff_length,
            )
            if name is None:
                continue
            output.append(
                {
                    "1.1.Region": region,
                    "AllProcesses.Code": code,
                    "m.Material": material_name,
                    "m.Length": material_length,
                    "to.QuantityInitial": initial_quantity,
                    "to.Cost": total_cost,
                    "to.Length": takeoff_length,
                    "to.Quantity": quantity,
                    "Materials1.Desc": material.get("description"),
                    "Materials1.Name": material.get("name"),
                    "Material": (
                        specification.get("material")
                        if specification is not None
                        else None
                    ),
                    "Specification": specification_name,
                    "to.Name": name,
                }
            )
    return sorted(
        output,
        key=lambda row: (
            row["m.Material"] is not None,
            row["m.Material"] or "",
            row["m.Length"] is not None,
            row["m.Length"] if row["m.Length"] is not None else 0,
        ),
        reverse=True,
    )


def _bt_estimate(
    time_rows: Sequence[Record],
    material_rows: Sequence[Record],
    regions: Sequence[Record],
    scopes_and_codes: Sequence[Record],
) -> list[dict[str, Any]]:
    region_rows = _index_records(regions, "region")
    csi_rows = _index_records(scopes_and_codes, "scope")

    time_groups: dict[tuple[Any, Any], dict[str, list[Any]]] = {}
    for row in time_rows:
        key = (row["1.1.1.Region"], row["Code"])
        group = time_groups.setdefault(key, {"areas": [], "hours": []})
        group["areas"].append(row["CountTheseAreas"])
        group["hours"].append(row["Hours"])

    estimate: list[dict[str, Any]] = []
    for (region, code), totals in time_groups.items():
        quantity = _sum(totals["areas"])
        hours = _sum(totals["hours"])
        for scope in _matches(csi_rows, code):
            for region_info in _matches(region_rows, region):
                time_group = {
                    "Title": _join_text(region, code, "Labor"),
                    "Parent Group": (
                        region_info.get("superregion") if region_info else None
                    ),
                    "Subgroup": region,
                    "Cost Code": (
                        scope.get("budget_code_labor") if scope else None
                    ),
                    "Quantity": quantity,
                    "Unit": "sf",
                    "Unit Cost": _divide(
                        _multiply(hours, 45),
                        quantity,
                        f"TimeGroups unit cost for {region!r}, {code!r}",
                    ),
                    "Cost Type": "Labor",
                    "Markup": _number(scope.get("markup_labor")) if scope else None,
                    "Markup Type": (
                        scope.get("markup_type_labor") if scope else None
                    ),
                    "Code": code,
                    "Hours": hours,
                }
                estimate.append(_bt_row(time_group))

                supervision = {
                    **time_group,
                    "Title": _join_text(region, code, "Supervision"),
                    "Cost Code": "1003 Project Supervision",
                    "Quantity": hours,
                    "Unit": "hr",
                    "Unit Cost": 60,
                }
                estimate.append(_bt_row(supervision))

    material_groups: dict[tuple[Any, Any], list[Any]] = {}
    for row in material_rows:
        key = (row["1.1.Region"], row["AllProcesses.Code"])
        material_groups.setdefault(key, []).append(row["to.Cost"])

    for (region, code), costs in material_groups.items():
        total_cost = _sum(costs)
        for scope in _matches(csi_rows, code):
            for region_info in _matches(region_rows, region):
                estimate.append(
                    _bt_row(
                        {
                            "Title": _join_text(region, code, "Material"),
                            "Parent Group": (
                                region_info.get("superregion")
                                if region_info
                                else None
                            ),
                            "Subgroup": region,
                            "Cost Code": (
                                scope.get("budget_code_material") if scope else None
                            ),
                            "Quantity": 1,
                            "Unit": "ea",
                            "Unit Cost": total_cost,
                            "Cost Type": "Material",
                            "Markup": (
                                _number(scope.get("markup_material"))
                                if scope
                                else None
                            ),
                            "Markup Type": (
                                scope.get("markup_type_material")
                                if scope
                                else None
                            ),
                        }
                    )
                )

    return sorted(
        estimate,
        key=lambda row: (
            row["Parent Group"] is not None,
            row["Parent Group"] or "",
            row["Subgroup"] is not None,
            row["Subgroup"] or "",
            row["Cost Code"] is not None,
            row["Cost Code"] or "",
        ),
        reverse=True,
    )


def _bt_row(fields: Mapping[str, Any]) -> dict[str, Any]:
    return {**_BT_BLANK_COLUMNS, **fields}


def _material_length(
    material: Record,
    metric: Any,
    step: Record,
) -> float | None:
    if material.get("properties") != "Length":
        return None
    if metric in {"Length+Height", "#+Height"}:
        return step["height"]
    if metric == "#+Length":
        return step["length"]
    if metric == "Length":
        return material.get("multiplier")
    return 1.0


def _material_quantity(
    material: Record,
    use_multiplier: float | None,
    metric: Any,
    step: Record,
) -> float | None:
    properties = material.get("properties")
    multiplier = 1 if properties == "Length" else material.get("multiplier")
    count = step["length"] if step["subject"] == "Count Measurement" else 1
    #if step["region"] == "Trusses": #DEBUG
    #    breakpoint()  #DEBUG
   
    if metric == "Area":





        return _divide(
            _multiply(use_multiplier, step["area"], count),
            multiplier,
            "Material quantity for Area",
        )
    if metric == "Length":
        return _divide(
            _multiply(use_multiplier, step["length"], count),
            multiplier,
            "Material quantity for Length",
        )
    if metric == "Length+Height":
        return _multiply(use_multiplier, step["length"], count)
    if metric == "#+Height":
        return _divide(
            _multiply(use_multiplier, count),
            multiplier,
            "Material quantity for #+Height",
        )
    if metric == "#+Length":
        return _divide(
            _multiply(use_multiplier, count),
            multiplier,
            "Material quantity for #+Length",
        )
    if metric == "#+Length+Height":
        divisions = _integer_divide(
            step["height"],
            use_multiplier,
            "Material quantity for #+Length+Height",
        )
        return _divide(
            _multiply(divisions, step["length"]),
            multiplier,
            "Material quantity for #+Length+Height",
        )
    return 0.0


def _takeoff_length(
    material_length: float | None,
    stock_lengths: Sequence[float | None],
) -> float | None:
    if material_length is None:
        return None
    if material_length < 7 and material_length != 0:
        available = [length for length in stock_lengths if length is not None]
        if not available:
            raise ValueError(
                "A material requires a cut length, but no stock stud lengths "
                "are configured in Materials Master."
            )
        return min(available, key=lambda length: length % material_length)
    return float(math.ceil(material_length / 2) * 2)


def _takeoff_quantity(
    initial_quantity: float | None,
    takeoff_length: float | None,
    material_length: float | None,
) -> float | None:
    if takeoff_length == material_length:
        return initial_quantity
    count_per_stock = _integer_divide(
        takeoff_length,
        material_length,
        "Material takeoff stock length",
    )
    return _divide(
        initial_quantity,
        count_per_stock,
        "Material takeoff quantity",
    )


def _takeoff_name(
    specification: Any,
    material_name: Any,
    material: Any,
    length: float | None,
) -> str | None:
    base = specification if specification is not None else material_name
    if base is None:
        base = material
    if base is None:
        return None
    suffix = f" {_format_number(length)} '" if length is not None else ""
    return f"{base}{suffix}"


def _index_records(
    records: Sequence[Record],
    key: str,
) -> dict[Any, list[Record]]:
    indexed: dict[Any, list[Record]] = defaultdict(list)
    for record in records:
        indexed[record.get(key)].append(record)
    return indexed


def _matches(
    indexed: Mapping[Any, Sequence[Record]],
    key: Any,
) -> Sequence[Record | None]:
    return indexed.get(key, [None])


def _is_blank_use(source: Record) -> bool:
    return all(
        value is None or value == "" or value == "0" or value == 0
        for value in source.values()
    )


def _number(value: Any) -> float | None:
    if value is None:
        return None
    if isinstance(value, bool):
        raise ValueError(f"Expected a numeric value, found {value!r}.")
    try:
        return float(value)
    except (TypeError, ValueError) as exc:
        raise ValueError(f"Expected a numeric value, found {value!r}.") from exc


def _sum(values: Iterable[float | None]) -> float | None:
    present = [value for value in values if value is not None]
    return sum(present) if present else None


def _multiply(*values: float | int | None) -> float | None:
    if any(value is None for value in values):
        return None
    result = 1.0
    for value in values:
        result *= value
    return result


def _divide(
    numerator: float | int | None,
    denominator: float | int | None,
    context: str,
) -> float | None:
    if numerator is None or denominator is None:
        return None
    if denominator == 0:
        raise ValueError(f"Cannot divide by zero while calculating {context}.")
    return numerator / denominator


def _integer_divide(
    numerator: float | int | None,
    denominator: float | int | None,
    context: str,
) -> int | None:
    if numerator is None or denominator is None:
        return None
    if denominator == 0:
        raise ValueError(f"Cannot divide by zero while calculating {context}.")
    return math.floor(numerator / denominator)


def _join_text(*values: Any) -> str | None:
    if any(value is None for value in values):
        return None
    return " ".join(str(value) for value in values)


def _format_number(value: float) -> str:
    return format(value, ".15g")
