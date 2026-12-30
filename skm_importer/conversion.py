from collections import defaultdict
from decimal import Decimal, InvalidOperation
import logging
from pathlib import Path
import re
from typing import Any, Literal

import openpyxl  # pyright: ignore[reportMissingModuleSource]

from .rpt_schema import SECTION_DEFAULTS, SECTION_FIELDS


_CIRCULAR_MILS_BY_AWG = {
    "30": 100,
    "28": 160,
    "26": 250,
    "24": 404,
    "22": 642,
    "20": 1020,
    "18": 1620,
    "16": 2580,
    "14": 4110,
    "13": 5180,
    "12": 6530,
    "11": 8230,
    "10": 10380,
    "9": 13090,
    "8": 16510,
    "7": 20820,
    "6": 26240,
    "5": 33090,
    "4": 41740,
    "3": 52620,
    "2": 66360,
    "1": 83690,
    "0": 105600,
    "00": 133100,
    "000": 167800,
    "0000": 211600,
    "1/0": 105600,
    "2/0": 133100,
    "3/0": 167800,
    "4/0": 211600,
}
_ASSUMED_TRANSFORMER_SIZES_KVA = tuple(
    Decimal(value)
    for value in (
        "5", "7.5", "15", "25", "30", "37.5", "45", "50", "75", "100",
        "112.5", "150", "167", "225", "300", "500", "750", "1000",
        "1500", "2000", "2500", "3000", "5000",
    )
)
_DISTRIBUTION_TRANSFORMER_X_OVER_R = "3.1562"
_INFINITE_BUS_UTILITY_FIELDS = {
    "Init Voltage": "1.000",
    "Init VoltageAngle": "0.00",
    "SC Contribution Unit": "1",
    "SC Contribution 3P": "999999.9",
    "SC Contribution SLG": "333333.3",
    "SC Contribution Type": "0",
    "X/R 3P": "9999.000",
    "X/R SLG": "9999.000",
    "Rated MVA": "100.00",
    "Rated Voltage": "0",
    "RPos PU": "0.000000",
    "XPos PU": "0.000100",
    "RZero PU": "0.000000",
    "XZero PU": "0.000100",
}


def build_records(
    workbook_path: str | Path,
    logger: logging.Logger | None = None,
    infinite_bus: bool = False,
) -> tuple[dict[str, list[tuple[str, ...]]], tuple[str, ...]]:
    path = Path(workbook_path)
    log = logger or logging.getLogger(__name__)
    log.info("Opening workbook for SKM conversion: %s", path)
    if path.suffix.lower() not in {".xlsx", ".xlsm"}:
        log.error("Unsupported input extension: %s", path.suffix)
        raise ValueError("Generating SKM reports requires an .xlsx or .xlsm workbook.")
    if not path.is_file():
        log.error("Input workbook does not exist: %s", path)
        raise FileNotFoundError(f"Workbook not found: {path}")

    workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        log.info("Workbook opened; sheets: %s", workbook.sheetnames)
        if "FIELD CABLEOCP" not in workbook.sheetnames:
            log.error("Required sheet FIELD CABLEOCP was not found")
            raise ValueError("The workbook is missing the FIELD CABLEOCP sheet.")

        records: dict[str, list[tuple[str, ...]]] = defaultdict(list)
        warnings: list[str] = []
        log.info("Converting transformer survey rows")
        transformer_sides = _transformers(workbook, records, warnings, log)
        buses: dict[str, dict[str, str]] = {}
        generator_buses = _generators(workbook, records, buses, warnings, log)
        log.info("Converting bus duct survey rows")
        bus_duct_data = _bus_ducts(workbook, buses, warnings, log)
        utilities: dict[str, tuple[str, str]] = {}
        utility_service_rows: dict[str, list[tuple[str, str, bool, str]]] = defaultdict(list)
        main_ocp_by_bus: dict[str, list[str]] = defaultdict(list)
        cable_names: set[str] = set()
        device_names: set[str] = set()
        cable_indexes: dict[str, int] = {}
        incoming_cables: dict[str, str] = {}
        ats_groups: dict[str, dict[str, str]] = {}
        direct_connections: list[tuple[str, str, str]] = []
        sheet = workbook["FIELD CABLEOCP"]

        riser_plug_rows: dict[str, list[int]] = defaultdict(list)
        riser_segment_by_row: dict[int, str] = {}
        riser_first_segment_lengths: dict[str, Decimal] = {}
        bp_node_by_row: dict[int, str] = {}
        bp_occurrence_by_row: dict[int, int] = {}
        bp_occurrences: dict[str, int] = defaultdict(int)
        for row_number, values in enumerate(sheet.iter_rows(min_row=6, values_only=True), start=6):
            source_type, source_label = _text(_cell(values, 1)), _text(_cell(values, 2))
            load_type, load_label = _text(_cell(values, 3)), _text(_cell(values, 4))
            if source_type.upper() != "BUS RISER" or load_type.upper() != "BP":
                continue
            riser_name = _node_name(source_type, source_label)
            riser_plug_rows[riser_name].append(row_number)
            riser_segment_by_row[row_number] = riser_name
            bp_node = _node_name(load_type, load_label)
            bp_occurrences[bp_node.casefold()] += 1
            occurrence = bp_occurrences[bp_node.casefold()]
            bp_occurrence_by_row[row_number] = occurrence
            bp_node_by_row[row_number] = (
                bp_node if occurrence == 1 else f"{bp_node} - {occurrence}"
            )
            if occurrence > 1:
                _warn(
                    warnings,
                    f"FIELD CABLEOCP row {row_number}: duplicate bus plug ID {load_label}; "
                    f"kept as {bp_node_by_row[row_number]}.",
                    log,
                )

        for riser_name, row_numbers in riser_plug_rows.items():
            riser_data = bus_duct_data.get(riser_name)
            riser_length = _decimal_value(riser_data.get("length") if riser_data else "")
            if riser_length is None:
                _warn(
                    warnings,
                    f"{riser_name}: BUS DUCT length is missing or invalid; "
                    "bus-riser segments were not generated.",
                    log,
                )
                continue
            if _decimal_value(riser_data.get("ampacity") if riser_data else "") is None:
                _warn(
                    warnings,
                    f"{riser_name}: BUS DUCT ampacity is missing or invalid; "
                    "bus-riser segments were not generated.",
                    log,
                )
                continue
            first_segment_length = riser_length - Decimal("0.1") * (len(row_numbers) - 1)
            if first_segment_length < 0:
                _warn(
                    warnings,
                    f"{riser_name}: {len(row_numbers)} bus plugs require more 0.1 ft "
                    f"segments than its {riser_length} ft length allows; "
                    "bus-riser segments were not generated.",
                    log,
                )
                continue
            riser_first_segment_lengths[riser_name] = first_segment_length
            for segment_number, row_number in enumerate(row_numbers[1:], start=1):
                riser_segment_by_row[row_number] = f"{riser_name} - {segment_number}"

        bp_node_by_label: dict[str, str] = {}
        bp_occurrence_by_label: dict[str, int] = {}
        for row_number, values in enumerate(sheet.iter_rows(min_row=6, values_only=True), start=6):
            source_type, source_label = _text(_cell(values, 1)), _text(_cell(values, 2))
            load_type, load_label = _text(_cell(values, 3)), _text(_cell(values, 4))
            if source_type.upper() in {"ATS-E", "ATS-N", "ATS-L"}:
                _register_ats_endpoint(ats_groups, source_type, source_label)
            if load_type.upper() in {"ATS-E", "ATS-N", "ATS-L"}:
                _register_ats_endpoint(ats_groups, load_type, load_label)
            if not any((source_type, source_label, load_type, load_label)):
                continue
            source_bp_node = (
                bp_node_by_label.get(source_label.casefold())
                if source_type.upper() == "BP"
                else None
            )
            load_bp_node = (
                bp_node_by_row.get(row_number)
                if load_type.upper() == "BP"
                else None
            )
            if load_bp_node:
                bp_node_by_label[load_label.casefold()] = load_bp_node
                bp_occurrence_by_label[load_label.casefold()] = bp_occurrence_by_row[row_number]
            row_context = f"FIELD CABLEOCP row {row_number}"
            for component_type, label in (
                (source_type, source_label),
                (load_type, load_label),
            ):
                if (
                    component_type.upper() == "GEN"
                    and label
                    and label not in generator_buses
                ):
                    _warn(
                        warnings,
                        f"{row_context}: GEN endpoint {label} has no exact match "
                        "in the GENERATOR sheet; its feeder connects to a bus only.",
                        log,
                    )
            log.debug(
                "%s inputs: %s",
                row_context,
                {
                    "source_type": source_type,
                    "source_label": source_label,
                    "load_type": load_type,
                    "load_label": load_label,
                    "voltage": _text(_cell(values, 5)),
                    "conductors": _text(_cell(values, 9)),
                    "cable_size": _text(_cell(values, 10)),
                    "length": _text(_cell(values, 11)),
                    "conductor_material": _text(_cell(values, 12)),
                    "cable_type": _text(_cell(values, 13)),
                    "raceway": _text(_cell(values, 14)),
                    "feeder_configuration": _text(_cell(values, 15)),
                    "protection_manufacturer": _text(_cell(values, 19)),
                    "protection_model": _text(_cell(values, 20)),
                    "interrupting_rating": _text(_cell(values, 21)),
                    "sensor_or_plug_rating": _text(_cell(values, 22)),
                    "breaker_settings": {
                        column: _text(_cell(values, index))
                        for column, index in zip("XYZ", (23, 24, 25))
                    } | {
                        column: _text(_cell(values, index))
                        for column, index in zip(("AA", "AB", "AC", "AD", "AE"), range(26, 31))
                    },
                },
            )

            protection_values = tuple(_text(_cell(values, column)) for column in (19, 20, 21, 22))
            has_protection = any(protection_values)
            settings_values = {
                column: _text(_cell(values, index))
                for column, index in zip(("X", "Y", "Z", "AA", "AB", "AC", "AD", "AE"), range(23, 31))
                if _text(_cell(values, index))
            }
            if has_protection and settings_values:
                _warn(
                    warnings,
                    f"{row_context}: breaker settings {settings_values} were not imported; "
                    "SKM settings remain blank for manual verification.",
                    log,
                )
            is_main_protection = has_protection and (
                load_type in {"CB MAIN", "FUSE MAIN"}
                or not load_type and not load_label
            )
            if is_main_protection and not (source_type and source_label):
                _warn(
                    warnings,
                    f"{row_context}: QUESTION FOR FIELD ENGINEER: main protective "
                    "device has no complete declared SOURCE panel; it was not "
                    "imported. Confirm the SOURCE type and name.",
                    log,
                )
                continue
            if source_type and source_label and is_main_protection:
                voltage = _text(_cell(values, 5))
                source_transformer_side = _transformer_side(
                    source_type,
                    source_label,
                    transformer_sides,
                    "secondary",
                )
                source_ref = (
                    f"{source_bp_node}:1"
                    if source_bp_node
                    else _endpoint_ref(
                        source_type,
                        source_label,
                        transformer_sides,
                        "secondary",
                    )
                )
                if source_ref is None:
                    _warn(warnings, f"{row_context}: main protective device has an unresolved source endpoint.", log)
                    continue
                main_ocp_by_bus[source_ref].append(_text(_cell(values, 22)))
                if source_transformer_side is not None:
                    voltage = source_transformer_side[1]
                incoming_cable_name = incoming_cables.get(source_ref)
                if incoming_cable_name is None:
                    direct_connection_index = next(
                        (
                            index
                            for index, (_, direct_load_ref, _) in enumerate(direct_connections)
                            if direct_load_ref == source_ref
                        ),
                        None,
                    )
                    if direct_connection_index is None:
                        _warn(warnings, f"{row_context}: no incoming feeder was found for the main protective device.", log)
                        continue

                    direct_source_ref, _, _ = direct_connections.pop(
                        direct_connection_index
                    )
                    base_cable_name = f"FEED {source_type} {source_label}"
                    incoming_cable_name = _unique_component_name(
                        base_cable_name,
                        cable_names,
                    )
                    if incoming_cable_name != base_cable_name:
                        _warn(
                            warnings,
                            f"{row_context}: duplicate topology-only feeder name "
                            f"{base_cable_name}; generated {incoming_cable_name}.",
                            log,
                        )
                    cable_names.add(incoming_cable_name)
                    _append_record(
                        records,
                        "Cable",
                        {
                            "ComponentName": incoming_cable_name,
                            "ComponentType": "20",
                            "ConnectedComponent1": direct_source_ref,
                            "ConnectedComponent2": source_ref,
                            "SystemNominalVoltage": voltage,
                            "InsulationType": "",
                            "KeyInLibrary": "0",
                        },
                        logger=log,
                        context=f"{row_context} topology-only incoming feeder",
                    )
                    cable_indexes[incoming_cable_name] = len(records["Cable"]) - 1
                    incoming_cables[source_ref] = incoming_cable_name
                    _warn(
                        warnings,
                        f"{row_context}: no cable data was supplied for the "
                        f"incoming feeder {incoming_cable_name}; cable size and "
                        "length remain blank. Verify feeder electrical data "
                        "before study.",
                        log,
                    )

                cable_index = cable_indexes[incoming_cable_name]
                cable_fields = SECTION_FIELDS["Cable"]
                incoming_record = dict(zip(cable_fields, records["Cable"][cable_index]))
                if incoming_record["ConnectedComponent2"] != source_ref:
                    _warn(
                        warnings,
                        f"{row_context}: incoming feeder {incoming_cable_name} already terminates at {incoming_record['ConnectedComponent2']}; main device was not inserted.",
                        log,
                    )
                    continue

                equipment_label = f"{source_type} {source_label}"
                model = _text(_cell(values, 20))
                device_name = _device_name(load_type, equipment_label, model)
                if device_name in device_names:
                    device_name = f"{device_name} {row_number}"
                    _warn(warnings, f"{row_context}: duplicate main-device name; generated {device_name}.", log)
                device_names.add(device_name)

                voltage = buses.get(_node_name(source_type, source_label), {}).get("SystemNominalVoltage", "")
                if not voltage:
                    voltage = _text(_cell(values, 5))
                protection_code = _protection_code(device_name, model)
                if not protection_code:
                    _warn(warnings, f"{row_context}: protective-device type is unknown; left its SKM type blank.", log)
                incoming_record["ConnectedComponent2"] = f"{device_name}:1"
                records["Cable"][cable_index] = tuple(incoming_record[field] for field in cable_fields)
                log.debug(
                    "%s inserted %s between feeder %s and bus %s:1",
                    row_context,
                    device_name,
                    incoming_cable_name,
                    source_ref.removesuffix(":1"),
                )
                _append_record(
                    records,
                    "Protective Device",
                    {
                        "ComponentName": device_name,
                        "ComponentType": "112",
                        "ConnectedComponent1": f"{incoming_cable_name}:2",
                        "ConnectedComponent2": source_ref,
                        "SystemNominalVoltage": _rpt_real(voltage),
                        "ProtectionType": protection_code,
                        "Manufacturer": protection_values[0],
                        "Type": model,
                        "Frame/Model": model,
                        "Frame/Rating": _rpt_real(protection_values[3]),
                        "FrameVoltage": _rpt_real(voltage),
                        "InterruptingRating": _rpt_real(protection_values[2]),
                        "Sensor/Trip": _rpt_real(protection_values[3]),
                        "Plug": _rpt_real(protection_values[3]),
                        "ProtectiveDeviceLibName": "",
                    },
                    logger=log,
                    context=row_context,
                )
                continue

            if not all((source_type, source_label, load_type, load_label)):
                if load_type and load_label and not (source_type and source_label):
                    _warn(
                        warnings,
                        f"{row_context}: QUESTION FOR FIELD ENGINEER: load "
                        f"{load_type} {load_label} has no complete declared source; "
                        "feeder was not imported. Confirm the source type and name.",
                        log,
                    )
                else:
                    _warn(warnings, f"{row_context}: skipped because a source or load type/label is missing.", log)
                continue

            voltage = _text(_cell(values, 5))
            source_transformer_side = _transformer_side(
                source_type,
                source_label,
                transformer_sides,
                "secondary",
            )
            load_transformer_side = _transformer_side(
                load_type,
                load_label,
                transformer_sides,
                "primary",
            )
            source_ref = (
                f"{source_bp_node}:1"
                if source_bp_node
                else _endpoint_ref(
                    source_type,
                    source_label,
                    transformer_sides,
                    "secondary",
                )
            )
            if source_type.upper() == "BUS RISER" and row_number in riser_segment_by_row:
                source_ref = f"{riser_segment_by_row[row_number]}:1"
            load_ref = (
                f"{load_bp_node}:1"
                if load_bp_node
                else _endpoint_ref(
                    load_type,
                    load_label,
                    transformer_sides,
                    "primary",
                )
            )
            if source_ref is None or load_ref is None:
                _warn(warnings, f"{row_context}: skipped because a transformer endpoint is ambiguous or missing from XFMR.", log)
                continue
            if source_transformer_side is not None:
                voltage = source_transformer_side[1]
            elif load_transformer_side is not None:
                voltage = load_transformer_side[1]
            log.debug("%s endpoint resolution: source=%s load=%s", row_context, source_ref, load_ref)

            for component_type, label in ((source_type, source_label), (load_type, load_label)):
                if component_type == "TRANS":
                    continue
                bus_name = _node_name(component_type, label)
                if component_type.upper() == "BP":
                    if load_type.upper() == "BP" and label.casefold() == load_label.casefold():
                        bus_name = load_bp_node or bus_name
                    elif source_type.upper() == "BP" and label.casefold() == source_label.casefold():
                        bus_name = source_bp_node or bus_name
                bus = buses.setdefault(bus_name, {"ComponentName": bus_name, "ComponentType": "10"})
                if voltage and not bus.get("SystemNominalVoltage"):
                    bus["SystemNominalVoltage"] = voltage
                elif voltage and bus.get("SystemNominalVoltage") != voltage:
                    _warn(
                        warnings,
                        f"{row_context}: {bus_name} has conflicting nominal voltages; kept {bus['SystemNominalVoltage']}.",
                        log,
                    )
                if component_type.upper() == "UTILITY":
                    utilities[bus_name] = (f"UTILITY-{label}", voltage)
                    if source_type.upper() == "UTILITY":
                        utility_service_rows[bus_name].append(
                            (
                                load_ref,
                                voltage,
                                load_type.upper() == "TRANS",
                                _text(_cell(values, 22)),
                            )
                        )

            if not has_protection and not _has_cable_information(values):
                direct_connections.append((source_ref, load_ref, row_context))
                log.info(
                    "%s: no cable data supplied; connected source and load directly.",
                    row_context,
                )
                continue

            cable_name = f"FEED {load_type} {load_label}"
            if cable_name in cable_names:
                if source_type.upper() == "BP" or load_type.upper() == "BP":
                    occurrence = (
                        bp_occurrence_by_row.get(row_number)
                        or bp_occurrence_by_label.get(source_label.casefold())
                        or row_number
                    )
                    cable_name = _unique_feeder_name(cable_name, cable_names, occurrence)
                    _warn(
                        warnings,
                        f"{row_context}: duplicate feeder name {f'FEED {load_type} {load_label}'}; "
                        f"retained as {cable_name} for a separate bus plug.",
                        log,
                    )
                else:
                    _warn(warnings, f"{row_context}: duplicate feeder name {cable_name}; skipped.", log)
                    continue
            cable_names.add(cable_name)
            circular_mils = _circular_mils(_cell(values, 10))
            conductor_count = _conductor_count(_cell(values, 9))
            if not conductor_count:
                _warn(
                    warnings,
                    f"{row_context}: conductor count {_text(_cell(values, 9)) or '<blank>'} "
                    "is missing or not an integer from 1 to 6; SKM conductor count was set to 0.",
                    log,
                )
                conductor_count = "0"

            model = _text(_cell(values, 20))
            device_name = _device_name(load_type, load_label, model)
            protection_before_cable = has_protection and source_type.upper() == "UTILITY"
            if has_protection:
                if device_name in device_names:
                    device_name = f"{device_name} {row_number}"
                    _warn(warnings, f"{row_context}: duplicate protection name; generated {device_name}.", log)
                device_names.add(device_name)
                protection_code = _protection_code(device_name, model)
                if not protection_code:
                    _warn(warnings, f"{row_context}: protective-device type is unknown; left its SKM type blank.", log)
                _append_record(
                    records,
                    "Protective Device",
                    {
                        "ComponentName": device_name,
                        "ComponentType": "112",
                        "ConnectedComponent1": (
                            source_ref if protection_before_cable else f"{cable_name}:2"
                        ),
                        "ConnectedComponent2": (
                            f"{cable_name}:1" if protection_before_cable else load_ref
                        ),
                        "SystemNominalVoltage": _rpt_real(voltage),
                        "ProtectionType": protection_code,
                        "Manufacturer": protection_values[0],
                        "Type": model,
                        "Frame/Model": model,
                        "Frame/Rating": _rpt_real(protection_values[3]),
                        "FrameVoltage": _rpt_real(voltage),
                        "InterruptingRating": _rpt_real(protection_values[2]),
                        "Sensor/Trip": _rpt_real(protection_values[3]),
                        "Plug": _rpt_real(protection_values[3]),
                        "ProtectiveDeviceLibName": "",
                    },
                    logger=log,
                    context=row_context,
                )

            cable_values = {
                "ComponentName": cable_name,
                "ComponentType": "20",
                "ConnectedComponent1": (
                    f"{device_name}:2" if protection_before_cable else source_ref
                ),
                "ConnectedComponent2": (
                    load_ref
                    if protection_before_cable or not has_protection
                    else f"{device_name}:1"
                ),
                "SystemNominalVoltage": voltage,
                "CableSize": _text(_cell(values, 10)),
                "Length": _text(_cell(values, 11)),
                "ConductorType": _conductor_type(_cell(values, 12)),
                "InsulationClass": _text(_cell(values, 13)),
                "Manufacturer": "IEEE 141 - Red Book",
                "Description": "NEC Table 310-16",
                "DuctMaterial": _text(_cell(values, 14)),
                "Conductor Desc": _text(_cell(values, 15)),
                "Installation": "Conduit",
                "VoltageRating": "600",
                "CircularMils": circular_mils,
                "#/Conductors": conductor_count,
            }
            is_busway_cable = False
            if (
                source_type.upper() == "BUS RISER" and load_type.upper() == "BP"
            ) or (
                load_type.upper() == "BUS RISER"
                and _text(_cell(values, 10)).upper().startswith("BUS")
            ):
                riser_label = source_label if source_type.upper() == "BUS RISER" else load_label
                riser_name = _node_name("BUS RISER", riser_label)
                riser_data = bus_duct_data.get(riser_name)
                if riser_data and _decimal_value(riser_data.get("ampacity")) is not None:
                    cable_values.update(_busway_cable_values(riser_data))
                    is_busway_cable = True
            if load_type.upper() == "BUS RISER":
                riser_name = _node_name(load_type, load_label)
                if riser_name in riser_first_segment_lengths:
                    cable_values["Length"] = _rpt_real(
                        riser_first_segment_lengths[riser_name]
                    )

            _append_record(
                records,
                "Cable",
                cable_values,
                logger=log,
                context=row_context,
            )
            cable_indexes[cable_name] = len(records["Cable"]) - 1
            incoming_cables[load_ref] = cable_name
            if not _text(_cell(values, 10)) or not _text(_cell(values, 11)):
                _warn(warnings, f"{row_context}: {cable_name} is missing cable size or length.", log)
            elif not circular_mils and not is_busway_cable:
                _warn(warnings, f"{row_context}: {cable_name} has an unsupported cable size; circular mils were left blank.", log)

        utility_source_buses = {bus_name: bus_name for bus_name in utilities}
        utility_source_voltages = {
            bus_name: voltage for bus_name, (_, voltage) in utilities.items()
        }
        if infinite_bus:
            _append_assumed_utility_transformers(
                records,
                buses,
                utilities,
                utility_service_rows,
                main_ocp_by_bus,
                utility_source_buses,
                utility_source_voltages,
                logger=log,
            )

        _append_bus_riser_segments(
            records,
            buses,
            riser_plug_rows,
            riser_segment_by_row,
            riser_first_segment_lengths,
            bus_duct_data,
            logger=log,
        )

        for bus in buses.values():
            _append_record(records, "Bus", bus, logger=log, context="FIELD CABLEOCP bus aggregation")
        _append_auto_transfer_switches(records, ats_groups, warnings, logger=log)
        for bus_name, (utility_name, voltage) in utilities.items():
            utility_values = {
                "ComponentName": utility_name,
                "ComponentType": "70",
                "ConnectedComponent1": f"{utility_source_buses[bus_name]}:1",
                "SystemNominalVoltage": utility_source_voltages[bus_name] or voltage,
            }
            if infinite_bus:
                utility_values.update(_INFINITE_BUS_UTILITY_FIELDS)
            _append_record(
                records,
                "Utility",
                utility_values,
                logger=log,
                context="infinite-bus utility aggregation" if infinite_bus else "UTILITY endpoint aggregation",
            )
        _merge_direct_connections(records, direct_connections, warnings, log)

        log.info("Conversion completed; records by section: %s", {name: len(rows) for name, rows in records.items()})
        log.info("Conversion completed with %d warning(s)", len(warnings))
        return dict(records), tuple(warnings)
    finally:
        workbook.close()


def _append_assumed_utility_transformers(
    records: dict[str, list[tuple[str, ...]]],
    buses: dict[str, dict[str, str]],
    utilities: dict[str, tuple[str, str]],
    service_rows: dict[str, list[tuple[str, str, bool, str]]],
    main_ocp_by_bus: dict[str, list[str]],
    utility_source_buses: dict[str, str],
    utility_source_voltages: dict[str, str],
    logger: logging.Logger,
) -> None:
    transformer_fields = SECTION_FIELDS["2-Winding Transformer"]
    existing_transformer_names = {
        dict(zip(transformer_fields, row))["ComponentName"]
        for row in records.get("2-Winding Transformer", [])
    }

    for utility_bus, (utility_name, _) in utilities.items():
        service = service_rows.get(utility_bus, [])
        if not service:
            continue
        if any(row[2] for row in service):
            logger.info(
                "%s: using the surveyed service transformer; no assumed "
                "transformer was added.",
                utility_name,
            )
            continue

        service_refs = {row[0] for row in service}
        voltage_values = {row[1] for row in service if row[1]}
        if len(voltage_values) != 1:
            raise ValueError(
                f"{utility_name}: infinite-bus mode needs one consistent service voltage."
            )
        secondary_voltage = next(iter(voltage_values))
        amps = {
            row[3]
            for row in service
            if row[3]
        }
        for service_ref in service_refs:
            amps.update(
                rating
                for rating in main_ocp_by_bus.get(service_ref, [])
                if rating
            )
        if len(amps) != 1:
            reason = (
                "no service OCP amp rating was found"
                if not amps
                else "more than one service OCP amp rating was found"
            )
            raise ValueError(
                f"{utility_name}: {reason}; the assumed utility transformer "
                "cannot be calculated."
            )

        transformer_values = _assumed_transformer_values(
            next(iter(amps)),
            secondary_voltage,
        )
        if transformer_values is None:
            raise ValueError(
                f"{utility_name}: the OCP/feeder size and service voltage are "
                "invalid or exceed the calculator's 5,000 kVA maximum."
            )
        nominal_kva, impedance, resistance, reactance = transformer_values

        existing_bus_names = {bus["ComponentName"] for bus in buses.values()}
        existing_bus_names.update(existing_transformer_names)
        primary_bus = _unique_component_name(
            f"{utility_bus} PRIMARY BUS",
            existing_bus_names,
        )
        transformer_name = _unique_component_name(
            f"TRANS {utility_name}",
            existing_transformer_names,
        )
        primary_voltage = secondary_voltage
        utility_source_buses[utility_bus] = primary_bus
        utility_source_voltages[utility_bus] = primary_voltage
        buses[primary_bus] = {
            "ComponentName": primary_bus,
            "ComponentType": "10",
            "SystemNominalVoltage": primary_voltage,
        }
        _append_record(
            records,
            "2-Winding Transformer",
            {
                "ComponentName": transformer_name,
                "ComponentType": "30",
                "ConnectedComponent1": f"{primary_bus}:1",
                "ConnectedComponent2": f"{utility_bus}:1",
                "SystemNominalVoltage": primary_voltage,
                "SystemNominalVoltageSecondary": secondary_voltage,
                "Nominal kVA": nominal_kva,
                "FullLoad kVA": _rpt_real(Decimal(nominal_kva) * Decimal("1.25")),
                "Pri Connection": "0",
                "Pri RatedVoltage": primary_voltage,
                "Sec Connection": "2",
                "Sec RatedVoltage": secondary_voltage,
                "Rpos": resistance,
                "Rzero": resistance,
                "Xpos": reactance,
                "Xzero": reactance,
            },
            logger=logger,
            context="assumed utility transformer",
        )
        existing_transformer_names.add(transformer_name)
        logger.info(
            "%s: added infinite-bus service transformer %s; OCP/feeder=%s A, "
            "secondary voltage=%s V, nominal=%s kVA, assumed impedance=%s%%, "
            "Distribution X/R=%s.",
            utility_name,
            transformer_name,
            next(iter(amps)),
            secondary_voltage,
            nominal_kva,
            impedance,
            _DISTRIBUTION_TRANSFORMER_X_OVER_R,
        )


def _assumed_transformer_values(
    amps_text: str,
    voltage_text: str,
) -> tuple[str, str, str, str] | None:
    amps = _decimal_value(amps_text)
    voltage = _decimal_value(voltage_text)
    if amps is None or voltage is None or amps <= 0 or voltage <= 0:
        return None

    required_kva = (
        amps * voltage * Decimal("0.8") * Decimal(3).sqrt() / Decimal(1000)
    )
    nominal_kva = next(
        (size for size in _ASSUMED_TRANSFORMER_SIZES_KVA if size >= required_kva),
        None,
    )
    if nominal_kva is None:
        return None

    if nominal_kva <= Decimal("75"):
        impedance = Decimal("2.7")
    elif nominal_kva <= Decimal("300"):
        impedance = Decimal("3.1")
    elif nominal_kva <= Decimal("500"):
        impedance = Decimal("4.35")
    elif nominal_kva < Decimal("5000"):
        impedance = Decimal("5.75")
    else:
        impedance = Decimal("6")

    resistance, reactance = _impedance_components(
        str(impedance),
        _DISTRIBUTION_TRANSFORMER_X_OVER_R,
    )
    return _rpt_real(nominal_kva), _rpt_real(impedance), resistance, reactance


def _unique_component_name(base_name: str, existing_names: set[str]) -> str:
    existing = {name.casefold() for name in existing_names}
    if base_name.casefold() not in existing:
        return base_name
    suffix = 2
    while f"{base_name} {suffix}".casefold() in existing:
        suffix += 1
    return f"{base_name} {suffix}"


def _transformers(
    workbook: Any,
    records: dict[str, list[tuple[str, ...]]],
    warnings: list[str],
    logger: logging.Logger,
) -> dict[str, tuple[str, str, str, str]]:
    sides: dict[str, tuple[str, str, str, str]] = {}
    unmapped_construction_types = 0
    if "XFMR" not in workbook.sheetnames:
        logger.info("XFMR sheet not present; no transformer records to convert")
        return sides

    for row_number, values in enumerate(workbook["XFMR"].iter_rows(min_row=6, values_only=True), start=6):
        name = _text(_cell(values, 1))
        if not name:
            continue
        context = f"XFMR row {row_number}"
        component_name = name if name.upper().startswith("TRANS ") else f"TRANS {name}"
        label = component_name[6:].strip()
        primary_bus, secondary_bus = f"{label} PRIM BUS", label
        primary_voltage, secondary_voltage = _text(_cell(values, 2)), _text(_cell(values, 3))
        if not primary_voltage or not secondary_voltage:
            _warn(warnings, f"{context}: {component_name} is missing a primary or secondary voltage.", logger)
        if _text(_cell(values, 6)):
            unmapped_construction_types += 1
        sides[component_name.casefold()] = (primary_bus, secondary_bus, primary_voltage, secondary_voltage)
        resistance, reactance = _impedance_components(_text(_cell(values, 5)), _text(_cell(values, 8)))
        primary_connection, secondary_connection = _connection_codes(_text(_cell(values, 7)))
        _append_record(
            records,
            "2-Winding Transformer",
            {
                "ComponentName": component_name,
                "ComponentType": "30",
                "ConnectedComponent1": f"{primary_bus}:1",
                "ConnectedComponent2": f"{secondary_bus}:1",
                "SystemNominalVoltage": primary_voltage,
                "SystemNominalVoltageSecondary": secondary_voltage,
                "Nominal kVA": _text(_cell(values, 4)),
                "Pri Connection": primary_connection,
                "Sec Connection": secondary_connection,
                "Rpos": resistance,
                "Xpos": reactance,
            },
            logger=logger,
            context=context,
        )
        _append_record(records, "Bus", {"ComponentName": primary_bus, "ComponentType": "10", "SystemNominalVoltage": primary_voltage}, logger=logger, context=context)
        _append_record(records, "Bus", {"ComponentName": secondary_bus, "ComponentType": "10", "SystemNominalVoltage": secondary_voltage}, logger=logger, context=context)
    if unmapped_construction_types:
        _warn(
            warnings,
            f"XFMR: survey construction type was not mapped for {unmapped_construction_types} records; SKM transformer type fields were left blank.",
            logger,
        )
    return sides


def _generators(
    workbook: Any,
    records: dict[str, list[tuple[str, ...]]],
    buses: dict[str, dict[str, str]],
    warnings: list[str],
    logger: logging.Logger,
) -> set[str]:
    if "GENERATOR" not in workbook.sheetnames:
        logger.info("GENERATOR sheet not present; no generator records to convert")
        return set()

    generator_type_codes = {"SYNC": "0", "INDUCTION": "1", "SOLAR PV": "2"}
    generator_buses: set[str] = set()
    generator_names: set[str] = set()
    for row_number, values in enumerate(
        workbook["GENERATOR"].iter_rows(min_row=6, values_only=True),
        start=6,
    ):
        component_name = _text(_cell(values, 1))
        if not component_name:
            continue
        context = f"GENERATOR row {row_number}"
        if component_name in generator_names:
            _warn(
                warnings,
                f"{context}: duplicate generator ID {component_name}; record was skipped.",
                logger,
            )
            continue
        generator_names.add(component_name)

        generator_type = _text(_cell(values, 6)).upper()
        generator_type_code = generator_type_codes.get(generator_type)
        if generator_type_code is None:
            _warn(
                warnings,
                f"{context}: unsupported or missing generator type "
                f"{generator_type or '<blank>'}; record was skipped.",
                logger,
            )
            continue

        voltage = _decimal_value(_cell(values, 2))
        rated_size = _decimal_value(_cell(values, 3))
        rated_power_factor = _decimal_value(_cell(values, 4))
        if (
            voltage is None
            or voltage <= 0
            or rated_size is None
            or rated_size <= 0
            or rated_power_factor is None
        ):
            _warn(
                warnings,
                f"{context}: positive generator voltage, kVA rating, and power "
                "factor are required; record was skipped.",
                logger,
            )
            continue
        if rated_power_factor is not None and abs(rated_power_factor) > 1:
            _warn(
                warnings,
                f"{context}: power factor must be between -1 and 1; record was skipped.",
                logger,
            )
            continue

        bus_name = (
            component_name[4:].strip()
            if component_name[:4].upper() == "GEN "
            else component_name
        )
        generator_buses.add(bus_name)
        bus = buses.setdefault(
            bus_name,
            {"ComponentName": bus_name, "ComponentType": "10"},
        )
        generator_voltage = _rpt_real(voltage)
        bus_voltage = _text(_cell(values, 2))
        if bus.get("SystemNominalVoltage") and (
            bus["SystemNominalVoltage"] != bus_voltage
        ):
            _warn(
                warnings,
                f"{context}: bus {bus_name} has conflicting nominal voltage; "
                f"kept {bus['SystemNominalVoltage']}.",
                logger,
            )
        else:
            bus["SystemNominalVoltage"] = bus_voltage

        _append_record(
            records,
            "Synchronous Generator",
            {
                "ComponentName": component_name,
                "ComponentType": "80",
                "ConnectedComponent1": f"{bus_name}:1",
                "SystemNominalVoltage": generator_voltage,
                "GeneratorType": generator_type_code,
                "RatedVoltage": generator_voltage,
                "RatedSize": _rpt_real(rated_size),
                "RatedUnits": "0",
                "Rated PF": _rpt_real(rated_power_factor),
            },
            logger=logger,
            context=context,
        )
        _warn(
            warnings,
            f"{context}: only generator ID, voltage, kVA, power factor, and type "
            "were mapped. Service status, phase, connection, poles, and machine "
            "parameters are not in the workbook and were left blank; FLA, "
            "efficiency, and RPM have no direct SKM field mapping. Verify these "
            "values before using the generator in a study.",
            logger,
        )
    return generator_buses


def _bus_ducts(
    workbook: Any,
    buses: dict[str, dict[str, str]],
    warnings: list[str],
    logger: logging.Logger,
) -> dict[str, dict[str, str]]:
    bus_duct_data: dict[str, dict[str, str]] = {}
    if "BUS DUCT" not in workbook.sheetnames:
        logger.info("BUS DUCT sheet not present; no bus duct records to convert")
        return bus_duct_data
    for row_number, values in enumerate(workbook["BUS DUCT"].iter_rows(min_row=6, values_only=True), start=6):
        name = _text(_cell(values, 1))
        if not name:
            continue
        context = f"BUS DUCT row {row_number}"
        component_name = name if name.upper().startswith("BUS RISER ") else f"BUS RISER {name}"
        bus_duct_data[component_name] = {
            "model": _text(_cell(values, 2)),
            "ampacity": _text(_cell(values, 3)),
            "length": _text(_cell(values, 4)),
            "manufacturer": _text(_cell(values, 5)),
            "conductor": _conductor_type(_cell(values, 6)),
        }
        bus = buses.setdefault(component_name, {"ComponentName": component_name, "ComponentType": "10"})
        bus.update(
            {
                "ContinuousRating": _text(_cell(values, 3)),
                "Manufacturer": _text(_cell(values, 5)),
                "Description": _text(_cell(values, 2)),
            }
        )
        logger.debug("%s mapped to Bus record %s: %s", context, component_name, bus)
        if not bus["ContinuousRating"]:
            _warn(warnings, f"{context}: {component_name} is missing ampacity.", logger)
    return bus_duct_data


def _append_bus_riser_segments(
    records: dict[str, list[tuple[str, ...]]],
    buses: dict[str, dict[str, str]],
    riser_plug_rows: dict[str, list[int]],
    segment_by_row: dict[int, str],
    first_segment_lengths: dict[str, Decimal],
    bus_duct_data: dict[str, dict[str, str]],
    logger: logging.Logger,
) -> None:
    cable_fields = SECTION_FIELDS["Cable"]
    used_cable_names = {
        dict(zip(cable_fields, record))["ComponentName"]
        for record in records.get("Cable", ())
    }

    for riser_name, row_numbers in riser_plug_rows.items():
        if riser_name not in first_segment_lengths:
            continue
        root_bus = buses.get(riser_name, {})
        voltage = root_bus.get("SystemNominalVoltage", "")
        busway_cable_values = _busway_cable_values(bus_duct_data[riser_name])

        for segment_number, row_number in enumerate(row_numbers[1:], start=1):
            segment_name = segment_by_row[row_number]
            buses[segment_name] = {
                "ComponentName": segment_name,
                "ComponentType": "10",
                "SystemNominalVoltage": voltage,
                "ContinuousRating": "0.0",
            }

            cable_name = f"FEED {segment_name}"
            if cable_name in used_cable_names:
                unique_name = _unique_feeder_name(cable_name, used_cable_names, segment_number)
                logger.warning(
                    "%s: duplicate bus-riser segment cable name %s; retained as %s.",
                    riser_name,
                    cable_name,
                    unique_name,
                )
                cable_name = unique_name
            used_cable_names.add(cable_name)

            cable = dict(busway_cable_values)
            cable.update(
                {
                    "ComponentName": cable_name,
                    "ComponentType": "20",
                    "ConnectedComponent1": f"{segment_by_row[row_numbers[segment_number - 1]]}:1",
                    "ConnectedComponent2": f"{segment_name}:1",
                    "SystemNominalVoltage": voltage,
                    "Length": _rpt_real(Decimal("0.1")),
                }
            )
            _append_record(
                records,
                "Cable",
                cable,
                logger=logger,
                context=f"{riser_name} segment {segment_number}",
            )


def _busway_cable_values(riser_data: dict[str, str]) -> dict[str, str]:
    ampacity = _decimal_value(riser_data.get("ampacity", ""))
    cable_size = (
        f"{format(ampacity.normalize(), 'f')} Amps"
        if ampacity is not None
        else "BUS"
    )
    values = {
        "CableSize": cable_size,
        "NeutralSize": "N/A",
        "QtyPerPhase": "1",
        "Manufacturer": "BUS",
        "ConductorType": riser_data.get("conductor", ""),
        "#/Conductors": "0",
        "Description": "Generic",
        "DuctMaterial": "Busway",
        "InsulationType": "Epoxy",
        "InsulationClass": "Class B",
        "Conductor Desc": "225-5000A",
        "Installation": "Sandwich",
        "AmpacityDescription": "NONE",
        "VoltageRating": "600",
        "KeyInLibrary": "1",
    }
    if ampacity is not None:
        values["Ampacity"] = _rpt_real(ampacity)
        values["Ampacity Sec"] = _rpt_real(ampacity)
        circular_mils = ampacity * 1000
        values["CircularMils"] = (
            str(int(circular_mils))
            if circular_mils == circular_mils.to_integral_value()
            else format(circular_mils, "f")
        )
    return values


def _unique_feeder_name(base_name: str, used_names: set[str], suffix: int) -> str:
    candidate = f"{base_name} - {suffix}"
    disambiguator = 2
    while candidate in used_names:
        candidate = f"{base_name} - {suffix}-{disambiguator}"
        disambiguator += 1
    return candidate


def _endpoint_ref(
    component_type: str,
    label: str,
    transformer_sides: dict[str, tuple[str, str, str, str]],
    transformer_side: Literal["primary", "secondary"],
) -> str | None:
    if component_type.upper() != "TRANS":
        return f"{_node_name(component_type, label)}:1"
    side = _transformer_side(
        component_type,
        label,
        transformer_sides,
        transformer_side,
    )
    return f"{side[0]}:1" if side is not None else None


def _transformer_side(
    component_type: str,
    label: str,
    transformer_sides: dict[str, tuple[str, str, str, str]],
    side: Literal["primary", "secondary"],
) -> tuple[str, str] | None:
    if component_type.upper() != "TRANS":
        return None
    transformer = transformer_sides.get(f"TRANS {label}".casefold())
    if transformer is None:
        return None
    primary_bus, secondary_bus, primary_voltage, secondary_voltage = transformer
    return (
        (primary_bus, primary_voltage)
        if side == "primary"
        else (secondary_bus, secondary_voltage)
    )


def _ats_key(label: str) -> str:
    cleaned = re.sub(r"(?i)^ATS(?:[- ]+)", "", label.strip())
    return re.sub(r"[^A-Z0-9]", "", cleaned.upper())


def _ats_endpoint_name(component_type: str, label: str) -> str:
    label = label.strip()
    if not label:
        return ""
    suffix = component_type.upper().rsplit("-", 1)[-1]
    if suffix in {"N", "L"}:
        if label.upper().startswith("ATS-"):
            display_label = "ATS " + label[4:]
        elif label.upper().startswith("ATS "):
            display_label = label
        else:
            display_label = f"ATS {label}"
    else:
        if label.upper().startswith("ATS-"):
            display_label = label
        elif label.upper().startswith("ATS "):
            display_label = "ATS-" + label[4:]
        else:
            display_label = f"ATS-{label}"
    return f"{display_label} ({suffix})"


def _register_ats_endpoint(
    ats_groups: dict[str, dict[str, str]],
    component_type: str,
    label: str,
) -> None:
    if not label:
        return
    key = _ats_key(label)
    if not key:
        return
    suffix = component_type.upper().rsplit("-", 1)[-1]
    ats_groups.setdefault(key, {})[suffix] = _ats_endpoint_name(component_type, label)


def _ats_base_name(endpoints: dict[str, str]) -> str:
    preferred = next(
        (
            endpoints[suffix].rsplit(" (", 1)[0]
            for suffix in ("N", "L", "E")
            if suffix in endpoints
        ),
        "",
    )
    if preferred.upper().startswith("ATS-"):
        preferred = "ATS " + preferred[4:]
    return preferred


def _append_auto_transfer_switches(
    records: dict[str, list[tuple[str, ...]]],
    ats_groups: dict[str, dict[str, str]],
    warnings: list[str],
    logger: logging.Logger,
) -> None:
    for endpoints in ats_groups.values():
        if not endpoints:
            continue
        component_name = _ats_base_name(endpoints)
        if not component_name:
            continue
        missing_endpoints = [
            suffix for suffix in ("E", "N", "L") if not endpoints.get(suffix)
        ]
        if missing_endpoints:
            _warn(
                warnings,
                f"{component_name}: ATS switch was not generated because its "
                f"{', '.join(missing_endpoints)} terminal(s) are missing.",
                logger,
            )
            continue
        emergency_bus = endpoints.get("E", "")
        normal_bus = endpoints.get("N", "")
        load_bus = endpoints.get("L", "")
        _append_record(
            records,
            "Auto-Transfer Switch",
            {
                "ComponentName": component_name,
                "ComponentType": "250",
                "ConnectedComponent1": f"{emergency_bus}:1" if emergency_bus else "",
                "ConnectedComponent2": f"{normal_bus}:1" if normal_bus else "",
                "ConnectedComponent3": f"{load_bus}:1" if load_bus else "",
                "Switch Position": "1",
                "ConnectedBus": emergency_bus,
                "ConnectedBus2": normal_bus,
                "ConnectedBus3": load_bus,
            },
            logger=logger,
            context="Auto-Transfer Switch aggregation",
        )


def _node_name(component_type: str, label: str) -> str:
    if component_type.upper() in {"ATS-E", "ATS-N", "ATS-L"}:
        return _ats_endpoint_name(component_type, label)
    if component_type.upper() == "GEN":
        return label
    return f"UTILITY {label}" if component_type == "UTILITY" else f"{component_type} {label}"


def _has_cable_information(values: tuple[object, ...]) -> bool:
    return any(_text(_cell(values, index)) for index in range(9, 16))


def _merge_direct_connections(
    records: dict[str, list[tuple[str, ...]]],
    connections: list[tuple[str, str, str]],
    warnings: list[str],
    logger: logging.Logger,
) -> None:
    if not connections:
        return

    bus_records = [
        dict(zip(SECTION_FIELDS["Bus"], record))
        for record in records.get("Bus", ())
    ]
    buses_by_name = {bus["ComponentName"]: bus for bus in bus_records}
    parents: dict[str, str] = {}

    def find(bus_name: str) -> str:
        parent = parents.setdefault(bus_name, bus_name)
        if parent != bus_name:
            parents[bus_name] = find(parent)
        return parents[bus_name]

    for source_ref, load_ref, context in connections:
        source_bus = source_ref.rsplit(":", 1)[0]
        load_bus = load_ref.rsplit(":", 1)[0]
        source_voltage = buses_by_name.get(source_bus, {}).get("SystemNominalVoltage", "")
        load_voltage = buses_by_name.get(load_bus, {}).get("SystemNominalVoltage", "")
        source_voltage_value = _decimal_value(source_voltage)
        load_voltage_value = _decimal_value(load_voltage)
        if (
            source_voltage_value is not None
            and load_voltage_value is not None
            and source_voltage_value != load_voltage_value
        ):
            _warn(
                warnings,
                f"{context}: direct connection has conflicting nominal voltages "
                f"{source_voltage} and {load_voltage}; confirm the connection "
                "with the field engineer.",
                logger,
            )
            continue
        source_root, load_root = find(source_bus), find(load_bus)
        if source_root != load_root:
            parents[load_root] = source_root

    aliases = {bus_name: find(bus_name) for bus_name in parents}
    if not aliases:
        return

    merged_buses: dict[str, dict[str, str]] = {}
    for bus in bus_records:
        original_name = bus["ComponentName"]
        bus_name = aliases.get(original_name, original_name)
        bus["ComponentName"] = bus_name
        existing = merged_buses.setdefault(bus_name, {})
        for field, value in bus.items():
            if not value:
                continue
            if not existing.get(field):
                existing[field] = value
            elif existing[field] != value:
                if field == "SystemNominalVoltage":
                    existing_voltage = _decimal_value(existing[field])
                    value_voltage = _decimal_value(value)
                    if existing_voltage is not None and existing_voltage == value_voltage:
                        continue
                _warn(
                    warnings,
                    f"{bus_name}: directly connected buses have conflicting {field}; "
                    f"kept {existing[field]}.",
                    logger,
                )
    records["Bus"] = [
        tuple(bus.get(field, "") for field in SECTION_FIELDS["Bus"])
        for bus in merged_buses.values()
    ]

    connection_fields = {
        "ConnectedComponent1",
        "ConnectedComponent2",
        "ConnectedComponent3",
        "ConnectedBus",
        "ConnectedBus2",
        "ConnectedBus3",
    }
    for section, section_records in records.items():
        if section == "Bus":
            continue
        fields = SECTION_FIELDS[section]
        for record_index, record in enumerate(section_records):
            values = dict(zip(fields, record))
            for field in connection_fields.intersection(values):
                value = values[field]
                if not value:
                    continue
                if field.startswith("ConnectedBus"):
                    values[field] = aliases.get(value, value)
                    continue
                bus_name, separator, terminal = value.rpartition(":")
                if separator and bus_name in aliases:
                    values[field] = f"{aliases[bus_name]}:{terminal}"
            section_records[record_index] = tuple(values[field] for field in fields)


def _device_name(load_type: str, load_label: str, model: str) -> str:
    model_name = model.upper()
    fuse_models = {
        "A4BY", "A4J", "A6D", "AJT", "CLF", "ECSR", "FLSRID", "FRN-R", "FRS-R",
        "JKS", "LPJ_SP", "LPN-RK", "LPS-RK", "TR", "TRS",
    }
    words = load_type.strip().split(maxsplit=1)
    declared_prefix = words[0].upper() if words else ""
    category = words[1] if declared_prefix in {"CB", "FUSE"} and len(words) > 1 else load_type
    prefix = "FUSE" if declared_prefix == "FUSE" or model_name in fuse_models else "CB"
    parts = [prefix]
    if category:
        parts.append(category)
    if load_label:
        parts.append(load_label)
    return " ".join(parts)


def _protection_code(device_name: str, model: str) -> str:
    if device_name.startswith("FUSE "):
        return "11041"
    if model.upper() in {"TP", "THP", "SKPB"}:
        return "11001"
    if model.upper() in {"EHB", "LA", "NF", "QB", "QP", "TED", "TEY", "THQB", "TQD"}:
        return "11003"
    if device_name.startswith("CB "):
        return "11001"
    return ""


def _append_record(
    records: dict[str, list[tuple[str, ...]]],
    section: str,
    values: dict[str, str],
    logger: logging.Logger | None = None,
    context: str = "",
) -> None:
    log = logger or logging.getLogger(__name__)
    log.debug("Building %s record%s; mapped fields: %s", section, f" from {context}" if context else "", values)
    record = {field: "" for field in SECTION_FIELDS[section]}
    record.update(SECTION_DEFAULTS.get(section, {}))
    for field, value in values.items():
        if field not in record:
            raise ValueError(f"Unknown {section} field: {field}")
        record[field] = value
    records.setdefault(section, []).append(tuple(record[field] for field in SECTION_FIELDS[section]))
    log.debug("Built %s record %s with %d fields", section, record.get("ComponentName", "<unnamed>"), len(record))


def _warn(warnings: list[str], message: str, logger: logging.Logger) -> None:
    warnings.append(message)
    logger.warning(message)


def _cell(values: tuple[object, ...], index: int) -> object:
    return values[index] if index < len(values) else None


def _text(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _decimal_value(value: object) -> Decimal | None:
    text = _text(value)
    if not text:
        return None
    try:
        number = Decimal(text)
    except InvalidOperation:
        return None
    return number if number.is_finite() else None


def _rpt_real(value: object) -> str:
    text = _text(value)
    if not text:
        return ""
    try:
        number = Decimal(text)
    except InvalidOperation:
        return text
    if not number.is_finite():
        return text
    number = number.normalize()
    if number == number.to_integral_value():
        return f"{number:.1f}"
    return format(number, "f")


def _conductor_type(value: object) -> str:
    return {"CU": "Copper", "AL": "Aluminum"}.get(_text(value).upper(), _text(value))


def _conductor_count(value: object) -> str:
    count_value = _decimal_value(value)
    if count_value is None or count_value != count_value.to_integral_value():
        return ""
    count = int(count_value)
    return str(count - 1) if 1 <= count <= 6 else ""


def _circular_mils(value: object) -> str:
    size = _text(value).upper().replace(" ", "")
    if size.endswith("AWG"):
        size = size[:-3]
    if size in _CIRCULAR_MILS_BY_AWG:
        return str(_CIRCULAR_MILS_BY_AWG[size])
    for suffix in ("KCMIL", "MCM"):
        if size.endswith(suffix):
            size = size[: -len(suffix)]
            break
    try:
        numeric_size = float(size)
    except ValueError:
        return ""
    if not numeric_size.is_integer() or numeric_size <= 4:
        return ""
    return str(int(numeric_size) * 1000)


def _connection_codes(connection: str) -> tuple[str, str]:
    codes = {"DELTA": "0", "WYE": "1", "WYE GND": "2", "WYE-GND": "2"}
    sides = [side.strip() for side in connection.upper().split("-")]
    if len(sides) != 2:
        return "", ""
    return codes.get(sides[0], ""), codes.get(sides[1], "")


def _impedance_components(impedance: str, x_over_r: str) -> tuple[str, str]:
    try:
        magnitude, ratio = float(impedance), float(x_over_r)
    except ValueError:
        return "", ""
    resistance = magnitude / (1 + ratio * ratio) ** 0.5
    reactance = resistance * ratio
    return f"{resistance:.4f}", f"{reactance:.4f}"