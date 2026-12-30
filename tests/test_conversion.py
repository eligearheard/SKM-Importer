import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

from skm_importer.conversion import build_records
from skm_importer.pipeline import generate_import_report
from skm_importer.rpt import write_default_report
from skm_importer.rpt_schema import SECTION_FIELDS


class WorkbookConversionTests(unittest.TestCase):
    def test_maps_auto_transfer_switch_endpoints(self) -> None:
        workbook = Workbook()
        cable_sheet = workbook.active
        cable_sheet.title = "FIELD CABLEOCP"
        for _ in range(5):
            cable_sheet.append([None] * 32)
        cable_sheet.append([1, "SWBD", "GEN", "ATS-E", "ATS-EM-930B", 480, "VCBB", "NO", None, 2, 25, "CU", "THHN", "Magnetic", "4-1/C+G"])
        cable_sheet.append([2, "SWBD", "MAIN", "ATS-N", "ATS EM-930-B", 480, "VCBB", "NO", None, 2, 150, "CU", "THHN", "Magnetic", "4-1/C+G"])
        cable_sheet.append([3, "ATS-L", "ATS EM-930-B", "PNL", "LOAD", 480, "VCBB", "NO", None, 2, 100, "CU", "THHN", "Magnetic", "4-1/C+G"])
        cable_sheet.append([4, "SWBD", "GEN", "ATS-E", "SB-930-B-1", 480, "VCBB", "NO", None, 4, 25, "CU", "THHN", "Non-Magnetic", "4-1/C+G"])
        cable_sheet.append([5, "SWBD", "MAIN", "ATS-N", "ATS-SB-930B-1", 480, "VCBB", "NO", None, 4, 150, "CU", "THHN", "Non-Magnetic", "4-1/C+G"])
        cable_sheet.append([6, "ATS-L", "SB-930B-1", "SWBD", "LOAD", 480, "VCBB", "NO", None, 4, 100, "CU", "THHN", "Non-Magnetic", "4-1/C+G"])

        with tempfile.TemporaryDirectory() as temporary_directory:
            path = Path(temporary_directory) / "survey.xlsx"
            workbook.save(path)
            records, warnings = build_records(path)

        ats = dict(zip(SECTION_FIELDS["Auto-Transfer Switch"], records["Auto-Transfer Switch"][0]))
        ats_by_name = {
            entry["ComponentName"]: entry
            for entry in (
                dict(zip(SECTION_FIELDS["Auto-Transfer Switch"], record))
                for record in records["Auto-Transfer Switch"]
            )
        }
        cable_records = [
            dict(zip(SECTION_FIELDS["Cable"], record))
            for record in records["Cable"]
        ]
        cable_by_name = {record["ComponentName"]: record for record in cable_records}
        bus_names = [
            dict(zip(SECTION_FIELDS["Bus"], record))["ComponentName"]
            for record in records["Bus"]
        ]
        self.assertEqual(warnings, ())
        self.assertEqual(ats["ComponentName"], "ATS EM-930-B")
        self.assertEqual(ats["ComponentType"], "250")
        self.assertEqual(ats["Switch Position"], "1")
        self.assertEqual(ats["ConnectedComponent1"], "ATS-EM-930B (E):1")
        self.assertEqual(ats["ConnectedComponent2"], "ATS EM-930-B (N):1")
        self.assertEqual(ats["ConnectedComponent3"], "ATS EM-930-B (L):1")
        self.assertEqual(ats["ConnectedBus"], "ATS-EM-930B (E)")
        self.assertEqual(ats["ConnectedBus2"], "ATS EM-930-B (N)")
        self.assertEqual(ats["ConnectedBus3"], "ATS EM-930-B (L)")
        ats_sb = ats_by_name["ATS SB-930B-1"]
        self.assertEqual(ats_sb["ConnectedComponent1"], "ATS-SB-930-B-1 (E):1")
        self.assertEqual(ats_sb["ConnectedComponent2"], "ATS SB-930B-1 (N):1")
        self.assertEqual(ats_sb["ConnectedComponent3"], "ATS SB-930B-1 (L):1")
        self.assertIn("ATS-EM-930B (E)", bus_names)
        self.assertIn("ATS EM-930-B (N)", bus_names)
        self.assertIn("ATS EM-930-B (L)", bus_names)
        self.assertIn("ATS-SB-930-B-1 (E)", bus_names)
        self.assertIn("ATS SB-930B-1 (N)", bus_names)
        self.assertIn("ATS SB-930B-1 (L)", bus_names)
        self.assertEqual(
            cable_by_name["FEED ATS-E ATS-EM-930B"]["ConnectedComponent2"],
            "ATS-EM-930B (E):1",
        )
        self.assertEqual(
            cable_by_name["FEED ATS-N ATS EM-930-B"]["ConnectedComponent2"],
            "ATS EM-930-B (N):1",
        )
        self.assertEqual(
            cable_by_name["FEED PNL LOAD"]["ConnectedComponent1"],
            "ATS EM-930-B (L):1",
        )

    def test_maps_transformer_feeders_by_direction_and_rated_voltage(self) -> None:
        workbook = Workbook()
        cable_sheet = workbook.active
        cable_sheet.title = "FIELD CABLEOCP"
        for _ in range(5):
            cable_sheet.append([None] * 32)
        cable_sheet.append([1, "SWBD", "PP-1 HERTZ", "TRANS", "T-DISC CAMLOCK", 480, "VCBB", "NO", None, 2, 250, 10, "CU", "THHN", "Magnetic", "3-1/C+G"])
        cable_sheet.append([2, "TRANS", "T-DISC CAMLOCK", "DISC", "CAMLOCK", 480, "VCBB", "NO", None, 1, 500, 10, "CU", "THHN", "Magnetic", "4-1/C+G"])
        transformer_sheet = workbook.create_sheet("XFMR")
        for _ in range(5):
            transformer_sheet.append([None] * 9)
        transformer_sheet.append([1, "TRANS T-DISC CAMLOCK", 480, 208, 150, 4.5, None, "DELTA - WYE GND", None])

        with tempfile.TemporaryDirectory() as temporary_directory:
            path = Path(temporary_directory) / "survey.xlsx"
            workbook.save(path)
            records, warnings = build_records(path)

        cables = [
            dict(zip(SECTION_FIELDS["Cable"], record))
            for record in records["Cable"]
        ]
        cable_by_name = {record["ComponentName"]: record for record in cables}
        buses = [
            dict(zip(SECTION_FIELDS["Bus"], record))
            for record in records["Bus"]
        ]
        bus_by_name = {record["ComponentName"]: record for record in buses}
        transformer = dict(
            zip(
                SECTION_FIELDS["2-Winding Transformer"],
                records["2-Winding Transformer"][0],
            )
        )
        self.assertEqual(warnings, ())
        self.assertIn("T-DISC CAMLOCK PRIM BUS", bus_by_name)
        self.assertEqual(
            transformer["ConnectedComponent1"],
            "T-DISC CAMLOCK PRIM BUS:1",
        )
        self.assertEqual(
            cable_by_name["FEED TRANS T-DISC CAMLOCK"]["ConnectedComponent2"],
            "T-DISC CAMLOCK PRIM BUS:1",
        )
        self.assertEqual(
            cable_by_name["FEED DISC CAMLOCK"]["ConnectedComponent1"],
            "T-DISC CAMLOCK:1",
        )
        self.assertEqual(cable_by_name["FEED DISC CAMLOCK"]["SystemNominalVoltage"], "208")
        self.assertEqual(bus_by_name["DISC CAMLOCK"]["SystemNominalVoltage"], "208")

    def test_maps_generator_to_its_declared_bus_using_workbook_fields(self) -> None:
        workbook = Workbook()
        cable_sheet = workbook.active
        cable_sheet.title = "FIELD CABLEOCP"
        for _ in range(5):
            cable_sheet.append([None] * 32)
        cable_sheet.append([1, "GEN", "WOODRUFF GEN", "SWBD", "GENSB", 480, "VCBB", "NO", None, 2, 500, 35, "CU", "THHN", "Magnetic", "4-1/C+G"])
        generator_sheet = workbook.create_sheet("GENERATOR")
        for _ in range(5):
            generator_sheet.append([None] * 9)
        generator_sheet.append([1, "GEN WOODRUFF GEN", 480, 2500, 0.8, 3007, "SYNC", None, 1800])

        with tempfile.TemporaryDirectory() as temporary_directory:
            path = Path(temporary_directory) / "survey.xlsx"
            workbook.save(path)
            records, warnings = build_records(path)

        generator = dict(
            zip(
                SECTION_FIELDS["Synchronous Generator"],
                records["Synchronous Generator"][0],
            )
        )
        buses = [
            dict(zip(SECTION_FIELDS["Bus"], record))
            for record in records["Bus"]
        ]
        bus_by_name = {record["ComponentName"]: record for record in buses}
        cable = dict(zip(SECTION_FIELDS["Cable"], records["Cable"][0]))

        self.assertEqual(generator["ComponentName"], "GEN WOODRUFF GEN")
        self.assertEqual(generator["ComponentType"], "80")
        self.assertEqual(generator["ConnectedComponent1"], "WOODRUFF GEN:1")
        self.assertEqual(generator["SystemNominalVoltage"], "480.0")
        self.assertEqual(generator["GeneratorType"], "0")
        self.assertEqual(generator["RatedVoltage"], "480.0")
        self.assertEqual(generator["RatedSize"], "2500.0")
        self.assertEqual(generator["RatedUnits"], "0")
        self.assertEqual(generator["Rated PF"], "0.8")
        self.assertEqual(generator["InService"], "")
        self.assertEqual(generator["ConnectionType"], "")
        self.assertEqual(bus_by_name["WOODRUFF GEN"]["SystemNominalVoltage"], "480")
        self.assertEqual(cable["ConnectedComponent1"], "WOODRUFF GEN:1")
        self.assertEqual(len(warnings), 1)
        self.assertIn("Service status, phase, connection, poles, and machine parameters", warnings[0])

    def test_requires_power_factor_for_generator_record(self) -> None:
        workbook = Workbook()
        cable_sheet = workbook.active
        cable_sheet.title = "FIELD CABLEOCP"
        for _ in range(5):
            cable_sheet.append([None] * 32)
        generator_sheet = workbook.create_sheet("GENERATOR")
        for _ in range(5):
            generator_sheet.append([None] * 9)
        generator_sheet.append([1, "GEN WOODRUFF GEN", 480, 2500, None, 3007, "SYNC", None, 1800])

        with tempfile.TemporaryDirectory() as temporary_directory:
            path = Path(temporary_directory) / "survey.xlsx"
            workbook.save(path)
            records, warnings = build_records(path)

        self.assertNotIn("Synchronous Generator", records)
        self.assertTrue(any("voltage, kVA rating, and power factor are required" in warning for warning in warnings))

    def test_directly_connects_endpoints_when_no_cable_data_is_provided(self) -> None:
        workbook = Workbook()
        cable_sheet = workbook.active
        cable_sheet.title = "FIELD CABLEOCP"
        for _ in range(5):
            cable_sheet.append([None] * 32)
        cable_sheet.append([1, "UTILITY", "WAC", "TRANS", "T1", 13800, "VCBB", "NO"])
        cable_sheet.append([2, "UTILITY", "WAC2", "TRANS", "T2", 480, "VCBB", "NO", None, 2, 500, 40, "CU", "THHN", "Magnetic", "4-1/C+G"])
        transformer_sheet = workbook.create_sheet("XFMR")
        for _ in range(5):
            transformer_sheet.append([None] * 9)
        transformer_sheet.append([1, "TRANS T1", 13800, 480, 2500, 7.3, None, "DELTA - WYE GND", None])
        transformer_sheet.append([2, "TRANS T2", 480, 208, 75, 4.5, None, "DELTA - WYE GND", None])

        with tempfile.TemporaryDirectory() as temporary_directory:
            path = Path(temporary_directory) / "survey.xlsx"
            workbook.save(path)
            records, warnings = build_records(path)

        utilities = [
            dict(zip(SECTION_FIELDS["Utility"], record))
            for record in records["Utility"]
        ]
        transformers = [
            dict(zip(SECTION_FIELDS["2-Winding Transformer"], record))
            for record in records["2-Winding Transformer"]
        ]
        buses = [
            dict(zip(SECTION_FIELDS["Bus"], record))
            for record in records["Bus"]
        ]
        cables = [
            dict(zip(SECTION_FIELDS["Cable"], record))
            for record in records["Cable"]
        ]
        utility_by_name = {record["ComponentName"]: record for record in utilities}
        transformer_by_name = {
            record["ComponentName"]: record for record in transformers
        }
        bus_names = {record["ComponentName"] for record in buses}
        cable_by_name = {record["ComponentName"]: record for record in cables}

        self.assertEqual(warnings, ())
        self.assertEqual(
            utility_by_name["UTILITY-WAC"]["ConnectedComponent1"],
            transformer_by_name["TRANS T1"]["ConnectedComponent1"],
        )
        self.assertEqual(
            utility_by_name["UTILITY-WAC"]["ConnectedComponent1"],
            "UTILITY WAC:1",
        )
        self.assertNotIn("FEED TRANS T1", cable_by_name)
        self.assertNotIn("T1 PRIM BUS", bus_names)
        self.assertIn("FEED TRANS T2", cable_by_name)
        self.assertEqual(
            cable_by_name["FEED TRANS T2"]["ConnectedComponent1"],
            "UTILITY WAC2:1",
        )
        self.assertEqual(
            cable_by_name["FEED TRANS T2"]["ConnectedComponent2"],
            "T2 PRIM BUS:1",
        )

    def test_adds_infinite_bus_and_assumed_transformer_when_enabled(self) -> None:
        workbook = Workbook()
        cable_sheet = workbook.active
        cable_sheet.title = "FIELD CABLEOCP"
        for _ in range(5):
            cable_sheet.append([None] * 32)
        cable_sheet.append(
            [
                1, "UTILITY", "SERVICE", "SWBD", "MAIN PANEL", 480,
                "VCBB", "NO", None, 2, 500, 40, "CU", "THHN",
                "Magnetic", "4-1/C+G",
            ]
        )
        main_breaker = [None] * 32
        main_breaker[0:8] = [2, "SWBD", "MAIN PANEL", "CB MAIN", None, 480, "VCB", "NO"]
        main_breaker[19:23] = ["GE", "SKPB", 65, 2500]
        cable_sheet.append(main_breaker)

        with tempfile.TemporaryDirectory() as temporary_directory:
            path = Path(temporary_directory) / "survey.xlsx"
            workbook.save(path)
            records, warnings = build_records(path, infinite_bus=True)
            default_records, _ = build_records(path)
            output_path = Path(temporary_directory) / "infinite-bus.rpt"
            _, report = generate_import_report(
                path,
                output_path,
                infinite_bus=True,
            )
            generated_report = output_path.read_text(encoding="utf-8")

        self.assertEqual(warnings, ())
        utility = dict(zip(SECTION_FIELDS["Utility"], records["Utility"][0]))
        transformer = dict(
            zip(SECTION_FIELDS["2-Winding Transformer"], records["2-Winding Transformer"][0])
        )
        self.assertEqual(utility["ConnectedComponent1"], "UTILITY SERVICE PRIMARY BUS:1")
        self.assertEqual(utility["SystemNominalVoltage"], "480")
        self.assertEqual(utility["SC Contribution Unit"], "1")
        self.assertEqual(utility["SC Contribution 3P"], "999999.9")
        self.assertEqual(utility["SC Contribution SLG"], "333333.3")
        self.assertEqual(utility["X/R 3P"], "9999.000")
        self.assertEqual(utility["X/R SLG"], "9999.000")
        self.assertEqual(utility["RPos PU"], "0.000000")
        self.assertEqual(utility["XPos PU"], "0.000100")
        self.assertEqual(transformer["ComponentName"], "TRANS UTILITY-SERVICE")
        self.assertEqual(transformer["ConnectedComponent1"], "UTILITY SERVICE PRIMARY BUS:1")
        self.assertEqual(transformer["ConnectedComponent2"], "UTILITY SERVICE:1")
        self.assertEqual(transformer["Nominal kVA"], "2000.0")
        self.assertEqual(transformer["FullLoad kVA"], "2500.0")
        self.assertEqual(transformer["SystemNominalVoltage"], "480")
        self.assertEqual(transformer["SystemNominalVoltageSecondary"], "480")
        self.assertEqual(transformer["Pri Connection"], "0")
        self.assertEqual(transformer["Sec Connection"], "2")
        self.assertAlmostEqual(
            (float(transformer["Rpos"]) ** 2 + float(transformer["Xpos"]) ** 2) ** 0.5,
            5.75,
            places=3,
        )
        self.assertEqual(transformer["Rpos"], transformer["Rzero"])
        self.assertEqual(transformer["Xpos"], transformer["Xzero"])
        self.assertAlmostEqual(
            float(transformer["Xpos"]) / float(transformer["Rpos"]),
            3.1562,
            places=3,
        )
        self.assertEqual(default_records.get("2-Winding Transformer", []), [])
        default_utility = dict(
            zip(SECTION_FIELDS["Utility"], default_records["Utility"][0])
        )
        self.assertEqual(default_utility["ConnectedComponent1"], "UTILITY SERVICE:1")
        self.assertEqual(default_utility["SC Contribution Unit"], "2")
        self.assertEqual(report.errors, ())
        self.assertIn("999999.9", generated_report)
        self.assertIn("TRANS UTILITY-SERVICE", generated_report)

    def test_places_utility_feeder_breaker_before_feeder_in_infinite_bus_mode(self) -> None:
        workbook = Workbook()
        cable_sheet = workbook.active
        cable_sheet.title = "FIELD CABLEOCP"
        for _ in range(5):
            cable_sheet.append([None] * 32)
        service_feeder = [
            1, "UTILITY", "WAC", "SWBD", "SSM-930B", 480,
            "VCBB", "NO", None, 4, 500, 20, "CU", "THHN",
            "Magnetic", "4-1/C+G",
        ]
        service_feeder.extend([None] * (19 - len(service_feeder)))
        service_feeder.extend(["SIEMENS", "SBS4040", 100, 4000])
        cable_sheet.append(service_feeder)

        with tempfile.TemporaryDirectory() as temporary_directory:
            path = Path(temporary_directory) / "survey.xlsx"
            workbook.save(path)
            records, warnings = build_records(path, infinite_bus=True)

        breaker = dict(
            zip(SECTION_FIELDS["Protective Device"], records["Protective Device"][0])
        )
        cable = dict(zip(SECTION_FIELDS["Cable"], records["Cable"][0]))
        transformer = dict(
            zip(
                SECTION_FIELDS["2-Winding Transformer"],
                records["2-Winding Transformer"][0],
            )
        )
        utility = dict(zip(SECTION_FIELDS["Utility"], records["Utility"][0]))

        self.assertEqual(warnings, ())
        self.assertEqual(utility["ConnectedComponent1"], "UTILITY WAC PRIMARY BUS:1")
        self.assertEqual(transformer["ConnectedComponent2"], "UTILITY WAC:1")
        self.assertEqual(breaker["ConnectedComponent1"], "UTILITY WAC:1")
        self.assertEqual(breaker["ConnectedComponent2"], "FEED SWBD SSM-930B:1")
        self.assertEqual(cable["ConnectedComponent1"], f"{breaker['ComponentName']}:2")
        self.assertEqual(cable["ConnectedComponent2"], "SWBD SSM-930B:1")

    def test_does_not_add_assumed_transformer_when_service_transformer_exists(self) -> None:
        workbook = Workbook()
        cable_sheet = workbook.active
        cable_sheet.title = "FIELD CABLEOCP"
        for _ in range(5):
            cable_sheet.append([None] * 32)
        cable_sheet.append([1, "UTILITY", "SERVICE", "TRANS", "T1", 13800, "VCBB", "NO"])
        transformer_sheet = workbook.create_sheet("XFMR")
        for _ in range(5):
            transformer_sheet.append([None] * 9)
        transformer_sheet.append(
            [1, "TRANS T1", 13800, 480, 2500, 7.3, None, "DELTA - WYE GND", None]
        )

        with tempfile.TemporaryDirectory() as temporary_directory:
            path = Path(temporary_directory) / "survey.xlsx"
            workbook.save(path)
            records, _ = build_records(path, infinite_bus=True)

        self.assertEqual(len(records["2-Winding Transformer"]), 1)
        utility = dict(zip(SECTION_FIELDS["Utility"], records["Utility"][0]))
        self.assertEqual(utility["SC Contribution 3P"], "999999.9")
        self.assertEqual(utility["ConnectedComponent1"], "UTILITY SERVICE:1")

    def test_requires_service_amp_rating_for_assumed_transformer(self) -> None:
        workbook = Workbook()
        cable_sheet = workbook.active
        cable_sheet.title = "FIELD CABLEOCP"
        for _ in range(5):
            cable_sheet.append([None] * 32)
        cable_sheet.append([1, "UTILITY", "SERVICE", "SWBD", "MAIN PANEL", 480, "VCBB", "NO"])

        with tempfile.TemporaryDirectory() as temporary_directory:
            path = Path(temporary_directory) / "survey.xlsx"
            workbook.save(path)
            with self.assertRaisesRegex(ValueError, "no service OCP amp rating"):
                build_records(path, infinite_bus=True)

    def test_logs_field_engineer_question_for_load_without_source(self) -> None:
        workbook = Workbook()
        cable_sheet = workbook.active
        cable_sheet.title = "FIELD CABLEOCP"
        for _ in range(5):
            cable_sheet.append([None] * 32)
        row = [None] * 32
        row[3:6] = ["PNL", "UNSOURCED LOAD", 480]
        cable_sheet.append(row)

        with tempfile.TemporaryDirectory() as temporary_directory:
            path = Path(temporary_directory) / "survey.xlsx"
            workbook.save(path)
            records, warnings = build_records(path)

        self.assertFalse(records.get("Cable"))
        self.assertEqual(len(warnings), 1)
        self.assertIn("QUESTION FOR FIELD ENGINEER", warnings[0])
        self.assertIn("load PNL UNSOURCED LOAD has no complete declared source", warnings[0])

    def test_places_main_breaker_upstream_of_its_source_panel(self) -> None:
        workbook = Workbook()
        cable_sheet = workbook.active
        cable_sheet.title = "FIELD CABLEOCP"
        for _ in range(5):
            cable_sheet.append([None] * 32)
        cable_sheet.append([1, "UTILITY", "SERVICE", "SWBD", "MAIN PANEL", 480, "VCBB", "NO", None, 2, 500, 40, "CU", "THHN", "Magnetic", "4-1/C+G"])
        main_breaker = [None] * 32
        main_breaker[0:8] = [2, "SWBD", "MAIN PANEL", "CB MAIN", None, 480, "VCB", "NO"]
        main_breaker[19:23] = ["SIEMENS", "QJ23B100", 22, 100]
        cable_sheet.append(main_breaker)

        with tempfile.TemporaryDirectory() as temporary_directory:
            path = Path(temporary_directory) / "survey.xlsx"
            workbook.save(path)
            records, warnings = build_records(path)

        cable = dict(zip(SECTION_FIELDS["Cable"], records["Cable"][0]))
        breaker = dict(
            zip(SECTION_FIELDS["Protective Device"], records["Protective Device"][0])
        )
        self.assertEqual(warnings, ())
        self.assertEqual(
            cable["ConnectedComponent2"],
            f"{breaker['ComponentName']}:1",
        )
        self.assertEqual(
            breaker["ConnectedComponent1"],
            "FEED SWBD MAIN PANEL:2",
        )
        self.assertEqual(breaker["ConnectedComponent2"], "SWBD MAIN PANEL:1")

    def test_preserves_switchboard_and_main_breaker_after_direct_connection(self) -> None:
        workbook = Workbook()
        cable_sheet = workbook.active
        cable_sheet.title = "FIELD CABLEOCP"
        for _ in range(5):
            cable_sheet.append([None] * 32)
        cable_sheet.append([1, "UTILITY", "WAC", "SWBD", "SSM-930B", 480])
        main_breaker = [None] * 32
        main_breaker[0:8] = [2, "SWBD", "SSM-930B", "CB MAIN", None, 480, "VCB", "NO"]
        main_breaker[19:23] = ["SIEMENS", "SBS4040", 100, 4000]
        cable_sheet.append(main_breaker)
        cable_sheet.append(
            [
                3, "SWBD", "SSM-930B", "SWBD", "MSB-930B", 480,
                "VCBB", "NO", None, 4, 500, 20, "CU", "THHN",
                "Magnetic", "4-1/C+G",
            ]
        )

        with tempfile.TemporaryDirectory() as temporary_directory:
            path = Path(temporary_directory) / "survey.xlsx"
            workbook.save(path)
            records, warnings = build_records(path, infinite_bus=True)

        buses = {
            entry["ComponentName"]
            for entry in (
                dict(zip(SECTION_FIELDS["Bus"], record))
                for record in records["Bus"]
            )
        }
        cables = {
            entry["ComponentName"]: entry
            for entry in (
                dict(zip(SECTION_FIELDS["Cable"], record))
                for record in records["Cable"]
            )
        }
        breaker = dict(
            zip(SECTION_FIELDS["Protective Device"], records["Protective Device"][0])
        )
        transformer = dict(
            zip(
                SECTION_FIELDS["2-Winding Transformer"],
                records["2-Winding Transformer"][0],
            )
        )

        self.assertIn("SWBD SSM-930B", buses)
        self.assertEqual(transformer["ConnectedComponent2"], "UTILITY WAC:1")
        self.assertEqual(
            cables["FEED SWBD SSM-930B"]["ConnectedComponent1"],
            "UTILITY WAC:1",
        )
        self.assertEqual(
            cables["FEED SWBD SSM-930B"]["ConnectedComponent2"],
            f"{breaker['ComponentName']}:1",
        )
        self.assertEqual(cables["FEED SWBD SSM-930B"]["CableSize"], "")
        self.assertEqual(cables["FEED SWBD SSM-930B"]["Length"], "0.1")
        self.assertEqual(cables["FEED SWBD SSM-930B"]["KeyInLibrary"], "0")
        self.assertEqual(
            breaker["ConnectedComponent1"],
            "FEED SWBD SSM-930B:2",
        )
        self.assertEqual(breaker["ConnectedComponent2"], "SWBD SSM-930B:1")
        self.assertEqual(
            cables["FEED SWBD MSB-930B"]["ConnectedComponent1"],
            "SWBD SSM-930B:1",
        )
        self.assertTrue(
            any("0.1 ft placeholder length was used" in warning for warning in warnings)
        )

    def test_does_not_treat_blank_load_type_with_label_as_main_breaker(self) -> None:
        workbook = Workbook()
        cable_sheet = workbook.active
        cable_sheet.title = "FIELD CABLEOCP"
        for _ in range(5):
            cable_sheet.append([None] * 32)
        cable_sheet.append([1, "UTILITY", "SERVICE", "SWBD", "MAIN PANEL", 480, "VCBB", "NO", None, 2, 500, 40, "CU", "THHN", "Magnetic", "4-1/C+G"])
        spare = [None] * 32
        spare[0:5] = [2, "SWBD", "MAIN PANEL", None, "SPARE-1"]
        spare[5:8] = [480, "VCB", "NO"]
        spare[9:16] = [2, 100, 10, "CU", "THHN", "Magnetic", "4-1/C+G"]
        spare[19:23] = ["SIEMENS", "SHJD69400HGT", 65, 400]
        cable_sheet.append(spare)

        with tempfile.TemporaryDirectory() as temporary_directory:
            path = Path(temporary_directory) / "survey.xlsx"
            workbook.save(path)
            records, warnings = build_records(path)

        cable = dict(zip(SECTION_FIELDS["Cable"], records["Cable"][0]))
        self.assertEqual(cable["ConnectedComponent2"], "SWBD MAIN PANEL:1")
        self.assertNotIn("Protective Device", records)
        self.assertTrue(any("source or load type/label is missing" in warning for warning in warnings))

    def test_logs_field_engineer_question_for_main_breaker_without_source(self) -> None:
        workbook = Workbook()
        cable_sheet = workbook.active
        cable_sheet.title = "FIELD CABLEOCP"
        for _ in range(5):
            cable_sheet.append([None] * 32)
        main_breaker = [None] * 32
        main_breaker[3:8] = ["CB MAIN", None, 480, "VCB", "NO"]
        main_breaker[19:23] = ["SIEMENS", "QJ23B100", 22, 100]
        cable_sheet.append(main_breaker)

        with tempfile.TemporaryDirectory() as temporary_directory:
            path = Path(temporary_directory) / "survey.xlsx"
            workbook.save(path)
            records, warnings = build_records(path)

        self.assertNotIn("Protective Device", records)
        self.assertEqual(len(warnings), 1)
        self.assertIn("QUESTION FOR FIELD ENGINEER", warnings[0])
        self.assertIn("main protective device has no complete declared SOURCE panel", warnings[0])

    def test_skips_incomplete_auto_transfer_switch_with_warning(self) -> None:
        workbook = Workbook()
        cable_sheet = workbook.active
        cable_sheet.title = "FIELD CABLEOCP"
        for _ in range(5):
            cable_sheet.append([None] * 32)
        cable_sheet.append([1, "SWBD", "GEN", "ATS-E", "FIRE PUMP", 480, "VCBB", "NO", None, 2, 25, 10, "CU", "THHN", "Magnetic", "4-1/C+G"])
        cable_sheet.append([2, "ATS-L", "FIRE PUMP", "PNL", "LOAD", 480, "VCBB", "NO", None, 2, 25, 10, "CU", "THHN", "Magnetic", "4-1/C+G"])

        with tempfile.TemporaryDirectory() as temporary_directory:
            path = Path(temporary_directory) / "survey.xlsx"
            workbook.save(path)
            records, warnings = build_records(path)

        self.assertNotIn("Auto-Transfer Switch", records)
        self.assertEqual(len(warnings), 1)
        self.assertIn("ATS FIRE PUMP", warnings[0])
        self.assertIn("N terminal(s) are missing", warnings[0])

    def test_maps_conduit_quantity_to_qty_per_phase(self) -> None:
        workbook = Workbook()
        cable_sheet = workbook.active
        cable_sheet.title = "FIELD CABLEOCP"
        for _ in range(5):
            cable_sheet.append([None] * 32)
        cable_sheet.append([1, "SWBD", "A", "PNL", "B", 480, "VCBB", "NO", None, None, 100, 10, "CU", "THHN", "Magnetic", "4-1/C+G"])
        cable_sheet.append([2, "SWBD", "B", "PNL", "C", 480, "VCBB", "NO", None, 10, 100, 10, "CU", "THHN", "Magnetic", "4-1/C+G"])
        cable_sheet.append([3, "SWBD", "C", "PNL", "D", 480, "VCBB", "NO", None, 1.5, 100, 10, "CU", "THHN", "Magnetic", "4-1/C+G"])

        with tempfile.TemporaryDirectory() as temporary_directory:
            path = Path(temporary_directory) / "survey.xlsx"
            workbook.save(path)
            records, warnings = build_records(path)

        cable_records = [
            dict(zip(SECTION_FIELDS["Cable"], record)) for record in records["Cable"]
        ]
        self.assertEqual([record["QtyPerPhase"] for record in cable_records], ["", "10", ""])
        self.assertTrue(all(record["#/Conductors"] == "" for record in cable_records))
        self.assertEqual(len(warnings), 2)
        self.assertTrue(all("QtyPerPhase was left blank" in warning for warning in warnings))

    def test_uses_generic_skm_type_for_unrecognized_circuit_breaker(self) -> None:
        workbook = Workbook()
        cable_sheet = workbook.active
        cable_sheet.title = "FIELD CABLEOCP"
        for _ in range(5):
            cable_sheet.append([None] * 32)
        breaker_row = [None] * 32
        breaker_row[0:8] = [1, "SWBD", "MAIN", "DISC", "FAN", 480, "VCB", "NO"]
        breaker_row[9:16] = [2, 100, 10, "CU", "THHN", "Magnetic", "4-1/C+G"]
        breaker_row[19:23] = ["ACME", "UNLISTED MODEL", 22, 100]
        cable_sheet.append(breaker_row)

        with tempfile.TemporaryDirectory() as temporary_directory:
            path = Path(temporary_directory) / "survey.xlsx"
            workbook.save(path)
            records, warnings = build_records(path)

        protection = dict(
            zip(SECTION_FIELDS["Protective Device"], records["Protective Device"][0])
        )
        self.assertEqual(protection["ProtectionType"], "11001")
        self.assertEqual(warnings, ())

    def test_maps_cable_to_expected_library_entry(self) -> None:
        workbook = Workbook()
        cable_sheet = workbook.active
        cable_sheet.title = "FIELD CABLEOCP"
        for _ in range(5):
            cable_sheet.append([None] * 32)
        cable_sheet.append([90, "BP", "AHU-4", "STR", "AHU-4", 480, "VCB", "NO", None, 1, 10, 3, "CU", "THHN", "Magnetic", "4-1/C+G"])

        with tempfile.TemporaryDirectory() as temporary_directory:
            path = Path(temporary_directory) / "survey.xlsx"
            workbook.save(path)
            records, warnings = build_records(path)

        cable = dict(zip(SECTION_FIELDS["Cable"], records["Cable"][0]))
        self.assertEqual(warnings, ())
        self.assertEqual(cable["ConnectedComponent1"], "BP AHU-4:1")
        self.assertEqual(cable["ConnectedComponent2"], "STR AHU-4:1")
        self.assertEqual(cable["Manufacturer"], "IEEE 141 - Red Book")
        self.assertEqual(cable["Description"], "NEC Table 310-16")
        self.assertEqual(cable["DuctMaterial"], "Magnetic")
        self.assertEqual(cable["InsulationClass"], "THHN")
        self.assertEqual(cable["Installation"], "Conduit")
        self.assertEqual(cable["VoltageRating"], "600")
        self.assertEqual(cable["CableSize"], "10")
        self.assertEqual(cable["CircularMils"], "10380")
        self.assertEqual(cable["KeyInLibrary"], "1")

    def test_maps_fuse_display_fields_without_library_link(self) -> None:
        workbook = Workbook()
        cable_sheet = workbook.active
        cable_sheet.title = "FIELD CABLEOCP"
        for _ in range(5):
            cable_sheet.append([None] * 32)
        cable_sheet.append([98, "BP", "MAIN", "PNL", "H4", 480, "VCB", "NO", None, 1, 10, 3, "CU", "THHN", "Magnetic", "4-1/C+G"])
        fuse_row = [None] * 32
        fuse_row[0:3] = [99, "PNL", "H4"]
        fuse_row[19:23] = ["GOULD SHAWMUT", "A4BY", None, 2000]
        fuse_row[23:31] = [0.8, 10, 5, 0.3, 10, 0.1, 8, 0.05]
        cable_sheet.append(fuse_row)

        with tempfile.TemporaryDirectory() as temporary_directory:
            path = Path(temporary_directory) / "survey.xlsx"
            report_path = Path(temporary_directory) / "generated.rpt"
            workbook.save(path)
            records, warnings = build_records(path)
            write_default_report(report_path, records)
            report_lines = report_path.read_text(encoding="utf-8").splitlines()
            device_section = report_lines.index("// --- Protective Device ---")
            report_fuse = dict(
                zip(
                    SECTION_FIELDS["Protective Device"],
                    report_lines[device_section + 2].split("\t"),
                )
            )

        fuse = dict(zip(SECTION_FIELDS["Protective Device"], records["Protective Device"][0]))
        self.assertEqual(len(warnings), 1)
        self.assertIn("SKM settings remain blank", warnings[0])
        self.assertEqual(fuse["ProtectionType"], "11041")
        self.assertEqual(fuse["Description"], "")
        self.assertEqual(fuse["Manufacturer"], "GOULD SHAWMUT")
        self.assertEqual(fuse["Type"], "A4BY")
        self.assertEqual(fuse["Frame/Model"], "A4BY")
        self.assertEqual(fuse["Frame/Rating"], "2000.0")
        self.assertEqual(fuse["InterruptingRating"], "")
        self.assertEqual(fuse["Sensor/Trip"], "2000.0")
        self.assertEqual(fuse["Plug"], "2000.0")
        self.assertEqual(fuse["ProtectiveDeviceLibName"], "")
        self.assertEqual(fuse["TCC No."], "")
        self.assertEqual(fuse["Settings"], "")
        self.assertEqual(report_fuse["Description"], "")
        self.assertEqual(report_fuse["Manufacturer"], "GOULD SHAWMUT")
        self.assertEqual(report_fuse["Type"], "A4BY")
        self.assertEqual(report_fuse["Frame/Model"], "A4BY")
        self.assertEqual(report_fuse["Frame/Rating"], "2000.0")
        self.assertEqual(report_fuse["InterruptingRating"], "")
        self.assertEqual(report_fuse["Sensor/Trip"], "2000.0")
        self.assertEqual(report_fuse["Plug"], "2000.0")
        self.assertEqual(report_fuse["ProtectiveDeviceLibName"], "")
        self.assertEqual(report_fuse["TCC No."], "")
        self.assertEqual(report_fuse["Settings"], "")

    def test_maps_breaker_display_fields_without_library_link(self) -> None:
        workbook = Workbook()
        cable_sheet = workbook.active
        cable_sheet.title = "FIELD CABLEOCP"
        for _ in range(5):
            cable_sheet.append([None] * 32)
        breaker_row = [None] * 32
        breaker_row[0:8] = [97, "BP", "PNL H4", "DISC", "PNL H4", 480, "VCB", "NO"]
        breaker_row[9:16] = [1, 6, 3, "CU", "THHN", "Magnetic", "4-1/C+G"]
        breaker_row[19:23] = ["FEDERAL PIONEER", "NF", 18, 100]
        breaker_row[23:31] = [0.8, 10, 5, 0.3, 10, 0.1, 8, 0.05]
        cable_sheet.append(breaker_row)

        with tempfile.TemporaryDirectory() as temporary_directory:
            path = Path(temporary_directory) / "survey.xlsx"
            report_path = Path(temporary_directory) / "generated.rpt"
            workbook.save(path)
            records, warnings = build_records(path)
            write_default_report(report_path, records)
            report_lines = report_path.read_text(encoding="utf-8").splitlines()
            device_section = report_lines.index("// --- Protective Device ---")
            report_headers = [
                header.lstrip("/").strip("<>")
                for header in report_lines[device_section + 1].split("\t")
            ]
            report_values = report_lines[device_section + 2].split("\t")
            report_breaker = dict(
                zip(
                    SECTION_FIELDS["Protective Device"],
                    report_values,
                )
            )

        breaker = dict(zip(SECTION_FIELDS["Protective Device"], records["Protective Device"][0]))
        reference_positions = {
            "Manufacturer": 14,
            "Type": 15,
            "Description": 16,
            "TCC No.": 17,
            "Frame/Model": 19,
            "Frame/Rating": 20,
            "FrameVoltage": 21,
            "InterruptingRating": 22,
            "Sensor/Trip": 23,
            "Plug": 24,
            "ProtectiveDeviceLibName": 30,
            "Settings": 37,
        }
        self.assertEqual(len(report_headers), 51)
        self.assertEqual(len(report_values), 51)
        for field, position in reference_positions.items():
            self.assertEqual(report_headers[position - 1], field)
        self.assertEqual(len(warnings), 1)
        self.assertIn("SKM settings remain blank", warnings[0])
        self.assertEqual(breaker["ProtectionType"], "11003")
        self.assertEqual(breaker["Description"], "")
        self.assertEqual(breaker["Manufacturer"], "FEDERAL PIONEER")
        self.assertEqual(breaker["Type"], "NF")
        self.assertEqual(breaker["Frame/Model"], "NF")
        self.assertEqual(breaker["Frame/Rating"], "100.0")
        self.assertEqual(breaker["FrameVoltage"], "480.0")
        self.assertEqual(breaker["InterruptingRating"], "18.0")
        self.assertEqual(breaker["Sensor/Trip"], "100.0")
        self.assertEqual(breaker["Plug"], "100.0")
        self.assertEqual(breaker["ProtectiveDeviceLibName"], "")
        self.assertEqual(breaker["TCC No."], "")
        self.assertEqual(breaker["Settings"], "")
        self.assertEqual(report_breaker["Description"], "")
        self.assertEqual(report_breaker["Manufacturer"], "FEDERAL PIONEER")
        self.assertEqual(report_breaker["Type"], "NF")
        self.assertEqual(report_breaker["Frame/Model"], "NF")
        self.assertEqual(report_breaker["Frame/Rating"], "100.0")
        self.assertEqual(report_breaker["FrameVoltage"], "480.0")
        self.assertEqual(report_breaker["InterruptingRating"], "18.0")
        self.assertEqual(report_breaker["Sensor/Trip"], "100.0")
        self.assertEqual(report_breaker["Plug"], "100.0")
        self.assertEqual(report_breaker["ProtectiveDeviceLibName"], "")
        self.assertEqual(report_breaker["TCC No."], "")
        self.assertEqual(report_breaker["Settings"], "")

    def test_builds_skm_records_without_a_reference_report(self) -> None:
        workbook = Workbook()
        cable_sheet = workbook.active
        cable_sheet.title = "FIELD CABLEOCP"
        cable_sheet.append([None] * 32)
        cable_sheet.append([None] * 32)
        cable_sheet.append([None] * 32)
        cable_sheet.append([None] * 32)
        cable_sheet.append([None] * 32)
        cable_sheet.append([1, "TRANS", "TX1", "PNL", "L8C", 208, "VCB", "NO", None, 3, 2, 20, "CU", "XHHW", "Magnetic", "3-1/C+G"])
        main_device = [None] * 32
        main_device[0:4] = [2, "PNL", "L8C", "CB MAIN"]
        main_device[19:23] = ["GE", "TQD", 10, 225]
        cable_sheet.append(main_device)
        cable_sheet.append([3, "UTILITY", "1", "SWBD", "MAIN", 480, None, None, None, 3, 500, 40, "CU", "THHN", "Magnetic", "4-1/C+G"])

        transformer_sheet = workbook.create_sheet("XFMR")
        for _ in range(5):
            transformer_sheet.append([])
        transformer_sheet.append([1, "TRANS TX1", 480, 208, 75, 5.5, "DRY", "DELTA - WYE GND", 3.15])

        bus_duct_sheet = workbook.create_sheet("BUS DUCT")
        for _ in range(5):
            bus_duct_sheet.append([])
        bus_duct_sheet.append([1, "BUS RISER 1", "Spectra", 2000, 100, "GE", "AL"])

        with tempfile.TemporaryDirectory() as temporary_directory:
            path = Path(temporary_directory) / "survey.xlsx"
            output_path = Path(temporary_directory) / "generated.rpt"
            log_path = output_path.with_suffix(".log")
            workbook.save(path)
            records, warnings = build_records(path)
            workbook_summary, report_summary = generate_import_report(path, output_path)
            log_text = log_path.read_text(encoding="utf-8")
            self.assertTrue(output_path.is_file())
            self.assertTrue(log_path.is_file())

        self.assertEqual(len(warnings), 1)
        self.assertIn("construction type was not mapped for 1 records", warnings[0])
        self.assertIn("FIELD CABLEOCP row 6 inputs", log_text)
        self.assertIn("mapped fields", log_text)
        self.assertIn("Generation completed successfully", log_text)
        self.assertEqual(report_summary.errors, warnings)
        self.assertEqual(len(workbook_summary.sheets), 3)
        transformer = dict(zip(SECTION_FIELDS["2-Winding Transformer"], records["2-Winding Transformer"][0]))
        cable = dict(zip(SECTION_FIELDS["Cable"], records["Cable"][0]))
        protection = dict(zip(SECTION_FIELDS["Protective Device"], records["Protective Device"][0]))
        utility = dict(zip(SECTION_FIELDS["Utility"], records["Utility"][0]))
        bus_records = [dict(zip(SECTION_FIELDS["Bus"], record)) for record in records["Bus"]]
        bus_duct = next(bus for bus in bus_records if bus["ComponentName"] == "BUS RISER 1")
        survey_bus = next(bus for bus in bus_records if bus["ComponentName"] == "PNL L8C")
        self.assertEqual(transformer["ComponentName"], "TRANS TX1")
        self.assertEqual(transformer["ConnectedComponent2"], "TX1:1")
        self.assertEqual(transformer["InService"], "1")
        self.assertEqual(transformer["TransformerType"], "0")
        self.assertEqual(transformer["Phase"], "7")
        self.assertEqual(transformer["Size/Do Not Size"], "0")
        self.assertEqual(transformer["SizingCriteria"], "0")
        self.assertEqual(cable["ComponentName"], "FEED PNL L8C")
        self.assertEqual(cable["ConnectedComponent1"], "TX1:1")
        self.assertEqual(cable["ConnectedComponent2"], "CB MAIN PNL L8C:1")
        self.assertEqual(cable["CableSize"], "2")
        self.assertEqual(cable["Length"], "20")
        self.assertEqual(cable["InService"], "1")
        self.assertEqual(cable["Phase"], "7")
        self.assertEqual(cable["Size/Do Not Size"], "0")
        self.assertEqual(cable["DuctMaterial"], "Magnetic")
        self.assertEqual(cable["KeyInLibrary"], "1")
        self.assertEqual(cable["InsulationType"], "PVC")
        self.assertEqual(cable["InsulationClass"], "XHHW")
        self.assertEqual(protection["ComponentName"], "CB MAIN PNL L8C")
        self.assertEqual(protection["InService"], "1")
        self.assertEqual(protection["ProtectionType"], "11003")
        self.assertEqual(protection["SystemNominalVoltage"], "208.0")
        self.assertEqual(protection["Description"], "")
        self.assertEqual(protection["Manufacturer"], "GE")
        self.assertEqual(protection["Type"], "TQD")
        self.assertEqual(protection["Frame/Model"], "TQD")
        self.assertEqual(protection["Frame/Rating"], "225.0")
        self.assertEqual(protection["FrameVoltage"], "208.0")
        self.assertEqual(protection["ProtectiveDeviceLibName"], "")
        self.assertEqual(protection["InterruptingRating"], "10.0")
        self.assertEqual(protection["Sensor/Trip"], "225.0")
        self.assertEqual(protection["Plug"], "225.0")
        self.assertEqual(protection["Settings"], "")
        self.assertEqual(protection["Poles"], "0")
        self.assertEqual(protection["INT/SC RatingBasis"], "0")
        self.assertEqual(protection["ConnectionType"], "2")
        self.assertEqual(protection["AF_ElectrodeConfig"], "0")
        self.assertEqual(protection["AF_EquipType"], "1")
        self.assertEqual(protection["AF_UnLinkedBoxDimensions"], "0")
        self.assertEqual(protection["AF_UnLinkedElectrodeConfig"], "0")
        self.assertEqual(protection["AF_UnLinkedEquipType"], "0")
        self.assertEqual(protection["ConnectedComponent1"], "FEED PNL L8C:2")
        self.assertEqual(protection["ConnectedComponent2"], "PNL L8C:1")
        self.assertEqual(protection["Frame/Rating"], "225.0")
        self.assertEqual(utility["InService"], "1")
        self.assertEqual(utility["Phase"], "7")
        self.assertEqual(utility["SC Contribution Unit"], "2")
        self.assertEqual(utility["SC Contribution Type"], "0")
        self.assertEqual(survey_bus["AF_Inst/ZSI Avail"], "0")
        self.assertEqual(survey_bus["AF_ElectrodeConfig"], "1")
        self.assertEqual(survey_bus["AF_EquipType"], "1")
        self.assertEqual(survey_bus["AF_UnLinkedBoxDimensions"], "0")
        self.assertEqual(survey_bus["AF_UnLinkedElectrodeConfig"], "1")
        self.assertEqual(survey_bus["AF_UnLinkedEquipType"], "1")
        self.assertEqual(bus_duct["ContinuousRating"], "2000")
        self.assertEqual(bus_duct["Manufacturer"], "GE")
        self.assertEqual(bus_duct["Description"], "Spectra")

    def test_splits_bus_riser_for_each_bus_plug_and_keeps_duplicate_plugs(self) -> None:
        workbook = Workbook()
        cable_sheet = workbook.active
        cable_sheet.title = "FIELD CABLEOCP"
        for _ in range(5):
            cable_sheet.append([None] * 32)
        cable_sheet.append([1, "SWBD", "MSB", "BUS RISER", "1", 480, None, None, None, 3, "BUS (2000A)", 99, "AL"])
        cable_sheet.append([2, "BUS RISER", "1", "BP", "H1", 480, None, None, None, 3, "BUS (2000A)", 0.1, "AL"])
        cable_sheet.append([3, "BP", "H1", "PNL", "H1", 480, None, None, None, 3, "10", 20, "CU", "THHN", "Magnetic", "4-1/C+G"])
        cable_sheet.append([4, "BUS RISER", "1", "BP", "H1", 480, None, None, None, 3, "BUS (2000A)", 0.1, "AL"])
        cable_sheet.append([5, "BP", "H1", "PNL", "H1", 480, None, None, None, 3, "10", 20, "CU", "THHN", "Magnetic", "4-1/C+G"])
        cable_sheet.append([6, "BUS RISER", "1", "BP", "H2", 480, None, None, None, 3, "BUS (2000A)", 0.1, "AL"])
        cable_sheet.append([7, "BP", "H2", "PNL", "H2", 480, None, None, None, 3, "10", 20, "CU", "THHN", "Magnetic", "4-1/C+G"])

        bus_duct_sheet = workbook.create_sheet("BUS DUCT")
        for _ in range(5):
            bus_duct_sheet.append([])
        bus_duct_sheet.append([1, "BUS RISER 1", "Spectra", 2000, 10, "GE", "AL"])

        with tempfile.TemporaryDirectory() as temporary_directory:
            path = Path(temporary_directory) / "survey.xlsx"
            workbook.save(path)
            records, warnings = build_records(path)

        cables = {
            cable["ComponentName"]: cable
            for cable in (
                dict(zip(SECTION_FIELDS["Cable"], record))
                for record in records["Cable"]
            )
        }
        buses = {
            bus["ComponentName"]
            for bus in (
                dict(zip(SECTION_FIELDS["Bus"], record))
                for record in records["Bus"]
            )
        }

        self.assertEqual(cables["FEED BUS RISER 1"]["ConnectedComponent1"], "SWBD MSB:1")
        self.assertEqual(cables["FEED BUS RISER 1"]["ConnectedComponent2"], "BUS RISER 1:1")
        self.assertEqual(cables["FEED BUS RISER 1"]["Length"], "9.8")
        self.assertEqual(cables["FEED BUS RISER 1 - 1"]["Length"], "0.1")
        self.assertEqual(cables["FEED BUS RISER 1 - 2"]["Length"], "0.1")
        self.assertEqual(cables["FEED BUS RISER 1 - 1"]["ConnectedComponent1"], "BUS RISER 1:1")
        self.assertEqual(cables["FEED BUS RISER 1 - 1"]["ConnectedComponent2"], "BUS RISER 1 - 1:1")
        self.assertEqual(cables["FEED BUS RISER 1 - 2"]["ConnectedComponent1"], "BUS RISER 1 - 1:1")
        self.assertEqual(cables["FEED BUS RISER 1 - 2"]["ConnectedComponent2"], "BUS RISER 1 - 2:1")
        for cable_name in ("FEED BUS RISER 1", "FEED BUS RISER 1 - 1", "FEED BP H1"):
            self.assertEqual(cables[cable_name]["CableSize"], "2000 Amps")
            self.assertEqual(cables[cable_name]["NeutralSize"], "N/A")
            self.assertEqual(cables[cable_name]["QtyPerPhase"], "1")
            self.assertEqual(cables[cable_name]["Manufacturer"], "BUS")
            self.assertEqual(cables[cable_name]["ConductorType"], "Aluminum")
            self.assertEqual(cables[cable_name]["#/Conductors"], "0")
            self.assertEqual(cables[cable_name]["DuctMaterial"], "Busway")
            self.assertEqual(cables[cable_name]["InsulationType"], "Epoxy")
            self.assertEqual(cables[cable_name]["InsulationClass"], "Class B")
            self.assertEqual(cables[cable_name]["Conductor Desc"], "225-5000A")
            self.assertEqual(cables[cable_name]["Installation"], "Sandwich")
            self.assertEqual(cables[cable_name]["AmpacityDescription"], "NONE")
            self.assertEqual(cables[cable_name]["CircularMils"], "2000000")
            self.assertEqual(cables[cable_name]["Ampacity"], "2000.0")
            self.assertEqual(cables[cable_name]["Ampacity Sec"], "2000.0")
            self.assertEqual(cables[cable_name]["KeyInLibrary"], "1")
        self.assertEqual(cables["FEED BP H1"]["ConnectedComponent1"], "BUS RISER 1:1")
        self.assertEqual(cables["FEED BP H1 - 2"]["ConnectedComponent1"], "BUS RISER 1 - 1:1")
        self.assertEqual(cables["FEED BP H2"]["ConnectedComponent1"], "BUS RISER 1 - 2:1")
        self.assertEqual(cables["FEED PNL H1 - 2"]["ConnectedComponent1"], "BP H1 - 2:1")
        self.assertIn("BP H1 - 2", buses)
        self.assertIn("BUS RISER 1 - 2", buses)
        self.assertNotIn("BUS RISER 1 - 3", buses)
        self.assertTrue(any("duplicate bus plug ID H1" in warning for warning in warnings))
        self.assertFalse(any("FEED BP H1 has an unsupported cable size" in warning for warning in warnings))

    def test_reports_unsupported_workbook_format(self) -> None:
        with self.assertRaisesRegex(ValueError, "requires an .xlsx or .xlsm"):
            build_records("survey.xls")


if __name__ == "__main__":
    unittest.main()