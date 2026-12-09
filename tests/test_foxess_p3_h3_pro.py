#!/usr/bin/env python3
"""
Unit and integration tests for the deduplicated & consolidated FoxESS definitions suite:
- Exactly 9 non-redundant FoxESS ranges (1 CSV + 1 INI per range, 0 duplicate folders)
- P3_H3_Pro unified All-In-One definition (P3 Pro + H3 Pro + Meter1/2 + BMS1/2)
- P3_H3_Smart_Common unified smart/hybrid definition (P3 + H3 Smart + EVO + KH)
- H1_G1_AC1 unified Gen1/US definition (H1-G1 + H1-LAN + AC1 + AIO-H1 + H1-US)
- Dedicated R_Series, R_V_H3plus_GmaxPlus, Battery_HV_ECS_EP_Mira, G_MAX, H1_G2_P1, H3
"""

import csv
import json
import unittest
from pathlib import Path

from DefFileGenerator.def_gen import Generator
from DefFileGenerator.project_layout import find_manufacturer_range, iter_manufacturer_ranges
from DefFileGenerator.range_consolidator import is_legacy_range

REPO_ROOT = Path(__file__).resolve().parent.parent
PROD_FOX_DIR = REPO_ROOT / "production" / "FoxESS"
SOURCES_FOX_DIR = REPO_ROOT / "sources" / "FoxESS"

EXPECTED_CONSOLIDATED_RANGES = {
    "Battery_HV_ECS_EP_Mira",
    "G_MAX",
    "H1_G1_AC1",
    "H1_G2_P1",
    "H3",
    "P3_H3_Pro",
    "P3_H3_Smart_Common",
    "R_Series",
    "R_V_H3plus_GmaxPlus",
}

DEPRECATED_DUPLICATE_RANGES = {
    "P3_Pro",
    "H3_Pro",
    "P3",
    "H3_Smart",
    "KH_Series",
    "H1_US",
    "Meter_CT",
    "Sensor_Environment",
}


def _foxess_range(name: str) -> Path:
    directory = find_manufacturer_range(PROD_FOX_DIR, name)
    assert directory is not None, f"Missing FoxESS range {name}"
    return directory


P3_H3_PRO_DIR = _foxess_range("P3_H3_Pro")


class TestFoxESSP3H3Pro(unittest.TestCase):
    """Test suite verifying 100% compliance & zero duplication across FoxESS definitions."""

    generator: Generator

    @classmethod
    def setUpClass(cls) -> None:
        cls.generator = Generator()

    def test_zero_duplicate_ranges_and_single_file_per_range(self) -> None:
        """Verify FoxESS contains exactly the 9 consolidated ranges with 1 CSV and 1 INI each."""
        range_dirs = iter_manufacturer_ranges(PROD_FOX_DIR)
        actual = {directory.name for directory in range_dirs}
        historical = {directory.name for directory in range_dirs if is_legacy_range(directory)}
        self.assertEqual(historical, set())
        self.assertEqual(len(range_dirs), len(actual), "Duplicate FoxESS range names")
        self.assertEqual(actual, EXPECTED_CONSOLIDATED_RANGES, f"Mismatch in {PROD_FOX_DIR}")
        for deprecated in DEPRECATED_DUPLICATE_RANGES:
            self.assertFalse(
                list(PROD_FOX_DIR.glob(deprecated)) + list(PROD_FOX_DIR.glob(f"*/{deprecated}")),
                f"Deprecated duplicate remains: {deprecated}",
            )

        for directory in range_dirs:
            csvs = list((directory / "WebdynSunPM").glob("*.csv"))
            inis = list((directory / "WebdynSun").glob("*.ini"))
            self.assertEqual(len(csvs), 1, f"{directory}: expected 1 CSV, found {len(csvs)}")
            self.assertEqual(len(inis), 1, f"{directory}: expected 1 INI, found {len(inis)}")

        # No stale Fox/ alias directory
        self.assertFalse((REPO_ROOT / "production" / "Fox").exists())

    def test_merged_multi_range_coverage(self) -> None:
        """Verify H1_G1_AC1 covers H1_US and P3_H3_Smart_Common covers P3/H3_Smart/EVO/KH."""
        h1_csv = _foxess_range("H1_G1_AC1") / "WebdynSunPM" / "INV_FoxESS_H1_G1_AC1_Generic.csv"
        with open(h1_csv, encoding="utf-8-sig") as fp:
            h1_rows = list(csv.reader(fp, delimiter=";"))[1:]
        h1_keys = {(r[1], r[2].split("_")[0]) for r in h1_rows}
        self.assertIn(
            ("4", "5213"), h1_keys, "H1_G1_AC1 must include H1-US split-phase FC4 registers"
        )
        self.assertIn(("4", "11024"), h1_keys, "H1_G1_AC1 must include H1_G1/AC1 FC4 registers")
        self.assertIn(("3", "31006"), h1_keys, "H1_G1_AC1 must include H1_G1/AC1 FC3 registers")

        smart_csv = (
            _foxess_range("P3_H3_Smart_Common")
            / "WebdynSunPM"
            / "INV_FoxESS_P3_H3_Smart_Common_Generic.csv"
        )
        with open(smart_csv, encoding="utf-8-sig") as fp:
            smart_rows = list(csv.reader(fp, delimiter=";"))[1:]
        smart_keys = {(r[1], r[2].split("_")[0]) for r in smart_rows}
        self.assertIn(("3", "36001"), smart_keys, "Must include P3 / H3_SMART registers")
        self.assertIn(("3", "31015"), smart_keys, "Must include KH_Series CT2 register")
        self.assertIn(("3", "49203"), smart_keys, "Must include EVO extension registers")
        self.assertIn(("3", "45003"), smart_keys, "Must include H3 Smart V1.05.05.00 registers")
        self.assertIn(
            ("3", "46619"), smart_keys, "Must include KH V1.05.05.00 export current limit register"
        )

    def test_root_readmes_and_reports(self) -> None:
        """Verify centralized FoxESS source protocols and production companion INI exist."""
        self.assertTrue(
            (SOURCES_FOX_DIR / "FoxESS Modbus Protocol--20260701 (V1.05.05.00).pdf").is_file(),
            "Missing FoxESS V1.05.05.00 PDF in centralized sources/FoxESS/",
        )
        self.assertTrue(
            (SOURCES_FOX_DIR / "foxess_modbus_upstream_reference.json").is_file(),
            "Missing FoxESS upstream reference JSON in sources/FoxESS/",
        )
        self.assertTrue(
            (P3_H3_PRO_DIR / "WebdynSun" / "INV_FoxESS_P3_H3_Pro_Generic.ini").is_file(),
            "Missing companion INI for P3_H3_Pro Generic",
        )
        self.assertTrue((REPO_ROOT / "sources" / "MANIFEST.json").is_file())
        versions_path = P3_H3_PRO_DIR / "VERSIONS.json"
        self.assertTrue(versions_path.is_file(), "Missing VERSIONS.json for P3_H3_Pro")
        data = json.loads(versions_path.read_text(encoding="utf-8"))
        self.assertEqual(data["manufacturer"], "FoxESS")

    def test_inverter_canonical_telemetry_tags(self) -> None:
        """Verify Inverter canonical tags: P_DC, P_AC, Q_AC, FREQ, PF, P_RATED, CMD_ON, CMD_OFF."""
        inv_file = P3_H3_PRO_DIR / "WebdynSunPM" / "INV_FoxESS_P3_H3_Pro_Generic.csv"
        self.assertTrue(inv_file.exists(), f"Missing {inv_file}")

        with open(inv_file, encoding="utf-8-sig") as f:
            rows = list(csv.reader(f, delimiter=";"))[1:]

        addr_to_tag = {r[2].split("_")[0]: r[6].strip() for r in rows if r[6].strip()}
        exact_addr_to_tag = {r[2].strip(): r[6].strip() for r in rows if r[6].strip()}

        self.assertEqual(
            addr_to_tag.get("39118"), "P_DC", "39118 must be tagged P_DC (Total PV input power)"
        )
        self.assertEqual(
            addr_to_tag.get("38814"), "P_AC", "38814 must be tagged P_AC (Active power)"
        )
        self.assertEqual(
            addr_to_tag.get("38822"), "Q_AC", "38822 must be tagged Q_AC (Reactive power)"
        )
        self.assertEqual(addr_to_tag.get("38838"), "PF", "38838 must be tagged PF (Power Factor)")
        self.assertEqual(
            addr_to_tag.get("38846"), "FREQ", "38846 must be tagged FREQ (Grid Frequency)"
        )
        self.assertEqual(addr_to_tag.get("39053"), "P_RATED", "39053 must be tagged P_RATED")
        self.assertEqual(addr_to_tag.get("30000"), "MODEL", "30000 must be tagged MODEL")
        self.assertEqual(addr_to_tag.get("30016"), "SERIAL", "30016 must be tagged SERIAL")
        self.assertEqual(
            addr_to_tag.get("30032"), "MANUFACTURER", "30032 must be tagged MANUFACTURER"
        )
        self.assertEqual(exact_addr_to_tag.get("49077"), "CMD_ON", "49077 must be CMD_ON")
        self.assertEqual(exact_addr_to_tag.get("49078"), "CMD_OFF", "49078 must be CMD_OFF")

        for r in rows:
            addr = r[2]
            if addr.startswith(("39067_", "39068_", "39069_", "38324_", "38329_")):
                self.assertNotIn(
                    r[6],
                    ("FREQ", "I_DC", "R_ISO", "P_AC", "Q_AC", "P_DC"),
                    f"Alarm register {addr} must not steal analog telemetry tags",
                )
                self.assertEqual(r[10], "9", f"Alarm register {addr} must have Action = 9")

    def test_meter_canonical_telemetry_tags(self) -> None:
        """Verify integrated Meter 3-phase grid telemetry inside unified P3_H3_Pro Generic."""
        met_file = P3_H3_PRO_DIR / "WebdynSunPM" / "INV_FoxESS_P3_H3_Pro_Generic.csv"
        self.assertTrue(met_file.exists(), f"Missing {met_file}")

        with open(met_file, encoding="utf-8-sig") as f:
            rows = list(csv.reader(f, delimiter=";"))[1:]

        tags = {r[6].strip() for r in rows if r[6].strip()}
        for mt in (
            "SERIAL",
            "MANUFACTURER",
            "MODEL",
            "U_AC_1",
            "U_AC_2",
            "U_AC_3",
            "I_AC_1",
            "I_AC_2",
            "I_AC_3",
            "P_AC",
            "P_AC_1",
            "P_AC_2",
            "P_AC_3",
            "Q_AC",
            "Q_AC_1",
            "Q_AC_2",
            "Q_AC_3",
            "S_AC",
            "S_AC_1",
            "S_AC_2",
            "S_AC_3",
            "PF",
            "FREQ",
        ):
            self.assertIn(mt, tags, f"Unified P3_H3_Pro must contain meter tag '{mt}'")

    def test_battery_canonical_telemetry_tags(self) -> None:
        """Verify unified BMS telemetry, unique tags, and commands."""
        bat_file = P3_H3_PRO_DIR / "WebdynSunPM" / "INV_FoxESS_P3_H3_Pro_Generic.csv"
        self.assertTrue(bat_file.exists(), f"Missing {bat_file}")

        with open(bat_file, encoding="utf-8-sig") as f:
            rows = list(csv.reader(f, delimiter=";"))[1:]

        tags = {r[6].strip() for r in rows if r[6].strip()}
        for mt in (
            "MODEL",
            "SERIAL",
            "MANUFACTURER",
            "U_DC",
            "I_DC",
            "TEMP",
            "SOC",
            "SOH",
            "TEMP_MAX",
            "TEMP_MIN",
            "U_CELL_MAX",
            "U_CELL_MIN",
            "ALARM_1",
        ):
            self.assertIn(mt, tags, f"Unified P3_H3_Pro must contain BMS tag '{mt}'")

        tag_counts: dict[str, int] = {}
        for r in rows:
            t = r[6].strip()
            if t:
                tag_counts[t] = tag_counts.get(t, 0) + 1
        for unique_tag in ("MODEL", "SERIAL", "MANUFACTURER", "SOC", "SOH", "TEMP", "U_DC", "I_DC"):
            if unique_tag in tag_counts:
                self.assertEqual(
                    tag_counts[unique_tag],
                    1,
                    f"Tag '{unique_tag}' must be unique, found {tag_counts[unique_tag]} occurrences",
                )

    def test_all_in_one_unified_definition(self) -> None:
        """Verify consolidated P3_H3_Pro Generic definition combines Inverter, Meter, and Battery."""
        aio_file = P3_H3_PRO_DIR / "WebdynSunPM" / "INV_FoxESS_P3_H3_Pro_Generic.csv"
        self.assertTrue(aio_file.exists(), f"Missing {aio_file}")

        rep = self.generator.validate_csv_detailed(
            str(aio_file), strict=False, strict_overlap=False
        )
        self.assertTrue(
            rep.is_valid,
            f"All-In-One validation failed: {[i.message for i in rep.issues if i.severity == 'ERROR']}",
        )
        self.assertEqual(
            rep.register_count,
            1280,
            "All-In-One must have exactly 1,280 registers (1,233 + 47 V1.05.05.00)",
        )

        with open(aio_file, encoding="utf-8-sig") as f:
            reader = csv.reader(f, delimiter=";")
            hdr = next(reader)
            rows = list(reader)

        self.assertEqual(hdr[1], "Inverter")
        self.assertEqual(hdr[2], "FoxESS")
        self.assertEqual(hdr[3], "P3_H3_Pro Generic")

        for i, row in enumerate(rows, 1):
            self.assertEqual(row[0], str(i), f"Device ID mismatch at row {i}")
            self.assertEqual(row[4], "", f"ScaleFactor (col 5) must be empty at row {i}")

        addrs = {r[2].split("_")[0] for r in rows}
        self.assertIn("39134", addrs, "Inverter active power must be present")
        self.assertIn("38814", addrs, "Meter active power must be present")
        self.assertIn("37612", addrs, "Battery SoC must be present")
        for v10505_addr in ("39225", "39605", "45003", "46501", "46618", "49203"):
            self.assertIn(v10505_addr, addrs, f"V1.05.05.00 register {v10505_addr} must be present")

    def test_other_foxess_ranges_clean_and_valid(self) -> None:
        """Verify all remaining consolidated FoxESS ranges validate cleanly."""
        gmax_dir = _foxess_range("G_MAX")
        r_dir = _foxess_range("R_Series")
        rv_dir = _foxess_range("R_V_H3plus_GmaxPlus")
        bat_hv_dir = _foxess_range("Battery_HV_ECS_EP_Mira")
        for rng_d in (gmax_dir, r_dir, rv_dir, bat_hv_dir):
            self.assertTrue((rng_d / "WebdynSunPM").is_dir(), f"Missing {rng_d}/WebdynSunPM")
            self.assertTrue((rng_d / "WebdynSun").is_dir(), f"Missing {rng_d}/WebdynSun")
            self.assertTrue(
                (rng_d / "VERSIONS.json").is_file(), f"Missing VERSIONS.json in {rng_d}"
            )

        gmax_file = gmax_dir / "WebdynSunPM" / "BAT_FoxESS_G_MAX_Generic.csv"
        rep_gmax = self.generator.validate_csv_detailed(
            str(gmax_file), strict=False, strict_overlap=False
        )
        self.assertTrue(rep_gmax.is_valid, "GMAX validation failed")
        self.assertGreater(rep_gmax.register_count, 800)

        r_inv = r_dir / "WebdynSunPM" / "INV_FoxESS_R_Series_Generic.csv"
        rep_rinv = self.generator.validate_csv_detailed(
            str(r_inv), strict=False, strict_overlap=False
        )
        self.assertTrue(rep_rinv.is_valid, "R-Series validation failed")
        r_txt = r_inv.read_text(encoding="utf-8")
        self.assertNotIn(";reserve;", r_txt, "Empty 'reserve' rows must be stripped from R_Series")

        sun_file = rv_dir / "WebdynSunPM" / "INV_FoxESS_R_V_H3plus_GmaxPlus_Generic.csv"
        rep_sun = self.generator.validate_csv_detailed(
            str(sun_file), strict=False, strict_overlap=False
        )
        self.assertTrue(rep_sun.is_valid, "SunSpec validation failed")

    def test_foxess_surgical_remediations_across_all_ranges(self) -> None:
        """Verify 32-bit offsets, CMD_ actions, scaling, reserve stripping, and SunSpec controls."""
        # 1. P3_H3_Smart_Common: 32-bit high-word alignment & writable control actions
        smart_csv = (
            _foxess_range("P3_H3_Smart_Common")
            / "WebdynSunPM"
            / "INV_FoxESS_P3_H3_Smart_Common_Generic.csv"
        )
        with open(smart_csv, encoding="utf-8-sig", newline="") as fp:
            smart_rows = list(csv.reader(fp, delimiter=";"))[1:]
        smart_by_addr = {(r[1], r[2].split("_")[0]): r for r in smart_rows}
        self.assertIn(("3", "46501"), smart_by_addr)
        self.assertNotIn(("3", "46502"), smart_by_addr)
        self.assertEqual(smart_by_addr[("3", "46501")][6], "CMD_P_AC_SET_ABS")
        self.assertEqual(smart_by_addr[("3", "46501")][10], "1")
        self.assertIn(("3", "46616"), smart_by_addr)
        self.assertNotIn(("3", "46617"), smart_by_addr)
        self.assertEqual(smart_by_addr[("3", "46616")][6], "CMD_P_AC_LIM_ABS")
        self.assertEqual(smart_by_addr[("3", "46616")][10], "1")
        self.assertIn(("3", "46618"), smart_by_addr)
        self.assertEqual(smart_by_addr[("3", "46618")][10], "1")
        for wr_addr in ("46607", "46608", "46609", "46610", "46611", "46619"):
            self.assertEqual(smart_by_addr[("3", wr_addr)][10], "1")
        self.assertIn(("3", "39601"), smart_by_addr)
        self.assertNotIn(("3", "39602"), smart_by_addr)

        # 2. H1_G1_AC1 / H1_G2_P1 / H3: 32000 high-word fix recovers 32002 daily energy
        for rng_name, fname in (
            ("H1_G1_AC1", "INV_FoxESS_H1_G1_AC1_Generic.csv"),
            ("H1_G2_P1", "INV_FoxESS_H1_G2_P1_Generic.csv"),
            ("H3", "INV_FoxESS_H3_Generic.csv"),
        ):
            p = _foxess_range(rng_name) / "WebdynSunPM" / fname
            with open(p, encoding="utf-8-sig", newline="") as fp:
                rdict = {
                    (r[1], r[2].split("_")[0]): r for r in list(csv.reader(fp, delimiter=";"))[1:]
                }
            self.assertIn(("3", "32000"), rdict)
            self.assertEqual(rdict[("3", "32000")][3], "U32")
            self.assertIn(("3", "32002"), rdict)
            self.assertEqual(rdict[("3", "32002")][3], "U16")

        # 3. R_Series: no CP1252 \x92, no '% quotes, fixed 40300 (0.10) & 701 VA/Var scaling
        rs_csv = _foxess_range("R_Series") / "WebdynSunPM" / "INV_FoxESS_R_Series_Generic.csv"
        self.assertNotIn(b"\x92", rs_csv.read_bytes())
        with open(rs_csv, encoding="utf-8-sig", newline="") as fp:
            rs_rows = list(csv.reader(fp, delimiter=";"))[1:]
        self.assertFalse(any(r[9].startswith("'") for r in rs_rows))
        rs_by_addr = {r[2].split("_")[0]: r for r in rs_rows}
        self.assertEqual(rs_by_addr["40300"][7], "0.100000")
        self.assertEqual(rs_by_addr["40300"][9], "%")
        self.assertEqual(rs_by_addr["40079"][7], "0.100000")
        self.assertEqual(rs_by_addr["40079"][9], "kVA")
        self.assertEqual(rs_by_addr["40080"][7], "0.100000")
        self.assertEqual(rs_by_addr["40080"][9], "kvar")

        # 4. R_V_H3plus_GmaxPlus: Model 701 fixes & Model 704 + 43142=85 export control
        rv_csv = (
            _foxess_range("R_V_H3plus_GmaxPlus")
            / "WebdynSunPM"
            / "INV_FoxESS_R_V_H3plus_GmaxPlus_Generic.csv"
        )
        with open(rv_csv, encoding="utf-8-sig", newline="") as fp:
            rv_by_addr = {r[2].split("_")[0]: r for r in list(csv.reader(fp, delimiter=";"))[1:]}
        self.assertEqual(rv_by_addr["40078"][6], "P_AC")
        self.assertEqual(rv_by_addr["40078"][7], "100.000000")
        self.assertEqual(rv_by_addr["40081"][6], "PF")
        self.assertEqual(rv_by_addr["40102"][6], "")
        self.assertEqual(rv_by_addr["40102"][10], "4")
        self.assertEqual(rv_by_addr["40299"][6], "CMD_P_ENA")
        self.assertEqual(rv_by_addr["40300"][6], "CMD_P_AC_SET_PERCENT")
        self.assertEqual(rv_by_addr["40300"][7], "0.100000")
        self.assertEqual(rv_by_addr["40300"][10], "1")
        self.assertEqual(rv_by_addr["40301"][6], "CMD_Q_ENA")
        self.assertEqual(rv_by_addr["40302"][6], "CMD_Q_AC_SET_PERCENT")
        self.assertEqual(rv_by_addr["43142"][10], "1")

        # 5. Battery_HV_ECS_EP_Mira & G_MAX: zero reserve rows, zero '%, no false CMD_ON / FC4 writes
        for p in (
            _foxess_range("Battery_HV_ECS_EP_Mira")
            / "WebdynSunPM"
            / "BAT_FoxESS_Battery_HV_ECS_EP_Mira_Generic.csv",
            _foxess_range("G_MAX") / "WebdynSunPM" / "BAT_FoxESS_G_MAX_Generic.csv",
        ):
            with open(p, encoding="utf-8-sig", newline="") as fp:
                rows = list(csv.reader(fp, delimiter=";"))[1:]
            self.assertFalse(any(r[5].strip().lower() == "reserve" for r in rows), str(p))
            self.assertFalse(any(r[9].startswith("'") for r in rows), str(p))
        gmax_csv = _foxess_range("G_MAX") / "WebdynSunPM" / "BAT_FoxESS_G_MAX_Generic.csv"
        with open(gmax_csv, encoding="utf-8-sig", newline="") as fp:
            g_rows = list(csv.reader(fp, delimiter=";"))[1:]
        self.assertFalse(any(r[6] == "CMD_ON" for r in g_rows if r[2] == "763"))
        self.assertFalse(any(r[1] == "4" and r[10] == "1" for r in g_rows))


if __name__ == "__main__":
    unittest.main()
