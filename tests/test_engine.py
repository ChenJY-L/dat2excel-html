import json
import math
import shutil
import uuid
import unittest
from pathlib import Path

from engine import compute


class EngineTests(unittest.TestCase):
    def test_filter_preserves_steps_runs_and_missing_neighbors(self):
        import numpy as np
        from engine import _despike
        for values in ([100, 100, 300, 300, 300], [100, 300, 100, 300, 100],
                       [100, 300, np.nan, 100, 100]):
            samples = np.repeat(values, 6).reshape(1, -1, 1).astype(float)
            original = samples.copy()
            self.assertEqual(_despike(samples, np.arange(5), np.zeros(5), {"despike": True}), [])
            np.testing.assert_equal(samples, original)

    def setUp(self):
        self.folder = Path(__file__).resolve().parent / ("fixture-" + uuid.uuid4().hex)
        self.folder.mkdir()
        self.addCleanup(shutil.rmtree, self.folder)
        self.times = [12 * 3600, 12 * 3600 + 10, 12 * 3600 + 120, 12 * 3600 + 130]
        for ring in range(1, 6):
            self.make_ring(ring, "校准后")
        (self.folder / "温度.dat").write_text(
            "时间\tTC1实际温度\t室温\n0.5\t30\t25\n"
            f"{(12 * 3600 + 120) / 86400}\t36\t27\n", encoding="gb18030"
        )

    def make_ring(self, ring, kind):
        rows = []
        for i, second in enumerate(self.times):
            for j in range(6):
                power = ring * (1 + i + j / 10) ** (ring / 4)
                rows.append(f"{power}\t{power * 2}\t{second / 86400}")
        (self.folder / f"20260503-OP1({kind})-{ring}环.dat").write_text(
            "\n".join(rows), encoding="ascii"
        )

    def test_gap_is_strict_and_optional(self):
        self.times = [43200, 43210, 43221, 43233]
        for ring in range(1, 6):
            self.make_ring(ring, "校准后")
        for settings, expected in [({}, [2, 3, 4]), ({"gap": 11}, [2, 4]),
                                   ({"auto": False}, [1])]:
            with self.subTest(settings=settings):
                rows = compute(self.folder, settings, [])["segments"]
                self.assertEqual([s["cycle"] for s in rows], expected)

    def test_despike_before_baseline_and_ratios_without_changing_dat(self):
        self.times = [43200, 43203, 43210, 43220]
        for ring in range(1, 6):
            self.make_ring(ring, "校准后")
        path = next(self.folder.glob("*-3环.dat"))
        lines = path.read_text().splitlines()
        for i, value in enumerate([100, 300, 110, 110]):
            lines[i*6] = f"{value}\t{value}\t{self.times[i]/86400}"
        path.write_text("\n".join(lines))
        original = path.read_bytes()
        plain = compute(self.folder, {"cycle": 2}, [])
        fixed = compute(self.folder, {"cycle": 2, "despike": True}, [])
        self.assertEqual(plain["spikes"], [])
        self.assertEqual(plain["raw"]["Ring3 1050"][1], 300)
        self.assertEqual(len(fixed["spikes"]), 1)
        self.assertEqual(fixed["spikes"][0]["cycle"], 2)
        self.assertAlmostEqual(fixed["raw"]["Ring3 1050"][1], 103)
        self.assertAlmostEqual(fixed["series"]["Ring3 1050"][0], math.log(103/100))
        self.assertAlmostEqual(fixed["raw"]["Diff35 1050"][1] - plain["raw"]["Diff35 1050"][1],
                               math.log(103/300))
        self.assertEqual(fixed["raw"]["Ring3 1550"], plain["raw"]["Ring3 1550"])
        self.assertEqual(path.read_bytes(), original)
        self.assertFalse(compute(self.folder, {"despike": True, "gap": 5, "auto": False}, [])["spikes"])
        segments = [dict(start=t, target=t) for t in ("12:00:00", "12:00:10")]
        self.assertFalse(compute(self.folder, {"despike": True}, segments)["spikes"])
        with self.assertRaises(ValueError):
            compute(self.folder, {"despike": True, "spikePercent": 0}, [])

    def test_auto_segments_and_computations(self):
        result = compute(self.folder, {}, [])
        json.dumps(result, allow_nan=False)
        self.assertEqual(result["date"], "20260503")
        self.assertEqual(result["times"], ["12:00:00", "12:00:10", "12:02:00", "12:02:10"])
        self.assertEqual([row["cycle"] for row in result["segments"]], [2, 4])
        self.assertEqual(len(result["series"]), 92)
        for key in ("Ring1 1219", "Diff12 1609", "Diff35 1050"):
            self.assertAlmostEqual(result["series"][key][1], 0)
            self.assertAlmostEqual(result["series"][key][3], 0)
        self.assertAlmostEqual(result["series"]["Diff35 1050"][0], math.log(2) / 2)
        self.assertAlmostEqual(result["series"]["Ring2 1050"][0], math.log(2) / 2)
        self.assertEqual(result["series"]["TC1"], [30, 30.5, 36, 36])
        for a, b, c in zip(*(result["series"][k] for k in
                            ("Diff35 1550", "Diff35 1050", "Diff35 1550-1050"))):
            self.assertAlmostEqual(a - b, c)

    def test_blank_and_duplicate_temperature_columns(self):
        (self.folder / "温度.dat").write_text(
            "\t室温\t\t室温\tTC1 实际温度（℃）\t\t\n"
            "0.5\t21\t45\t22\t33\t80\t\n"
            "0.51\t22\t46\t23\t34\n", encoding="gb18030")
        result = compute(self.folder, {}, [])
        self.assertEqual(list(result["temperature"]),
                         ["室温", "未命名列3", "室温 (2)", "TC1 实际温度（℃）", "未命名列6"])
        self.assertEqual([x[0] for x in result["temperature"].values()], [21, 45, 22, 33, 80])
        self.assertEqual(result["series"]["TC1"][0], 33)

    def test_empty_tc1_placeholder_and_trailing_tabs(self):
        (self.folder / "温度.dat").write_text(
            "时间\tTC1实际温度\tTC1实际温度\t\t\n0.5\t\t36\t\n", encoding="utf-8-sig")
        result = compute(self.folder, {}, [])
        self.assertEqual(result["series"]["TC1"], [36] * 4)
        self.assertEqual(len(result["temperature"]), 2)

    def test_manual_changes_only_its_segment(self):
        auto = compute(self.folder, {}, [])
        manual = [dict(row) for row in auto["segments"]]
        manual[1]["target"] = "12:01:50"
        result = compute(self.folder, {"auto": False}, manual)
        self.assertEqual(result["segments"][1]["cycle"], 3)
        self.assertEqual(result["series"]["Diff35 1550"][:2], auto["series"]["Diff35 1550"][:2])
        self.assertEqual(result["series"]["Diff35 1550"][2], 0)
        self.assertEqual(compute(self.folder, {"auto": False, "cycle": 3}, [])["segments"][0]["cycle"], 3)

    def test_never_fills_calibrated_missing_ring_from_original(self):
        for ring in range(1, 6):
            self.make_ring(ring, "原始值")
        (self.folder / "20260503-OP1(校准后)-5环.dat").unlink()
        with self.assertRaisesRegex(ValueError, "第 5 环"):
            compute(self.folder, {}, [])

    def test_validate_boundary_and_target(self):
        with self.assertRaisesRegex(ValueError, "首段"):
            compute(self.folder, {}, [{"start": "12:00:10", "target": "12:00:10"}])
        with self.assertRaisesRegex(ValueError, "无效时间"):
            compute(self.folder, {}, [{"start": "12:00:00", "target": "25:00:00"}])


if __name__ == "__main__":
    unittest.main()


