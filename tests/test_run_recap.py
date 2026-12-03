import sys
import unittest
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

import run_recap


class FakeClock:
    def __init__(self):
        self.now = 1000.0

    def __call__(self):
        return self.now


class FormatTest(unittest.TestCase):
    def test_durations(self):
        self.assertEqual(run_recap.format_duration(0.4), "0 s")
        self.assertEqual(run_recap.format_duration(59.6), "1 min 00 s")
        self.assertEqual(run_recap.format_duration(125), "2 min 05 s")
        self.assertEqual(run_recap.format_duration(3725.4), "1 h 02 min 05 s")

    def test_volumes(self):
        self.assertEqual(run_recap.format_bytes(0), "0.0 B")
        self.assertEqual(run_recap.format_bytes(1536), "1.5 KB")
        self.assertEqual(run_recap.format_bytes(5 * 1024**3), "5.0 GB")


class RunRecapTest(unittest.TestCase):
    def setUp(self):
        self.clock = FakeClock()
        self.logger = mock.Mock()
        self.recap = run_recap.RunRecap(self.logger, clock=self.clock)

    def logged(self):
        return self.logger.info.call_args.args[0]

    def test_counts_and_volume_get_a_rate(self):
        self.clock.now += 125

        recap = self.recap.log({"files downloaded": 250}, size_bytes=125 * 1024**2)

        self.assertEqual(
            self.logged(),
            "Recap: 2 min 05 s, 250 files downloaded (120.0/min), "
            "125.0 MB (1.0 MB/s)",
        )
        self.assertEqual(recap["duration_seconds"], 125)
        self.assertEqual(recap["files downloaded"], {"count": 250, "per_minute": 120.0})
        self.assertEqual(recap["bytes_per_second"], 1024**2)

    def test_duration_alone(self):
        self.clock.now += 42

        self.recap.log()

        self.assertEqual(self.logged(), "Recap: 42 s")

    def test_no_rate_under_one_second(self):
        self.clock.now += 0.2

        recap = self.recap.log({"sites": 3}, size_bytes=0)

        self.assertEqual(self.logged(), "Recap: 0 s, 3 sites, 0.0 B")
        self.assertNotIn("bytes_per_second", recap)


if __name__ == "__main__":
    unittest.main()
