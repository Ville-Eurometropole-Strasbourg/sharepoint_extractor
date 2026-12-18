import os
import sys
import unittest
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

import persistent_session as ps
from office365.runtime.client_request import ClientRequest

MB = 1024 * 1024


class ThrottleTest(unittest.TestCase):
    """Every call goes through the patched request, with a fake session and clock."""

    def setUp(self):
        self.session = mock.Mock()
        self.clock = mock.Mock()
        for patcher in (
            mock.patch.object(
                ClientRequest,
                "execute_request_direct",
                ClientRequest.execute_request_direct,
            ),
            mock.patch.object(ps, "_patched", False),
            mock.patch.object(ps, "_shared_session", self.session),
            mock.patch.object(ps, "_current_delay", ps.BASE_DELAY_SECONDS),
            mock.patch.object(ps, "_success_streak", 0),
            mock.patch.object(ps, "time", self.clock),
            mock.patch.object(ps.monitoring, "record_call"),
        ):
            patcher.start()
            self.addCleanup(patcher.stop)
        ps.logger.disabled = True
        self.addCleanup(setattr, ps.logger, "disabled", False)
        ps.enable_persistent_session()

    def call(self, seconds, size=0, status=200, stream=False):
        self.clock.monotonic.side_effect = [0, seconds]
        self.session.get.return_value = mock.Mock(
            status_code=status,
            text="",
            content=b"x" * size,
            headers={"Content-Length": str(size)},
        )
        request = mock.Mock(method="GET", stream=stream)
        ClientRequest.execute_request_direct(mock.Mock(), request)

    def assert_backed_off(self):
        self.assertEqual(
            ps.get_current_delay(), ps.BASE_DELAY_SECONDS * ps.DELAY_INCREASE_FACTOR
        )

    def assert_no_back_off(self):
        self.assertEqual(ps.get_current_delay(), ps.BASE_DELAY_SECONDS)

    def test_large_file_is_not_strain(self):
        self.call(seconds=6, size=10 * MB)
        self.assert_no_back_off()

    def test_large_file_below_the_minimum_rate_is_strain(self):
        self.call(seconds=14, size=10 * MB)
        self.assert_backed_off()

    def test_small_slow_response_is_strain(self):
        self.call(seconds=3.5, size=1000)
        self.assert_backed_off()

    def test_streamed_body_is_not_allowed_for(self):
        self.call(seconds=6, size=10 * MB, stream=True)
        self.assert_backed_off()

    def test_429_and_5xx_are_strain_whatever_the_size(self):
        for status in (429, 500, 503):
            with self.subTest(status=status):
                ps._current_delay = ps.BASE_DELAY_SECONDS
                self.call(seconds=0.1, size=MB, status=status)
                self.assert_backed_off()

    def test_delay_eases_back_to_the_base_after_fast_responses(self):
        ps._current_delay = ps.BASE_DELAY_SECONDS * 1.2
        for _ in range(ps.SUCCESS_STREAK_BEFORE_DECREASE):
            self.call(seconds=0.1)
        self.assert_no_back_off()


class BaseDelayTest(unittest.TestCase):
    def read(self, value):
        with mock.patch.dict(os.environ, {ps.BASE_DELAY_ENV: value}):
            return ps.read_base_delay()

    def test_default_when_unset_or_empty(self):
        self.assertEqual(self.read(""), ps.DEFAULT_BASE_DELAY_SECONDS)
        with mock.patch.dict(os.environ):
            os.environ.pop(ps.BASE_DELAY_ENV, None)
            self.assertEqual(ps.read_base_delay(), ps.DEFAULT_BASE_DELAY_SECONDS)

    def test_value_in_range(self):
        self.assertEqual(self.read("0.05"), 0.05)
        self.assertEqual(self.read("5"), 5)

    def test_invalid_value_exits(self):
        for value in ("0", "0.01", "6", "-1", "nan", "0,05", "fast"):
            with self.subTest(value=value), mock.patch("builtins.print"):
                with self.assertRaises(SystemExit):
                    self.read(value)


if __name__ == "__main__":
    unittest.main()
