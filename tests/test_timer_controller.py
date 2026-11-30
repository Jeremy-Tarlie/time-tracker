"""TimerState / format_elapsed / discard helpers."""

from __future__ import annotations

import unittest
from datetime import datetime, timedelta
from unittest.mock import patch

from time_tracker.timer_controller import (
    TimerState,
    can_discard_session,
    format_elapsed,
    resolve_quit_with_active_session,
)


class TestFormatElapsed(unittest.TestCase):
    def test_zero(self) -> None:
        self.assertEqual(format_elapsed(0), "00:00:00")

    def test_hours_minutes_seconds(self) -> None:
        self.assertEqual(format_elapsed(3661), "01:01:01")


class TestTimerState(unittest.TestCase):
    def test_begin_and_pause(self) -> None:
        timer = TimerState()
        gen = timer.begin("P1", now=datetime(2026, 1, 1, 12, 0, 0))
        self.assertTrue(timer.tracking)
        self.assertEqual(timer.active_project, "P1")
        self.assertGreater(gen, 0)
        with (
            patch("time_tracker.timer_controller.clear_active_session"),
            patch("time_tracker.timer_controller.save_active_session"),
        ):
            timer.elapsed = 10.0
            pause_gen = timer.pause()
            self.assertTrue(timer.paused)
            self.assertFalse(timer.running)
            self.assertEqual(timer.accumulated, 10.0)
            self.assertNotEqual(pause_gen, gen)

    def test_stop_clock_returns_session(self) -> None:
        timer = TimerState()
        timer.begin("P1", now=datetime(2026, 1, 1, 12, 0, 0))
        timer.elapsed = 30.0
        timer.accumulated = 30.0
        timer.paused = True
        with patch("time_tracker.timer_controller.clear_active_session"):
            project, _start, _end, elapsed = timer.stop_clock()
        self.assertEqual(project, "P1")
        self.assertEqual(elapsed, 30.0)
        self.assertFalse(timer.tracking)

    def test_begin_with_past_now_elapses_correctly(self) -> None:
        timer = TimerState()
        past = datetime.now() - timedelta(hours=2)
        timer.begin("P1", now=past)
        elapsed = timer.tick_elapsed()
        self.assertGreaterEqual(elapsed, 2 * 3600 - 2)
        self.assertLess(elapsed, 2 * 3600 + 5)

    def test_begin_accepts_future_now(self) -> None:
        """Validation « pas de futur » est côté UI, pas du contrôleur."""
        timer = TimerState()
        future = datetime.now() + timedelta(hours=1)
        timer.begin("P1", now=future)
        self.assertEqual(timer.start_time, future)

    def test_discard_after_begin_resets_to_idle(self) -> None:
        timer = TimerState()
        gen_before = timer.begin("P1", now=datetime(2026, 1, 1, 12, 0, 0))
        timer.elapsed = 45.0
        with patch("time_tracker.timer_controller.clear_active_session") as clear_mock:
            discarded = timer.discard_clock()
        self.assertTrue(discarded)
        clear_mock.assert_called_once()
        self.assertFalse(timer.tracking)
        self.assertFalse(timer.running)
        self.assertFalse(timer.paused)
        self.assertIsNone(timer.active_project)
        self.assertIsNone(timer.start_time)
        self.assertEqual(timer.elapsed, 0.0)
        self.assertEqual(timer.accumulated, 0.0)
        self.assertGreater(timer.timer_gen, gen_before)

    def test_discard_after_pause_resets_to_idle(self) -> None:
        timer = TimerState()
        timer.begin("P1", now=datetime(2026, 1, 1, 12, 0, 0))
        timer.elapsed = 20.0
        with (
            patch("time_tracker.timer_controller.clear_active_session"),
            patch("time_tracker.timer_controller.save_active_session"),
        ):
            gen_after_pause = timer.pause()
        with patch("time_tracker.timer_controller.clear_active_session") as clear_mock:
            discarded = timer.discard_clock()
        self.assertTrue(discarded)
        clear_mock.assert_called_once()
        self.assertFalse(timer.tracking)
        self.assertFalse(timer.paused)
        self.assertIsNone(timer.active_project)
        self.assertEqual(timer.elapsed, 0.0)
        self.assertEqual(timer.accumulated, 0.0)
        self.assertGreater(timer.timer_gen, gen_after_pause)

    def test_discard_when_idle_is_noop(self) -> None:
        timer = TimerState()
        gen_before = timer.timer_gen
        with patch("time_tracker.timer_controller.clear_active_session") as clear_mock:
            discarded = timer.discard_clock()
        self.assertFalse(discarded)
        clear_mock.assert_not_called()
        self.assertEqual(timer.timer_gen, gen_before)
        self.assertFalse(timer.tracking)
        self.assertEqual(timer.elapsed, 0.0)
        self.assertIsNone(timer.active_project)

    def test_double_discard_second_returns_false(self) -> None:
        timer = TimerState()
        timer.begin("P1", now=datetime(2026, 1, 1, 12, 0, 0))
        with patch("time_tracker.timer_controller.clear_active_session"):
            self.assertTrue(timer.discard_clock())
        gen_after_first = timer.timer_gen
        with patch("time_tracker.timer_controller.clear_active_session") as clear_mock:
            discarded_again = timer.discard_clock()
        self.assertFalse(discarded_again)
        clear_mock.assert_not_called()
        self.assertEqual(timer.timer_gen, gen_after_first)

    def test_stop_clock_keeps_elapsed_discard_resets_to_zero(self) -> None:
        stop_timer = TimerState()
        stop_timer.begin("P1", now=datetime(2026, 1, 1, 12, 0, 0))
        stop_timer.elapsed = 30.0
        stop_timer.accumulated = 30.0
        stop_timer.paused = True
        with patch("time_tracker.timer_controller.clear_active_session"):
            project, _start, _end, elapsed = stop_timer.stop_clock()
        self.assertEqual(project, "P1")
        self.assertEqual(elapsed, 30.0)

        discard_timer = TimerState()
        discard_timer.begin("P1", now=datetime(2026, 1, 1, 12, 0, 0))
        discard_timer.elapsed = 30.0
        discard_timer.accumulated = 30.0
        discard_timer.paused = True
        with patch("time_tracker.timer_controller.clear_active_session"):
            discarded = discard_timer.discard_clock()
        self.assertTrue(discarded)
        self.assertEqual(discard_timer.elapsed, 0.0)
        self.assertIsNone(discard_timer.active_project)

    def test_persist_after_discard_does_not_save(self) -> None:
        timer = TimerState()
        timer.begin("P1", now=datetime(2026, 1, 1, 12, 0, 0))
        timer.elapsed = 12.0
        with patch("time_tracker.timer_controller.clear_active_session"):
            self.assertTrue(timer.discard_clock())
        with (
            patch("time_tracker.timer_controller.clear_active_session") as clear_mock,
            patch("time_tracker.timer_controller.save_active_session") as save_mock,
        ):
            timer.persist()
        save_mock.assert_not_called()
        clear_mock.assert_called_once()


class TestCanDiscardSession(unittest.TestCase):
    def test_tracking_not_writing_allows_discard(self) -> None:
        self.assertTrue(can_discard_session(tracking=True, writing=False))

    def test_tracking_while_writing_blocks_discard(self) -> None:
        self.assertFalse(can_discard_session(tracking=True, writing=True))

    def test_idle_not_writing_blocks_discard(self) -> None:
        self.assertFalse(can_discard_session(tracking=False, writing=False))

    def test_idle_while_writing_blocks_discard(self) -> None:
        self.assertFalse(can_discard_session(tracking=False, writing=True))


class TestResolveQuitWithActiveSession(unittest.TestCase):
    def test_yes_means_stop_save(self) -> None:
        self.assertEqual(resolve_quit_with_active_session(True), "stop_save")

    def test_no_means_discard(self) -> None:
        self.assertEqual(resolve_quit_with_active_session(False), "discard")

    def test_cancel_means_abort(self) -> None:
        self.assertEqual(resolve_quit_with_active_session(None), "abort")


if __name__ == "__main__":
    unittest.main()
