"""Regression tests for configurable calendar coverage."""

from unittest.mock import patch

import frappe
from frappe.utils import get_datetime, add_to_date

from frappe_microsoft365 import microsoft_calendar_sync as sync
from frappe_microsoft365 import microsoft_graph as graph
from frappe_microsoft365.tests.test_calendar_sync import (
    CALENDAR,
    SyncTestCase,
    ms_event,
)

GRAPH = "https://graph.microsoft.com/v1.0"


class TestFixedCalendarWindow(SyncTestCase):

    def setUp(self):
        super().setUp()

        frappe.db.set_value(
            "Microsoft Calendar",
            CALENDAR,
            {
                "sync_history_mode": "Fixed Start Date",
                "sync_history_start": "2000-01-01",
                "sync_future_days": 365,
                "sync_renewal_days": 30,
            },
        )

        self.calendar.reload()

    def _stored(self, field):
        return frappe.db.get_value(
            "Microsoft Calendar", CALENDAR, field
        )

    def _pull_at(self, when, events=None, next_link=None):
        self.calendar.reload()

        delta = (
            None if next_link else
            f"{GRAPH}/me/calendarView/delta?$deltatoken=done"
        )

        with (
            patch.object(
                sync, "now_datetime",
                return_value=get_datetime(when)
            ),
            patch.object(
                graph, "graph_delta",
                return_value=(events or [], delta, next_link)
            ) as request,
        ):
            sync._pull(self.calendar)

        return request.call_args_list[0].args[0]

    def test_fixed_window_is_persisted(self):
        now = get_datetime("2026-12-14 12:00:00")

        self._pull_at(now)

        self.assertEqual(
            get_datetime(self._stored("delta_window_start")),
            get_datetime("2000-01-01")
        )

        self.assertEqual(
            get_datetime(self._stored("delta_window_end")),
            add_to_date(now, days=395)
        )

        self.assertTrue(self._stored("delta_window_config"))

    def test_fixed_start_survives_renewal(self):
        self._pull_at("2026-12-14 12:00:00")

        url = self._pull_at("2027-01-15 12:00:00")

        self.assertIn("startDateTime=", url)

        self.assertEqual(
            get_datetime(self._stored("delta_window_start")),
            get_datetime("2000-01-01")
        )

    def test_incremental_sync_reuses_delta_link(self):
        self._pull_at("2026-12-14 12:00:00")
        old = self._stored("delta_link")

        url = self._pull_at("2026-12-15 12:00:00")

        self.assertEqual(url, old)

    def test_changed_start_date_reinitialises_window(self):
        self._pull_at("2026-12-14 12:00:00")

        frappe.db.set_value(
            "Microsoft Calendar", CALENDAR,
            "sync_history_start", "2007-01-01"
        )

        url = self._pull_at("2026-12-15 12:00:00")

        self.assertIn("startDateTime=", url)

        self.assertEqual(
            get_datetime(self._stored("delta_window_start")),
            get_datetime("2007-01-01")
        )

    def test_unfinished_round_keeps_original_boundary(self):
        resume = (
            f"{GRAPH}/me/calendarView/delta?$skiptoken=page2"
        )

        self._pull_at(
            "2026-12-14 12:00:00",
            next_link=resume
        )

        self.assertEqual(
            get_datetime(self._stored("delta_next_window_start")),
            get_datetime("2000-01-01")
        )

        url = self._pull_at("2026-12-15 12:00:00")

        self.assertEqual(url, resume)

        self.assertEqual(
            get_datetime(self._stored("delta_window_start")),
            get_datetime("2000-01-01")
        )

        self.assertFalse(
            self._stored("delta_next_window_start")
        )

    def test_configuration_change_restarts_unfinished_round(self):
        resume = (
            f"{GRAPH}/me/calendarView/delta?$skiptoken=page2"
        )

        self._pull_at(
            "2026-12-14 12:00:00",
            next_link=resume
        )

        frappe.db.set_value(
            "Microsoft Calendar", CALENDAR,
            "sync_history_start", "2007-01-01"
        )

        url = self._pull_at("2026-12-15 12:00:00")

        self.assertNotEqual(url, resume)
        self.assertIn("startDateTime=", url)

        self.assertEqual(
            get_datetime(self._stored("delta_window_start")),
            get_datetime("2007-01-01")
        )

    def test_historical_event_remains_after_renewal(self):
        event = ms_event(
            "ms-historical-2007",
            subject="Historical appointment",
            start={
                "dateTime": "2007-06-01T09:00:00",
                "timeZone": "UTC"
            },
            end={
                "dateTime": "2007-06-01T10:00:00",
                "timeZone": "UTC"
            },
        )

        self._pull_at("2026-12-14 12:00:00", [event])

        original = self._event_for("ms-historical-2007")
        self.assertIsNotNone(original)

        self._pull_at("2027-01-15 12:00:00", [event])

        current = self._event_for("ms-historical-2007")

        self.assertEqual(current.name, original.name)
        self.assertFalse(current.custom_microsoft_orphaned)

    def test_old_deletion_cannot_remove_confirmed_event(self):
        event = ms_event(
            "ms-renewal-conflict",
            subject="Historical appointment",
        )

        self._pull_at(
            "2026-12-14 12:00:00",
            events=[event],
        )

        original = self._event_for(
            "ms-renewal-conflict"
        ).name

        removed = {
            "id": "ms-renewal-conflict",
            "@removed": {"reason": "deleted"},
        }

        delta = (
            f"{GRAPH}/me/calendarView/delta"
            "?$deltatoken=renewed"
        )

        self.calendar.reload()

        with (
            patch.object(
                sync, "now_datetime",
                return_value=get_datetime("2027-01-15 12:00:00"),
            ),
            patch.object(
                graph, "graph_delta",
                side_effect=[
                    ([event], delta, None),
                    ([removed], delta, None),
                ],
            ) as request,
        ):
            sync._pull(self.calendar)

        self.assertEqual(request.call_count, 2)

        current = self._event_for("ms-renewal-conflict")

        self.assertEqual(current.name, original)
        self.assertFalse(current.custom_microsoft_orphaned)

    def test_failed_import_retains_watermark_and_retries(self):
        self._pull_at("2026-12-14 12:00:00")

        original_link = self._stored("delta_link")

        event = ms_event(
            "ms-retry-import",
            subject="Recoverable appointment",
        )

        new_link = (
            f"{GRAPH}/me/calendarView/delta"
            "?$deltatoken=recovered"
        )

        self.calendar.reload()

        with (
            patch.object(
                sync, "now_datetime",
                return_value=get_datetime("2026-12-15 12:00:00"),
            ),
            patch.object(
                graph, "graph_delta",
                return_value=([event], new_link, None),
            ),
            patch.object(
                sync, "_upsert_event",
                side_effect=ValueError("Simulated import failure"),
            ),
            patch.object(frappe, "log_error"),
        ):
            with self.assertRaises(sync.MsGraphError):
                sync._pull(self.calendar)

        self.assertEqual(
            self._stored("delta_link"),
            original_link,
        )

        self.calendar.reload()

        with (
            patch.object(
                sync, "now_datetime",
                return_value=get_datetime("2026-12-15 12:00:00"),
            ),
            patch.object(
                graph, "graph_delta",
                return_value=([event], new_link, None),
            ),
        ):
            sync._pull(self.calendar)

        self.assertEqual(
            self._stored("delta_link"),
            new_link,
        )

        self.assertEqual(
            self._event_for("ms-retry-import").subject,
            "Recoverable appointment",
        )

    def test_removed_event_that_still_exists_is_retained(self):
        event = ms_event(
            "ms-moved-event",
            subject="Original appointment",
        )

        self._pull_at("2026-12-14 12:00:00", events=[event])

        original = self._event_for("ms-moved-event").name

        moved = dict(event)
        moved["subject"] = "Moved appointment"
        moved["start"] = {
            "dateTime": "2030-01-01T09:00:00",
            "timeZone": "UTC",
        }
        moved["end"] = {
            "dateTime": "2030-01-01T10:00:00",
            "timeZone": "UTC",
        }

        removed = {
            "id": "ms-moved-event",
            "@removed": {"reason": "deleted"},
        }

        with patch.object(
            graph, "graph_request", return_value=moved
        ):
            self._pull_at(
                "2026-12-15 12:00:00",
                events=[removed],
            )

        current = self._event_for("ms-moved-event")

        self.assertEqual(current.name, original)
        self.assertEqual(current.subject, "Moved appointment")
        self.assertFalse(current.custom_microsoft_orphaned)

    def test_verified_remote_deletion_removes_event(self):
        event = ms_event("ms-verified-deletion")

        self._pull_at("2026-12-14 12:00:00", events=[event])

        removed = {
            "id": "ms-verified-deletion",
            "@removed": {"reason": "deleted"},
        }

        with patch.object(
            graph, "graph_request",
            side_effect=graph.MsGraphNotFound("Not found"),
        ):
            self._pull_at(
                "2026-12-15 12:00:00",
                events=[removed],
            )

        self.assertIsNone(
            self._event_for("ms-verified-deletion")
        )

    def test_failed_deletion_verification_retains_event(self):
        event = ms_event("ms-unverified-deletion")

        self._pull_at("2026-12-14 12:00:00", events=[event])

        original_link = self._stored("delta_link")

        removed = {
            "id": "ms-unverified-deletion",
            "@removed": {"reason": "deleted"},
        }

        with (
            patch.object(
                graph, "graph_request",
                side_effect=ConnectionError("Offline"),
            ),
            patch.object(frappe, "log_error"),
        ):
            with self.assertRaises(sync.MsGraphError):
                self._pull_at(
                    "2026-12-15 12:00:00",
                    events=[removed],
                )

        self.assertIsNotNone(
            self._event_for("ms-unverified-deletion")
        )

        self.assertEqual(
            self._stored("delta_link"),
            original_link,
        )
