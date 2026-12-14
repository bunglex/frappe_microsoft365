"""Regression tests for long calendar field values."""

import frappe

from frappe_microsoft365 import microsoft_calendar_sync as sync
from frappe_microsoft365.tests.test_calendar_sync import (
    SyncTestCase,
    ms_event,
)


class TestLongCalendarFields(SyncTestCase):

    def test_long_location_is_preserved(self):
        location = "https://example.com/meeting/" + "a" * 300

        event = ms_event(
            location={"displayName": location}
        )

        self.assertEqual(
            sync._upsert_event(self.calendar, event),
            "created",
        )

        stored = frappe.db.get_value(
            "Event",
            {"custom_microsoft_event_id": event["id"]},
            "location",
        )

        self.assertEqual(stored, location)
