"""Regression tests for historical Exchange calendar compatibility."""

from frappe_microsoft365 import microsoft_calendar_sync as sync
from frappe_microsoft365.tests.test_calendar_sync import (
    SyncTestCase,
    ms_event,
    ms_attendee,
)


class TestLegacyOrganizer(SyncTestCase):

    def test_legacy_exchange_organizer_imports(self):
        address = "/O=FIRST ORGANIZATION/OU=EXCHANGE/CN=RECIPIENTS/CN=TEST"

        event = ms_event(
            organizer={"emailAddress": {"address": address}},
            attendees=[
                ms_attendee("Example", "example@example.com")
            ],
        )

        values = sync._people_values(event)

        self.assertEqual(values["custom_microsoft_organizer"], "")
        self.assertIn(address, values["custom_microsoft_attendees"])
        self.assertIn(
            "example@example.com",
            values["custom_microsoft_attendees"],
        )

        self.assertEqual(
            sync._upsert_event(self.calendar, event),
            "created",
        )

    def test_valid_organizer_preserved(self):
        values = sync._people_values({
            "organizer": {
                "emailAddress": {"address": "test@example.com"}
            }
        })

        self.assertEqual(
            values["custom_microsoft_organizer"],
            "test@example.com",
        )

    def test_missing_organizer(self):
        values = sync._people_values({})
        self.assertEqual(values["custom_microsoft_organizer"], "")
        self.assertEqual(values["custom_microsoft_attendees"], "")

    def test_overlength_organizer(self):
        address = "a" * 250 + "@example.com"

        values = sync._people_values({
            "organizer": {
                "emailAddress": {"address": address}
            }
        })

        self.assertEqual(values["custom_microsoft_organizer"], "")
        self.assertIn(address, values["custom_microsoft_attendees"])
