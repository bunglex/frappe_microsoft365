"""Regression tests for editing imported Outlook appointments."""

import json
import uuid
from unittest.mock import patch

import frappe

from frappe_microsoft365 import microsoft_calendar_sync as sync
from frappe_microsoft365 import microsoft_graph as graph
from frappe_microsoft365.tests.test_calendar_sync import (
    CALENDAR,
    SyncTestCase,
    ms_event,
)


class TestImportedEditing(SyncTestCase):

    def setUp(self):
        super().setUp()

        frappe.db.set_value(
            "Microsoft Calendar",
            CALENDAR,
            {
                "sync_edit_imported_events": 1,
                "push_to_microsoft_calendar": 1,
            },
        )

        self.calendar.reload()

        self.ms_id = "ms-historical-" + uuid.uuid4().hex

        self.remote = ms_event(
            self.ms_id,
            subject="Original appointment",
            isOrganizer=True,
            type="singleInstance",
        )

        self.remote["@odata.etag"] = 'W/"test-version"'

        previous = frappe.flags.in_microsoft_sync
        frappe.flags.in_microsoft_sync = True

        try:
            sync._upsert_event(self.calendar, self.remote)
        finally:
            frappe.flags.in_microsoft_sync = previous

        self.event = self._event_for(self.ms_id)

    def _rename(self, title):
        previous_user = frappe.session.user

        try:
            frappe.set_user(self.event.owner)
            self.event.reload()
            self.event.subject = title
            self.event.save(ignore_permissions=True)
        finally:
            frappe.set_user(previous_user)

        self.event.reload()

    def test_rename_is_persisted(self):
        self._rename("Renamed appointment")

        self.assertEqual(
            json.loads(self.event.custom_microsoft_pending_changes),
            {"subject": "Renamed appointment"},
        )

    def test_pull_preserves_pending_title(self):
        self._rename("Local title")

        remote = dict(self.remote)
        remote["location"] = {"displayName": "New location"}

        previous = frappe.flags.in_microsoft_sync
        frappe.flags.in_microsoft_sync = True

        try:
            sync._upsert_event(self.calendar, remote)
        finally:
            frappe.flags.in_microsoft_sync = previous

        self.event.reload()

        self.assertEqual(self.event.subject, "Local title")
        self.assertEqual(self.event.location, "New location")

    def test_patch_sends_only_changed_subject(self):
        self._rename("Local title")

        with patch.object(
            graph,
            "graph_request",
            side_effect=[self.remote, {}],
        ) as request:
            self.assertTrue(
                sync._patch_imported_event(
                    self.calendar, self.event
                )
            )

        args, kwargs = request.call_args_list[1]

        self.assertEqual(args[0], "PATCH")
        self.assertEqual(kwargs["json"], {"subject": "Local title"})
        self.assertEqual(
            kwargs["headers"]["If-Match"],
            self.remote["@odata.etag"],
        )

    def test_success_acknowledges_pending_edit(self):
        self._rename("Local title")

        sync._acknowledge_imported_edit(
            self.event, {"subject": "Local title"}
        )

        self.event.reload()
        self.assertFalse(
            self.event.custom_microsoft_pending_changes
        )

    def test_newer_title_survives_acknowledgement(self):
        self._rename("First title")
        self._rename("Second title")

        sync._acknowledge_imported_edit(
            self.event, {"subject": "First title"}
        )

        self.event.reload()

        self.assertEqual(
            json.loads(self.event.custom_microsoft_pending_changes),
            {"subject": "Second title"},
        )

    def test_failed_patch_retains_pending_edit(self):
        self._rename("Local title")

        with patch.object(
            graph,
            "graph_request",
            side_effect=ConnectionError("Connection unavailable"),
        ):
            with self.assertRaises(ConnectionError):
                sync._patch_imported_event(
                    self.calendar, self.event
                )

        self.event.reload()

        self.assertEqual(
            json.loads(self.event.custom_microsoft_pending_changes),
            {"subject": "Local title"},
        )

    def test_remote_deletion_preserves_pending_edit(self):
        self._rename("Unsynchronised title")

        removed = {
            "id": self.ms_id,
            "@removed": {"reason": "deleted"},
        }

        previous = frappe.flags.in_microsoft_sync
        frappe.flags.in_microsoft_sync = True

        try:
            sync._upsert_event(self.calendar, removed)
        finally:
            frappe.flags.in_microsoft_sync = previous

        self.event.reload()

        self.assertEqual(self.event.subject, "Unsynchronised title")
        self.assertTrue(self.event.custom_microsoft_orphaned)
        self.assertTrue(self.event.custom_microsoft_pending_changes)
        self.assertTrue(self.event.custom_microsoft_pending_error)

    def test_full_reconciliation_preserves_pending_edit(self):
        self._rename("Unsynchronised title")

        with (
            patch.object(
                sync, "_unseen_mirrors",
                return_value=[self.event.name],
            ),
            patch.object(
                sync, "_delete_orphans",
                return_value=True,
            ),
        ):
            deleted = sync._settle_unseen_mirrors(
                self.calendar, "2028-01-01 00:00:00"
            )

        self.assertEqual(deleted, 0)

        self.event.reload()
        self.assertTrue(self.event.custom_microsoft_orphaned)
        self.assertTrue(self.event.custom_microsoft_pending_changes)

    def test_missing_etag_prevents_patch(self):
        self._rename("Local title")

        remote = dict(self.remote)
        remote.pop("@odata.etag", None)

        with patch.object(
            graph, "graph_request",
            return_value=remote,
        ) as request:
            with self.assertRaises(frappe.ValidationError):
                sync._patch_imported_event(
                    self.calendar, self.event
                )

        self.assertEqual(request.call_count, 1)

    def test_non_organizer_prevents_patch(self):
        self._rename("Local title")

        remote = dict(self.remote)
        remote["isOrganizer"] = False

        with patch.object(
            graph, "graph_request",
            return_value=remote,
        ) as request:
            with self.assertRaises(frappe.ValidationError):
                sync._patch_imported_event(
                    self.calendar, self.event
                )

        self.assertEqual(request.call_count, 1)

    def test_disabled_imported_editing_prevents_patch(self):
        self._rename("Local title")
        self.calendar.sync_edit_imported_events = 0

        with patch.object(graph, "graph_request") as request:
            self.assertFalse(
                sync._patch_imported_event(
                    self.calendar, self.event
                )
            )

        request.assert_not_called()

    def test_scheduled_push_sends_pending_edit(self):
        self._rename("Scheduled update")

        with (
            patch.object(
                graph, "graph_request",
                side_effect=[self.remote, {}],
            ) as request,
            patch.object(frappe.db, "commit"),
        ):
            count = sync._push_pending_imported_events(
                self.calendar
            )

        self.assertEqual(count, 1)
        self.assertEqual(request.call_count, 2)

        self.event.reload()

        self.assertFalse(
            self.event.custom_microsoft_pending_changes
        )

    def test_scheduled_push_retries_after_failure(self):
        self._rename("Retry this update")

        with (
            patch.object(
                graph, "graph_request",
                side_effect=ConnectionError("Offline"),
            ),
            patch.object(frappe.db, "commit"),
            patch.object(frappe, "log_error"),
        ):
            count = sync._push_pending_imported_events(
                self.calendar
            )

        self.assertEqual(count, 0)

        self.event.reload()

        self.assertTrue(
            self.event.custom_microsoft_pending_changes
        )
        self.assertTrue(
            self.event.custom_microsoft_pending_error
        )

        with (
            patch.object(
                graph, "graph_request",
                side_effect=[self.remote, {}],
            ),
            patch.object(frappe.db, "commit"),
        ):
            count = sync._push_pending_imported_events(
                self.calendar
            )

        self.assertEqual(count, 1)

        self.event.reload()

        self.assertFalse(
            self.event.custom_microsoft_pending_changes
        )
        self.assertFalse(
            self.event.custom_microsoft_pending_error
        )

    def test_account_switch_detaches_pending_imported_edit(self):
        from frappe_microsoft365.frappe_microsoft_365.doctype.microsoft_calendar.microsoft_calendar import (
            _unlink_events_of_previous_account,
        )

        self._rename("Pending historical edit")

        _unlink_events_of_previous_account(CALENDAR)

        self.event.reload()

        self.assertEqual(
            self.event.subject,
            "Pending historical edit",
        )

        self.assertFalse(
            self.event.custom_sync_with_microsoft_calendar
        )

        self.assertEqual(
            self.event.custom_microsoft_event_id,
            self.ms_id,
        )

        self.assertFalse(
            self.event.custom_microsoft_calendar
        )

        self.assertTrue(
            self.event.custom_microsoft_pending_changes
        )

        self.assertTrue(
            self.event.custom_microsoft_pending_error
        )

        with patch.object(graph, "graph_request") as request:
            self.assertFalse(
                sync._patch_imported_event(
                    self.calendar, self.event
                )
            )

        request.assert_not_called()

    def test_imported_event_cannot_change_calendar(self):
        self.event.custom_microsoft_calendar = None

        with self.assertRaises(frappe.ValidationError):
            self.event.save(ignore_permissions=True)

    def test_unticking_does_not_allow_calendar_change(self):
        self.event.custom_sync_with_microsoft_calendar = 0
        self.event.custom_microsoft_calendar = None

        with self.assertRaises(frappe.ValidationError):
            self.event.save(ignore_permissions=True)

    def test_imported_deletion_never_queues_remote_delete(self):
        with patch.object(
            sync, "_queue_or_do_it_after_commit"
        ) as queued:
            sync.event_on_trash(self.event)

        queued.assert_not_called()

    def test_case_sensitive_event_identifiers(self):
        upper_id = self.ms_id + "-ABC"
        lower_id = self.ms_id + "-abc"

        upper = dict(self.remote)
        upper.update(id=upper_id, subject="Uppercase appointment")

        lower = dict(self.remote)
        lower.update(id=lower_id, subject="Lowercase appointment")

        previous = frappe.flags.in_microsoft_sync
        frappe.flags.in_microsoft_sync = True

        try:
            sync._upsert_event(self.calendar, upper)
            sync._upsert_event(self.calendar, lower)

            first = self._event_for(upper_id)
            second = self._event_for(lower_id)

            self.assertIsNotNone(first)
            self.assertIsNotNone(second)
            self.assertNotEqual(first.name, second.name)

            upper["subject"] = "Updated uppercase appointment"

            sync._upsert_event(self.calendar, upper)

            first.reload()
            second.reload()

            self.assertEqual(
                first.subject, "Updated uppercase appointment"
            )
            self.assertEqual(
                second.subject, "Lowercase appointment"
            )

        finally:
            frappe.flags.in_microsoft_sync = previous
