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
        self.enterContext(patch.object(frappe.db, "commit"))
        self._rename("Local title")

        with patch.object(
            graph,
            "graph_request",
            side_effect=[self.remote, {"id": self.ms_id, "subject": "Local title"}],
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
                side_effect=[self.remote, {"id": self.ms_id, "subject": "Scheduled update"}],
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
                side_effect=[self.remote, {"id": self.ms_id, "subject": "Retry this update"}],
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

    def test_original_baseline_is_captured(self):
        self._rename("Local title")

        self.assertEqual(
            json.loads(self.event.custom_microsoft_pending_base),
            {"subject": "Original appointment"},
        )

    def test_repeated_edits_preserve_original_baseline(self):
        self._rename("First title")
        self._rename("Second title")

        self.assertEqual(
            json.loads(self.event.custom_microsoft_pending_base),
            {"subject": "Original appointment"},
        )

    def test_competing_title_change_blocks_patch(self):
        self._rename("Local title")

        remote = dict(self.remote)
        remote["subject"] = "Different Outlook title"

        with patch.object(
            graph, "graph_request", return_value=remote
        ) as request:
            with self.assertRaises(frappe.ValidationError):
                sync._patch_imported_event(
                    self.calendar, self.event
                )

        self.assertEqual(request.call_count, 1)

        self.event.reload()
        self.assertEqual(self.event.subject, "Local title")
        self.assertTrue(self.event.custom_microsoft_pending_changes)

    def test_independent_remote_location_change_is_preserved(self):
        self.enterContext(patch.object(frappe.db, "commit"))
        self._rename("Local title")

        remote = dict(self.remote)
        remote["location"] = {"displayName": "New Outlook location"}

        with patch.object(
            graph, "graph_request", side_effect=[remote, {"id": self.ms_id, "subject": "Local title"}]
        ) as request:
            self.assertTrue(
                sync._patch_imported_event(
                    self.calendar, self.event
                )
            )

        self.assertEqual(
            request.call_args_list[1].kwargs["json"],
            {"subject": "Local title"},
        )

    def test_identical_remote_edit_requires_no_patch(self):
        self._rename("Identical title")

        remote = dict(self.remote)
        remote["subject"] = "Identical title"

        with patch.object(
            graph, "graph_request", return_value=remote
        ) as request:
            self.assertTrue(
                sync._patch_imported_event(
                    self.calendar, self.event
                )
            )

        self.assertEqual(request.call_count, 1)

    def test_acknowledgement_clears_baseline(self):
        self._rename("Local title")

        sync._acknowledge_imported_edit(
            self.event, {"subject": "Local title"}
        )

        self.event.reload()

        self.assertFalse(self.event.custom_microsoft_pending_changes)
        self.assertFalse(self.event.custom_microsoft_pending_base)

    def test_newer_edit_advances_acknowledged_baseline(self):
        self._rename("First title")
        self._rename("Second title")

        sync._acknowledge_imported_edit(
            self.event, {"subject": "First title"}
        )

        self.event.reload()

        self.assertEqual(
            json.loads(self.event.custom_microsoft_pending_base),
            {"subject": "First title"},
        )

        self.assertEqual(
            json.loads(self.event.custom_microsoft_pending_changes),
            {"subject": "Second title"},
        )

    def test_missing_baseline_blocks_unsafe_patch(self):
        self._rename("Local title")

        self.event.db_set("custom_microsoft_pending_base", None)

        with patch.object(
            graph, "graph_request", return_value=self.remote
        ) as request:
            with self.assertRaises(frappe.ValidationError):
                sync._patch_imported_event(
                    self.calendar, self.event
                )

        self.assertEqual(request.call_count, 1)

    def test_equivalent_datetime_formats(self):
        original = dict(self.remote)

        equivalent = dict(original)
        equivalent["start"] = {
            "dateTime": "2026-09-15T09:00:00",
            "timeZone": "UTC",
        }
        equivalent["end"] = {
            "dateTime": "2026-09-15T09:30:00",
            "timeZone": "UTC",
        }

        keys = ("start", "end", "isAllDay")

        self.assertEqual(
            sync._normalise_imported_properties(original, keys),
            sync._normalise_imported_properties(equivalent, keys),
        )

    def test_location_metadata_does_not_create_false_conflict(self):
        original = {
            "location": {"displayName": "Room 1"}
        }

        remote = {
            "location": {
                "displayName": "Room 1",
                "locationType": "default",
                "uniqueId": "Room 1",
            }
        }

        self.assertEqual(
            sync._normalise_imported_properties(
                original, ("location",)
            ),
            sync._normalise_imported_properties(
                remote, ("location",)
            ),
        )

    def test_review_displays_all_three_versions(self):
        self._rename("Local title")

        remote = dict(self.remote, subject="Outlook title")

        with patch.object(graph, "graph_request", return_value=remote):
            review = sync.review_imported_edit(self.event.name)

        group = review["groups"][0]

        self.assertEqual(group["state"], "conflict")
        self.assertEqual(group["original"]["subject"], "Original appointment")
        self.assertEqual(group["frappe"]["subject"], "Local title")
        self.assertEqual(group["outlook"]["subject"], "Outlook title")
        self.assertTrue(review["revision"])

    def test_resolution_keep_outlook(self):
        self._rename("Local title")

        remote = dict(self.remote, subject="Outlook title")

        with patch.object(graph, "graph_request", return_value=remote) as request:
            review = sync.review_imported_edit(self.event.name)

            result = sync._resolve_imported_edit_locked(
                self.event.name,
                CALENDAR,
                review["revision"],
                {"subject": "outlook"},
            )

        self.event.reload()

        self.assertTrue(result["resolved"])
        self.assertFalse(result["pending"])
        self.assertEqual(self.event.subject, "Outlook title")
        self.assertFalse(self.event.custom_microsoft_pending_changes)
        self.assertFalse(self.event.custom_microsoft_pending_base)

        self.assertTrue(
            all(call.args[0] == "GET" for call in request.call_args_list)
        )

    def test_resolution_keep_frappe(self):
        self.enterContext(patch.object(frappe.db, "commit"))
        self._rename("Local title")

        remote = dict(self.remote, subject="Outlook title")

        with patch.object(graph, "graph_request", return_value=remote):
            review = sync.review_imported_edit(self.event.name)

            result = sync._resolve_imported_edit_locked(
                self.event.name,
                CALENDAR,
                review["revision"],
                {"subject": "frappe"},
            )

        self.event.reload()

        self.assertTrue(result["resolved"])
        self.assertTrue(result["pending"])

        self.assertEqual(
            json.loads(self.event.custom_microsoft_pending_base),
            {"subject": "Outlook title"},
        )

        self.assertEqual(
            json.loads(self.event.custom_microsoft_pending_changes),
            {"subject": "Local title"},
        )

        with patch.object(
            graph, "graph_request", side_effect=[remote, {"id": self.ms_id, "subject": "Local title"}]
        ) as request:
            self.assertTrue(
                sync._patch_imported_event(self.calendar, self.event)
            )

        self.assertEqual(
            request.call_args_list[1].kwargs["json"],
            {"subject": "Local title"},
        )

    def test_resolution_rejects_new_remote_version(self):
        self._rename("Local title")

        remote = dict(self.remote, subject="Outlook title")

        with patch.object(graph, "graph_request", return_value=remote):
            review = sync.review_imported_edit(self.event.name)

        remote["@odata.etag"] = 'W/"new-version"'
        remote["subject"] = "Another Outlook title"

        with patch.object(graph, "graph_request", return_value=remote):
            with self.assertRaises(frappe.ValidationError):
                sync._resolve_imported_edit_locked(
                    self.event.name,
                    CALENDAR,
                    review["revision"],
                    {"subject": "outlook"},
                )

        self.event.reload()
        self.assertEqual(self.event.subject, "Local title")

    def test_resolution_rejects_new_local_edit(self):
        self._rename("Local title")

        remote = dict(self.remote, subject="Outlook title")

        with patch.object(graph, "graph_request", return_value=remote):
            review = sync.review_imported_edit(self.event.name)

            self._rename("Newer local title")

            with self.assertRaises(frappe.ValidationError):
                sync._resolve_imported_edit_locked(
                    self.event.name,
                    CALENDAR,
                    review["revision"],
                    {"subject": "outlook"},
                )

        self.event.reload()
        self.assertEqual(self.event.subject, "Newer local title")

    def test_resolution_preserves_independent_pending_location(self):
        self._rename("Local title")

        self.event.location = "New local location"
        self.event.save(ignore_permissions=True)
        self.event.reload()

        remote = dict(self.remote, subject="Outlook title")

        with patch.object(graph, "graph_request", return_value=remote):
            review = sync.review_imported_edit(self.event.name)

            sync._resolve_imported_edit_locked(
                self.event.name,
                CALENDAR,
                review["revision"],
                {"subject": "outlook"},
            )

        self.event.reload()

        self.assertEqual(self.event.subject, "Outlook title")
        self.assertEqual(self.event.location, "New local location")

        self.assertEqual(
            json.loads(self.event.custom_microsoft_pending_changes),
            {"location": {"displayName": "New local location"}},
        )

    def test_review_rejects_non_owner(self):
        self._rename("Local title")

        previous = frappe.session.user

        try:
            frappe.set_user("Guest")

            with patch.object(graph, "graph_request") as request:
                with self.assertRaises(frappe.PermissionError):
                    sync.review_imported_edit(self.event.name)

            request.assert_not_called()

        finally:
            frappe.set_user(previous)

    def test_resolution_rejects_invalid_choice(self):
        self._rename("Local title")

        remote = dict(self.remote, subject="Outlook title")

        with patch.object(graph, "graph_request", return_value=remote):
            review = sync.review_imported_edit(self.event.name)

            with self.assertRaises(frappe.ValidationError):
                sync._resolve_imported_edit_locked(
                    self.event.name,
                    CALENDAR,
                    review["revision"],
                    {"subject": "invalid"},
                )

    def test_resolution_graph_request_precedes_row_lock(self):
        self._rename("Local title")

        remote = dict(self.remote, subject="Outlook title")

        with patch.object(graph, "graph_request", return_value=remote):
            review = sync.review_imported_edit(self.event.name)

        operations = []
        original_get_value = frappe.db.get_value

        def tracked_get_value(*args, **kwargs):
            if (
                args
                and args[0] == "Event"
                and kwargs.get("for_update")
            ):
                operations.append("row_lock")

            return original_get_value(*args, **kwargs)

        def tracked_graph(*args, **kwargs):
            operations.append("graph")
            self.assertNotIn("row_lock", operations)
            return remote

        with (
            patch.object(
                frappe.db, "get_value",
                side_effect=tracked_get_value,
            ),
            patch.object(
                graph, "graph_request",
                side_effect=tracked_graph,
            ),
        ):
            result = sync._resolve_imported_edit_locked(
                self.event.name,
                CALENDAR,
                review["revision"],
                {"subject": "outlook"},
            )

        self.assertTrue(result["resolved"])
        self.assertEqual(operations, ["graph", "row_lock"])

    def test_locked_resolution_reuses_remote_response(self):
        self._rename("Local title")

        remote = dict(self.remote, subject="Outlook title")

        with patch.object(graph, "graph_request", return_value=remote):
            review = sync.review_imported_edit(self.event.name)

        with patch.object(graph, "graph_request") as request:
            result = sync._resolve_imported_edit_locked(
                self.event.name,
                CALENDAR,
                review["revision"],
                {"subject": "outlook"},
                remote=remote,
            )

        request.assert_not_called()
        self.assertTrue(result["resolved"])

        self.event.reload()
        self.assertEqual(self.event.subject, "Outlook title")
        self.assertFalse(self.event.custom_microsoft_pending_changes)
