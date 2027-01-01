"""Calendar safety regressions. Graph and OAuth stop at the transport boundary."""

from contextlib import ExitStack
from unittest.mock import patch

import frappe
import requests

from frappe_microsoft365 import calendar_binding as binding
from frappe_microsoft365 import microsoft_calendar_sync as sync
from frappe_microsoft365 import microsoft_meetings, microsoft_rsvp
from frappe_microsoft365.frappe_microsoft_365.doctype.microsoft_calendar import microsoft_calendar as calendar
from frappe_microsoft365.tests.network import Response, fake_graph
from frappe_microsoft365.tests.test_calendar_sync import (
	CALENDAR,
	HEALTHY_QUEUE,
	SyncTestCase,
	_ensure_user,
	ms_attendee,
	ms_event,
)

REMOVED = {"@removed": {"reason": "deleted"}}


class CalendarSafetyCase(SyncTestCase):
	def setUp(self):
		# Native integration tests share a transaction within a class. Include
		# user, mirror and secondary calendar fixtures in this test's rollback.
		frappe.db.savepoint("calendar_safety_fixture")
		self.addCleanup(frappe.db.rollback, save_point="calendar_safety_fixture")
		super().setUp()
		self.addCleanup(frappe.set_user, "Administrator")
		self.other_name = "_Test second calendar binding " + frappe.generate_hash(length=10)
		stack = ExitStack()
		self.addCleanup(stack.close)
		stack.enter_context(patch.object(sync.background, "health", return_value=HEALTHY_QUEUE))
		self.queue = stack.enter_context(patch.object(frappe, "enqueue"))
		stack.enter_context(patch.object(frappe.db, "commit"))
		frappe.db.set_value("Microsoft Calendar", CALENDAR, {
			"push_to_microsoft_calendar": 1, "sync_edit_imported_events": 1,
		})
		self.calendar.reload()
		self.connection = binding.identity(self.calendar)

	def _other(self, owner="Administrator"):
		doc = frappe.get_doc(
			doctype="Microsoft Calendar", account_name=self.other_name, user=owner, authorized=1, enabled=1,
			push_to_microsoft_calendar=1, pull_from_microsoft_calendar=1, sync_edit_imported_events=1,
		).insert()
		frappe.db.set_value("Microsoft Calendar", self.other_name, {"microsoft_account_id": "another-oid", "ms_calendar_id": "default"})
		return doc.reload()

	def _job_for(self, kind):
		method = f"{sync.__name__}.{kind}_event_in_graph"
		jobs = [call.kwargs for call in self.queue.call_args_list if call.args and call.args[0] == method]
		self.assertTrue(jobs)
		args = jobs[-1]
		self.assertTrue(args["enqueue_after_commit"])
		self.assertEqual(args["connection"], self.connection)
		self.assertEqual(args["event_owner"], frappe.session.user)
		payload = {k: v for k, v in args.items() if k not in (
			"queue", "timeout", "job_id", "deduplicate", "enqueue_after_commit",
		)}
		self.assertEqual(set(payload), {"calendar_name", "ms_event_id", "event_name", "event_owner", "connection"})
		return payload

	def _edit(self, event, **changes):
		event.update(changes)
		event.save()
		return self._job_for("patch")


class TestScopedLock(CalendarSafetyCase):
	def test_single_appointment_lock_does_not_scan_the_calendar_index(self):
		query = sync._scoped_event_query(CALENDAR, ["one-appointment"])
		sql = query.get_sql()
		self.assertIn("custom_microsoft_calendar", sql)
		self.assertIn("custom_microsoft_event_id", sql)
		if frappe.db.db_type == "mariadb":
			self.assertIn("FOR UPDATE", sql)
			self.assertIn("FORCE INDEX", sql)
			self.assertIn("custom_microsoft_event_id_index", sql)
		self.assertEqual(len(query.run()), 0)


class TestConfirmedPatch(CalendarSafetyCase):
	def setUp(self):
		super().setUp()
		self.event = self._local_event(ms_id="target")
		self.remote = {"id": "target", "@odata.etag": "original-version", "subject": self.event.subject}
		self.confirmed = self.event.custom_microsoft_sync_state
		self.job = self._edit(self.event, subject="Owner revision")

	def _unchanged(self):
		event = self.event.reload()
		self.assertEqual(event.subject, "Owner revision")
		self.assertEqual(event.custom_microsoft_calendar, CALENDAR)
		self.assertEqual(event.custom_microsoft_event_id, "target")
		self.assertEqual(event.custom_microsoft_sync_state, self.confirmed)
		self.assertTrue(event.custom_microsoft_pending_changes)
		self.assertTrue(event.custom_microsoft_pending_error)
		self.assertFalse(event.custom_microsoft_web_link)

	def _remote(self, method, url, kwargs):
		self.assertTrue(url.endswith("/me/events/target"))
		if method == "GET":
			return Response(200, self.remote)
		self.assertEqual(method, "PATCH")
		self.assertEqual(kwargs["headers"]["If-Match"], "original-version")
		self.assertEqual(kwargs["json"], {"subject": "Owner revision"})
		self.remote.update(subject="Owner revision", webLink="https://example.invalid/link")
		return Response(200, self.remote)

	def test_ack_failure_and_retry_reconcile_without_a_second_write(self):
		write = frappe.db.set_value

		def fail(doctype, name, values, *args, **kwargs):
			if doctype == "Event" and name == self.event.name and isinstance(values, dict):
				if values.get("custom_microsoft_event_id") == "target":
					raise RuntimeError("metadata write failed")
			return write(doctype, name, values, *args, **kwargs)

		with fake_graph(self._remote) as calls:
			with patch.object(frappe.db, "set_value", side_effect=fail):
				self.assertFalse(sync.patch_event_in_graph(**self.job))
			self._unchanged()
			self.assertFalse(sync.patch_event_in_graph(**self.job))
			self.assertFalse(sync.patch_event_in_graph(**self.job))
		self.assertEqual([m for m, *_ in calls], ["GET", "PATCH", "GET"])
		self.event.reload()
		self.assertFalse(self.event.custom_microsoft_pending_changes)
		self.assertFalse(self.event.custom_microsoft_pending_error)
		self.assertEqual(self.event.custom_microsoft_web_link, self.remote["webLink"])
		self.assertEqual(sync._stored_sync_state(self.event), sync._sync_state_of(sync._event_to_graph_body(self.event)))

	def test_readback_failure_rolls_back_all_metadata_and_preserves_intervening_edits(self):
		read = frappe.db.get_value
		faults = []

		def bad_read(doctype, name=None, fields="name", *args, **kwargs):
			row = read(doctype, name, fields, *args, **kwargs)
			if doctype == "Event" and name == self.event.name and isinstance(fields, list):
				if "custom_microsoft_sync_state" in fields:
					faults.append(True)
					row.custom_microsoft_event_id = "truncated"
			return row

		with fake_graph(self._remote) as calls:
			with patch.object(frappe.db, "get_value", side_effect=bad_read):
				self.assertFalse(sync.patch_event_in_graph(**self.job))
			self.assertEqual(faults, [True])
			self._unchanged()
			self.remote["subject"] = "Outlook revision"
			self.assertEqual(sync._push(self.calendar), 0)
			self._unchanged()
		self.assertEqual([m for m, *_ in calls], ["GET", "PATCH", "GET"])
		self.assertEqual(self.remote["subject"], "Outlook revision")

	def test_missing_mismatched_or_uncertain_response_never_acknowledges(self):
		for result in ({}, {"id": "elsewhere"}, None):
			def network(method, url, kwargs):
				if method == "GET":
					return Response(200, self.remote)
				if result is None:
					raise requests.Timeout()
				return Response(200, result)

			with self.subTest(result=result), fake_graph(network) as calls:
				self.assertFalse(sync.patch_event_in_graph(**self.job))
				self.assertEqual([m for m, *_ in calls], ["GET", "PATCH"])
				self._unchanged()

	def test_etag_and_matching_remote_id_required_before_patch(self):
		for remote in ({"id": "target"}, {"id": "other", "@odata.etag": "v1"}, {**self.remote, "isCancelled": True}):
			with self.subTest(remote=remote), fake_graph(lambda *_: Response(200, remote)) as calls:
				self.assertFalse(sync.patch_event_in_graph(**self.job))
				self.assertEqual([m for m, *_ in calls], ["GET"])
				self._unchanged()

	def test_intervening_outlook_revert_cannot_be_replayed_as_an_unseen_edit(self):
		with fake_graph(self._remote) as calls:
			with patch.object(sync, "_save_acknowledgement", side_effect=RuntimeError("failed")):
				self.assertFalse(sync.patch_event_in_graph(**self.job))
			self.remote.update({"subject": "Local meeting", "@odata.etag": "later-version"})
			self.assertFalse(sync.patch_event_in_graph(**self.job))
			self._unchanged()
		self.assertEqual([m for m, *_ in calls], ["GET", "PATCH", "GET"])
		self.assertTrue(self.event.custom_microsoft_pending_base)

	def test_withdrawal_at_read_boundary_prevents_the_conditional_write(self):
		def withdraw(method, url, kwargs):
			self.assertEqual(method, "GET")
			frappe.db.set_value("Event", self.event.name, "custom_sync_with_microsoft_calendar", 0)
			return Response(200, self.remote)

		with fake_graph(withdraw) as calls:
			self.assertFalse(sync.patch_event_in_graph(**self.job))
		self.assertEqual([m for m, *_ in calls], ["GET"])
		self.assertFalse(self.event.reload().custom_sync_with_microsoft_calendar)
		self.assertEqual(self.event.custom_microsoft_sync_state, self.confirmed)
		self.assertTrue(self.event.custom_microsoft_pending_changes)
		self.assertFalse(self.event.custom_microsoft_pending_error)

	def test_preflight_version_is_stored_before_patch_and_opt_out_wins_on_relock(self):
		markers = []

		def withdraw():
			row = frappe.get_doc("Event", self.event.name)
			self.assertEqual(row.custom_microsoft_sync_state, self.confirmed)
			markers.append(sync._pending_local_base(row)["attempt"])
			if len(markers) == 1:
				frappe.db.set_value("Event", row.name, "custom_sync_with_microsoft_calendar", 0)

		with fake_graph(self._remote) as calls, patch.object(frappe.db, "commit", side_effect=withdraw):
			self.assertFalse(sync.patch_event_in_graph(**self.job))
		self.assertEqual([m for m, *_ in calls], ["GET"])
		self.assertEqual(markers, [binding.digest("target", "original-version")] * 2)
		self.assertFalse(self.event.reload().custom_sync_with_microsoft_calendar)
		self.assertTrue(self.event.custom_microsoft_pending_changes)
		self.assertEqual(self.event.custom_microsoft_sync_state, self.confirmed)

	def test_owner_revert_after_lost_ack_is_not_acknowledged_as_a_noop(self):
		with fake_graph(self._remote) as calls:
			with patch.object(sync, "_save_acknowledgement", side_effect=RuntimeError("failed")):
				self.assertFalse(sync.patch_event_in_graph(**self.job))
			revert = self._edit(self.event.reload(), subject="Local meeting")
			self.assertFalse(sync.patch_event_in_graph(**revert))
		self.assertEqual([m for m, *_ in calls], ["GET", "PATCH", "GET"])
		self.assertEqual(self.remote["subject"], "Owner revision")
		self.assertEqual(self.event.reload().subject, "Local meeting")
		self.assertTrue(self.event.custom_microsoft_pending_changes)
		self.assertTrue(self.event.custom_microsoft_pending_error)
		self.assertEqual(self.event.custom_microsoft_sync_state, self.confirmed)

	def test_contradictory_response_never_confirms_a_patch(self):
		with fake_graph(lambda *_: Response(200, self.remote)) as calls:
			self.assertFalse(sync.patch_event_in_graph(**self.job))
			self._unchanged()
		self.assertEqual([m for m, *_ in calls], ["GET", "PATCH"])

	def test_creation_helper_refuses_a_linked_event_or_an_existing_id(self):
		unlinked = self._local_event()
		with fake_graph(lambda *_: Response(500)) as calls:
			self.assertFalse(self._complete_post(self.event, {"id": "new-id"}))
			self.assertFalse(self._complete_post(unlinked, {"id": "target"}))
			self.assertFalse(calls)
		self.assertEqual(self.event.reload().custom_microsoft_event_id, "target")
		self.assertEqual(self.event.custom_microsoft_sync_state, self.confirmed)
		self.assertFalse(unlinked.reload().custom_microsoft_event_id)

	def test_outlook_change_during_patch_is_not_overwritten(self):
		with fake_graph(lambda m, *_: Response(200, self.remote) if m == "GET" else Response(412, {})) as calls:
			self.assertFalse(sync.patch_event_in_graph(**self.job))
			self._unchanged()
			self.remote["subject"] = "New in Outlook"
			self.assertFalse(sync.patch_event_in_graph(**self.job))
			self._unchanged()
		self.assertEqual([m for m, *_ in calls], ["GET", "PATCH", "GET"])

	def test_pending_local_change_survives_a_pull_and_tombstone(self):
		for item in (ms_event("target", subject="Other"), {"id": "target", **REMOVED}):
			with self.subTest(item=item), fake_graph(lambda *_: Response(200, {
				"value": [item], "@odata.deltaLink": "new-link",
			})) as calls:
				with self.assertRaisesRegex(sync.MsGraphError, "retained"):
					sync._pull(self.calendar)
				self.assertEqual([m for m, *_ in calls], ["GET"])
				self.assertFalse(self.calendar.reload().delta_link)
				self.assertEqual(self.event.reload().subject, "Owner revision")
				self.assertEqual(self.event.custom_microsoft_sync_state, self.confirmed)
				self.assertTrue(self.event.custom_microsoft_pending_changes)
		self.assertTrue(self.event.custom_microsoft_orphaned)

	def test_attendee_merge_preserves_both_outlook_additions_and_removals(self):
		remote = {"attendees": [ms_attendee("Remote", "extra@example.test", "accepted")]}
		wanted = [ms_attendee("Removed", "old@example.test"), ms_attendee("Added", "new@example.test")]
		merged = sync._merged_attendees(remote, wanted, {"attendees": ["old@example.test"]})
		self.assertEqual([sync._attendee_address(a) for a in merged], ["extra@example.test", "new@example.test"])
		self.assertNotIn("status", merged[0])


class TestOwnerApproval(CalendarSafetyCase):
	def test_owner_can_add_teams_to_the_linked_meeting_only_once(self):
		event = self._local_event(ms_id="linked")
		job = self._edit(event, custom_add_teams_meeting=1)
		remote = {"id": "linked", "@odata.etag": "v1", "isOnlineMeeting": False, "subject": event.subject}

		def transport(method, url, kwargs):
			if method == "PATCH":
				remote.update(kwargs["json"])
				remote["onlineMeeting"] = {"joinUrl": "https://example.invalid/teams"}
			return Response(200, remote)

		with fake_graph(transport) as calls:
			self.assertTrue(sync.patch_event_in_graph(**job))
			self.assertEqual(event.reload().custom_teams_join_url, "https://example.invalid/teams")
			self.assertEqual(event.custom_microsoft_event_id, "linked")
			self.assertFalse(sync.patch_event_in_graph(**job))
			job = self._edit(event, subject="Updated")
			self.assertTrue(sync.patch_event_in_graph(**job))
		self.assertEqual([m for m, *_ in calls], ["GET", "PATCH", "GET", "PATCH"])
		self.assertEqual(calls[1][2]["json"], {"isOnlineMeeting": True, "onlineMeetingProvider": "teamsForBusiness"})
		self.assertEqual(calls[-1][2]["json"], {"subject": "Updated"})
		self.assertEqual(event.reload().custom_teams_join_url, "https://example.invalid/teams")

	def test_public_editor_can_save_local_fields_only(self):
		event = self._local_event(ms_id="public", event_type="Public")
		owner_job = self._edit(event, subject="Owner revision")
		editor = _ensure_user("public-editor@example.test")
		frappe.set_user(editor)
		event.reload()
		self.assertTrue(event.has_permission("write"))
		self.assertFalse(frappe.has_permission("Microsoft Calendar", "write", doc=CALENDAR))
		self.queue.reset_mock()
		with fake_graph(lambda *_: Response(500)) as calls:
			for values in (
				{"subject": "Edit"}, {"location": "Office"}, {"description": "Edit"},
				{"starts_on": "2026-09-15 08:45:00"}, {"all_day": 1},
				{"custom_add_teams_meeting": 1}, {"custom_sync_with_microsoft_calendar": 0},
				{"repeat_this_event": 1, "repeat_on": "Weekly", "tuesday": 1},
				{"owner": editor, "subject": "Spoofed"},
				{"event_participants": [{"reference_doctype": "User", "reference_docname": editor}]},
			):
				with self.subTest(fields=list(values)), self.assertRaises(frappe.PermissionError):
					event.reload().update(values).save()
			self.assertEqual(event.reload().subject, "Owner revision")
			self.assertFalse(event.event_participants)
			self.assertFalse(event.custom_add_teams_meeting)
			event.color = "#ABCDEF"
			event.save()
			self.assertEqual(event.reload().color, "#ABCDEF")
			self.assertFalse(sync.patch_event_in_graph(**owner_job))
			self.assertFalse(sync.patch_event_in_graph(**{**owner_job, "event_owner": editor}))
			self.assertFalse(calls)
			self.assertFalse([c for c in self.queue.call_args_list if "microsoft_calendar_sync" in str(c)])
		frappe.set_user("Administrator")
		with fake_graph(lambda method, *_: Response(200, {
			"id": "public", "subject": "Local meeting" if method == "GET" else "Owner revision", "@odata.etag": "v1",
		})) as calls:
			self.assertTrue(sync.patch_event_in_graph(**owner_job))
		self.assertEqual([m for m, *_ in calls], ["GET", "PATCH"])
		self.assertEqual(calls[-1][2]["json"], {"subject": "Owner revision"})

	def test_unapproved_revision_sealed_off_from_worker_and_scheduler(self):
		event = self._local_event(ms_id="public", event_type="Public")
		job = self._edit(event, subject="Owner revision")
		new = self._local_event()
		create = self._job_for("create")
		# A direct database change is not an owner save, even with the same modified_by.
		for row in (event, new):
			frappe.db.set_value("Event", row.name, "subject", "Unapproved")
		with fake_graph(lambda *_: Response(500)) as calls:
			self.assertFalse(sync.patch_event_in_graph(**job))
			self.assertFalse(sync.create_event_in_graph(**create))
			self.assertEqual(sync._push(self.calendar), 0)
		self.assertFalse(calls)
		self.assertTrue(event.reload().custom_microsoft_pending_changes)
		self.assertFalse(new.reload().custom_microsoft_event_id)

	def test_owner_opt_out_and_initial_choice_are_preserved(self):
		other = self._other()
		unlinked = self._local_event(custom_sync_with_microsoft_calendar=0, custom_microsoft_calendar=None)
		unlinked.custom_sync_with_microsoft_calendar = 1
		unlinked.custom_microsoft_calendar = other.name
		unlinked.save()
		self.assertEqual(unlinked.reload().custom_microsoft_calendar, self.other_name)
		linked = self._local_event(ms_id="opt-out")
		state = linked.custom_microsoft_sync_state
		self.queue.reset_mock()
		linked.custom_sync_with_microsoft_calendar = 0
		linked.save()
		self.assertEqual(linked.reload().custom_microsoft_event_id, "opt-out")
		self.assertEqual(linked.custom_microsoft_sync_state, state)
		self.queue.assert_not_called()

	def test_a_teams_series_cannot_be_moved_or_detached_with_forged_fields(self):
		self._other()
		event = self._local_event(
			ms_id="master", custom_add_teams_meeting=1, custom_teams_join_url="https://example.test/join",
			custom_microsoft_web_link="https://example.test/web", custom_microsoft_online_meeting_id="online",
			custom_microsoft_series_master_id="master", repeat_this_event=1, repeat_on="Weekly", tuesday=1,
		)
		fields = (
			"custom_microsoft_calendar", "custom_sync_with_microsoft_calendar", "custom_microsoft_event_id",
			"custom_teams_join_url", "custom_microsoft_web_link", "custom_microsoft_online_meeting_id",
			"custom_microsoft_series_master_id", "custom_microsoft_sync_state", "repeat_on", "tuesday",
		)
		before = tuple(event.get(f) for f in fields)
		with fake_graph(lambda *_: Response(500)) as calls:
			for destination, tick in ((self.other_name, 0), (self.other_name, 1), (None, 0)):
				event.reload()
				event.custom_microsoft_calendar = destination
				event.custom_sync_with_microsoft_calendar = tick
				event.custom_microsoft_event_id = None
				self.queue.reset_mock()
				with self.assertRaisesRegex(frappe.ValidationError, "original Microsoft Calendar"):
					event.save()
				self.queue.assert_not_called()
				event.reload()
				self.assertEqual(tuple(event.get(f) for f in fields), before)
			self.assertFalse(calls)

	def test_admin_cannot_use_someone_elses_teams_or_rsvp(self):
		other = self._other(_ensure_user("other-owner@example.test"))
		sync._upsert_event(other, ms_event("reply", isOrganizer=False))
		event = self._event_for("reply")
		with fake_graph(lambda *_: Response(500)) as calls:
			with self.assertRaises(frappe.PermissionError):
				microsoft_meetings.create_meeting(self.other_name, "Meeting", "2027-01-02 10:00:00")
			with self.assertRaises(frappe.PermissionError):
				microsoft_rsvp.respond_to_event(event.name, "accept")
		self.assertFalse(calls)

	def test_insert_cannot_manufacture_an_existing_link(self):
		with self.assertRaisesRegex(frappe.ValidationError, "assign an Outlook"):
			frappe.get_doc(
				doctype="Event", subject="Spoofed", starts_on="2027-01-03 10:00:00", event_type="Private",
				custom_sync_with_microsoft_calendar=1, custom_microsoft_calendar=CALENDAR,
				custom_microsoft_event_id="someone-elses-meeting",
			).insert()


class TestDelayedWork(CalendarSafetyCase):
	def test_connection_switch_back_and_legacy_jobs_are_held(self):
		event = self._local_event(ms_id="delete")
		event.delete()
		job = self._job_for("delete")
		with fake_graph(lambda *_: Response(204)) as calls:
			sync.delete_event_in_graph(CALENDAR, "delete", event_owner="Administrator")
			frappe.db.set_value("Microsoft Calendar", CALENDAR, "microsoft_account_id", "new-oid")
			calendar._unlink_events_of_previous_account(CALENDAR)
			self.assertFalse(sync.delete_event_in_graph(**job))
			frappe.db.set_value("Microsoft Calendar", CALENDAR, {"microsoft_account_id": "synthetic-owner", "ms_calendar_id": "default"})
			calendar._unlink_events_of_previous_account(CALENDAR)
			self.assertNotEqual(binding.identity(self.calendar.reload()), self.connection)
			self.assertFalse(sync.delete_event_in_graph(**job))
			self.assertFalse(sync.run_sync_job(CALENDAR, connection=self.connection)["ok"])
			self.assertFalse(sync.run_sync_job(CALENDAR)["ok"])
			self.assertFalse(calls)

	def test_no_mailbox_identity_no_dispatch(self):
		event = self._local_event()
		create = self._job_for("create")
		frappe.db.set_value("Microsoft Calendar", CALENDAR, "microsoft_account_id", None)
		with fake_graph(lambda *_: Response(500)) as calls:
			self.assertFalse(sync.create_event_in_graph(**create))
			self.assertFalse(sync.create_event_in_graph(event.name))
			self.assertFalse(sync.enqueue_sync(CALENDAR)["queued"])
			self.assertEqual(sync._push(self.calendar), 0)
			self.assertFalse(calls)
		self.assertFalse(event.reload().custom_microsoft_event_id)

	def test_both_workers_and_scan_recheck_every_switch(self):
		new = self._local_event()
		create = self._job_for("create")
		event = self._local_event(ms_id="same")
		update = self._edit(event, subject="Changed")
		for doctype, field, value in (
			("Event", "custom_sync_with_microsoft_calendar", 0),
			("Event", "custom_pulled_from_microsoft", 1),
			("Event", "owner", "Guest"),
			("Event", "custom_microsoft_calendar", self.other_name),
			("Event", "custom_microsoft_event_id", "another"),
			("Microsoft Calendar", "authorized", 0),
			("Microsoft Calendar", "enabled", 0),
			("Microsoft Calendar", "push_to_microsoft_calendar", 0),
			("Microsoft Calendar", "user", "Guest"),
			("Microsoft Calendar", "microsoft_account_id", "switched"),
			("Microsoft Calendar", "sync_generation", "recreated"),
		):
			with self.subTest(field=field), fake_graph(lambda *_: Response(500)) as calls:
				frappe.db.savepoint("withdrawn")
				for name in ([event.name, new.name] if doctype == "Event" else [CALENDAR]):
					frappe.db.set_value(doctype, name, field, value)
				self.assertFalse(sync.create_event_in_graph(**create))
				self.assertFalse(sync.patch_event_in_graph(**update))
				self.assertEqual(sync._push(self.calendar), 0)
				self.assertFalse(calls)
				frappe.db.rollback(save_point="withdrawn")
		self.assertTrue(event.reload().custom_microsoft_pending_changes)
		self.assertFalse(new.reload().custom_microsoft_event_id)

	def test_reused_calendar_name_cannot_authorise_delete(self):
		event = self._local_event(ms_id="former")
		event.delete()
		job = self._job_for("delete")
		self.calendar.delete()
		frappe.get_doc(
			doctype="Microsoft Calendar", account_name=CALENDAR, authorized=1, enabled=1,
			user="Administrator", push_to_microsoft_calendar=1,
		).insert()
		frappe.db.set_value("Microsoft Calendar", CALENDAR, {"microsoft_account_id": "synthetic-owner", "ms_calendar_id": "default"})
		with fake_graph(lambda *_: Response(204)) as calls:
			self.assertFalse(sync.delete_event_in_graph(**job))
			self.assertFalse(calls)

	def test_ordinary_owner_delete_still_works(self):
		event = self._local_event(ms_id="deleted/opaque")
		event.delete()
		job = self._job_for("delete")
		with fake_graph(lambda *_: Response(204)) as calls:
			self.assertTrue(sync.delete_event_in_graph(**job))
		self.assertEqual([m for m, *_ in calls], ["DELETE"])
		self.assertTrue(calls[0][1].endswith("deleted%2Fopaque"))

	def test_legacy_comparison_stays_pending_until_acknowledged(self):
		event = self._local_event(ms_id="old")
		event.db_set("custom_microsoft_sync_state", None)
		frappe.db.set_value("Microsoft Calendar", CALENDAR, {
			"sync_generation": None, "last_sync": frappe.utils.now_datetime(),
		})
		self.connection = binding.identity(self.calendar.reload())
		job = self._edit(event, subject="Revised")
		self.assertFalse(event.reload().custom_microsoft_sync_state)
		self.assertIn("baseline", sync._pending_local_base(event))
		remote = {"id": "old", "subject": "Local meeting", "@odata.etag": "one"}
		with fake_graph(lambda m, *_: Response(200, remote) if m == "GET" else Response(412, {})) as calls:
			self.assertFalse(sync.patch_event_in_graph(**job))
		self.assertEqual([m for m, *_ in calls], ["GET", "PATCH"])
		self.assertFalse(event.reload().custom_microsoft_sync_state)
		self.assertTrue(event.custom_microsoft_pending_error)
		self.assertTrue(event.custom_microsoft_pending_changes)
		self.assertTrue(sync._pending_local_base(event)["baseline"])

	def test_original_owner_and_account_cannot_be_replaced_via_desk(self):
		self.calendar.user = _ensure_user("other-owner@example.test")
		with self.assertRaisesRegex(frappe.ValidationError, "another user"):
			self.calendar.save()
		self.calendar.reload()
		self.calendar.ms_calendar_id = "substitute"
		self.calendar.authorized = 0
		self.calendar.microsoft_account_id = "forged"
		self.calendar.save()
		self.assertTrue(self.calendar.reload().authorized)
		self.assertEqual(binding.identity(self.calendar), self.connection)

	def test_generation_cannot_be_changed_by_an_ordinary_save(self):
		self.calendar.sync_generation = "forged"
		self.calendar.save()
		self.assertEqual(binding.identity(self.calendar.reload()), self.connection)


class TestScopedPull(CalendarSafetyCase):
	DELTA = "https://graph.microsoft.com/v1.0/me/calendarView/delta"

	def _page(self, doc, items):
		def network(method, url, kwargs):
			self.assertEqual(method, "GET")
			self.assertTrue(url.startswith(self.DELTA))
			return Response(200, {"value": items, "@odata.deltaLink": self.DELTA + "?next=1"})

		with fake_graph(network) as calls:
			result = sync._pull(doc.reload())
			self.assertEqual(len(calls), 1)
			return result

	def _mirror(self, doc, ms_id, **values):
		self.assertEqual(sync._upsert_event(doc, ms_event(ms_id, **values)), "created")
		return frappe.get_doc("Event", {
			"custom_microsoft_event_id": ms_id, "custom_microsoft_calendar": doc.name,
		})

	def _exists(self, event):
		return bool(frappe.db.exists("Event", event.name))

	def test_equal_ids_on_two_mailboxes_have_independent_pages_and_removals(self):
		other = self._other(_ensure_user("other-mailbox@example.test"))
		self.queue.reset_mock()
		first = self._mirror(self.calendar, "shared", subject="First")
		self.assertEqual(self._page(other, [ms_event("shared", subject="Second")]), (1, 0))
		second = frappe.get_doc("Event", {"custom_microsoft_calendar": self.other_name, "custom_microsoft_event_id": "shared"})
		self.assertNotEqual(first.name, second.name)
		self.assertEqual(second.owner, other.user)
		self.assertEqual(second.subject, "Second")
		self.assertTrue(second.custom_microsoft_seen_in_round)
		self.assertFalse(first.reload().custom_microsoft_seen_in_round)
		self.assertEqual(self._page(other, [{"id": "shared", **REMOVED}]), (0, 1))
		self.assertFalse(self._exists(second))
		self.assertEqual(first.reload().subject, "First")
		self.assertFalse(first.custom_microsoft_orphaned)
		self.assertTrue(binding.matches(first, self.calendar))
		self.queue.assert_called_once()
		self.assertEqual(self.queue.call_args.args[0], "frappe.model.delete_doc.delete_dynamic_links")
		self.assertEqual(self.queue.call_args.kwargs["name"], second.name)

	def test_same_owner_different_calendar_direct_lookup_and_stale_map(self):
		other = self._other()
		first = self._mirror(self.calendar, "identical", subject="Keep")
		page = sync._existing_event_map(self.calendar, ["identical"])
		item = {"id": "identical", **REMOVED}
		with self.assertRaisesRegex(sync.MsGraphError, "different connection"):
			sync._upsert_event(other, item, page)
		self.assertEqual(sync._upsert_event(other, item), "skipped")
		self._mirror(other, "identical", subject="Other")
		self.assertEqual(sync._upsert_event(other, ms_event("identical", subject="New")), "updated")
		self.assertEqual(sync._upsert_event(other, item), "deleted")
		self.assertEqual(first.reload().subject, "Keep")

	def test_duplicate_within_one_connection_holds_page_and_outbound_work(self):
		linked = self._local_event(ms_id="duplicate")
		job = self._edit(linked, subject="Pending")
		duplicate = self._local_event(ms_id="duplicate")
		old = self.DELTA + "?original=1"
		resume = self.DELTA + "?resume=1"
		frappe.db.set_value("Microsoft Calendar", CALENDAR, {"delta_link": old, "delta_next_link": resume})
		with self.assertRaisesRegex(sync.MsGraphError, "Ambiguous"):
			self._page(self.calendar, [{"id": "duplicate", **REMOVED}])
		self.assertEqual(self.calendar.reload().delta_link, old)
		self.assertEqual(self.calendar.delta_next_link, resume)
		self.assertTrue(self._exists(duplicate))
		self.assertEqual(linked.reload().subject, "Pending")
		with fake_graph(lambda *_: Response(500)) as calls:
			self.assertFalse(sync.patch_event_in_graph(**job))
			self.assertEqual(sync._push(self.calendar), 0)
			self.assertFalse(calls)

	def test_changed_owner_account_or_generation_cannot_remove_or_reuse_a_link(self):
		event = self._mirror(self.calendar, "target")
		for doctype, name, field, value in (
			("Event", event.name, "owner", "Guest"),
			("Event", event.name, "custom_pulled_from_microsoft", 0),
			("Microsoft Calendar", CALENDAR, "microsoft_account_id", "replacement-oid"),
			("Microsoft Calendar", CALENDAR, "sync_generation", "replacement-version"),
		):
			with self.subTest(field=field):
				frappe.db.savepoint("stale_binding")
				frappe.db.set_value(doctype, name, field, value)
				with self.assertRaisesRegex(sync.MsGraphError, "original mailbox"):
					self._page(self.calendar, [{"id": "target", **REMOVED}])
				self.assertTrue(self._exists(event))
				self.assertFalse(self.calendar.reload().delta_link)
				frappe.db.rollback(save_point="stale_binding")
		self.assertEqual(self._page(self.calendar, [{"id": "target", **REMOVED}]), (0, 1))

	def test_detached_history_is_preserved_across_reused_identifiers(self):
		event = self._mirror(self.calendar, "reused", isOrganizer=True)
		event.subject = "Unsent"
		event.save()
		previous = (event.custom_microsoft_pending_changes, event.custom_microsoft_pending_base)
		self.assertTrue(all(previous))
		calendar._unlink_events_of_previous_account(CALENDAR)
		frappe.db.set_value("Microsoft Calendar", CALENDAR, "microsoft_account_id", "new-oid")
		with fake_graph(lambda *_: Response(500)) as calls:
			with self.assertRaises(sync.MsGraphError):
				sync._pull(self.calendar)
			self.assertFalse(sync._patch_imported_event(self.calendar, event))
			self.assertEqual(sync._push_pending_imported_events(self.calendar), 0)
			self.assertFalse(calls)
		self.calendar.reload()
		new = self._mirror(self.calendar, "reused", subject="New mailbox")
		self.assertNotEqual(new.name, event.name)
		self.assertEqual(self._page(self.calendar, [{"id": "reused", **REMOVED}]), (0, 1))
		event.reload()
		self.assertFalse(event.custom_microsoft_calendar)
		self.assertFalse(event.custom_sync_with_microsoft_calendar)
		self.assertEqual(event.custom_microsoft_event_id, "reused")
		self.assertEqual(event.subject, "Unsent")
		self.assertEqual((event.custom_microsoft_pending_changes, event.custom_microsoft_pending_base), previous)

	def test_pending_imported_tombstone_holds_the_checkpoint(self):
		event = self._mirror(self.calendar, "edited", isOrganizer=True)
		event.subject = "Owner revision"
		event.save()
		pending = event.custom_microsoft_pending_changes
		with self.assertRaisesRegex(sync.MsGraphError, "retained"):
			self._page(self.calendar, [{"id": "edited", **REMOVED}])
		self.assertFalse(self.calendar.reload().delta_link)
		self.assertTrue(event.reload().custom_microsoft_orphaned)
		self.assertEqual(event.custom_microsoft_pending_changes, pending)
		self.assertEqual(event.subject, "Owner revision")
		self.assertEqual(sync._push_pending_imported_events(self.calendar), 0)

	def test_missing_pending_import_survives_full_reads_in_both_deletion_modes(self):
		event = self._mirror(self.calendar, "unseen", isOrganizer=True)
		event.subject = "Pending"
		event.starts_on = frappe.utils.now_datetime()
		event.ends_on = frappe.utils.add_to_date(event.starts_on, hours=1)
		event.save()
		for delete in (False, True):
			with self.subTest(delete=delete), patch.object(sync, "_delete_orphans", return_value=delete):
				with self.assertRaisesRegex(sync.MsGraphError, "retained"):
					self._page(self.calendar, [])
				self.assertFalse(self.calendar.reload().delta_link)
				self.assertTrue(event.reload().custom_microsoft_orphaned)
				self.assertTrue(event.custom_microsoft_pending_changes)
				self.assertEqual(event.subject, "Pending")

	def _series(self):
		return self._local_event(
			ms_id="master", repeat_this_event=1, repeat_on="Weekly", tuesday=1,
			custom_microsoft_series_master_id="master",
		)

	def test_series_ownership_and_exceptions_are_scoped_to_the_calendar(self):
		other = self._other()
		master = self._series()
		self.assertIsNone(sync._is_ours(other, "master"))
		self.assertEqual(sync._is_ours(self.calendar, "master").name, master.name)
		occurrence = ms_event("occurrence", type="occurrence", seriesMasterId="master")
		self.assertEqual(sync._upsert_event(self.calendar, occurrence), "skipped")
		self.assertEqual(sync._upsert_event(other, occurrence), "created")
		local = self._mirror(self.calendar, "changed", type="exception", seriesMasterId="master")
		foreign = self._mirror(other, "changed", type="exception", seriesMasterId="master")
		self.calendar.flags.series_to_check = {"master"}
		with (
			patch.object(sync, "_delete_orphans", return_value=True),
			fake_graph(lambda *_: Response(404, {"error": {"code": "ErrorItemNotFound"}})) as calls,
		):
			self.assertEqual(sync._settle_our_series(self.calendar), 1)
			self.assertEqual([m for m, *_ in calls], ["GET"])
		self.assertFalse(self._exists(local))
		self.assertFalse(self._exists(master))
		self.assertTrue(self._exists(foreign))
		self.assertTrue(binding.matches(foreign.reload(), other))
		self.assertTrue(self._event_for("occurrence"))

	def test_outstanding_exception_prevents_series_removal(self):
		master = self._series()
		mirror = self._mirror(self.calendar, "change", type="exception", seriesMasterId="master")
		# Historical pending data may exist even for a currently unsupported edit.
		mirror.db_set("custom_microsoft_pending_changes", '{"subject":"Review me"}')
		self.calendar.flags.series_to_check = {"master"}
		with (
			patch.object(sync, "_delete_orphans", return_value=True),
			fake_graph(lambda *_: Response(404, {"error": {"code": "ErrorItemNotFound"}})) as calls,
		):
			with self.assertRaisesRegex(sync.MsGraphError, "retained"):
				sync._finish_page(self.calendar)
			self.assertEqual([m for m, *_ in calls], ["GET"])
		self.assertTrue(self._exists(master))
		self.assertTrue(mirror.reload().custom_microsoft_pending_changes)
		self.assertTrue(mirror.custom_microsoft_orphaned)

	def test_series_404_does_not_authorise_deletion_after_a_binding_change(self):
		master = self._series()
		other = self._other()
		exception = self._mirror(self.calendar, "changed", type="exception", seriesMasterId="master")
		self.calendar.flags.series_to_check = {"master"}

		def missing(method, url, kwargs):
			self.assertEqual(method, "GET")
			frappe.db.set_value("Event", master.name, "custom_microsoft_calendar", other.name)
			return Response(404, {"error": {"code": "ErrorItemNotFound"}})

		with patch.object(sync, "_delete_orphans", return_value=True), fake_graph(missing) as calls:
			with self.assertRaisesRegex(sync.MsGraphError, "series link changed"):
				sync._finish_page(self.calendar)
			self.assertEqual([m for m, *_ in calls], ["GET"])
		self.assertEqual(master.reload().custom_microsoft_calendar, other.name)
		self.assertFalse(master.custom_microsoft_orphaned)
		self.assertTrue(self._exists(exception))

	def test_truncated_master_scan_cannot_consume_an_unidentified_removal(self):
		first = self._series()
		second = self._local_event(
			ms_id="second", repeat_this_event=1, repeat_on="Weekly", tuesday=1,
			custom_microsoft_series_master_id="second",
		)
		with patch.object(sync, "SERIES_CHECKS_PER_RUN", 1):
			with self.assertRaisesRegex(sync.MsGraphError, "Too many possible Outlook series removals"):
				self._page(self.calendar, [{"id": "unidentified", **REMOVED}])
		self.assertFalse(self.calendar.reload().delta_link)
		self.assertFalse(self.calendar.delta_next_link)
		self.assertFalse(first.reload().custom_microsoft_orphaned)
		self.assertFalse(second.reload().custom_microsoft_orphaned)

	def test_inconsistent_master_reference_holds_unidentified_removal(self):
		master = self._series()
		master.db_set("custom_microsoft_series_master_id", "unrelated")
		with self.assertRaisesRegex(sync.MsGraphError, "refers to another master"):
			self._page(self.calendar, [{"id": "unidentified", **REMOVED}])
		self.assertFalse(self.calendar.reload().delta_link)
		self.assertTrue(self._exists(master))
		self.assertFalse(master.reload().custom_microsoft_orphaned)

	def test_mismatched_series_on_tombstone_cannot_delete_exception(self):
		event = self._mirror(self.calendar, "change", type="exception", seriesMasterId="master")
		with self.assertRaisesRegex(sync.MsGraphError, "retained"):
			self._page(self.calendar, [{"id": "change", "seriesMasterId": "other", **REMOVED}])
		self.assertTrue(self._exists(event))
		self.assertFalse(self.calendar.reload().delta_link)

	def test_explicit_master_tombstone_preserves_a_pending_exception(self):
		master = self._series()
		mirror = self._mirror(self.calendar, "change", type="exception", seriesMasterId="master")
		mirror.db_set("custom_microsoft_pending_changes", '{"location":{"displayName":"Unsent"}}')
		with self.assertRaisesRegex(sync.MsGraphError, "retained"):
			self._page(self.calendar, [{"id": "master", **REMOVED}])
		self.assertTrue(master.reload().custom_microsoft_orphaned)
		self.assertTrue(mirror.reload().custom_microsoft_pending_changes)
		self.assertFalse(self.calendar.reload().delta_link)

	def test_opted_out_master_is_untouched_and_gets_no_new_mirrors(self):
		master = self._series()
		master.custom_sync_with_microsoft_calendar = 0
		master.save()
		for kind in ("occurrence", "exception"):
			with self.subTest(kind=kind):
				event = ms_event("new", type=kind, seriesMasterId="master")
				self.assertEqual(sync._upsert_event(self.calendar, event), "skipped")
				self.assertIsNone(self._event_for("new"))
		self.assertFalse(master.reload().custom_sync_with_microsoft_calendar)

	def test_a_single_appointment_is_not_evidence_of_a_series(self):
		event = self._local_event(ms_id="one-off")
		item = ms_event("new", type="occurrence", seriesMasterId="one-off")
		with self.assertRaisesRegex(sync.MsGraphError, "retained"):
			self._page(self.calendar, [item])
		self.assertFalse(self.calendar.reload().delta_link)
		self.assertFalse(event.reload().custom_microsoft_series_master_id)
		self.assertIsNone(self._event_for("new"))

	def test_imported_approval_cannot_send_over_an_edit_made_while_opted_out(self):
		event = self._mirror(self.calendar, "edit", isOrganizer=True)
		event.subject = "Approved"
		event.save()
		event.custom_sync_with_microsoft_calendar = 0
		event.subject = "Later local revision"
		event.save()
		event.custom_sync_with_microsoft_calendar = 1
		event.save()
		with fake_graph(lambda *_: Response(500)) as calls:
			self.assertEqual(sync._push_pending_imported_events(self.calendar), 0)
			self.assertFalse(calls)
		self.assertEqual(event.reload().subject, "Later local revision")
		self.assertTrue(event.custom_microsoft_pending_changes)
		self.assertTrue(event.custom_microsoft_pending_error)

	def test_imported_revert_after_lost_response_requires_review_and_keeps_checkpoint(self):
		event = self._mirror(self.calendar, "reverted", isOrganizer=True)
		event.subject = "Owner edit"
		event.save()
		remote = ms_event("reverted", isOrganizer=True, **{"@odata.etag": "before"})
		original = self.calendar.delta_link

		def transport(method, url, kwargs):
			if method == "GET":
				return Response(200, remote)
			self.assertEqual(method, "PATCH")
			self.assertEqual(kwargs["headers"]["If-Match"], "before")
			self.assertEqual(sync._pending_imported_base(event.reload())["attempt"], binding.digest("reverted", "before"))
			raise requests.Timeout()

		with fake_graph(transport) as calls:
			self.assertEqual(sync._push_pending_imported_events(self.calendar), 0)
			remote["@odata.etag"] = "reverted-in-outlook"
			self.assertEqual(sync._push_pending_imported_events(self.calendar), 0)
			review = sync.review_imported_edit(event.name)
			self.assertEqual(review["groups"][0]["state"], "conflict")
			self.assertEqual([m for m, *_ in calls], ["GET", "PATCH", "GET", "GET"])
		with self.assertRaisesRegex(sync.MsGraphError, "retained"):
			self._page(self.calendar, [remote])
		self.assertEqual(self.calendar.reload().delta_link, original)
		self.assertEqual(event.reload().subject, "Owner edit")
		self.assertTrue(event.custom_microsoft_pending_changes)
		self.assertTrue(event.custom_microsoft_pending_error)
		sync._resolve_imported_edit_locked(event.name, CALENDAR, review["revision"], {"subject": "outlook"}, remote)
		self.assertEqual(event.reload().subject, remote["subject"])
		self.assertFalse(event.custom_microsoft_pending_base)
		self.assertFalse(event.custom_microsoft_pending_changes)

	def test_previous_round_removals_consult_this_connection_only(self):
		other = self._other()
		first = self._mirror(self.calendar, "old")
		second = self._mirror(other, "old")
		with fake_graph(lambda *_: Response(200, {
			"value": [{"id": "old", **REMOVED}], "@odata.deltaLink": self.DELTA + "?previous=done",
		})) as calls:
			with binding.incoming(other):
				self.assertEqual(sync._drain_previous_round(other, self.DELTA + "?previous=1"), 1)
			self.assertEqual([m for m, *_ in calls], ["GET"])
		self.assertTrue(self._exists(first))
		self.assertFalse(self._exists(second))

	def test_incomplete_previous_round_holds_the_old_checkpoint(self):
		old = self.DELTA + "?old=1"
		frappe.db.set_value("Microsoft Calendar", CALENDAR, "delta_link", old)
		item = self._mirror(self.calendar, "do-not-discard")

		def transport(method, url, kwargs):
			self.assertEqual(method, "GET")
			if url == old:
				return Response(200, {
					"value": [{"id": "do-not-discard", **REMOVED}], "@odata.nextLink": old + "&page=2",
				})
			return Response(200, {"value": [], "@odata.deltaLink": self.DELTA + "?fresh=1"})

		with patch.object(sync.graph, "MAX_PAGES", 1), fake_graph(transport) as calls:
			with self.assertRaisesRegex(sync.MsGraphError, "incomplete"):
				sync._pull(self.calendar.reload())
			self.assertEqual([m for m, *_ in calls], ["GET", "GET"])
		self.assertEqual(self.calendar.reload().delta_link, old)
		self.assertTrue(self._exists(item))

	def test_imported_catch_up_requires_the_same_enabled_connection(self):
		event = self._mirror(self.calendar, "edit", isOrganizer=True)
		event.subject = "Owner edit"
		event.save()
		for field, value in (
			("push_to_microsoft_calendar", 0), ("authorized", 0), ("enabled", 0),
			("sync_edit_imported_events", 0), ("sync_generation", "new-version"),
			("microsoft_account_id", "another-account"),
		):
			with self.subTest(field=field), fake_graph(lambda *_: Response(500)) as calls:
				frappe.db.savepoint("stale_import")
				frappe.db.set_value("Microsoft Calendar", CALENDAR, field, value)
				self.assertFalse(sync._patch_imported_event(self.calendar, event))
				self.assertEqual(sync._push_pending_imported_events(self.calendar), 0)
				self.assertFalse(calls)
				self.assertTrue(event.reload().custom_microsoft_pending_changes)
				frappe.db.rollback(save_point="stale_import")
		remote = ms_event("edit", isOrganizer=True, **{"@odata.etag": "version"})
		with fake_graph(lambda m, *_: Response(200, remote if m == "GET" else {"id": "edit", "subject": "Owner edit"})) as calls:
			self.assertEqual(sync._push_pending_imported_events(self.calendar), 1)
			self.assertEqual([m for m, *_ in calls], ["GET", "PATCH"])
			self.assertEqual(calls[-1][2]["json"], {"subject": "Owner edit"})
			self.assertEqual(calls[-1][2]["headers"]["If-Match"], "version")
		self.assertFalse(event.reload().custom_microsoft_pending_changes)
		self.assertFalse(event.custom_microsoft_pending_base)
