"""Graph responses are synthetic. No credentials or network required."""

import json
from unittest.mock import patch

import frappe

from frappe_microsoft365 import calendar_repair as repair
from frappe_microsoft365 import microsoft_calendar_sync as sync
from frappe_microsoft365 import microsoft_graph as graph
from frappe_microsoft365.tests.test_calendar_sync import CALENDAR, SyncTestCase, ms_event


def occurrence(event_id="Aa1", **kwargs):
	return ms_event(event_id, type="occurrence", seriesMasterId="Master", isOrganizer=True, **kwargs)


def partial(event_id="Aa1"):
	full = occurrence(event_id)
	return {
		"@odata.etag": 'W/"old"',
		"@odata.type": "#microsoft.graph.event",
		**{k: full[k] for k in ("id", "start", "end", "seriesMasterId", "type")},
	}


class TestCalendarDelta(SyncTestCase):
	def test_complete_and_explicit_clears(self):
		with patch.object(graph, "graph_request") as request:
			self._pull_with([occurrence()])
			self._pull_with([occurrence(subject=None, location=None, preview="")])
			request.assert_not_called()
		event = self._event_for("Aa1")
		self.assertEqual(event.subject, "(No subject)")
		self.assertFalse(event.location or event.description)
		self.assertNotIn("$select", sync._initial_delta_path())

	def test_exact_sparse_occurrence_and_replay(self):
		current = occurrence(subject="Recovered")
		current.update(type="exception", **{"@odata.etag": 'W/"new"'})
		with patch.object(graph, "graph_request", return_value=current) as request:
			self._pull_with([partial()])
			request.assert_called_once_with("GET", "/me/events/Aa1", CALENDAR, headers=sync.UTC_PREFER)
			event = self._event_for("Aa1")
			self.assertEqual(event.custom_microsoft_series_master_id, "Master")
			self.assertEqual((event.subject, event.location, event.description),
				("Recovered", "Room 1", "Graph preview"))
			self._pull_with([partial(), occurrence("aa1")])
			self.assertEqual(event.name, self._event_for("Aa1").name)
			self.assertNotEqual(event.name, self._event_for("aa1").name)
			self.assertEqual(frappe.db.count("Event", {"custom_microsoft_calendar": CALENDAR}), 2)

	def test_missing_all_day_and_invitation_fields(self):
		for key in ("isAllDay", "isOrganizer", "attendees", "organizer", "responseStatus", "subject",
			"location", "bodyPreview"):
			ev = occurrence()
			del ev[key]
			with self.subTest(key=key), patch.object(
				graph, "graph_request", return_value=occurrence(isAllDay=True)
			) as request:
				self._pull_with([ev])
				request.assert_called_once()
				self.assertTrue(self._event_for("Aa1").all_day)

	def test_optional_detail_omissions_preserve_existing_values(self):
		self._pull_with([occurrence(responseStatus={"response": "accepted"})])
		detail = occurrence(subject="Changed")
		for key in ("location", "bodyPreview", "organizer", "attendees", "responseStatus", "isOrganizer"):
			del detail[key]
		with patch.object(graph, "graph_request", return_value=detail):
			self._pull_with([partial()])
		event = self._event_for("Aa1")
		self.assertEqual(event.subject, "Changed")
		self.assertEqual(event.location, "Room 1")
		self.assertEqual(event.description, "Graph preview")
		self.assertEqual(event.custom_microsoft_my_response, "accepted")
		self.assertEqual(event.custom_microsoft_is_organizer, "Yes")

	def test_previous_window_live_verification_survives_orphan_deletion(self):
		self._pull_with([occurrence()])
		self.calendar.sync_history_mode = "Fixed Start Date"
		self.calendar.sync_history_start = "2020-01-01"
		self.calendar.delta_link = "https://graph.microsoft.com/v1.0/me/calendarView/delta?$deltatoken=old"
		removed = {"id": "Aa1", "@removed": {"reason": "deleted"}}
		with (
			patch.object(sync, "now_datetime", return_value=sync.get_datetime("2026-09-14")),
			patch.object(sync, "_delete_orphans", return_value=True),
			patch.object(graph, "graph_delta", side_effect=[([], "fresh", None), ([removed], "end", None)]),
			patch.object(graph, "graph_request", return_value=occurrence(subject="Verified")),
		):
			sync._pull(self.calendar)
		event = self._event_for("Aa1")
		self.assertEqual(event.subject, "Verified")
		self.assertFalse(event.custom_microsoft_orphaned)

	def test_timeout_diagnostic_and_page_budget(self):
		with patch.object(graph, "graph_delta", return_value=([partial()], "end", None)) as delta, patch.object(
			graph, "graph_request", side_effect=TimeoutError("private")
		):
			with self.assertRaisesRegex(sync.MsGraphError, "unimported.*TimeoutError") as caught:
				sync._pull(self.calendar)
			self.assertNotIn("private", str(caught.exception))
			self.assertLessEqual(delta.call_args.kwargs["max_pages"], 4)

	def test_failed_details_freeze_links_and_preserve_record(self):
		self._pull_with([occurrence()], "previous")
		self.calendar.reload()
		event = self._event_for("Aa1")
		for error in (graph.MsGraphNotFound(), graph.MsGraphThrottled(), ConnectionError()):
			with self.subTest(error=type(error)), patch.object(
				graph, "graph_delta", return_value=([partial(), partial("Second")], None, "next")
			), patch.object(graph, "graph_request", side_effect=error) as request:
				with self.assertRaises(sync.MsGraphError):
					sync._pull(self.calendar)
				request.assert_called_once()
				self.calendar.reload()
				self.assertEqual(self.calendar.delta_link, "previous")
				self.assertFalse(self.calendar.delta_next_link)
				event.reload()
				self.assertEqual((event.subject, event.location, event.description),
					("Standup", "Room 1", "Graph preview"))
				self.assertFalse(event.custom_microsoft_orphaned)

	def test_inconsistent_details_never_create_or_advance(self):
		for remote in (None, partial(), occurrence("aa1"), occurrence(isCancelled=True),
			dict(occurrence(), seriesMasterId="Other"), dict(occurrence(), type="seriesMaster")):
			with self.subTest(remote=remote), patch.object(graph, "graph_request", return_value=remote):
				with self.assertRaises(sync.MsGraphError):
					self._pull_with([partial()])
				self.calendar.reload()
				self.assertFalse(self.calendar.delta_link)
				self.assertIsNone(self._event_for("Aa1"))

	def test_pending_changes_still_conflict(self):
		self._pull_with([occurrence()])
		event = self._event_for("Aa1")
		base, pending = {"subject": "Standup"}, {"subject": "Local"}
		frappe.db.set_value("Event", event.name, {
			"subject": "Local", "custom_microsoft_pending_base": json.dumps(base),
			"custom_microsoft_pending_changes": json.dumps(pending),
		})
		remote = occurrence(subject="Competing")
		previous = self.calendar.reload().delta_link
		with patch.object(graph, "graph_request", return_value=remote):
			with self.assertRaisesRegex(sync.MsGraphError, "retained"):
				self._pull_with([partial()], delta_link="blocked-by-conflict")
		self.assertEqual(self.calendar.reload().delta_link, previous)
		event.reload()
		self.assertEqual(event.subject, "Local")
		self.assertTrue(event.custom_microsoft_pending_error)
		with self.assertRaisesRegex(frappe.ValidationError, "conflict"):
			sync._imported_patch_body(sync._pending_imported_changes(event),
				sync._pending_imported_base(event), remote)

	def test_previous_round_incomplete_verification_stops_renewal(self):
		self._pull_with([occurrence()])
		self.calendar.sync_history_mode = "Fixed Start Date"
		self.calendar.sync_history_start = "2020-01-01"
		link = "https://graph.microsoft.com/v1.0/me/calendarView/delta?$deltatoken=old"
		self.calendar.delta_link = link
		self.calendar.delta_window_end = None
		removed = {"id": "Aa1", "@removed": {"reason": "deleted"}}
		with patch.object(graph, "graph_delta", side_effect=[
			([], "fresh", None), ([removed], "end", None),
		]), patch.object(graph, "graph_request", return_value=partial()):
			with self.assertRaises(sync.MsGraphError):
				sync._pull(self.calendar)
		self.calendar.reload()
		self.assertEqual(self.calendar.delta_link, "DELTA-1")
		self.assertFalse(self._event_for("Aa1").custom_microsoft_orphaned)


	def test_resumed_page_retries_same_cursor_then_finishes(self):
		with patch.object(graph, "graph_delta", return_value=([], None, "resume")):
			sync._pull(self.calendar)
		self.calendar.reload()
		window = self.calendar.delta_next_window_end
		with patch.object(graph, "graph_delta", return_value=([partial()], "final", None)) as delta:
			with patch.object(graph, "graph_request", side_effect=graph.MsGraphThrottled()):
				with self.assertRaises(graph.MsGraphThrottled):
					sync._pull(self.calendar)
			self.calendar.reload()
			self.assertEqual(self.calendar.delta_next_link, "resume")
			self.assertEqual(self.calendar.delta_next_window_end, window)
			with patch.object(graph, "graph_request", return_value=occurrence()):
				sync._pull(self.calendar)
			self.assertEqual([c.args[0] for c in delta.call_args_list], ["resume", "resume"])
		self.calendar.reload()
		self.assertEqual(self.calendar.delta_link, "final")
		self.assertFalse(self.calendar.delta_next_link)


class TestCalendarRepair(SyncTestCase):
	def setUp(self):
		super().setUp()
		self._pull_with([occurrence(subject="", location=None, preview="")])
		self.event = self._event_for("Aa1")
		commit = patch.object(frappe.db, "commit")
		self.commit = commit.start()
		self.addCleanup(commit.stop)

	def test_dry_run_apply_and_repeat_are_inbound_only(self):
		with patch.object(graph, "graph_request", return_value=occurrence()) as request, patch.object(
			frappe, "enqueue"
		) as enqueue:
			result = repair.repair(CALENDAR)
			self.assertTrue(result["dry_run"])
			self.assertEqual(result["records"][0]["fields"], ["description", "location", "subject"])
			self.assertNotIn("Standup", json.dumps(result))
			self.event.reload()
			self.assertEqual(self.event.subject, "(No subject)")
			self.assertEqual(repair.repair(CALENDAR, apply=1)["records"][0]["status"], "repaired")
			self.assertEqual(repair.repair(CALENDAR, apply=1)["records"][0]["status"], "unchanged")
			self.event.reload()
			self.assertEqual(self.event.subject, "Standup")
			self.assertFalse(self.event.custom_microsoft_pending_changes)
			self.commit.assert_called_once()
			enqueue.assert_not_called()
			self.assertEqual([call.args[0] for call in request.call_args_list], ["GET"] * 3)

	def test_empty_subject_and_valid_location(self):
		frappe.db.set_value("Event", self.event.name, "location", "Keep")
		with patch.object(graph, "graph_request", return_value=occurrence(subject=None)):
			item = repair.repair(CALENDAR, apply=1)["records"][0]
		self.assertTrue(item["empty_subject"])
		self.assertIn("location", item["review"])
		self.event.reload()
		self.assertEqual((self.event.subject, self.event.location), ("(No subject)", "Keep"))

	def test_concurrent_pending_edit_protected(self):
		def edit(*args, **kwargs):
			frappe.db.set_value("Event", self.event.name, "custom_microsoft_pending_error", "Conflict",
				update_modified=False)
			return occurrence()

		with patch.object(graph, "graph_request", side_effect=edit) as request:
			self.assertEqual(repair.repair(CALENDAR, apply=1)["records"][0]["status"], "changed_since_read")
			self.assertEqual(repair.repair(CALENDAR, apply=1)["records"][0]["status"], "protected")
			request.assert_called_once()
		self.event.reload()
		self.assertEqual(self.event.subject, "(No subject)")

	def test_bounded_retry(self):
		self._pull_with([occurrence("Second")])
		with patch.object(graph, "graph_request", side_effect=graph.MsGraphThrottled()):
			result = repair.repair(CALENDAR, limit=1)
			self.assertEqual(result["next_after"], "")
		with patch.object(graph, "graph_request", side_effect=graph.MsGraphNotFound("private")):
			first = repair.repair(CALENDAR, limit=1)
			second = repair.repair(CALENDAR, after=first["next_after"], limit=1)
			self.assertNotIn("private", json.dumps(first))
			self.assertNotEqual(first["records"][0]["event"], second["records"][0]["event"])
			self.assertIsNone(second["next_after"])

	def test_optional_details_fill_only_supplied_fields_without_event_hooks(self):
		detail = occurrence()
		del detail["isOrganizer"], detail["location"], detail["bodyPreview"]
		with patch.object(graph, "graph_request", return_value=detail), patch.object(
			sync, "event_on_update"
		) as hook:
			item = repair.repair(CALENDAR, apply=1)["records"][0]
			self.assertEqual(item["fields"], ["subject"])
			hook.assert_not_called()


class TestHistoricalAllDay(SyncTestCase):
	def setUp(self):
		super().setUp()
		for mocked in (patch.object(sync, "get_system_timezone", return_value="Europe/London"),
			patch.object(frappe.db, "commit")):
			mocked.start()
			self.addCleanup(mocked.stop)
		self._pull_with([occurrence()])
		self.event = self._event_for("Aa1")
		self.remote = occurrence(isAllDay=True)
		self._dates("2027-04-12", "2027-04-13", "01", "01")

	def _dates(self, first, after, start_hour, end_hour):
		self.remote["start"] = {"dateTime": first + "T00:00:00.0000000", "timeZone": "UTC"}
		self.remote["end"] = {"dateTime": after + "T00:00:00.0000000", "timeZone": "UTC"}
		frappe.db.set_value("Event", self.event.name, {
			"all_day": 0, "starts_on": f"{first} {start_hour}:00:00", "ends_on": f"{after} {end_hour}:00:00",
		})
		self.event.reload()

	def _run(self, **options):
		with patch.object(graph, "graph_request", return_value=self.remote) as request:
			result = repair.repair(CALENDAR, **options)
			request.assert_called_once_with("GET", "/me/events/Aa1", CALENDAR, headers=sync.UTC_PREFER)
		self.event.reload()
		return result["records"][0]

	def test_summer_preview_and_independent_opt_ins(self):
		self.assertEqual(set(self._run(apply=1)["review"]), set(repair._TIMING))
		item = self._run(repair_all_day=1)
		self.assertEqual(item["status"], "proposed")
		self.assertEqual(item["proposed_timing"], {
			"all_day": 1, "starts_on": "2027-04-12 00:00:00", "ends_on": "2027-04-12 23:59:59",
		})
		self.assertEqual(self.event.all_day, 0)
		self.assertEqual(str(self.event.starts_on), "2027-04-12 01:00:00")
		self.assertEqual(str(self.event.ends_on), "2027-04-13 01:00:00")

	def test_winter_atomic_write_and_repeat(self):
		self._dates("2027-01-03", "2027-01-04", "00", "00")
		with (
			patch.object(frappe.db, "set_value", wraps=frappe.db.set_value) as update,
			patch.object(type(self.event), "save") as save,
			patch.object(frappe, "enqueue") as enqueue,
		):
			self.assertEqual(self._run(apply=1, repair_all_day=1)["status"], "repaired")
			self.assertEqual(self._run(apply=1, repair_all_day=1)["status"], "unchanged")
			update.assert_called_once()
			self.assertEqual(update.call_args.args[:2], ("Event", self.event.name))
			# Frappe adds its audit columns to the supplied dict in place.
			fields = set(update.call_args.args[2]) - {"modified", "modified_by"}
			self.assertEqual(fields, {"all_day", "starts_on", "ends_on"})
			save.assert_not_called()
			enqueue.assert_not_called()
		self.assertEqual(self.event.all_day, 1)
		self.assertEqual(str(self.event.ends_on), "2027-01-03 23:59:59")
		self.assertEqual(self.event.custom_microsoft_event_id, "Aa1")

	def test_multi_day_occurrence_and_exception_across_dst(self):
		for kind, first, after, last, start_hour, end_hour in (
			("occurrence", "2027-03-27", "2027-03-30", "2027-03-29", "00", "01"),
			("exception", "2027-10-30", "2027-11-02", "2027-11-01", "01", "00"),
		):
			with self.subTest(kind=kind):
				self._dates(first, after, start_hour, end_hour)
				self.remote["type"] = kind
				self.assertEqual(self._run(apply=1, repair_all_day=1)["status"], "repaired")
				self.assertEqual(str(self.event.starts_on), first + " 00:00:00")
				self.assertEqual(str(self.event.ends_on), last + " 23:59:59")
				self.assertEqual(self.event.custom_microsoft_series_master_id, "Master")

	def test_zero_duration_timed_null_end_untouched(self):
		self.remote.update(isAllDay=False, end=self.remote["start"])
		frappe.db.set_value("Event", self.event.name, {"ends_on": None, "location": ""})
		item = self._run(apply=1, repair_all_day=1)
		self.assertFalse(item["fields"])
		self.assertIn("ends_on", item["review"])
		self.assertIsNone(self.event.ends_on)
		self.assertFalse(self.event.location)

	def test_unrelated_mismatch_and_invalid_range_stay_for_review(self):
		for end in ("2027-04-14T00:00:00", "2027-04-12T00:00:00", "2027-04-13T00:01:00"):
			self.remote["end"]["dateTime"] = end
			self.assertEqual(self._run(apply=1, repair_all_day=1)["status"], "review")
			self.assertEqual(self.event.all_day, 0)

	def test_pending_edits_prevent_reads_and_writes(self):
		frappe.db.set_value("Event", self.event.name, "custom_microsoft_pending_changes", '{"subject":"Local"}')
		with patch.object(graph, "graph_request") as request:
			item = repair.repair(CALENDAR, apply=1, repair_all_day=1)["records"][0]
			self.assertEqual(item["status"], "protected")
			request.assert_not_called()
		self.event.reload()
		self.assertEqual(self.event.all_day, 0)

	def test_concurrent_change_to_unchanged_winter_boundary_blocks_whole_write(self):
		self._dates("2027-01-03", "2027-01-04", "00", "00")

		def edit(*args, **kwargs):
			frappe.db.set_value("Event", self.event.name, "starts_on", "2027-01-03 09:00:00",
				update_modified=False)
			return self.remote

		with patch.object(graph, "graph_request", side_effect=edit):
			item = repair.repair(CALENDAR, apply=1, repair_all_day=1)["records"][0]
		self.assertEqual(item["status"], "changed_since_read")
		self.event.reload()
		self.assertEqual(self.event.all_day, 0)
		self.assertEqual(str(self.event.starts_on), "2027-01-03 09:00:00")
		self.assertEqual(str(self.event.ends_on), "2027-01-04 00:00:00")

	def test_non_midnight_matching_timed_values_are_not_proof(self):
		self.remote["start"]["dateTime"] = "2027-04-12T08:00:00"
		frappe.db.set_value("Event", self.event.name, "starts_on", "2027-04-12 09:00:00")
		self.assertEqual(self._run(apply=1, repair_all_day=1)["status"], "review")
		self.assertEqual(self.event.all_day, 0)

	def test_missing_cancellation_state_or_invalid_option_cannot_write_times(self):
		del self.remote["isCancelled"]
		self.assertEqual(self._run(apply=1, repair_all_day=1)["status"], "review")
		with self.assertRaises(frappe.ValidationError):
			repair.repair(CALENDAR, apply=1, repair_all_day="yes")
		self.event.reload()
		self.assertEqual(self.event.all_day, 0)
