"""Overlapping calendar windows and concurrent claims on Outlook appointments."""

from unittest.mock import patch

import frappe
from frappe.utils import add_to_date, get_datetime

from frappe_microsoft365 import calendar_binding as binding
from frappe_microsoft365 import microsoft_calendar_sync as sync
from frappe_microsoft365.tests.network import Response, fake_graph
from frappe_microsoft365.tests.test_calendar_safeguards import REMOVED, CalendarSafetyCase
from frappe_microsoft365.tests.test_calendar_sync import CALENDAR, ms_event

DELTA = "https://graph.microsoft.com/v1.0/me/calendarView/delta"
OLD, FRESH, RESUME = (DELTA + "?token=" + key for key in ("old", "fresh", "resume"))


class TestRenewal(CalendarSafetyCase):
	def setUp(self):
		super().setUp()
		self.now = get_datetime("2027-01-01 10:00:00")
		clock = patch.object(sync, "now_datetime", return_value=self.now)
		clock.start()
		self.addCleanup(clock.stop)
		frappe.db.set_value("Microsoft Calendar", CALENDAR, {
			"delta_link": OLD, "delta_window_end": add_to_date(self.now, days=150),
			"last_sync": add_to_date(self.now, days=1), "ms_calendar_id": "primary",
		})
		self.connection = binding.identity(self.calendar.reload())
		start = add_to_date(self.now, days=190)
		self.moved = ms_event(
			"visit", subject="Moved",
			start={"dateTime": start.isoformat(), "timeZone": "UTC"},
			end={"dateTime": add_to_date(start, minutes=30).isoformat(), "timeZone": "UTC"},
		)

	def _renew(self, live, removed, *, resume=False):
		def transport(method, url, kwargs):
			self.assertEqual(method, "GET")
			if url == OLD:
				return Response(200, {"value": removed, "@odata.deltaLink": OLD + "-end"})
			if resume:
				self.assertEqual(url, RESUME)
			else:
				self.assertTrue(url.startswith(DELTA + "?startDateTime="))
			return Response(200, {"value": live, "@odata.deltaLink": FRESH})

		with fake_graph(transport) as calls:
			result = sync._pull(self.calendar.reload())
			self.assertEqual([m for m, *_ in calls], ["GET", "GET"])
			return result

	def test_moved_local_and_imported_appointments_keep_original_records(self):
		local = self._local_event(ms_id="visit")
		mirror = ms_event("mirror")
		sync._upsert_event(self.calendar, mirror)
		imported = self._event_for("mirror")
		self.assertEqual(self._renew(
			[self.moved, mirror], [{"id": key, **REMOVED} for key in ("visit", "mirror")],
		), (1, 0))
		self.assertEqual(self.calendar.reload().delta_link, FRESH)
		self.assertEqual(local.reload().subject, "Moved")
		self.assertFalse(local.custom_pulled_from_microsoft)
		for event in (local, imported):
			self.assertTrue(binding.matches(event.reload(), self.calendar))
			self.assertFalse(event.custom_microsoft_orphaned)
			self.assertEqual(event.custom_microsoft_seen_in_round, self.calendar.delta_window_end)

	def test_interrupted_pages_and_replay_preserve_first_page_links(self):
		event = self._local_event(ms_id="visit")
		with patch.object(sync.graph, "MAX_PAGES", 1), fake_graph(
			lambda *_: Response(200, {"value": [self.moved], "@odata.nextLink": RESUME})
		) as calls:
			self.assertEqual(sync._pull(self.calendar.reload()), (1, 0))
			self.assertEqual([m for m, *_ in calls], ["GET"])
		self.assertEqual(self.calendar.reload().delta_next_link, RESUME)
		with patch.object(sync.graph, "graph_delta", side_effect=[
			([], FRESH, None), ([], None, RESUME + "-old"),
		]):
			with self.assertRaisesRegex(sync.MsGraphError, "incomplete"):
				sync._pull(self.calendar.reload())
		self.assertEqual(self.calendar.reload().delta_next_link, RESUME)
		self.assertEqual(self.calendar.delta_link, OLD)
		self.assertEqual(self._renew([], [{"id": "visit", **REMOVED}], resume=True), (0, 0))
		self.assertEqual(event.reload().subject, "Moved")
		self.assertEqual(self.calendar.reload().delta_link, FRESH)
		self.assertFalse(self.calendar.delta_next_link)

	def test_removal_before_live_results_on_a_later_page_preserves_both_origins(self):
		local = self._local_event(ms_id="visit")
		mirror = ms_event("mirror")
		sync._upsert_event(self.calendar, mirror)
		imported = self._event_for("mirror")
		gone = [{"id": key, **REMOVED} for key in ("visit", "mirror")]
		with (
			patch.object(sync.graph, "graph_delta", return_value=(gone, None, RESUME)),
			patch.object(sync.graph, "graph_request", side_effect=[self.moved, mirror]) as detail,
		):
			self.assertEqual(sync._pull(self.calendar.reload()), (1, 0))
			self.assertEqual([c.args[:2] for c in detail.call_args_list], [
				("GET", "/me/events/visit"), ("GET", "/me/events/mirror"),
			])
		self.assertEqual(self.calendar.reload().delta_next_link, RESUME)
		self.assertEqual(self._renew([self.moved, mirror], [], resume=True), (0, 0))
		self.assertEqual(local.reload().subject, "Moved")
		self.assertFalse(local.custom_pulled_from_microsoft)
		self.assertTrue(imported.reload().custom_pulled_from_microsoft)
		self.assertEqual(self.calendar.reload().delta_link, FRESH)

	def test_unverified_first_page_removal_cannot_consume_a_resume_point(self):
		event = self._local_event(ms_id="visit")
		with (
			patch.object(sync.graph, "graph_delta", return_value=([{"id": "visit", **REMOVED}], None, RESUME)),
			patch.object(sync.graph, "graph_request", side_effect=TimeoutError()),
		):
			with self.assertRaisesRegex(sync.MsGraphError, "retained"):
				sync._pull(self.calendar.reload())
		self.assertEqual(self.calendar.reload().delta_link, OLD)
		self.assertFalse(self.calendar.delta_next_link)
		self.assertTrue(binding.matches(event.reload(), self.calendar))

	def test_fresh_tombstone_with_current_404_allows_deletion(self):
		event = self._local_event(ms_id="visit")
		with (
			patch.object(sync.graph, "graph_delta", side_effect=[
				([{"id": "visit", **REMOVED}], FRESH, None), ([], OLD + "-end", None),
			]),
			patch.object(sync.graph, "graph_request", side_effect=sync.MsGraphNotFound()) as detail,
		):
			self.assertEqual(sync._pull(self.calendar.reload()), (0, 1))
			detail.assert_called_once_with("GET", "/me/events/visit", CALENDAR, headers=sync.UTC_PREFER)
		self.assertFalse(frappe.db.exists("Event", event.name))
		self.assertEqual(self.calendar.reload().delta_link, FRESH)

	def test_other_mailbox_same_id_and_round_do_not_override_a_local_removal(self):
		other = self._other()
		sync._upsert_event(other, self.moved)
		first = self._event_for("visit")
		with binding.incoming(other):
			sync._mark_seen(other, [self.moved], sync._window_end_from(self.now, self.calendar))
		sync._upsert_event(self.calendar, self.moved)
		self.assertEqual(self._renew([], [{"id": "visit", **REMOVED}]), (0, 1))
		self.assertTrue(binding.matches(first.reload(), other))
		self.assertEqual(first.custom_microsoft_seen_in_round, self.calendar.reload().delta_window_end)
		self.assertFalse(frappe.db.exists("Event", {"custom_microsoft_calendar": CALENDAR}))

	def test_a_live_exception_protects_the_local_series_during_renewal(self):
		master = self._local_event(
			ms_id="series", repeat_this_event=1, repeat_on="Daily", custom_microsoft_series_master_id="series",
		)
		item = dict(self.moved, type="exception", seriesMasterId="series")
		sync._upsert_event(self.calendar, item)
		exception = self._event_for("visit")
		self.assertEqual(self._renew(
			[item], [{"id": key, **REMOVED} for key in ("visit", "series")],
		), (0, 0))
		self.assertTrue(binding.matches(master.reload(), self.calendar))
		self.assertEqual(exception.reload().custom_microsoft_series_master_id, "series")

	def test_missing_round_metadata_holds_contradictory_removal(self):
		event = self._local_event(ms_id="visit")
		has_field = sync._has_event_field
		with patch.object(sync, "_has_event_field", side_effect=lambda field:
			field != "custom_microsoft_seen_in_round" and has_field(field)):
			with self.assertRaises(sync.MsGraphError):
				self._renew([self.moved], [{"id": "visit", **REMOVED}])
		self.assertEqual(self.calendar.reload().delta_link, OLD)
		self.assertTrue(binding.matches(event.reload(), self.calendar))

	def test_pending_change_holds_checkpoint_without_false_removal(self):
		event = self._local_event(ms_id="visit")
		self._edit(event, subject="Pending revision")
		with self.assertRaisesRegex(sync.MsGraphError, "retained"):
			self._renew([self.moved], [{"id": "visit", **REMOVED}])
		self.assertEqual(self.calendar.reload().delta_link, OLD)
		self.assertEqual(event.reload().subject, "Pending revision")
		self.assertTrue(event.custom_microsoft_pending_changes)
		self.assertFalse(event.custom_microsoft_orphaned)

	def test_withdrawal_survives_and_a_distinct_verified_deletion_is_applied(self):
		opted_out = self._local_event(ms_id="visit")
		opted_out.db_set("custom_sync_with_microsoft_calendar", 0)
		sync._upsert_event(self.calendar, ms_event("gone"))
		self.assertEqual(self._renew(
			[self.moved], [{"id": key, **REMOVED} for key in ("visit", "gone")],
		), (0, 1))
		self.assertEqual(opted_out.reload().subject, "Local meeting")
		self.assertFalse(opted_out.custom_sync_with_microsoft_calendar)
		self.assertIsNone(self._event_for("gone"))
		self.assertEqual(self.calendar.reload().delta_link, FRESH)

	def test_unknown_removal_and_master_404_cannot_remove_current_exception(self):
		master = self._local_event(
			ms_id="series", repeat_this_event=1, repeat_on="Daily", custom_microsoft_series_master_id="series",
		)
		item = dict(self.moved, type="exception", seriesMasterId="series")
		sync._upsert_event(self.calendar, item)
		exception = self._event_for("visit")
		with (
			patch.object(sync, "_delete_orphans", return_value=True),
			patch.object(sync.graph, "graph_delta", side_effect=[
				([item], FRESH, None), ([{"id": "unknown", **REMOVED}], OLD + "-end", None),
			]),
			patch.object(sync.graph, "graph_request", side_effect=sync.MsGraphNotFound()) as detail,
		):
			with self.assertRaises(sync.MsGraphError):
				sync._pull(self.calendar.reload())
		detail.assert_called_once()
		self.assertEqual(self.calendar.reload().delta_link, OLD)
		self.assertTrue(binding.matches(master.reload(), self.calendar))
		self.assertEqual(exception.reload().custom_microsoft_series_master_id, "series")

	def test_contradictory_fresh_page_holds_the_checkpoint(self):
		event = self._local_event(ms_id="visit")
		with patch.object(sync.graph, "graph_delta", return_value=(
			[self.moved, {"id": "visit", **REMOVED}], FRESH, None,
		)):
			with self.assertRaises(sync.MsGraphError):
				sync._pull(self.calendar.reload())
		self.assertEqual(self.calendar.reload().delta_link, OLD)
		self.assertTrue(binding.matches(event.reload(), self.calendar))

	def _unmarked_local(self, result):
		# A resumed read might have begun before local Events were marked.
		with (
			patch.object(sync.graph, "graph_delta", side_effect=[
				([], FRESH, None), ([{"id": "visit", **REMOVED}], OLD + "-end", None),
			]),
			patch.object(sync.graph, "graph_request", side_effect=[result]) as detail,
		):
			outcome = sync._pull(self.calendar.reload())
			detail.assert_called_once_with("GET", "/me/events/visit", CALENDAR, headers=sync.UTC_PREFER)
			return outcome

	def test_unmarked_local_detail_failure_retains_link_and_checkpoint(self):
		event = self._local_event(ms_id="visit")
		with self.assertRaises(sync.MsGraphError):
			self._unmarked_local(TimeoutError())
		self.assertEqual(self.calendar.reload().delta_link, OLD)
		self.assertTrue(binding.matches(event.reload(), self.calendar))

	def test_unmarked_local_positive_read_preserves_original(self):
		event = self._local_event(ms_id="visit")
		self.assertEqual(self._unmarked_local(self.moved), (0, 0))
		self.assertEqual(event.reload().subject, "Moved")
		self.assertEqual(self.calendar.reload().delta_link, FRESH)

	def test_unmarked_local_tombstone_and_404_confirm_real_deletion(self):
		event = self._local_event(ms_id="visit")
		self.assertEqual(self._unmarked_local(sync.MsGraphNotFound()), (0, 1))
		self.assertFalse(frappe.db.exists("Event", event.name))
		self.assertEqual(self.calendar.reload().delta_link, FRESH)


class TestSurvivingLink(CalendarSafetyCase):
	def setUp(self):
		super().setUp()
		self.calendar.db_set("ms_calendar_id", "primary")
		self.connection = binding.identity(self.calendar)
		self.event = self._local_event(ms_id="shared")

	def _survivor(self, *, mailbox="SYNTHETIC-OWNER", provider_calendar="primary", event_id="shared"):
		other = self._other()
		frappe.db.set_value("Microsoft Calendar", other.name, {
			"microsoft_account_id": mailbox, "ms_calendar_id": provider_calendar,
			"sync_generation": "independent-generation",
		})
		self.assertNotEqual(other.reload().sync_generation, self.calendar.sync_generation)
		self.assertEqual(sync._upsert_event(other, ms_event(event_id)), "created")
		row = frappe.get_doc("Event", {
			"custom_microsoft_calendar": other.name, "custom_microsoft_event_id": event_id,
		})
		self.assertTrue(binding.matches(row, other))
		return row

	def _delete_job(self):
		self.event.delete()
		return self._job_for("delete")

	def test_equivalent_connection_with_a_surviving_mirror_blocks_owner_delete(self):
		mirror = self._survivor()
		job = self._delete_job()
		with fake_graph(lambda *_: Response(204)) as calls:
			self.assertFalse(sync.delete_event_in_graph(**job))
			self.assertFalse(calls)
		self.assertEqual(mirror.reload().custom_microsoft_event_id, "shared")

	def test_delayed_owner_delete_rechecks_equivalent_connections(self):
		# Keep Frappe from reusing the deleted Event's name for the new mirror.
		self._local_event(ms_id="another")
		job = self._delete_job()
		mirror = self._survivor()
		self.assertNotEqual(mirror.name, self.event.name)
		with fake_graph(lambda *_: Response(204)) as calls:
			self.assertFalse(sync.delete_event_in_graph(**job))
			self.assertFalse(calls)
		self.assertEqual(mirror.reload().custom_microsoft_event_id, "shared")

	def test_rollback_and_failed_link_cleanup_cannot_cancel_surviving_mirror(self):
		mirror = self._survivor()
		job = self._delete_job()
		with fake_graph(lambda *_: Response(204)) as calls:
			sync._undo_orphaned_graph_event(self.calendar, "shared", self.event.name)
			self.assertFalse(sync.delete_event_in_graph(**job, rollback_cleanup=True))
			self.assertFalse(calls)
		self.assertTrue(mirror.reload().custom_pulled_from_microsoft)

	def test_same_mailbox_with_conflicting_calendar_is_ambiguous(self):
		self._survivor(provider_calendar="another")
		job = self._delete_job()
		with fake_graph(lambda *_: Response(204)) as calls:
			self.assertFalse(sync.delete_event_in_graph(**job))
			self.assertFalse(calls)

	def test_an_unverified_other_mailbox_cannot_be_ignored(self):
		mirror = self._survivor(mailbox="other")
		mirror.db_set("custom_microsoft_sync_state", "{}")
		job = self._delete_job()
		with fake_graph(lambda *_: Response(204)) as calls:
			self.assertFalse(sync.delete_event_in_graph(**job))
			self.assertFalse(calls)

	def test_independent_mailbox_with_the_same_event_id_does_not_block_owner(self):
		mirror = self._survivor(mailbox="other")
		job = self._delete_job()
		with fake_graph(lambda *_: Response(204)) as calls:
			self.assertTrue(sync.delete_event_in_graph(**job))
			self.assertEqual([m for m, *_ in calls], ["DELETE"])
		self.assertEqual(mirror.reload().custom_microsoft_event_id, "shared")

	def test_exact_mixed_case_ids_are_distinct_in_one_mailbox(self):
		self._survivor(event_id="Shared")
		job = self._delete_job()
		with fake_graph(lambda *_: Response(204)) as calls:
			self.assertTrue(sync.delete_event_in_graph(**job))
			self.assertEqual([m for m, *_ in calls], ["DELETE"])
