"""New Teams Event attempts. See calendar-safety.md for the HTTP interruption rehearsal."""

from contextlib import closing
from unittest.mock import patch

import frappe
import requests

from frappe_microsoft365 import microsoft_calendar_sync as sync
from frappe_microsoft365.tests.network import Response, fake_graph
from frappe_microsoft365.tests.test_calendar_safeguards import CalendarSafetyCase
from frappe_microsoft365.tests.test_calendar_sync import CALENDAR


class TestTeamsDraft(CalendarSafetyCase):
	def draft(self):
		local = "new-event-" + frappe.generate_hash(length=10)
		return dict(
			doctype="Event", localname=local, subject="Review",
			starts_on="2027-01-12 09:00", ends_on="2027-01-12 10:00", event_type="Private",
			custom_sync_with_microsoft_calendar=1, custom_microsoft_calendar=CALENDAR,
			custom_add_teams_meeting=1, custom_microsoft_creation_attempt=sync.prepare_teams_draft(local, CALENDAR),
		)

	def test_lost_response_and_number_reuse(self):
		draft = self.draft()
		frappe.db.savepoint("unsaved")

		def timeout(*args):
			raise requests.Timeout()

		with fake_graph(timeout) as calls:
			first = frappe.get_doc(draft).insert()
			self.assertTrue(first.custom_microsoft_pending_error)
			frappe.db.rollback(save_point="unsaved")
			other = self._local_event(custom_sync_with_microsoft_calendar=0)
			self.assertEqual(first.name, other.name)
			for change in (
				{}, {"subject": "Another time"}, {"custom_add_teams_meeting": 0, sync.intent.ATTEMPT: ""},
				{sync.intent.ATTEMPT: sync.prepare_teams_draft(draft["localname"], CALENDAR)},
			):
				with self.subTest(change=tuple(change)), self.assertRaisesRegex(frappe.ValidationError, "mailbox"):
					frappe.get_doc({**draft, **change}).insert()
			self.assertFalse(sync._push(self.calendar))
		self.assertEqual([m for m, *_ in calls], ["POST"])
		self.assertFalse(other.reload().custom_microsoft_event_id)
		self.assertFalse(other.get(sync.intent.ATTEMPT))

	def test_invalid_or_expired_proof(self):
		draft = self.draft()
		with patch.object(sync.graph, "graph_request") as graph:
			for change in (
				{sync.intent.ATTEMPT: None}, {sync.intent.ATTEMPT: draft[sync.intent.ATTEMPT] + "0"},
				{"localname": "new-event-otherdraft"}, {"localname": None},
				{"custom_microsoft_calendar": self._other().name},
			):
				with self.subTest(change=tuple(change)), self.assertRaises(frappe.ValidationError):
					frappe.get_doc({**draft, **change}).insert()
			with patch.object(sync.intent, "DRAFT_LIFETIME", -1), self.assertRaises(frappe.ValidationError):
				frappe.get_doc(draft).insert()
			self.calendar.db_set("sync_generation", "replacement")
			with self.assertRaises(frappe.ValidationError):
				frappe.get_doc(draft).insert()
			graph.assert_not_called()

	def test_separate_identical_drafts_and_protected_reference(self):
		def accept(method, url, kwargs):
			return Response(201, {"id": kwargs["json"]["transactionId"]})

		with fake_graph(accept) as calls:
			first, second = [frappe.get_doc(self.draft()).insert() for _ in range(2)]
			self.assertNotEqual(first.custom_microsoft_event_id, second.custom_microsoft_event_id)
			key = first.get(sync.intent.ATTEMPT)
			self.assertNotEqual(key, second.get(sync.intent.ATTEMPT))
			first.set(sync.intent.ATTEMPT, None)
			first.save()
			self.assertEqual(first.reload().get(sync.intent.ATTEMPT), key)
		self.assertEqual([m for m, *_ in calls], ["POST", "POST"])

	def test_paused_attempt_cannot_move_to_another_connection(self):
		draft = self.draft()
		with patch.object(sync.graph, "integration_enabled", return_value=False):
			event = frappe.get_doc(draft).insert()
		self.assertTrue(event.custom_microsoft_pending_changes)
		event.custom_microsoft_calendar = self._other().name
		with self.assertRaisesRegex(frappe.ValidationError, "original Microsoft Calendar"):
			event.save()

	def _opt_out(self, draft, *, local=True, strip=False):
		return {
			**draft,
			"custom_add_teams_meeting": 0,
			"custom_sync_with_microsoft_calendar": int(not local),
			sync.intent.ATTEMPT: "" if strip else draft[sync.intent.ATTEMPT],
		}

	def _check_pending(self, draft):
		with fake_graph(lambda *_: self.fail("Dispatch while paused")) as calls:
			event = frappe.get_doc(draft).insert()
			key = sync.intent.draft_key(draft["localname"])
			approval = event.custom_microsoft_pending_changes
			self.assertEqual(frappe.parse_json(approval)["attempt"], key)
			self.assertFalse(frappe.db.exists(sync.intent.DOCTYPE, key))
			for local in (False, True):
				for strip in (False, True):
					retry = self._opt_out(draft, local=local, strip=strip)
					retry["subject"] = "Edited"
					with self.subTest(local=local, strip=strip), self.assertRaisesRegex(frappe.ValidationError, "saved Event"):
						frappe.get_doc(retry).insert()
			self.assertEqual(frappe.get_all("Event", {sync.intent.ATTEMPT: key}, pluck="name"), [event.name])
			self.assertEqual(event.reload().custom_microsoft_pending_changes, approval)
			self.assertEqual(event.owner, frappe.session.user)
			self.assertTrue(event.custom_add_teams_meeting)
			self.assertFalse(calls)

	def test_paused_push_preserves_pending_draft_without_reservation(self):
		self.calendar.db_set("push_to_microsoft_calendar", 0)
		self._check_pending(self.draft())

	def test_disabled_integration_preserves_pending_draft_without_reservation(self):
		with patch.object(sync.graph, "integration_enabled", return_value=False):
			self._check_pending(self.draft())

	def test_repeated_invalid_times_then_local_opt_out(self):
		draft = self.draft()
		with fake_graph(lambda *_: self.fail("Local save contacted Microsoft")) as calls:
			for _ in range(2):
				with self.assertRaises(frappe.ValidationError):
					frappe.get_doc({**draft, "ends_on": "2027-01-12 08:00"}).insert()
			event = frappe.get_doc(self._opt_out(draft)).insert()
			self.assertEqual(event.subject, draft["subject"])
			self.assertEqual(event.get(sync.intent.ATTEMPT), sync.intent.draft_key(draft["localname"]))
			self.assertFalse(event.custom_microsoft_pending_changes)
			self.assertFalse(sync._push(self.calendar))
			with self.assertRaisesRegex(frappe.ValidationError, "saved Event"):
				frappe.get_doc(draft).insert()
			self.assertFalse(calls)
			self.queue.assert_not_called()

	def test_unused_expired_ticket_is_not_needed_for_local_save(self):
		draft = self.draft()
		with patch.object(sync.intent, "DRAFT_LIFETIME", -1):
			with self.assertRaises(frappe.ValidationError):
				frappe.get_doc(self._opt_out(draft, local=False)).insert()
			event = frappe.get_doc(self._opt_out(draft)).insert()
		self.assertFalse(event.custom_microsoft_pending_changes)
		self.assertFalse(event.custom_sync_with_microsoft_calendar)
		self.queue.assert_not_called()

	def test_outlook_first_claims_same_draft_with_or_without_ticket(self):
		for strip in (False, True):
			draft = self.draft()
			event = frappe.get_doc(self._opt_out(draft, local=False, strip=strip)).insert()
			self.assertFalse(event.custom_add_teams_meeting)
			self.assertTrue(event.custom_microsoft_pending_changes)
			self.assertEqual(self._job_for("create")["event_name"], event.name)
			with self.assertRaisesRegex(frappe.ValidationError, "saved Event"):
				frappe.get_doc(draft).insert()

	def test_reservation_between_validation_and_insert_stops_local_save(self):
		draft = self.draft()
		key = sync.intent.draft_key(draft["localname"])
		event = frappe.get_doc(self._opt_out(draft))
		insert = event.db_insert

		def competing_save(**kwargs):
			# Another transaction reserved, then lost its Event. Its reservation
			# is independently committed and invisible in our original snapshot.
			sync.intent.reserve(event, self.connection)
			return insert(**kwargs)

		frappe.db.savepoint("concurrent_opt_out")
		with patch.object(event, "db_insert", competing_save), self.assertRaisesRegex(frappe.ValidationError, "mailbox"):
			event.insert()
		frappe.db.rollback(save_point="concurrent_opt_out")
		self.assertFalse(frappe.db.exists("Event", {sync.intent.ATTEMPT: key}))
		with self.assertRaisesRegex(frappe.ValidationError, "mailbox"):
			frappe.get_doc(self._opt_out(draft, strip=True)).insert()
		self.queue.assert_not_called()

	def test_busy_draft_refused_before_event_numbering(self):
		if frappe.db.db_type != "mariadb":
			self.skipTest("MariaDB naming series contention")

		draft = self.draft()
		key = sync.intent.draft_key(draft["localname"])
		lock = sync.binding.digest("event-draft", frappe.local.site, key)
		with closing(sync.graph.independent_db()) as writer:
			self.assertEqual(writer.sql("SELECT GET_LOCK(%s, 0)", lock)[0][0], 1)
			for retry in (draft, self._opt_out(draft), self._opt_out(draft, local=False, strip=True)):
				with self.assertRaisesRegex(frappe.ValidationError, "being saved"):
					frappe.get_doc(retry).insert()
		event = frappe.get_doc(self._opt_out(draft)).insert()
		self.assertEqual(event.get(sync.intent.ATTEMPT), key)
		self.assertFalse(event.custom_microsoft_pending_changes)
