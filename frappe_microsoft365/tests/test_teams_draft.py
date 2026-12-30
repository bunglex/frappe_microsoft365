"""New Teams Event attempts. See calendar-safety.md for the HTTP interruption rehearsal."""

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
