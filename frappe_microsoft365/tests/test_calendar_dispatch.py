"""Approval and dispatch regressions at the Graph transport boundary."""

import json
from contextlib import closing
from pathlib import Path
from unittest import TestCase
from unittest.mock import patch

import frappe
import requests

from frappe_microsoft365 import calendar_binding as binding
from frappe_microsoft365 import hooks, microsoft_graph as graph, microsoft_meetings, microsoft_rsvp
from frappe_microsoft365 import microsoft_calendar_sync as sync
from frappe_microsoft365.frappe_microsoft_365.doctype.microsoft_calendar import microsoft_calendar as calendar
from frappe_microsoft365.tests.network import Response, fake_graph
from frappe_microsoft365.tests.test_calendar_safeguards import CalendarSafetyCase
from frappe_microsoft365.tests.test_calendar_sync import CALENDAR, ms_event


class TestDispatch(CalendarSafetyCase):
	def setUp(self):
		super().setUp()
		self._enable_integration(1)
		graph.integration_enabled.side_effect = lambda: frappe.db.get_single_value(
			"Microsoft Settings", "enabled", cache=False
		)
		self.calendar.db_set("ms_calendar_id", "default")
		self.connection = binding.identity(self.calendar)

	def _mirror(self, key):
		remote = ms_event(key, isOrganizer=True, subject="Old", **{"@odata.etag": "v1"})
		sync._upsert_event(self.calendar, remote)
		return self._event_for(key), remote

	def _partial(self, imported, *, confirmed=False, fail=False):
		if imported:
			event, remote = self._mirror("edited")
		else:
			event = self._local_event(ms_id="edited", subject="Old")
			remote = {"id": "edited", "subject": "Old", "@odata.etag": "v1"}
		baseline = event.custom_microsoft_sync_state
		event.subject = "New"
		event.save()
		methods = []

		def transport(method, url, kwargs):
			methods.append(method)
			if method == "PATCH":
				self.assertEqual(kwargs["json"], {"subject": "New"})
				self.assertEqual(kwargs["headers"]["If-Match"], "v1")
				if confirmed:
					remote.update(subject="New")
				return Response(200, {"id": "edited"})
			if fail and len(methods) > 1:
				raise requests.Timeout()
			return Response(200, remote)

		with fake_graph(transport):
			self.assertEqual(sync._push(self.calendar), int(confirmed))
		self.assertEqual(methods, ["GET", "PATCH", "GET"])
		event.reload()
		self.assertEqual(event.subject, "New")
		self.assertEqual(event.custom_microsoft_event_id, "edited")
		self.assertEqual(bool(event.custom_microsoft_pending_changes), not confirmed)
		if not confirmed:
			self.assertEqual(event.custom_microsoft_sync_state, baseline)
			self.assertTrue(event.custom_microsoft_pending_error)

	def test_id_only_local_patch_keeps_owner_edit(self):
		self._partial(False)

	def test_id_only_imported_patch_keeps_owner_edit(self):
		self._partial(True)

	def test_missing_values_can_be_verified_by_readback(self):
		self._partial(False, confirmed=True)

	def test_missing_imported_values_can_be_verified_by_readback(self):
		self._partial(True, confirmed=True)

	def test_readback_timeout_holds_imported_edit(self):
		self._partial(True, fail=True)

	def test_readback_timeout_holds_local_edit(self):
		self._partial(False, fail=True)

	def test_incomplete_second_group_requires_confirmation(self):
		event = self._local_event(ms_id="both", subject="Old", location="South")
		job = self._edit(event, subject="New", location="North")
		remote = {"id": "both", "@odata.etag": "v1", "subject": "Old", "location": {"displayName": "South"}}

		def transport(method, url, kwargs):
			if method == "PATCH":
				remote.update(subject="New")
				return Response(200, {"id": "both", "subject": "New"})
			return Response(200, remote)

		with fake_graph(transport) as calls:
			self.assertFalse(sync.patch_event_in_graph(**job))
			self.assertTrue(event.reload().custom_microsoft_pending_changes)
			remote["location"] = {"displayName": "North", "locationType": "default"}
			self.assertFalse(sync.patch_event_in_graph(**job))
			self.assertFalse(event.reload().custom_microsoft_pending_changes)
		self.assertEqual([m for m, *_ in calls], ["GET", "PATCH", "GET", "GET"])

	def test_connected_calendar_cannot_be_renamed(self):
		event = self._local_event(ms_id="rename")
		with self.assertRaises(frappe.ValidationError):
			frappe.rename_doc("Microsoft Calendar", CALENDAR, CALENDAR + " renamed", force=True)
		self.assertTrue(binding.matches(event.reload(), self.calendar.reload()))

	def test_late_default_discovery_preserves_verified_link_only(self):
		self.calendar.db_set("ms_calendar_id", "")
		old = binding.digest(CALENDAR, self.calendar.user, "synthetic-owner", "",
			str(self.calendar.creation), self.calendar.sync_generation)
		event = self._local_event(ms_id="before")
		state = binding.state(event)
		state["_binding"] = binding.digest(old, "before", False)
		event.db_set("custom_microsoft_sync_state", json.dumps(state))
		with fake_graph(lambda *_: Response(200, {
			"value": [{"id": "real", "isDefaultCalendar": True}],
		})):
			calendar._fill_account_details(CALENDAR, {"id": "synthetic-owner"})
		self.assertEqual(self.calendar.reload().ms_calendar_id, "real")
		self.assertTrue(binding.matches(event.reload(), self.calendar))
		self.assertIsNone(binding.locked_calendar(CALENDAR, old, push=True))
		self.calendar.db_set("ms_calendar_id", "different")
		self.assertFalse(binding.matches(event, self.calendar))

	def test_no_new_stamp_or_guess_from_first_calendar(self):
		self.calendar.db_set("ms_calendar_id", "")
		with fake_graph(lambda *_: Response(200, {"value": [{"id": "unrelated"}]})):
			calendar._fill_account_details(CALENDAR, {"id": "synthetic-owner"})
		self.assertFalse(self.calendar.reload().ms_calendar_id)
		self.assertIsNone(binding.identity(self.calendar))

	def test_disabled_after_approval_prevents_send_until_rechecked(self):
		event = self._local_event()
		job = self._job_for("create")
		self._enable_integration(0)
		with fake_graph(lambda *_: Response(201, {"id": "new"})) as calls:
			self.assertFalse(sync.create_event_in_graph(**job))
			self.assertFalse(sync._push(self.calendar))
			self.assertTrue(event.reload().custom_microsoft_pending_changes)
			self.assertFalse(calls)
			self._enable_integration(1)
			self.assertTrue(sync.create_event_in_graph(**job))
		self.assertEqual([m for m, *_ in calls], ["POST"])

	def test_disabled_blocks_teams_and_rsvp(self):
		event, _remote = self._mirror("invite")
		self._enable_integration(0)
		with fake_graph(lambda *_: Response(200, {})) as calls:
			with self.assertRaises(frappe.ValidationError):
				microsoft_meetings.create_meeting(CALENDAR, "Meeting", "2027-01-02 10:00:00")
			with self.assertRaises(frappe.ValidationError):
				microsoft_rsvp.respond_to_event(event.name, "accept")
			self.assertFalse(calls)

	def test_disabling_during_backoff_prevents_retry(self):
		def throttle(*args):
			self._enable_integration(0)
			return Response(429, headers={"Retry-After": "1"})
		with fake_graph(throttle) as calls:
			with self.assertRaises(graph.MsGraphError):
				graph.graph_request("GET", "/me", CALENDAR)
		self.assertEqual(len(calls), 1)

	def test_intent_survives_loss_before_any_event_acknowledgement(self):
		event = self._local_event()
		job = self._job_for("create")
		frappe.db.savepoint("before_post")
		with fake_graph(lambda *_: Response(201, {"id": "accepted"})) as calls:
			with patch.object(sync, "_store_graph_response", side_effect=SystemExit):
				with self.assertRaises(SystemExit):
					sync.create_event_in_graph(**job)
			frappe.db.rollback(save_point="before_post")
			self.assertFalse(sync.create_event_in_graph(**job))
			event.reload().update({"subject": "Edited later"}).save()
			self.assertEqual(sync._push(self.calendar), 0)
			self.assertEqual([m for m, *_ in calls], ["POST"])
			self.assertTrue(calls[0][2]["json"]["transactionId"])
			self.assertFalse(event.reload().custom_microsoft_event_id)
			self.assertTrue(event.custom_microsoft_pending_error)

	def test_uncertain_service_failure_cannot_retry_a_creation(self):
		event = self._local_event()
		with fake_graph(lambda *_: Response(503, headers={"Retry-After": "1"})) as calls:
			self.assertFalse(sync.create_event_in_graph(**self._job_for("create")))
			self.assertFalse(sync._push(self.calendar))
		self.assertEqual([m for m, *_ in calls], ["POST"])
		self.assertTrue(event.reload().custom_microsoft_pending_changes)

	def test_documented_calendar_and_artifact_cadence(self):
		doc = (Path(__file__).resolve().parents[2] / "docs" / "faq.md").read_text()
		for minutes, method, description in (
			(5, "microsoft_calendar_sync.sync_all", "Outlook changes"),
			(15, "microsoft_meeting_artifacts.fetch_pending", "meeting artifacts"),
		):
			self.assertIn("frappe_microsoft365." + method, hooks.scheduler_events["cron"][f"*/{minutes} * * * *"])
			self.assertIn(f"{description} every {minutes} minutes", doc)

	def test_retry_after_explicit_refusal_reuses_creation_id(self):
		event = self._local_event()
		responses = iter([Response(429, headers={"Retry-After": "1"}), Response(201, {"id": "accepted"})])
		with fake_graph(lambda *_: next(responses)) as calls:
			self.assertTrue(sync.create_event_in_graph(**self._job_for("create")))
		self.assertEqual([m for m, *_ in calls], ["POST", "POST"])
		self.assertTrue(calls[0][2]["json"]["transactionId"])
		self.assertEqual(calls[0][2]["json"], calls[1][2]["json"])
		self.assertEqual(event.reload().custom_microsoft_event_id, "accepted")

	def test_failed_ack_retains_recovered_id_without_cancellation(self):
		event = self._local_event()
		job = self._job_for("create")
		with fake_graph(lambda *_: Response(201, {"id": "original"})) as calls:
			with patch.object(sync, "_save_acknowledgement", side_effect=RuntimeError("link failed")):
				self.assertFalse(sync.create_event_in_graph(**job))
			self.assertFalse(sync.create_event_in_graph(**job))
			self.assertFalse(event.reload().custom_microsoft_event_id)
			self.assertTrue(event.custom_microsoft_pending_changes)
			self.assertTrue(event.custom_microsoft_pending_error)
		self.assertEqual([m for m, *_ in calls], ["POST"])
		with closing(graph.independent_db()) as db:
			row = db.sql(
				"""select returned_id, transaction_id, connection_digest
				from `tabMicrosoft Creation Intent` where event_name=%s""", event.name,
			)[0]
		self.assertEqual(tuple(row), ("original", calls[0][2]["json"]["transactionId"], self.connection))

	def test_second_authorised_event_is_a_distinct_attempt(self):
		def transport(method, url, kwargs):
			if len(calls) == 1:
				raise requests.Timeout()
			return Response(201, {"id": "second"})

		with fake_graph(transport) as calls:
			first = self._local_event()
			self.assertFalse(sync.create_event_in_graph(**self._job_for("create")))
			second = self._local_event()
			self.assertTrue(sync.create_event_in_graph(**self._job_for("create")))
			self.assertEqual(sync._push(self.calendar), 0)
		self.assertEqual([m for m, *_ in calls], ["POST", "POST"])
		self.assertNotEqual(calls[0][2]["json"]["transactionId"], calls[1][2]["json"]["transactionId"])
		self.assertTrue(first.reload().custom_microsoft_pending_error)
		self.assertEqual(second.reload().custom_microsoft_event_id, "second")

	def test_disabled_inline_teams_preserves_approval(self):
		self._enable_integration(0)
		with fake_graph(lambda *_: Response(201, {
			"id": "teams", "onlineMeeting": {"joinUrl": "https://example.invalid/link"},
		})) as calls:
			event = self._local_event(custom_add_teams_meeting=1)
			self.assertTrue(event.reload().custom_microsoft_pending_changes)
			self.assertFalse(calls)
			self._enable_integration(1)
			self.assertEqual(sync._push(self.calendar), 1)
		self.assertEqual([m for m, *_ in calls], ["POST"])
		self.assertEqual(event.reload().custom_teams_join_url, "https://example.invalid/link")

	def test_missing_generation_column_with_stale_metadata_holds_binding(self):
		self.assertTrue(self.calendar.meta.has_field("sync_generation"))
		del self.calendar.sync_generation
		self.assertIsNone(binding.identity(self.calendar))

	def test_discovery_rolls_back_calendar_and_all_restamps_together(self):
		self.calendar.db_set("ms_calendar_id", "")
		old = binding.digest(CALENDAR, self.calendar.user, "synthetic-owner", "",
			str(self.calendar.creation), self.calendar.sync_generation)
		events = [self._local_event(ms_id=ms_id) for ms_id in ("one", "two")]
		for event in events:
			event.db_set("custom_microsoft_sync_state", json.dumps({
				"_binding": binding.digest(old, event.custom_microsoft_event_id, False),
			}))
		before = [event.custom_microsoft_sync_state for event in events]
		write = frappe.db.set_value
		count = 0

		def fail_second(doctype, *args, **kwargs):
			nonlocal count
			if doctype == "Event":
				count += 1
				if count == 2:
					raise RuntimeError("interrupted")
			return write(doctype, *args, **kwargs)

		with patch.object(frappe.db, "set_value", side_effect=fail_second):
			with self.assertRaisesRegex(RuntimeError, "interrupted"):
				binding.record_default(self.calendar, "primary", "Calendar")
		self.assertFalse(self.calendar.reload().ms_calendar_id)
		self.assertEqual([event.reload().custom_microsoft_sync_state for event in events], before)


class TestCommittedSwitch(TestCase):
	"""Exercise the real switch check with independent database reads and no test-site changes."""

	def test_disabled_blocks_direct_upload_and_redirect_dispatch(self):
		# Pre-authorized file ranges and redirects can reach the pooled HTTPS
		# adapter without entering graph_request again.
		url = "https://upload.example.invalid/session"
		adapter = graph._graph_session().get_adapter(url)
		with patch.object(graph, "independent_db") as db, patch.object(
			requests.adapters.HTTPAdapter, "send"
		) as send:
			db.return_value.sql.return_value = [("0",)]
			for method in ("GET", "PUT", "DELETE"):
				with self.subTest(method=method), self.assertRaises(graph.MsGraphDisabled):
					adapter.send(requests.Request(method, url).prepare())
			send.assert_not_called()
			db.return_value.sql.return_value = [("1",)]
			adapter.send(requests.Request("GET", url).prepare())
			send.assert_called_once()

	def test_committed_disable_wins_over_tokens_and_rechecks_after_resolution(self):
		for rows in ([[], []], [[("0",)], []], [[("1",)], [("0",)]]):
			with self.subTest(rows=rows), patch.object(graph, "independent_db") as db, patch.object(
				graph, "_token_for", return_value="unexpired"
			) as token, patch.object(graph, "_http_request") as transport:
				db.return_value.sql.side_effect = rows
				with self.assertRaises(graph.MsGraphDisabled):
					graph.graph_request("POST", "/me/events", CALENDAR, json={})
				self.assertEqual(token.call_count, int(rows[0] == [("1",)]))
				transport.assert_not_called()

	def test_stale_settings_cannot_refresh(self):
		with patch.object(graph, "independent_db") as db, patch.object(
			graph, "_settings_doc", return_value=frappe._dict(enabled=1)
		), patch.object(graph, "_msal_app") as oauth:
			db.return_value.sql.return_value = [("0",)]
			with self.assertRaises(graph.MsGraphDisabled):
				graph.refresh_tokens("synthetic")
			oauth.assert_not_called()
