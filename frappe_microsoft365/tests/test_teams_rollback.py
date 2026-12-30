"""Inline Teams creation across real Event transaction boundaries."""

import json
import os
import subprocess
import sys
from contextlib import closing
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from urllib.parse import unquote

import frappe
import requests

from frappe_microsoft365 import microsoft_calendar_sync as sync
from frappe_microsoft365.tests.base import BaseTestCase
from frappe_microsoft365.tests.network import Response, fake_graph
from frappe_microsoft365.tests.test_calendar_sync import HEALTHY_QUEUE, ms_event

ATTEMPT = sync.intent.ATTEMPT
CALENDAR = "Microsoft Calendar"


class TestTeamsRollback(BaseTestCase):
	def setUp(self):
		super().setUp()
		self.enterContext(patch.object(sync.background, "health", return_value=HEALTHY_QUEUE))
		self.queue = self.enterContext(patch.object(frappe, "enqueue"))
		self.ledger = Path(self.enterContext(TemporaryDirectory())) / "provider"
		self.enterContext(fake_graph(self._provider))
		self.delete = 204
		self.post = 201
		self.omit = None
		self.calendars = []
		self.events = set()
		self.reservations = []
		reserve = sync.intent.reserve

		def track(event, connection):
			txn = reserve(event, connection)
			self.reservations.append((event.name, txn, event.get(ATTEMPT)))
			return txn

		self.enterContext(patch.object(sync.intent, "reserve", track))
		self.addCleanup(self._clean)
		self.cal = self._calendar()
		frappe.db.commit()

	def _calendar(self):
		cal = frappe.get_doc(
			doctype=CALENDAR, account_name="_Test Teams " + frappe.generate_hash(length=12),
			user="Administrator", authorized=1, enabled=1, push_to_microsoft_calendar=1,
			pull_from_microsoft_calendar=1,
		).insert()
		self.calendars.append(cal.name)
		cal.db_set({"microsoft_account_id": "test-owner", "ms_calendar_id": "primary"})
		return cal.reload()

	def _clean(self):
		frappe.db.rollback()
		for name in self.events:
			frappe.db.delete("Event Participants", {"parent": name})
			frappe.db.delete("Event", name)
		for name, txn, attempt in self.reservations:
			sync.intent.retire(name, txn, attempt=attempt)
		for name in self.calendars:
			frappe.db.delete(CALENDAR, name)
		frappe.db.commit()

	def _provider(self, method, url, kwargs):
		"""Persist each acceptance before replying, even for repeated transaction IDs."""
		body = kwargs.get("json") or {}
		key = frappe.generate_hash(length=24) if method == "POST" else unquote(url.rsplit("/", 1)[1])
		status = {"POST": self.post, "DELETE": self.delete}.get(method, 200)
		with self.ledger.open("a") as stream:
			print(json.dumps([method, key, body.get("transactionId"), status]), file=stream)
			stream.flush()
			os.fsync(stream.fileno())
		if status == "timeout":
			raise requests.Timeout()
		if status == "interrupt":
			raise SystemExit()
		if method == "DELETE":
			return Response(status)
		if method == "POST":
			self.remote = dict(body, id=key, onlineMeeting={"joinUrl": "https://example.invalid/" + key})
			result = self.remote.copy()
			result.pop(self.omit, None)
			if self.omit == "conflict":
				result["transactionId"] = "another-request"
			return Response(status, result)
		if method == "PATCH":
			self.remote.update(body)
		return Response(200, {**self.remote, "@odata.etag": "v1", "isOrganizer": True})

	def _operations(self):
		return [json.loads(row) for row in self.ledger.read_text().splitlines()]

	def _methods(self):
		return [row[0] for row in self._operations()]

	def _read(self, sql, *args):
		with closing(sync.graph.independent_db()) as db:
			return db.sql(sql, args)

	def _intent(self):
		return self._read(
			"select event_name, transaction_id, returned_id, linked from `tabMicrosoft Creation Intent` where name=%s",
			self.key,
		)

	def _state(self):
		return (
			self._read("select * from tabEvent where name=%s", self.name),
			self._read("select * from `tabEvent Participants` where parent=%s", self.name),
		)

	def _local(self, kind="desk"):
		draft = "new-event-" + frappe.generate_hash(length=12)
		values = dict(
			doctype="Event", subject="Local", event_type="Private", starts_on="2027-05-07 10:00",
			ends_on="2027-05-07 11:00", localname=draft if kind != "legacy" else None,
			event_participants=[dict(reference_doctype="User", reference_docname="Administrator")],
			custom_add_teams_meeting=0, custom_sync_with_microsoft_calendar=0,
		)
		if kind in ("withdrawn", "new"):
			values.update(
				custom_microsoft_calendar=self.cal.name, custom_add_teams_meeting=1,
				custom_sync_with_microsoft_calendar=1,
				custom_microsoft_creation_attempt=sync.prepare_teams_draft(draft, self.cal.name),
			)
			if kind == "withdrawn":
				with self.assertRaises(frappe.ValidationError):
					frappe.get_doc({**values, "ends_on": "2027-05-07 09:00"}).insert()
				frappe.db.rollback()
				values.update(custom_add_teams_meeting=0, custom_sync_with_microsoft_calendar=0)
		self.key = sync.intent.draft_key(draft)
		if kind == "new":
			self.before = ((), ())
			return frappe.get_doc(values)
		event = frappe.get_doc(values).insert()
		self.name = event.name
		self.events.add(event.name)
		if kind == "legacy":
			self.assertFalse(event.get(ATTEMPT))
			self.key = sync.binding.digest(event.name)
		else:
			self.assertEqual(event.get(ATTEMPT), self.key)
		frappe.db.commit()
		self.before = self._state()
		self.assertEqual(len(self.before[1]), 1)
		self.assertFalse(self.ledger.exists())
		return event.reload()

	def _send(self, event):
		event.update(dict(
			subject="Add Teams", custom_add_teams_meeting=1, custom_sync_with_microsoft_calendar=1,
			custom_microsoft_calendar=self.cal.name,
		)).save()
		self.name = event.name
		self.events.add(event.name)
		self.assertEqual(event.reload().custom_microsoft_event_id, self.remote["id"])
		self.assertEqual(event.custom_teams_join_url, self.remote["onlineMeeting"]["joinUrl"])
		self.assertEqual(self._state(), self.before)
		self._check_intent(0)
		return event

	def _check_intent(self, linked):
		self.assertEqual(len(self._intent()), 1)
		((name, transaction, key, flag),) = self._intent()
		self.assertEqual((name, transaction, key, flag), (
			self.name, self.remote["transactionId"], self.remote["id"], linked,
		))

	def _rollback(self, kind="desk", *, savepoint=False):
		event = self._local(kind)
		frappe.db.savepoint("edit")
		self._send(event)
		if savepoint:
			frappe.db.rollback(save_point="edit")
			frappe.db.commit()
		else:
			frappe.db.rollback()
		self.assertEqual(self._state(), self.before)
		self.assertEqual(self._methods(), ["POST", "DELETE"])
		post, delete = self._operations()
		self.assertEqual(delete[1:], [post[1], None, 204])
		self.assertFalse(self._intent())

	def test_full_rollback(self):
		self._rollback()

	def test_savepoint_rollback(self):
		self._rollback(savepoint=True)

	def test_withdrawn_full_rollback(self):
		self._rollback("withdrawn")

	def test_withdrawn_savepoint_rollback(self):
		self._rollback("withdrawn", savepoint=True)

	def test_legacy_without_reference(self):
		self._rollback("legacy")

	def test_new_insert_rollback(self):
		self._rollback("new")

	def _callback(self):
		# Keep the actual callable for delayed delivery, including after another transaction.
		return next(fn for fn in frappe.db.after_rollback._functions if fn.__module__ == sync.__name__)

	def _commit(self, kind):
		event = self._send(self._local(kind))
		callback = self._callback()
		frappe.db.commit()
		self._check_intent(1)
		callback()
		self.assertFalse(sync._push(self.cal))
		self.assertEqual(self._methods(), ["POST"])
		self.assertEqual(event.reload().custom_microsoft_event_id, self.remote["id"])
		self.assertEqual(event.custom_teams_join_url, self.remote["onlineMeeting"]["joinUrl"])
		return event

	def test_successful_edit_and_lost_response(self):
		stale = self._local()
		event = self._send(frappe.get_doc("Event", stale.name))
		frappe.db.commit()
		with self.assertRaises(frappe.TimestampMismatchError):
			stale.update(dict(custom_add_teams_meeting=1, custom_sync_with_microsoft_calendar=1,
				custom_microsoft_calendar=self.cal.name)).save()
		frappe.db.rollback()
		self._check_intent(1)
		self.assertEqual(event.reload().custom_teams_join_url, self.remote["onlineMeeting"]["joinUrl"])
		self.assertEqual(self._methods(), ["POST"])

	def test_withdrawn_commit(self):
		self._commit("withdrawn")

	def test_new_commit(self):
		self._commit("new")

	def test_ordinary_update(self):
		event = self._commit("desk")
		event.subject = "Changed again"
		event.save()
		frappe.db.commit()
		self.assertTrue(sync.patch_event_in_graph(
			event.name, self.cal.name, event.owner, sync.binding.identity(self.cal), event.custom_microsoft_event_id,
		))
		self.assertEqual(self._methods(), ["POST", "GET", "PATCH"])
		self.assertEqual(event.reload().custom_teams_join_url, self.remote["onlineMeeting"]["joinUrl"])
		self._check_intent(1)

	def test_retry_after_compensation_and_delayed_callback(self):
		event = self._send(self._local())
		callback = self._callback()
		frappe.db.rollback()
		self.assertFalse(self._intent())
		self.assertEqual(self._state(), self.before)
		self._send(event.reload())
		frappe.db.commit()
		callback()
		self._check_intent(1)
		self.assertEqual(self._methods(), ["POST", "DELETE", "POST"])
		first, delete, second = self._operations()
		self.assertEqual(first[1], delete[1])
		self.assertNotEqual(first[1], second[1])
		self.assertNotEqual(first[2], second[2])

	def _mirror(self, *, equivalent=False, ambiguous=False):
		other = self._calendar() if equivalent else self.cal
		if equivalent:
			other.db_set("microsoft_account_id", "TEST-OWNER")
		# An independently committed Event will acquire the link after rollback,
		# before our callback checks the original Event and every surviving claim.
		self.assertEqual(sync._upsert_event(other, ms_event("placeholder")), "created")
		mirror = frappe.db.get_value("Event", {"custom_microsoft_calendar": other.name}, "name")
		self.events.add(mirror)
		if ambiguous:
			other.db_set("microsoft_account_id", "")
		frappe.db.commit()
		event = self._local()

		def concurrent_commit():
			key = self.remote["id"]
			stamp = sync.binding.stamp(other, key, True)
			with closing(sync.graph.independent_db()) as writer:
				writer.sql("""update tabEvent set custom_microsoft_event_id=%s,
					custom_microsoft_sync_state=%s where name=%s""", (key, json.dumps({"_binding": stamp}), mirror))
				writer.commit()

		frappe.db.after_rollback.add(concurrent_commit)
		self._send(event)
		frappe.db.rollback()
		row = frappe.get_doc("Event", mirror)
		self.assertEqual(row.custom_microsoft_event_id, self.remote["id"])
		self.assertEqual(sync.binding.matches(row, other), not ambiguous)
		self._check_intent(0)
		self.assertEqual(self._methods(), ["POST"])

	def test_concurrent_same_calendar_mirror(self):
		self._mirror()

	def test_equivalent_mailbox_mirror(self):
		self._mirror(equivalent=True)

	def test_unidentified_mirror(self):
		self._mirror(equivalent=True, ambiguous=True)

	def test_reused_insert_number(self):
		event = self._local("new")
		frappe.db.savepoint("initial")
		self._send(event)
		frappe.db.rollback(save_point="initial")
		other = frappe.get_doc(
			doctype="Event", subject="Unrelated", event_type="Private", starts_on="2027-05-07 10:00",
			ends_on="2027-05-07 11:00",
		).insert()
		self.events.add(other.name)
		self.assertEqual(other.name, self.name)
		frappe.db.commit()
		self._check_intent(0)
		self.assertEqual(self._methods(), ["POST"])
		self.assertEqual(other.reload().subject, "Unrelated")

	def _changed(self, field, value, *, target="Event", kind="desk"):
		event = self._local(kind)
		frappe.db.savepoint("edit")
		self._send(event)
		frappe.db.rollback(save_point="edit")
		name = self.cal.name if target == CALENDAR else event.name
		frappe.db.set_value(target, name, field, value, update_modified=False)
		frappe.db.commit()
		self._check_intent(0)
		self.assertEqual(self._methods(), ["POST"])

	def test_reused_legacy_number(self):
		self._changed("creation", "2020-01-01", kind="legacy")

	def test_changed_owner(self):
		self._changed("owner", "Guest")

	def test_generation_changed(self):
		self._changed("sync_generation", "replacement", target=CALENDAR)

	def test_unidentified_account(self):
		self._changed("microsoft_account_id", "", target=CALENDAR)

	def test_push_disabled(self):
		self._changed("push_to_microsoft_calendar", 0, target=CALENDAR)

	def test_integration_disabled(self):
		self._send(self._local())
		with patch.object(sync.graph, "integration_enabled", return_value=False):
			frappe.db.rollback()
		self._check_intent(0)
		self.assertEqual(self._methods(), ["POST"])

	def _conflicting_intent(self, field, value):
		self._send(self._local())
		with closing(sync.graph.independent_db()) as writer:
			writer.sql(f"update `tabMicrosoft Creation Intent` set {field}=%s where name=%s", (value, self.key))
			writer.commit()
		frappe.db.rollback()
		self.assertTrue(self._intent())
		self.assertEqual(self._methods(), ["POST"])

	def test_conflicting_historical_reservation(self):
		event = self._local()
		other = frappe.get_doc("Event", event.name)
		other.set(ATTEMPT, sync.binding.digest("historical", self.key))
		other.name = "historical-" + self.key
		txn = sync.intent.reserve(other, sync.binding.identity(self.cal))
		self._send(event)
		sync.intent.remember(other.name, txn, self.remote["id"], attempt=other.get(ATTEMPT))
		with closing(sync.graph.independent_db()) as db:
			db.sql("update `tabMicrosoft Creation Intent` set linked=1 where name=%s", other.get(ATTEMPT))
			db.commit()
		frappe.db.rollback()
		self._check_intent(0)
		self.assertEqual(self._methods(), ["POST"])
		self.assertEqual(self._read("select linked from `tabMicrosoft Creation Intent` where name=%s",
			other.get(ATTEMPT)), ((1,),))

	def test_returned_id_changed(self):
		self._conflicting_intent("returned_id", "unrelated")

	def test_replaced_transaction(self):
		self._conflicting_intent("transaction_id", "replacement")
		self.assertEqual(self._intent()[0][1], "replacement")
		sync.intent.retire(self.name, "replacement", attempt=self.key)

	def test_completed_intent(self):
		self._conflicting_intent("linked", 1)

	def test_approval_changed(self):
		self._conflicting_intent("approval_digest", "another-revision")

	def _uncertain(self, *, status=201, omit=None):
		self.post, self.omit = status, omit
		event = self._local()
		event.update(dict(custom_microsoft_calendar=self.cal.name, custom_add_teams_meeting=1,
			custom_sync_with_microsoft_calendar=1))
		if status == "interrupt":
			with self.assertRaises(SystemExit):
				event.save()
		else:
			event.save()
		frappe.db.rollback()
		self.assertEqual(self._state(), self.before)
		self.assertEqual(self._methods(), ["POST"])
		((name, transaction, key, linked),) = self._intent()
		self.assertEqual((name, transaction, linked), (self.name, self._operations()[0][2], 0))
		if status == 201 and omit != "id":
			self.assertEqual(key, self._operations()[0][1])

	def test_acceptance_timeout(self):
		self._uncertain(status="timeout")

	def test_interrupt_before_acknowledgement(self):
		self._uncertain(status="interrupt")

	def test_conflicting_transaction(self):
		self._uncertain(omit="conflict")

	def test_missing_transaction(self):
		self._uncertain(omit="transactionId")

	def test_missing_id(self):
		self._uncertain(omit="id")

	def test_missing_join_url(self):
		self._uncertain(omit="onlineMeeting")

	def test_incomplete_creation(self):
		self._uncertain(status=202)

	def _failed_delete(self, status):
		self.delete = status
		event = self._send(self._local())
		callback = self._callback()
		if status == "interrupt":
			with self.assertRaises(SystemExit):
				frappe.db.rollback()
		else:
			frappe.db.rollback()
		self.assertEqual(self._state(), self.before)
		self._check_intent(0)
		callback()
		self.assertFalse(sync._push(self.cal))
		self.assertFalse(sync.create_event_in_graph(event.name, self.cal.name, event.owner, sync.binding.identity(self.cal)))
		event.reload().update(dict(custom_microsoft_calendar=self.cal.name, custom_add_teams_meeting=1,
			custom_sync_with_microsoft_calendar=1)).save()
		self.assertIn("mailbox", event.reload().custom_microsoft_pending_error)
		frappe.db.commit()
		self.assertFalse(sync._push(self.cal))
		self._check_intent(0)
		self.assertEqual(self._methods(), ["POST", "DELETE"])
		self.assertEqual(self._operations()[1][1], self.remote["id"])

	def test_timeout_and_redelivery(self):
		self._failed_delete("timeout")

	def test_ambiguous_delete(self):
		self._failed_delete(202)

	def test_gateway_error_no_replay(self):
		self._failed_delete(504)

	def test_rejected_delete(self):
		self._failed_delete(403)

	def test_interrupted_delete(self):
		self._failed_delete("interrupt")

	def test_fresh_process_after_failed_cancellation(self):
		self._failed_delete(403)
		frappe.db.rollback()
		subprocess.run([
			sys.executable, __file__, frappe.local.site, str(Path(frappe.local.sites_path).resolve()),
			self.cal.name, self.name, self.key, str(self.ledger),
		], check=True, timeout=90)
		self._check_intent(0)
		self.assertEqual(self._methods(), ["POST", "DELETE"])


def _redeliver(site, sites_path, calendar, name, key, ledger):
	"""New process with the same independent provider ledger and no request-local callbacks."""
	frappe.init(site, sites_path=sites_path)
	frappe.connect()
	try:
		frappe.flags.in_test = True
		frappe.set_user("Administrator")
		cal = frappe.get_doc(CALENDAR, calendar)
		event = frappe.get_doc("Event", name)
		if not frappe.conf.allow_tests or not calendar.startswith("_Test Teams ") or event.get(ATTEMPT) != key:
			raise AssertionError("Expected the disposable Teams fixture")
		case = TestTeamsRollback()
		case.ledger, case.post, case.delete, case.omit = Path(ledger), 201, 204, None
		with patch.object(sync.graph, "integration_enabled", return_value=True), fake_graph(case._provider):
			case.assertFalse(sync._push(cal))
			case.assertFalse(sync.create_event_in_graph(name, calendar, event.owner, sync.binding.identity(cal)))
	finally:
		frappe.destroy()


if __name__ == "__main__":
	_redeliver(*sys.argv[1:])
