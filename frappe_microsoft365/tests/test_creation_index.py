"""MariaDB draft protection at the common Event creation boundary."""

from contextlib import closing, contextmanager
from unittest.mock import patch

import frappe

from frappe_microsoft365 import microsoft_calendar_sync as sync
from frappe_microsoft365.tests.network import Response, fake_graph
from frappe_microsoft365.tests.test_calendar_safeguards import CalendarSafetyCase
from frappe_microsoft365.tests.test_calendar_sync import CALENDAR, DEAD_QUEUE

ATTEMPT = sync.intent.ATTEMPT


def _indexes(definition=""):
	"""Physical variants on a private connection. Never alter the site's Event table."""
	with closing(sync.graph.independent_db()) as db:
		db.sql(
			f"CREATE TEMPORARY TABLE draft_fixture (name varchar(140) PRIMARY KEY, "
			f"{ATTEMPT} varchar(140), other varchar(140){', ' + definition if definition else ''})"
		)
		return db.sql("SHOW INDEX FROM draft_fixture", as_dict=True)


@contextmanager
def _inspection(indexes=None, *, late=False, checks=True):
	"""Substitute only the metadata read. All Event, approval and intent SQL still runs."""
	read = frappe.db.sql
	probes = []

	def inspect(query, *args, **kwargs):
		if str(query) == "SELECT @@SESSION.unique_checks" and not checks:
			return ((0,),)
		if str(query) == "SHOW INDEX FROM `tabEvent`":
			probes.append(query)
			if indexes is not None and (not late or len(probes) > 1):
				if isinstance(indexes, Exception):
					raise indexes
				return indexes
		return read(query, *args, **kwargs)

	with patch.object(frappe.db, "sql", inspect):
		yield probes


class TestCreationIndex(CalendarSafetyCase):
	def _intent(self, event):
		with closing(sync.graph.independent_db()) as db:
			return db.sql(
				"SELECT transaction_id, returned_id FROM `tabMicrosoft Creation Intent` WHERE name=%s",
				event.get(ATTEMPT),
			)

	def _accept(self, method, url, kwargs):
		self.accepted = frappe.generate_hash(length=24)
		return Response(201, {
			"id": self.accepted, "transactionId": kwargs["json"]["transactionId"],
			"onlineMeeting": {"joinUrl": "https://example.invalid/" + self.accepted},
		})

	def _deferred(self):
		event = self._local_event(localname="new-event-" + frappe.generate_hash(length=12))
		job = self._job_for("create")
		self.assertEqual(job["event_name"], event.name)
		self.assertTrue(event.custom_microsoft_pending_changes)
		return event, job

	def _exercise(self, path, *, held, **inspection):
		if path != "inline":
			# Save the owner's genuine approval before damaging the schema.
			event, job = self._deferred()
			approved = event.custom_microsoft_pending_changes

		with fake_graph(self._accept) as calls:
			with (
				_inspection(**inspection) as probes,
				patch.object(frappe, "log_error", wraps=frappe.log_error) as error,
				patch.object(frappe, "msgprint", wraps=frappe.msgprint) as warning,
			):
				if path == "inline":
					event = self._local_event(custom_add_teams_meeting=1)
					if held:
						self.assertTrue(any(ATTEMPT in str(call) for call in warning.call_args_list))
				elif path == "queued":
					self.assertEqual(sync.create_event_in_graph(**job), not held)
				else:
					self.assertEqual(sync._push(self.calendar), int(not held))
					if held:
						self.assertIn(ATTEMPT, self.calendar.flags.push_warning)
				if held:
					self.assertTrue(any(ATTEMPT in str(call) for call in error.call_args_list))
				if inspection.get("checks", True):
					self.assertEqual(len(probes), 2 if not held or inspection.get("late") else 1)

			if held:
				self.assertFalse(calls)
				self.assertFalse(self._intent(event))
				event.reload()
				self.assertFalse(event.custom_microsoft_event_id)
				self.assertFalse(event.custom_microsoft_pending_error)
				self.assertTrue(event.custom_microsoft_pending_changes)
				if path != "inline":
					self.assertEqual(event.custom_microsoft_pending_changes, approved)
				# The real index is visible again. No cache flush or data repair.
				if path == "inline":
					event.subject += " revised"
					event.save()
				elif path == "queued":
					self.assertTrue(sync.create_event_in_graph(**job))
				else:
					self.assertEqual(sync._push(self.calendar), 1)

			self.assertEqual([method for method, *_ in calls], ["POST"])
			self.assertEqual(event.reload().custom_microsoft_event_id, self.accepted)
			self.assertFalse(event.custom_microsoft_pending_changes)
			self.assertEqual(list(self._intent(event)), [(calls[0][2]["json"]["transactionId"], self.accepted)])
			self.assertFalse(sync.create_event_in_graph(**self._job(event, ms_event_id=None)))
			self.assertEqual(sync._push(self.calendar), 0)
			self.assertEqual(len(calls), 1)

	def _matrix(self, indexes=None, *, held=True, **kwargs):
		self.assertEqual(frappe.get_meta("Event").get_field(ATTEMPT).unique, 1)
		for path in ("inline", "queued", "scheduled"):
			with self.subTest(path=path):
				self._exercise(path, held=held, indexes=indexes, **kwargs)

	def test_installed_index(self):
		self._matrix(held=False)

	def test_unique_metadata_without_physical_index(self):
		self._matrix(_indexes())

	def test_non_unique_index(self):
		self._matrix(_indexes(f"KEY {ATTEMPT} ({ATTEMPT})"))

	def test_composite_indexes_in_both_orders(self):
		self._matrix(_indexes(f"UNIQUE KEY a ({ATTEMPT}, other), UNIQUE KEY b (other, {ATTEMPT})"))

	def test_prefix_unique_index(self):
		self._matrix(_indexes(f"UNIQUE KEY {ATTEMPT} ({ATTEMPT}(32))"))

	def test_right_name_wrong_column(self):
		self._matrix(_indexes(f"UNIQUE KEY {ATTEMPT} (other)"))

	def test_renamed_unique_index_alongside_composite(self):
		self._matrix(_indexes(f"UNIQUE KEY alternate ({ATTEMPT}), KEY multi ({ATTEMPT}, other)"), held=False)

	def test_inspection_denied(self):
		self._matrix(RuntimeError("Index read refused"))

	def test_session_unique_checks_disabled(self):
		self._matrix(checks=False)

	def test_index_lost_after_successful_reservation_check(self):
		self._matrix(_indexes(), late=True)

	def test_inspection_fails_immediately_before_post(self):
		self._matrix(RuntimeError("Index read failed"), late=True)

	def test_fallback_rechecks_after_approval(self):
		callbacks = type(frappe.db.after_commit)()

		def run(method, *, job_id, queue, timeout, **job):
			return frappe.get_attr(method)(**job)

		with (
			patch.object(sync.background, "health", return_value=DEAD_QUEUE),
			patch.object(frappe.db, "after_commit", callbacks),
		):
			event = self._local_event(localname="new-event-" + frappe.generate_hash(length=12))
		(callback,) = [
			fn for fn in callbacks._functions
			if getattr(fn, "__qualname__", "").startswith("_queue_or_do_it_after_commit.")
		]
		with patch.object(sync.background, "enqueue_or_run", side_effect=run), fake_graph(self._accept) as calls:
			with _inspection(_indexes()):
				self.assertFalse(callback())
				self.assertFalse(self._intent(event))
				self.assertFalse(calls)
			self.assertTrue(callback())
			self.assertFalse(callback())
			self.assertEqual([method for method, *_ in calls], ["POST"])
			self.assertEqual(event.reload().custom_microsoft_event_id, self.accepted)

	def test_competing_reservation_between_check_and_post(self):
		reserve = sync.intent.reserve
		conflicts = []

		def contend(event, connection):
			txn = reserve(event, connection)
			# A competing connection sees the committed reservation before this
			# worker has dispatched, even while the original Event is uncommitted.
			try:
				reserve(event, connection)
			except sync.MsGraphError as exc:
				conflicts.append(str(exc))
			return txn

		with patch.object(sync.intent, "reserve", contend):
			self._matrix(held=False)
		self.assertEqual(len(conflicts), 3)
		self.assertTrue(all("mailbox" in message for message in conflicts))

	def test_repair_does_not_release_an_existing_hold(self):
		event, job = self._deferred()
		txn = sync.intent.reserve(event, self.connection)
		sync.intent.remember(event.name, txn, "prior-result", attempt=event.get(ATTEMPT))
		with fake_graph(self._accept) as calls:
			with _inspection(_indexes()):
				self.assertFalse(sync.create_event_in_graph(**job))
				self.assertFalse(sync._push(self.calendar))
			self.assertFalse(sync.create_event_in_graph(**job))
			self.assertFalse(sync._push(self.calendar))
			self.assertFalse(calls)
		self.assertEqual(list(self._intent(event)), [(txn, "prior-result")])
		self.assertFalse(event.reload().custom_microsoft_event_id)

	def test_repair_does_not_restore_lost_authority(self):
		event, job = self._deferred()
		with fake_graph(self._accept) as calls:
			with _inspection(_indexes()):
				self.assertFalse(sync.create_event_in_graph(**job))
			with patch.object(sync.graph, "integration_enabled", return_value=False):
				self.assertFalse(sync.create_event_in_graph(**job))
			self.assertFalse(sync.create_event_in_graph(**{**job, "event_owner": "Guest"}))
			frappe.db.set_value("Event", event.name, "owner", "Guest")
			self.assertFalse(sync.create_event_in_graph(**job))
			frappe.db.set_value("Event", event.name, "owner", event.owner)
			generation = self.calendar.sync_generation
			self.calendar.db_set("sync_generation", "replacement")
			self.assertFalse(sync.create_event_in_graph(**job))
			self.assertFalse(sync._push(self.calendar))
			self.calendar.db_set("sync_generation", generation)
			event.db_set("subject", "Different approval required")
			self.assertFalse(sync.create_event_in_graph(**job))
			self.assertFalse(calls)
		self.assertFalse(self._intent(event))

	def test_withdrawal_and_local_only_save(self):
		event, job = self._deferred()
		with fake_graph(self._accept) as calls:
			with _inspection(_indexes()):
				self.assertFalse(sync.create_event_in_graph(**job))
				event.reload().update({"custom_sync_with_microsoft_calendar": 0}).save()
				draft = "new-event-" + frappe.generate_hash(length=12)
				local = self._local_event(
					localname=draft, custom_sync_with_microsoft_calendar=0,
					custom_microsoft_creation_attempt=sync.prepare_teams_draft(draft, CALENDAR),
				)
			self.assertFalse(local.reload().custom_microsoft_pending_changes)
			self.assertFalse(sync.create_event_in_graph(**job))
			self.assertFalse(sync._push(self.calendar))
			self.assertFalse(calls)
		self.assertFalse(self._intent(local))
		self.assertFalse(self._intent(event))

	def test_linked_update_does_not_depend_on_creation_index(self):
		event = self._local_event(ms_id="existing")
		remote = {"id": "existing", "subject": event.subject, "@odata.etag": "one"}
		job = self._edit(event, subject="Revised")

		def provider(method, url, kwargs):
			if method == "PATCH":
				remote.update(kwargs["json"])
			return Response(200, remote)

		with _inspection(_indexes()) as probes, fake_graph(provider) as calls:
			self.assertTrue(sync.patch_event_in_graph(**job))
			self.assertFalse(probes)
			self.assertEqual([method for method, *_ in calls], ["GET", "PATCH"])
		self.assertEqual(event.reload().custom_microsoft_event_id, "existing")
		self.assertFalse(event.custom_microsoft_pending_changes)
