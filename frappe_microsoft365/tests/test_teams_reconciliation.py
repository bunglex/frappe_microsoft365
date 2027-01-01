"""Owner reconciliation of accepted Teams invitations across real SQL transaction boundaries."""

import json
import os
import subprocess
import sys
import uuid
from concurrent.futures import ThreadPoolExecutor
from contextlib import closing, contextmanager
from itertools import product
from pathlib import Path
from tempfile import TemporaryDirectory
from threading import Event
from unittest.mock import patch
from urllib.parse import urlsplit

import frappe

from frappe_microsoft365 import microsoft_calendar_sync as sync
from frappe_microsoft365 import teams_reconciliation as recovery
from frappe_microsoft365.tests.base import BaseTestCase
from frappe_microsoft365.tests.network import Response, fake_graph
from frappe_microsoft365.tests.test_calendar_sync import HEALTHY_QUEUE, ms_event

INTENT = sync.intent.DOCTYPE
ATTEMPT = sync.intent.ATTEMPT
CALENDAR = "Microsoft Calendar"


@contextmanager
def _request():
	"""The failed request's named lock can outlive its rollback. Close its exact connection."""
	previous = frappe.local.db
	with closing(sync.graph.independent_db()) as connection:
		try:
			frappe.local.db = connection
			yield
		finally:
			frappe.local.db = previous


class Provider:
	"""No deduplication. Record each acceptance outside the SQL snapshot before replying."""

	def __init__(self, path):
		self.path = path
		self.account = "test-owner"
		self.calendar = "primary"
		self.status = 200
		self.override = {}

	def operations(self):
		if not self.path.exists():
			return []
		return [json.loads(line) for line in self.path.read_text().splitlines()]

	def __call__(self, method, url, kwargs):
		path = urlsplit(url).path.removeprefix("/v1.0")
		data = None
		if method == "POST":
			key = "Case-" + uuid.uuid4().hex
			data = {
				**ms_event(key), **kwargs["json"], "changeKey": "v1", "isOrganizer": True,
				"onlineMeeting": {"joinUrl": "https://example.invalid/" + key},
			}
		with self.path.open("a") as stream:
			print(json.dumps([method, path, data]), file=stream)
			stream.flush()
			os.fsync(stream.fileno())
		if method == "POST" and path == "/me/events":
			return Response(201, data)
		if method == "GET":
			if path == "/me":
				return Response(200, {"id": self.account})
			if path == "/me/calendar":
				return Response(200, {"id": self.calendar})
			for verb, _, item in self.operations():
				if verb == "POST" and path == "/me/calendars/primary/events/" + item["id"]:
					return Response(self.status, {**item, **self.override})
		raise AssertionError((method, path))


class _ReconciliationCase(BaseTestCase):
	owner = "Administrator"

	def setUp(self):
		super().setUp()
		self.provider = Provider(Path(self.enterContext(TemporaryDirectory())) / "ledger")
		self.enterContext(fake_graph(self.provider))
		self.enterContext(patch.object(sync.background, "health", return_value=HEALTHY_QUEUE))
		self.enterContext(patch.object(frappe, "enqueue"))
		self.events, self.references, self.acceptances = set(), set(), []
		self.cal = frappe.get_doc(
			doctype=CALENDAR, account_name="_Test Reconcile " + frappe.generate_hash(length=12),
			user=self.owner, authorized=1, enabled=1, push_to_microsoft_calendar=1,
			pull_from_microsoft_calendar=1,
		).insert()
		self.addCleanup(self._clean)
		self.cal.db_set({"microsoft_account_id": self.provider.account, "ms_calendar_id": self.provider.calendar})
		self.cal.reload()
		frappe.db.commit()

	def _clean(self):
		frappe.db.rollback()
		for name in self.events:
			frappe.db.delete("Event Participants", {"parent": name})
			frappe.db.delete("Event", name)
		for key in self.references:
			frappe.db.delete(INTENT, key)
		frappe.db.delete(CALENDAR, self.cal.name)
		frappe.db.commit()

	def tearDown(self):
		super().tearDown()
		mutations = [(method, data) for method, _, data in self.provider.operations() if method != "GET"]
		self.assertEqual(mutations, [("POST", item) for item in self.acceptances])

	def _row(self, key):
		with closing(sync.graph.independent_db()) as db:
			row, = db.sql("SELECT * FROM `tabMicrosoft Creation Intent` WHERE name=%s", key, as_dict=True)
			return row

	def _saved(self):
		with closing(sync.graph.independent_db()) as db:
			return {
				name: (
					db.sql("SELECT * FROM tabEvent WHERE name=%s", name),
					db.sql("SELECT * FROM `tabEvent Participants` WHERE parent=%s", name),
				)
				for name in self.events
			}

	def _create(self, *, edit=False, commit=False, legacy=False):
		draft = "new-event-" + frappe.generate_hash(length=12)
		key = sync.intent.draft_key(draft)
		self.references.add(key)
		values = dict(
			doctype="Event", subject="Identical meeting", event_type="Private",
			starts_on="2027-05-07 10:00", ends_on="2027-05-07 11:00", localname=draft,
			event_participants=[dict(reference_doctype="User", reference_docname="Administrator")],
		)
		teams = dict(custom_microsoft_calendar=self.cal.name, custom_add_teams_meeting=1,
			custom_sync_with_microsoft_calendar=1)
		with _request():
			if edit:
				if legacy:
					values.pop("localname")
				event = frappe.get_doc(values).insert()
				if legacy:
					self.assertFalse(event.get(ATTEMPT))
					key = sync.binding.digest(event.name)
					self.references.add(key)
				self.events.add(event.name)
				frappe.db.commit()
				before = self._saved()
				event.reload().update(teams).save()
			else:
				teams[ATTEMPT] = sync.prepare_teams_draft(draft, self.cal.name)
				self.draft = {**values, **teams}
				event = frappe.get_doc(self.draft).insert()
				self.events.add(event.name)
				before = self._saved()
			self.assertTrue(event.custom_microsoft_event_id, event.get("custom_microsoft_pending_error"))
			remote = self.provider.operations()[-1][2]
			self.acceptances.append(remote)
			self.assertTrue(remote["isOnlineMeeting"])
			self.assertTrue(remote["attendees"])
			self.assertEqual(event.reload().custom_microsoft_event_id, remote["id"])
			self.assertEqual(event.custom_teams_join_url, remote["onlineMeeting"]["joinUrl"])
			row = self._row(key)
			self.assertEqual((row.transaction_id, row.returned_id, row.linked),
				(remote["transactionId"], remote["id"], 0))
			self.assertTrue(row.creation_proof)
			self.delayed = next(fn for fn in frappe.db.after_rollback._functions if fn.__module__ == sync.__name__)
			if commit:
				frappe.db.commit()
			else:
				def fail():
					raise RuntimeError("failed before commit")

				frappe.db.before_commit.add(fail)
				with self.assertRaisesRegex(RuntimeError, "failed before commit"):
					frappe.db.commit()
				frappe.db.rollback()
				self.assertEqual(self._saved(), before)
				self.assertEqual(self._row(key), row)
		return key, event.name, remote

	def _review(self, key):
		result = recovery.review(key)
		self.assertFalse(result["resolved"])
		self.assertTrue(result["revision"])
		frappe.db.commit()
		return result["revision"]

	def _resolve(self, key, outcome="remote", event=None):
		before = self._row(key)
		saved = self._saved()
		result = recovery.confirm(key, self._review(key))
		frappe.db.commit()
		self.assertTrue(result["resolved"])
		row = self._row(key)
		audit = json.loads(row.resolution)
		for record in (result, audit):
			self.assertEqual((record["outcome"], record["event"], record["appointment_id"]),
				(outcome, event, before.returned_id))
		self.assertEqual(audit["transaction_id"], before.transaction_id)
		self.assertEqual(audit.pop("signature"), recovery._seal("teams-outcome", key, before.creation_proof, audit))
		self.assertEqual(audit["actor"], "Administrator")
		self.assertTrue(audit["resolved_at"])
		self.assertTrue(audit["evidence"])
		self.assertEqual(row.linked, int(outcome == "original"))
		for field in ("event_name", "owner", "creation_proof", "approval_digest", "connection_digest",
			"transaction_id", "returned_id"):
			self.assertEqual(row[field], before[field])
		self.assertEqual(self._saved(), saved)
		return row

	def _held(self, key, revision=None):
		before = self._row(key)
		with self.assertRaises(frappe.ValidationError):
			if revision is None:
				recovery.review(key)
			else:
				recovery.confirm(key, revision)
		frappe.db.rollback()
		self.assertEqual(self._row(key), before)
		self.assertFalse(before.resolution)

	def _import(self, remote):
		self.assertEqual(sync._upsert_event(self.cal, remote), "created")
		name = frappe.db.get_value("Event", {"custom_microsoft_event_id": remote["id"]}, "name")
		self.events.add(name)
		frappe.db.commit()
		self.assertEqual(sync._upsert_event(self.cal, remote), "skipped")
		frappe.db.commit()
		return name


class TestTeamsReconciliation(_ReconciliationCase):
	def _older_calendar(self, generation):
		self.cal.db_set("sync_generation", generation)
		frappe.db.commit()
		self.assertEqual(self.cal.reload().sync_generation, generation)
		frappe.db.commit()  # End the fixture snapshot before the independent save request.
		# The exact digest signed by 6.11 for both representations of the original connection.
		return sync.binding.digest(
			self.cal.name, self.cal.user, self.provider.account, self.provider.calendar,
			str(self.cal.creation), "",
		)

	def test_older_calendar_failed_edit_and_insert(self):
		for generation in (None, ""):
			with self.subTest(generation=generation):
				connection = self._older_calendar(generation)
				edit, _, _ = self._create(edit=True)
				draft, _, _ = self._create()
				for key in (edit, draft):
					self.assertEqual(self._row(key).connection_digest, connection)
					self._resolve(key)
				self.assertEqual(self.cal.reload().sync_generation, generation)

	def test_older_calendar_original_and_reused_number_with_imports(self):
		self._older_calendar(None)
		original, name, _ = self._create(commit=True)
		self._resolve(original, "original", name)
		edit, _, first = self._create(edit=True)
		draft, reused, second = self._create()
		self.assertEqual(self._import(first), reused)
		mirror = self._import(second)
		self._resolve(edit, "imported", reused)
		self._resolve(draft, "imported", mirror)

	def test_same_account_refresh_preserves_older_receipt(self):
		from frappe.utils.password import set_encrypted_password

		connection = self._older_calendar(None)
		key, _, _ = self._create()
		set_encrypted_password(CALENDAR, self.cal.name, "synthetic", "refresh_token")
		with sync.graph.calendar_transaction(self.cal.name), patch.object(
			sync.graph, "refresh_tokens",
			return_value={"access_token": "renewed", "id_token_claims": {"oid": self.provider.account}},
		):
			self.assertEqual(sync.graph._refresh_access_token(self.cal.name), "renewed")
		self.assertEqual(sync.binding.identity(self.cal.reload()), connection)
		frappe.db.delete("__Auth", {"doctype": CALENDAR, "name": self.cal.name})
		frappe.db.commit()
		self._resolve(key)

	def test_older_calendar_account_switch_and_return_invalidates_receipt(self):
		from frappe_microsoft365.frappe_microsoft_365.doctype.microsoft_calendar import microsoft_calendar

		connection = self._older_calendar("")
		key, name, _ = self._create(edit=True)
		for account in ("replacement", self.provider.account):
			self.cal.db_set("microsoft_account_id", account)
			microsoft_calendar._unlink_events_of_previous_account(self.cal.name)
			frappe.db.commit()
			self.assertNotEqual(sync.binding.identity(self.cal.reload()), connection)
			self._held(key)
			self.assertFalse(sync.create_event_in_graph(name, self.cal.name, self.cal.user, connection))
		self.assertEqual(len(self.provider.operations()), 1)

	def test_older_calendar_replaced_owner_or_missing_evidence(self):
		self._older_calendar(None)
		key, _, _ = self._create()
		for field, value in (("user", "Guest"), ("microsoft_account_id", ""), ("ms_calendar_id", "")):
			with self.subTest(field=field):
				frappe.db.set_value(CALENDAR, self.cal.name, field, value)
				self._held(key)
		frappe.db.set_value(INTENT, key, "creation_proof", None)
		self._held(key)
		frappe.db.delete(CALENDAR, self.cal.name)
		replacement = frappe.get_doc(
			doctype=CALENDAR, account_name=self.cal.name, user=self.cal.user, authorized=1, enabled=1,
			push_to_microsoft_calendar=1,
		).insert()
		replacement.db_set(dict(microsoft_account_id=self.provider.account, ms_calendar_id=self.provider.calendar,
			sync_generation=None))
		self.assertNotEqual(replacement.creation, self.cal.creation)
		self._held(key)
		self.assertEqual(len(self.provider.operations()), 1)

	def test_missing_generation_column_blocks_review_and_new_drafts(self):
		self._older_calendar(None)
		key, _, _ = self._create()
		# Shadow the table only on this connection. Metadata still describes
		# the generation field, but the row cannot prove it exists.
		with _request():
			columns = ", ".join(
				f"`{field}`" for field in frappe.db.get_table_columns(CALENDAR) if field != "sync_generation"
			)
			frappe.db.sql(
				f"CREATE TEMPORARY TABLE `tabMicrosoft Calendar` AS "
				f"SELECT {columns} FROM `tabMicrosoft Calendar` WHERE name=%s", self.cal.name,
			)
			frappe.db.commit()
			calendar = frappe.get_doc(CALENDAR, self.cal.name)
			self.assertTrue(calendar.meta.has_field("sync_generation"))
			self.assertFalse(sync.binding.has_generation(calendar))
			self._held(key)
			with self.assertRaises(frappe.PermissionError):
				sync.prepare_teams_draft("new-event-missingcolumn", self.cal.name)
		self.assertEqual(len(self.provider.operations()), 1)

	def test_unverifiable_generation_cannot_issue_or_recover_an_invitation(self):
		key, _, _ = self._create()
		for value in (None, "", " "):
			with self.subTest(generation=value):
				frappe.db.set_value(CALENDAR, self.cal.name, "sync_generation", value)
				self._held(key)
		frappe.db.set_value(CALENDAR, self.cal.name, "sync_generation", " ")
		with self.assertRaises(frappe.PermissionError):
			sync.prepare_teams_draft("new-event-whitespace", self.cal.name)
		self.assertEqual(len(self.provider.operations()), 1)

	def test_review_does_not_lock_an_unrelated_reservation(self):
		if frappe.db.db_type != "mariadb":
			self.skipTest("MariaDB locking reads")
		first, _, _ = self._create(edit=True)
		second, _, _ = self._create()
		recovery.review(first)
		try:
			with _request():
				frappe.db.sql("SET SESSION innodb_lock_wait_timeout=1")
				self.assertEqual(frappe.db.get_value(INTENT, second, "name", for_update=True), second)
		finally:
			frappe.db.rollback()

	def test_before_commit_insert_missing_event_and_stale_draft(self):
		key, name, _ = self._create()
		self.assertEqual(self._saved()[name], ((), ()))
		if frappe.db.db_type == "mariadb":
			lock = sync.binding.digest("event-draft", frappe.local.site, key)
			with closing(sync.graph.independent_db()) as db:
				self.assertEqual(db.sql("SELECT GET_LOCK(%s, 2)", lock)[0][0], 1)
				self.assertEqual(db.sql("SELECT RELEASE_LOCK(%s)", lock)[0][0], 1)
		resolved = self._resolve(key)
		with self.assertRaises(frappe.ValidationError):
			frappe.get_doc(self.draft).insert()
		frappe.db.rollback()
		self.assertEqual(self._row(key), resolved)

	def test_before_commit_edit_preserves_reverted_local_event(self):
		key, name, _ = self._create(edit=True)
		self.assertFalse(frappe.get_doc("Event", name).custom_microsoft_event_id)
		resolved = self._resolve(key)
		self.delayed()
		sync.intent.retire(name, resolved.transaction_id, attempt=key)
		self.assertEqual(self._row(key), resolved)

	def test_two_imports_when_event_number_is_reused_for_the_other_invitation(self):
		first, original, a = self._create(edit=True)
		second, reused, b = self._create()
		self.assertNotEqual(a["id"], b["id"])
		self.assertNotEqual(a["transactionId"], b["transactionId"])
		mirror_a = self._import(a)
		mirror_b = self._import(b)
		self.assertEqual(reused, mirror_a)
		self.assertNotEqual(reused, mirror_b)
		self.assertNotEqual(original, mirror_a)
		self.assertEqual(self._row(second).event_name, mirror_a)
		self.assertEqual(frappe.get_doc("Event", reused).custom_microsoft_event_id, a["id"])
		self._resolve(second, "imported", mirror_b)
		self._resolve(first, "imported", mirror_a)

	def test_reused_number_is_not_a_claim(self):
		key, reused, _ = self._create()
		unrelated = frappe.get_doc(
			doctype="Event", subject="Identical meeting", event_type="Private",
			starts_on="2027-05-07 10:00", ends_on="2027-05-07 11:00",
		).insert()
		self.events.add(unrelated.name)
		frappe.db.commit()
		self.assertEqual(unrelated.name, reused)
		self._resolve(key)

	def test_lost_response_after_successful_commit(self):
		key, name, _ = self._create(commit=True)
		self.assertEqual(self._row(key).linked, 1)
		self._resolve(key, "original", name)

	def test_lost_response_after_edit_of_event_without_draft_reference(self):
		key, name, _ = self._create(edit=True, commit=True, legacy=True)
		self.assertEqual(self._row(key).linked, 1)
		self._resolve(key, "original", name)

	def test_valid_original_when_after_commit_did_not_complete(self):
		with patch.object(sync.intent, "retire"):
			key, name, _ = self._create(commit=True)
		self.assertEqual(self._row(key).linked, 0)
		self._resolve(key, "original", name)

	def test_absent_or_contradictory_provider_evidence(self):
		key, _, _ = self._create()
		for field, wrong in (
			("id", "wrong"), ("transactionId", "wrong"), ("isCancelled", True),
			("isOrganizer", False), ("isOnlineMeeting", False), ("onlineMeetingProvider", "other"),
			("onlineMeeting", {"joinUrl": "https://example.invalid/other"}), ("changeKey", ""),
		):
			for value in (None, wrong):
				with self.subTest(field=field, value=value):
					self.provider.override = {field: value}
					self._held(key)
		self.provider.override = {}
		for status in (302, 404):
			with self.subTest(status=status):
				self.provider.status = status
				self._held(key)

	def test_provider_mailbox_or_calendar_changed(self):
		key, _, _ = self._create()
		for field in ("account", "calendar"):
			with self.subTest(field=field), patch.object(self.provider, field, "replacement"):
				self._held(key)

	def test_confirmation_requires_review_of_this_exact_creation(self):
		first, _, _ = self._create(edit=True)
		second, _, invitation = self._create()
		first_review = self._review(first)
		for forged in (invitation["id"], second, first_review):
			with self.subTest(revision=forged):
				self._held(second, forged)
		self._resolve(second)

	def test_generation_or_connection_changed(self):
		key, _, _ = self._create()
		for field in ("microsoft_account_id", "ms_calendar_id", "sync_generation"):
			with self.subTest(field=field):
				frappe.db.set_value(CALENDAR, self.cal.name, field, "other")
				self._held(key)

	def test_unauthorised_review_and_cross_owner_confirmation(self):
		key, _, remote = self._create()
		token = self._review(key)
		ops = self.provider.operations()
		for user in ("Guest", "other-owner@example.invalid"):
			with self.subTest(user=user):
				try:
					frappe.set_user(user)
					for action, args in ((recovery.review, (key,)), (recovery.confirm, (key, token))):
						with self.assertRaises(frappe.PermissionError) as denied:
							action(*args)
						self.assertNotIn(remote["id"], str(denied.exception))
						self.assertNotIn(remote["transactionId"], str(denied.exception))
						frappe.db.rollback()
				finally:
					frappe.set_user("Administrator")
		self.assertEqual(self.provider.operations(), ops)
		self.assertFalse(self._row(key).resolution)

	def test_owner_of_the_event_changed(self):
		key, name, _ = self._create(edit=True)
		frappe.db.set_value("Event", name, "owner", "Guest")
		self._held(key)

	def test_reference_changed_on_the_same_original_event(self):
		key, name, _ = self._create(edit=True)
		frappe.db.set_value("Event", name, ATTEMPT, sync.binding.digest("different", key))
		self._held(key)

	def test_import_with_conflicting_join_url(self):
		key, _, remote = self._create()
		mirror = self._import(remote)
		frappe.db.set_value("Event", mirror, "custom_teams_join_url", "https://example.invalid/different")
		self._held(key)

	def test_transplanted_resolution_cannot_close_a_second_attempt(self):
		first, _, _ = self._create(edit=True)
		second, _, _ = self._create()
		resolved = self._resolve(first)
		frappe.db.set_value(INTENT, second, "resolution", resolved.resolution)
		self._held(second)

	def test_owner_finds_reference_even_without_a_surviving_event(self):
		key, _, remote = self._create()
		entry, = recovery.references(self.cal.name)
		self.assertEqual(set(entry), {"reference", "creation", "linked", "resolved"})
		self.assertEqual(entry["reference"], key)
		self.assertTrue(entry["creation"])
		self.assertFalse(entry["linked"])
		self.assertFalse(entry["resolved"])
		self.assertEqual(len(self.provider.operations()), 1)
		frappe.db.commit()
		self._resolve(key)
		entry, = recovery.references(self.cal.name)
		self.assertTrue(entry["resolved"])
		self.assertFalse(entry["linked"])
		try:
			frappe.set_user("other-owner@example.invalid")
			with self.assertRaises(frappe.PermissionError) as denied:
				recovery.references(self.cal.name)
			self.assertNotIn(key, str(denied.exception))
			self.assertNotIn(remote["id"], str(denied.exception))
		finally:
			frappe.set_user("Administrator")

	def test_reference_pages_exclude_other_owners_and_connections(self):
		key, _, _ = self._create()
		connection = self._row(key).connection_digest
		expected = {key}
		# Include an earlier schema's unproved reservations with identical timestamps.
		for index in range(52):
			reference = sync.binding.digest(key, index)
			self.references.add(reference)
			owner = "Guest" if index == 50 else "Administrator"
			identity = "different" if index == 51 else connection
			frappe.db.sql(
				"""INSERT INTO `tabMicrosoft Creation Intent`
					(name, creation, transaction_id, owner, event_name, connection_digest, approval_digest)
				VALUES (%s, '2020-01-01', %s, %s, 'EV00000', %s, 'historical')""",
				(reference, str(uuid.uuid4()), owner, identity),
			)
			if index < 50:
				expected.add(reference)
		first = recovery.references(self.cal.name)
		second = recovery.references(self.cal.name, 50)
		self.assertEqual((len(first), len(second)), (50, 1))
		self.assertEqual({entry["reference"] for entry in first + second}, expected)
		self.assertEqual(len(self.provider.operations()), 1)

	def test_resolved_identity_is_still_private(self):
		key, _, _ = self._create()
		revision = self._review(key)
		resolved = self._resolve(key)
		ops = self.provider.operations()
		try:
			frappe.set_user("other-owner@example.invalid")
			with self.assertRaises(frappe.PermissionError):
				recovery.review(key)
			with self.assertRaises(frappe.PermissionError):
				recovery.confirm(key, revision)
		finally:
			frappe.set_user("Administrator")
		self.assertEqual(self.provider.operations(), ops)
		self.assertEqual(self._row(key), resolved)

	def test_historical_reservation_without_upgrade_proof_is_held(self):
		key, _, _ = self._create()
		frappe.db.set_value(INTENT, key, "creation_proof", None)
		frappe.db.commit()
		self._held(key)
		self.assertEqual(len(self.provider.operations()), 1)

	def test_tampered_creation_evidence(self):
		key, _, remote = self._create()
		for field, wrong in (
			("approval_digest", "wrong"), ("connection_digest", "wrong"), ("creation_proof", "{}"),
			("returned_id", remote["id"].swapcase()), ("event_name", "EV99999"),
			("transaction_id", str(uuid.uuid4())),
		):
			with self.subTest(field=field):
				frappe.db.set_value(INTENT, key, field, wrong)
				self._held(key)

	def test_competing_provider_or_transaction_claim(self):
		key, _, remote = self._create()
		other = sync.binding.digest("other", key)
		for identity, owner in product(("transaction", "appointment"), (self.owner, "other@example.test")):
			with self.subTest(identity=identity, owner=owner):
				frappe.db.sql(
					"""INSERT INTO `tabMicrosoft Creation Intent`
						(name, transaction_id, returned_id, linked, owner, event_name, connection_digest, approval_digest)
					VALUES (%s, %s, %s, 1, %s, 'EV00000', 'connection', 'approval')""",
					(other, remote["transactionId"] if identity == "transaction" else str(uuid.uuid4()),
					 remote["id"] if identity == "appointment" else "other-id", owner),
				)
				self._held(key)

	def test_conflicting_imported_mirrors(self):
		key, _, remote = self._create()
		self._import(remote)
		second = self._import({**remote, "id": "second-" + remote["id"]})
		frappe.db.set_value("Event", second, "custom_microsoft_event_id", remote["id"])
		self._held(key)

	def test_remote_changed_between_review_and_confirmation(self):
		key, _, _ = self._create()
		revision = self._review(key)
		self.provider.override = {"changeKey": "v2"}
		self._held(key, revision)
		self._resolve(key)

	def test_import_arrived_between_review_and_confirmation(self):
		key, _, remote = self._create()
		revision = self._review(key)
		mirror = self._import(remote)
		self._held(key, revision)
		self._resolve(key, "imported", mirror)

	def test_intervening_owner_edit_is_preserved(self):
		key, name, _ = self._create(edit=True)
		revision = self._review(key)
		event = frappe.get_doc("Event", name)
		event.subject = "An intervening owner edit"
		event.save()
		frappe.db.commit()
		self._held(key, revision)
		self._resolve(key)
		self.assertEqual(event.reload().subject, "An intervening owner edit")

	def test_concurrent_confirmation(self):
		key, _, _ = self._create()
		revision = self._review(key)
		recovery.confirm(key, revision)
		if frappe.db.db_type == "mariadb":
			with _request():
				frappe.db.sql("SET SESSION innodb_lock_wait_timeout=1")
				with self.assertRaises(frappe.QueryTimeoutError):
					recovery.confirm(key, revision)
				frappe.db.rollback()
		frappe.db.commit()
		first = self._row(key)
		self.assertTrue(first.resolution)
		self.assertTrue(recovery.confirm(key, revision)["resolved"])
		frappe.db.commit()
		self.assertEqual(self._row(key), first)

	def test_interrupted_confirmation_and_repeat_review(self):
		key, _, _ = self._create()
		revision = self._review(key)
		self.assertTrue(recovery.confirm(key, revision)["resolved"])
		self.assertFalse(self._row(key).resolution)
		frappe.db.rollback()
		self.assertFalse(self._row(key).resolution)
		final = self._resolve(key)
		ops = self.provider.operations()
		self.assertTrue(recovery.review(key)["resolved"])
		self.assertTrue(recovery.confirm(key, revision)["resolved"])
		frappe.db.commit()
		self.assertEqual(self._row(key), final)
		self.assertEqual(self.provider.operations(), ops)

	def test_restored_open_snapshot_can_be_reconciled_again(self):
		key, _, _ = self._create()
		snapshot = self._row(key)
		first = self._resolve(key)
		# Restore exactly this fixture's pre-resolution row. The journal is outside SQL.
		frappe.db.set_value(INTENT, key, {
			field: snapshot[field] for field in ("modified", "modified_by", "resolution", "linked")
		}, update_modified=False)
		frappe.db.commit()
		self.assertEqual(self._row(key), snapshot)
		self.assertEqual(self._resolve(key).returned_id, first.returned_id)

	def test_older_calendar_redelivery_after_restart(self):
		self._older_calendar("")
		self._restart_after_retry()

	def test_owner_retry_catchup_and_worker_redelivery_after_restart(self):
		self._restart_after_retry()

	def _restart_after_retry(self):
		key, name, _ = self._create(edit=True)
		resolved = self._resolve(key)
		event = frappe.get_doc("Event", name)
		event.update(dict(custom_sync_with_microsoft_calendar=1, custom_add_teams_meeting=1,
			custom_microsoft_calendar=self.cal.name)).save()
		frappe.db.commit()
		self.assertFalse(event.reload().custom_microsoft_event_id)
		frappe.db.rollback()
		subprocess.run([
			sys.executable, __file__, frappe.local.site, str(Path(frappe.local.sites_path).resolve()),
			self.cal.name, name, key, str(self.provider.path),
		], check=True, timeout=90)
		self.assertEqual(self._row(key), resolved)


class TestConcurrentReconciliation(_ReconciliationCase):
	"""Exercise the HTTP authentication, transaction and response boundaries on separate connections."""

	def setUp(self):
		from frappe import app
		from frappe.utils.password import update_password
		from werkzeug.test import Client

		if frappe.db.db_type != "mariadb":
			self.skipTest("MariaDB locking reads")
		self.owner = "review-" + uuid.uuid4().hex + "@example.test"
		password = uuid.uuid4().hex
		frappe.get_doc(
			doctype="User", first_name="Reviewer", email=self.owner, send_welcome_email=0,
			roles=[{"role": "System Manager"}],
		).insert()
		self.addCleanup(self._remove_owner)
		update_password(self.owner, password)
		super().setUp()
		self.enterContext(patch.object(app, "_site", frappe.local.site))
		self.enterContext(patch.object(app, "_sites_path", frappe.local.sites_path))
		self.pool = self.enterContext(ThreadPoolExecutor(max_workers=2))
		self.clients = [Client(app.application), Client(app.application)]
		for client in self.clients:
			response = self.pool.submit(
				client.post, "/api/method/login", data={"usr": self.owner, "pwd": password}, buffered=True,
			).result(timeout=30)
			self.assertEqual(response.status_code, 200)
		self.assertNotEqual(*(client.get_cookie("sid").value for client in self.clients))
		frappe.set_user(self.owner)

	def _remove_owner(self):
		frappe.set_user("Administrator")
		frappe.delete_doc("User", self.owner)
		frappe.db.commit()

	def _pair(self, methods, same, *, snapshot=False):
		from frappe.database.database import Database

		first, _, _ = self._create(edit=True)
		second = first if same else self._create()[0]
		keys = (first, second)
		revisions = {key: self._review(key) for key in set(keys)}
		saved = self._saved()
		initial = {key: self._row(key) for key in keys}
		start = len(self.provider.operations())
		inside = Event()
		competing = Event()
		connections = []
		verify = recovery._verify_remote
		get_value = Database.get_value

		# The first request owns the calendar. Release it when the second
		# *requests* the User lock, never wait for that lock to be granted.
		def observe(db, doctype, *args, **kwargs):
			if doctype == "User" and kwargs.get("for_update"):
				connections.append(db.sql("select connection_id()")[0][0])
				if inside.is_set():
					if snapshot:
						# Reproduce a request that already observed the open row
						# before the other session's confirmation committed.
						self.assertIsNone(db.get_value(INTENT, second, "resolution"))
					competing.set()
			return get_value(db, doctype, *args, **kwargs)

		def coordinated(*args):
			inside.set()
			self.assertTrue(competing.wait(10))
			return verify(*args)

		def request(index, method=None):
			key = keys[index]
			method = method or methods[index]
			data = {"reference": key}
			if method == "confirm":
				data["revision"] = revisions[key]
			return self.clients[index].post(
				"/api/method/frappe_microsoft365.teams_reconciliation." + method,
				data=data, buffered=True,
			)

		with patch.object(Database, "get_value", observe), patch.object(recovery, "_verify_remote", coordinated):
			a = self.pool.submit(request, 0)
			self.assertTrue(inside.wait(10))
			b = self.pool.submit(request, 1)
			responses = [future.result(timeout=30) for future in (a, b)]
		self.assertEqual(len(set(connections)), 2)
		if responses[1].status_code == 409:
			self.assertTrue(same and methods[0] == "confirm")
			self.assertEqual(responses[1].json["exc_type"], "TeamsReviewConflict")
			responses[1] = self.pool.submit(request, 1, "review").result(timeout=30)
		self.assertEqual([r.status_code for r in responses], [200, 200])
		reads = 3 if same and methods[0] == "confirm" else 6
		self.assertEqual([op[0] for op in self.provider.operations()[start:]], ["GET"] * reads)
		confirmed = {key for key, method in zip(keys, methods, strict=True) if method == "confirm"}
		for index, (key, method, response) in enumerate(zip(keys, methods, responses, strict=True)):
			result = response.json["message"]
			self.assertEqual(result["reference"], key)
			self.assertEqual(result["outcome"], "remote")
			row = self._row(key)
			if method == "confirm" or (index == 1 and same and methods[0] == "confirm"):
				decision = json.loads(row.resolution)
				signature = decision.pop("signature")
				self.assertEqual(signature, recovery._seal("teams-outcome", key, row.creation_proof, decision))
				self.assertEqual(result, decision)
				self.assertEqual(result["actor"], self.owner)
			else:
				self.assertFalse(result["resolved"])
				self.assertEqual(result["revision"], revisions[key])
			if key not in confirmed:
				self.assertEqual(row, initial[key])
		self.assertEqual(self._saved(), saved)

	def test_same_owner_sessions(self):
		for methods in product(("review", "confirm"), repeat=2):
			for same in (False, True):
				with self.subTest(methods=methods, same=same):
					self._pair(methods, same)

	def test_simultaneous_confirmation_with_earlier_snapshot(self):
		self._pair(("confirm", "confirm"), True, snapshot=True)


def _restart(site, sites_path, calendar, name, key, ledger):
	frappe.init(site, sites_path=sites_path)
	frappe.connect()
	try:
		frappe.flags.in_test = True
		frappe.set_user("Administrator")
		cal = frappe.get_doc(CALENDAR, calendar)
		event = frappe.get_doc("Event", name)
		if not frappe.conf.allow_tests or not calendar.startswith("_Test Reconcile ") or event.get(ATTEMPT) != key:
			raise AssertionError("Expected the disposable Teams fixture")
		with patch.object(sync.graph, "integration_enabled", return_value=True), fake_graph(Provider(Path(ledger))):
			if not recovery.review(key)["resolved"]:
				raise AssertionError("Reconciliation lost after restart")
			if sync._push(cal) or sync.create_event_in_graph(name, calendar, event.owner, sync.binding.identity(cal)):
				raise AssertionError("Resolved draft dispatched again")
	finally:
		frappe.destroy()


if __name__ == "__main__":
	_restart(*sys.argv[1:])
