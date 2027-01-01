"""Committed creation reservations for saved Events and unsaved Teams drafts."""

import hmac
import re
import time
import uuid
from contextlib import closing

import frappe
from frappe import _
from frappe.model.document import Document

from frappe_microsoft365 import calendar_binding, microsoft_graph

DOCTYPE = "Microsoft Creation Intent"
ATTEMPT = "custom_microsoft_creation_attempt"
DRAFT_NAME = re.compile(r"new-event-[a-zA-Z0-9_-]{6,64}")
DRAFT_LIFETIME = 24 * 60 * 60


class MicrosoftCreationIntent(Document):
	pass


def _signature(draft, connection, issued):
	from frappe.utils.verified_command import get_secret

	message = calendar_binding.digest("create-teams", draft, frappe.session.user, connection, issued)
	return hmac.digest(get_secret().encode(), message.encode(), "sha256").hex()


def _connection(calendar_name):
	cal = frappe.get_doc("Microsoft Calendar", calendar_name, for_update=True)
	connection = calendar_binding.identity(cal)
	if cal.user != frappe.session.user or not cal.authorized or not connection:
		frappe.throw(
			_("Verify your original Microsoft Calendar before saving this Teams meeting."), frappe.PermissionError
		)
	return connection


def draft_key(draft):
	if not isinstance(draft, str) or not DRAFT_NAME.fullmatch(draft):
		frappe.throw(_("This Teams draft has no valid identity. Check the original mailbox before starting again."))
	# Reissuing a signature, changing the account or editing the invitation
	# must never allocate a second reservation for the same Desk document.
	return calendar_binding.digest("teams-draft", draft)


def prepare(draft, calendar_name):
	draft_key(draft)
	issued = str(int(time.time()))
	return issued + "." + _signature(draft, _connection(calendar_name), issued)


def validate_draft(doc):
	"""Desk savedocs preserves the temporary name in localname before allocating EV..."""
	token = doc.get(ATTEMPT)
	draft = doc.get("localname")
	sync = doc.get("custom_sync_with_microsoft_calendar")
	teams = sync and doc.get("custom_add_teams_meeting")
	if not (teams or token) and not (isinstance(draft, str) and DRAFT_NAME.fullmatch(draft)):
		return

	# The same Desk name can arrive first as Teams, Outlook or a local opt-out.
	# All three must compete for the same unique Event column, even without a
	# ticket. A validation rollback releases that claim with the Event.
	key = draft_key(draft)
	if not doc.meta.has_field(ATTEMPT):
		frappe.throw(_("The Event creation reference is unavailable. Ask your administrator to check the installation."))
	_lock_draft(key)
	if sync and (teams or token):
		_verify_ticket(doc, draft, token)

	# A local save needs no authority to send. Never store the ticket itself
	# or let an expired one prevent withdrawal of an unused request.
	check_unreserved(key, check_event=True)
	doc.set(ATTEMPT, key)


def _lock_draft(key):
	# On MariaDB overlapping writers can lose the naming-series update
	# before reaching the unique index. Refuse the competing request early.
	if frappe.db.db_type != "mariadb":
		return
	lock = calendar_binding.digest("event-draft", frappe.local.site, key)
	if frappe.db.sql("SELECT GET_LOCK(%s, 0)", lock)[0][0] != 1:
		frappe.throw(_("This draft is being saved. Wait for that save and check saved Events before trying again."))

	def release():
		frappe.db.sql("SELECT RELEASE_LOCK(%s)", lock)

	frappe.db.after_commit.add(release)
	frappe.db.after_rollback.add(release)


def _verify_ticket(doc, draft, token):
	if not doc.get("custom_microsoft_calendar") or doc.get("custom_teams_join_url"):
		frappe.throw(_("Check the selected Microsoft Calendar and meeting details before saving."))
	connection = _connection(doc.custom_microsoft_calendar)
	issued, _separator, signature = token.partition(".") if isinstance(token, str) else ("", "", "")
	if not (
		re.fullmatch("[0-9]{10}", issued)
		and 0 <= time.time() - int(issued) <= DRAFT_LIFETIME
		and hmac.compare_digest(signature.encode(), _signature(draft, connection, issued).encode())
	):
		frappe.throw(_("Cannot verify this Teams draft. Check the original mailbox before starting again."))


def check_unreserved(key, *, check_event=False):
	# Read outside the Event snapshot because an interrupted request can
	# have committed only the reservation, even before a savepoint rollback.
	with closing(microsoft_graph.independent_db()) as db:
		if db.sql("select name from `tabMicrosoft Creation Intent` where name=%s", key):
			frappe.throw(_(
				"This draft may already have sent an invitation. Check the original mailbox and saved Events "
				"with your administrator before trying again. Creation reference {0}."
			).format(key))
		# Cover both a commit since our snapshot and a prior insert in
		# this transaction. After our own unique INSERT only the intent matters.
		if check_event and (
			db.sql("select name from `tabEvent` where custom_microsoft_creation_attempt=%s", key)
			or frappe.db.exists("Event", {ATTEMPT: key})
		):
			frappe.throw(_("This draft has already been saved. Open the saved Event to review or change it."))


def reserve(event, connection):
	"""The unique draft or Event key fences later revisions, even on a replacement connection.

	Don't use a Link here. The Event can be uncommitted on the other connection.
	Retirement needs proof of a committed link or a definitive non-delivery.
	"""
	name = event.get(ATTEMPT) or calendar_binding.digest(event.name)
	transaction_id = str(uuid.uuid4())
	with closing(microsoft_graph.independent_db()) as db:
		if db.sql("select name from `tabMicrosoft Creation Intent` where name=%s", name):
			raise microsoft_graph.MsGraphError(_("Previous creation unconfirmed. Check the original mailbox."))
		db.sql(
			"""insert into `tabMicrosoft Creation Intent`
				(name, creation, modified, owner, modified_by, docstatus, idx,
				 event_name, connection_digest, approval_digest, transaction_id, creation_proof, resolution)
			values (%s, NOW(), NOW(), %s, %s, 0, 0, %s, %s, %s, %s, NULL, NULL)""",
			(name, event.owner, event.owner, event.name, connection,
			 calendar_binding.digest(event.creation, event.custom_microsoft_pending_changes), transaction_id),
		)
		db.commit()
	return transaction_id


def remember(event_name, transaction_id, ms_id, *, attempt=None, proof=None):
	"""An ID for investigation if the Event write fails. Never use it to guess a link."""
	with closing(microsoft_graph.independent_db()) as db:
		db.sql(
			"""update `tabMicrosoft Creation Intent` set returned_id=%s, creation_proof=%s, modified=NOW()
			where name=%s and transaction_id=%s and returned_id is null and resolution is null""",
			(ms_id, proof, attempt or calendar_binding.digest(event_name), transaction_id),
		)
		db.commit()


def compensate(event, connection, transaction_id, ms_id, cancel):
	"""Hold the original open reservation through a single cancellation and retirement."""
	key = event.get(ATTEMPT) or calendar_binding.digest(event.name)
	approval = calendar_binding.digest(event.creation, event.custom_microsoft_pending_changes)
	with closing(microsoft_graph.independent_db()) as db:
		rows = db.sql(
			"""select name, event_name, owner, connection_digest, approval_digest, transaction_id, returned_id, linked
			from `tabMicrosoft Creation Intent` where name=%s and resolution is null for update""", key,
		)
		# Compare opaque identifiers exactly, independent of database collation.
		if not rows or rows[0] != (key, event.name, event.owner, connection, approval, transaction_id, ms_id, 0):
			return
		# Even a deleted Event can have a completed reservation. A conflicting
		# claim cannot be ruled out by inspecting today's Event links alone.
		if db.sql(
			"select name from `tabMicrosoft Creation Intent` where returned_id=%s and name!=%s limit 1",
			(ms_id, key),
		):
			return
		if cancel():
			db.sql(
				"delete from `tabMicrosoft Creation Intent` where name=%s and transaction_id=%s and resolution is null",
				(key, transaction_id),
			)
			db.commit()


def retire(event_name, transaction_id, *, linked_id=None, attempt=None):
	"""After commit, a savepoint rollback may have removed the acknowledgement.

	The caller's snapshot can predate the reservation. Use a fresh connection
	and never release a different attempt, even if an Event number is reused.
	"""
	with closing(microsoft_graph.independent_db()) as db:
		if linked_id is not None:
			rows = db.sql(
				"select custom_microsoft_event_id, custom_microsoft_creation_attempt from `tabEvent` where name=%s",
				event_name,
			)
			if not rows or rows[0][0] != linked_id or (rows[0][1] or None) != attempt:
				return
			key = attempt or calendar_binding.digest(event_name)
			if attempt or db.sql(
				"""select name from `tabMicrosoft Creation Intent`
				where name=%s and transaction_id=%s and creation_proof is not null""",
				(key, transaction_id),
			):
				# Keep the Teams receipt even for an edit of a pre-draft Event.
				# A lost Desk response can be retried even after commit or deletion.
				db.sql(
					"""update `tabMicrosoft Creation Intent` set linked=1, modified=NOW()
					where name=%s and transaction_id=%s and event_name=%s and resolution is null""",
					(key, transaction_id, event_name),
				)
				db.commit()
				return
		db.sql(
			"delete from `tabMicrosoft Creation Intent` where name=%s and transaction_id=%s and resolution is null",
			(attempt or calendar_binding.digest(event_name), transaction_id),
		)
		db.commit()
