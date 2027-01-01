"""Read-only Teams verification and an owner-confirmed disposition on the original reservation."""

import hmac
import json
import re
from urllib.parse import quote

import frappe
from frappe import _
from frappe.utils import now_datetime
from frappe.utils.verified_command import get_secret

from frappe_microsoft365 import calendar_binding as binding
from frappe_microsoft365 import microsoft_graph as graph
from frappe_microsoft365.frappe_microsoft_365.doctype.microsoft_creation_intent import (
	microsoft_creation_intent as intent,
)


def _seal(purpose, *values):
	message = binding.digest(purpose, frappe.local.site, *values)
	return hmac.digest(get_secret().encode(), message.encode(), "sha256").hex()


def _join(event):
	meeting = event.get("onlineMeeting")
	url = meeting.get("joinUrl") if isinstance(meeting, dict) else None
	if isinstance(url, str) and url.startswith("https://") and url == url.strip():
		return binding.digest(url)


def creation_proof(event, connection, transaction_id, created):
	"""Preserve the checked approval even when the entire Event transaction disappears."""
	join = _join(created)
	if (
		not join or created.get("transactionId") != transaction_id or created.get("@removed")
		or created.get("isCancelled") or created.get("isOrganizer") is False
		or created.get("isOnlineMeeting") is False
		or created.get("onlineMeetingProvider", "teamsForBusiness") != "teamsForBusiness"
	):
		return None
	proof = {
		"calendar": event.custom_microsoft_calendar, "creation": str(event.creation),
		"approval": event.custom_microsoft_pending_changes, "join": join,
	}
	key = event.get(intent.ATTEMPT) or binding.digest(event.name)
	proof["signature"] = _seal(
		"teams-receipt", key, event.name, event.owner, connection, transaction_id, created["id"], proof,
	)
	return json.dumps(proof, sort_keys=True)


def _hold():
	frappe.throw(_(
		"Teams creation held. Verify the original account, calendar, approval and appointment with "
		"your administrator. Older attempts may lack a signed receipt. Keep the reservation and "
		"do not resend or cancel the invitation."
	))


def _deny():
	frappe.throw(_("Only the original authorised owner can review this creation."), frappe.PermissionError)


def _receipt(row):
	try:
		proof = json.loads(row.creation_proof)
		signature = proof.pop("signature")
		approval = json.loads(proof["approval"])
	except (ValueError, KeyError, TypeError, AttributeError):
		_hold()
	expected = _seal(
		"teams-receipt", row.name, row.event_name, row.owner, row.connection_digest,
		row.transaction_id, row.returned_id, proof,
	)
	if (
		not isinstance(signature, str) or not hmac.compare_digest(signature.encode(), expected.encode())
		or not row.returned_id or row.returned_id.strip() != row.returned_id or row.returned_id in (".", "..")
		or not isinstance(approval, dict) or not approval.get("revision")
		or approval.get("connection") != row.connection_digest
		or (approval.get("attempt") or binding.digest(row.event_name)) != row.name
		or binding.digest(proof["creation"], proof["approval"]) != row.approval_digest
	):
		_hold()
	return proof, approval.get("attempt")


def _get(calendar, path, fields):
	try:
		response = graph.graph_request(
			"GET", path, calendar.name, params={"$select": fields}, raw=True, single_attempt=True,
		)
		value = response.json() if response.status_code == 200 else None
	except Exception:
		_hold()
	if not isinstance(value, dict) or "@removed" in value:
		_hold()
	return value


def _verify_remote(calendar, row, proof):
	with graph.calendar_transaction(calendar.name):
		if _get(calendar, "/me", "id").get("id") != calendar.microsoft_account_id:
			_hold()
		key = calendar.ms_calendar_id
		if key in (".", "..") or _get(calendar, "/me/calendar", "id").get("id") != key:
			_hold()
		event = _get(
			calendar, f"/me/calendars/{quote(key, safe='')}/events/{quote(row.returned_id, safe='')}",
			"id,transactionId,isCancelled,isOrganizer,isOnlineMeeting,onlineMeetingProvider,onlineMeeting,changeKey",
		)
	if (
		event.get("id") != row.returned_id or event.get("transactionId") != row.transaction_id
		or event.get("isCancelled") is not False or event.get("isOrganizer") is not True
		or event.get("isOnlineMeeting") is not True or event.get("onlineMeetingProvider") != "teamsForBusiness"
		or _join(event) != proof["join"] or not isinstance(event.get("changeKey"), str)
		or not event["changeKey"].strip()
	):
		_hold()
	return event["changeKey"]


def _local_claims(calendar, row, proof, attempt):
	"""Lock current claims, including other calendars. Never treat a recycled name as identity."""
	from frappe_microsoft365.microsoft_calendar_sync import _scoped_event_query

	# A locking OR scan can lock every reservation, including other owners'.
	# Keep both current reads global, even for completed or deleted Events.
	for field in ("returned_id", "transaction_id"):
		query = frappe.qb.get_query(
			intent.DOCTYPE, fields=["name"], filters={field: row[field], "name": ["!=", row.name]},
			limit=1, for_update=True,
		)
		if frappe.db.db_type == "mariadb":
			index = frappe.db.get_index_name([field])
			if frappe.db.has_index("tabMicrosoft Creation Intent", index):
				query = query.force_index(index)
		if query.run():
			_hold()
	names = frappe.db.sql(
		"select name from tabEvent where name=%s or custom_microsoft_creation_attempt=%s for update",
		(row.event_name, row.name),
	)
	links = _scoped_event_query(None, [row.returned_id]).run(as_dict=True)
	if len(links) > 1:
		_hold()
	linked = links[0].name if links else None
	outcome = "remote"
	evidence = []
	for name in sorted({n for n, in names} | ({linked} if linked else set())):
		event = frappe.get_doc("Event", name, for_update=True)
		evidence.append(binding.digest(event.as_dict()))
		reference = event.get(intent.ATTEMPT) or None
		original = name == row.event_name and str(event.creation) == proof["creation"]
		if (original and reference != attempt) or (reference == row.name and not original):
			_hold()
		if original:
			if event.owner != row.owner or event.custom_pulled_from_microsoft or (
				event.custom_microsoft_event_id and name != linked
			):
				_hold()
			if not frappe.has_permission("Event", "write", doc=event):
				_deny()
		if name != linked:
			continue
		if (
			event.custom_microsoft_event_id != row.returned_id or not binding.matches(event, calendar)
			or event.get("custom_microsoft_orphaned")
			or (event.custom_teams_join_url and binding.digest(event.custom_teams_join_url) != proof["join"])
			or (binding.state(event) or {}).get("_binding") != binding.stamp(
				calendar, row.returned_id, event.custom_pulled_from_microsoft,
			)
		):
			_hold()
		if not frappe.has_permission("Event", "read", doc=event):
			_deny()
		if original:
			outcome = "original"
		elif event.custom_pulled_from_microsoft and not reference:
			outcome = "imported"
		else:
			_hold()
	return outcome, linked, evidence


class TeamsReviewConflict(frappe.ValidationError):
	http_status_code = 409


def _reconcile(reference, revision=None):
	try:
		return _locked_review(reference, revision)
	except frappe.QueryDeadlockError as exc:
		# MariaDB snapshot isolation rejects a locking read of a row changed
		# since authentication (1020). Frappe groups this with deadlocks
		# (1213). Let the request roll back and start a fresh review once.
		if frappe.db.db_type != "mariadb" or getattr(exc.__cause__, "args", ())[:1] != (1020,):
			raise
		frappe.throw(_(
			"Teams evidence changed during this request. Review the same reference once more. "
			"If this continues, keep the reservation and contact your administrator."
		), TeamsReviewConflict)


def _locked_review(reference, revision):
	if not isinstance(reference, str) or not re.fullmatch("[0-9a-f]{64}", reference):
		_deny()
	# Serialise this owner's reviews before taking *any* reservation lock.
	# Otherwise a second reviewer can hold a claim the first needs to check
	# while waiting for the first reviewer's User row.
	user = frappe.session.user
	if user == "Guest" or not frappe.db.get_value("User", user, "enabled", for_update=True):
		_deny()
	rows = frappe.db.sql(
		"select * from `tabMicrosoft Creation Intent` where name=%s and owner=%s for update",
		(reference, user), as_dict=True,
	)
	if not rows or rows[0].name != reference or rows[0].owner != user:
		_deny()
	row = rows[0]
	if not frappe.has_permission("Event", "create"):
		_deny()
	proof, attempt = _receipt(row)
	# The signed digest must match both the locked row and the credential
	# snapshot, including record creation and the exact generation used to send.
	calendar = binding.locked_calendar(proof["calendar"], row.connection_digest)
	if not calendar or calendar.user != row.owner:
		_hold()
	if not frappe.has_permission("Microsoft Calendar", "write", doc=calendar):
		_deny()
	if row.resolution:
		try:
			audit = json.loads(row.resolution)
			signature = audit.pop("signature")
		except (KeyError, ValueError, TypeError, AttributeError):
			_hold()
		expected = _seal("teams-outcome", row.name, row.creation_proof, audit)
		if not isinstance(signature, str) or not hmac.compare_digest(signature.encode(), expected.encode()):
			_hold()
		return audit

	# A confirm request starts from scratch. Hold the connection and the intent across
	# the reads. Take competing-claim locks only after network I/O, until outer commit.
	change_key = _verify_remote(calendar, row, proof)
	outcome, event, claims = _local_claims(calendar, row, proof, attempt)
	if not graph.integration_enabled():
		_hold()
	evidence = binding.digest(row, change_key, outcome, event, claims)
	token = _seal("teams-review", row.owner, evidence)
	result = {
		"reference": row.name, "appointment_id": row.returned_id, "transaction_id": row.transaction_id,
		"outcome": outcome, "event": event, "calendar": calendar.name,
	}
	if revision is None:
		return {**result, "resolved": False, "revision": token}
	if not isinstance(revision, str) or not hmac.compare_digest(revision.encode(), token.encode()):
		frappe.throw(_("Teams evidence changed. Review the creation again before confirming."))

	result.update(
		resolved=True, actor=frappe.session.user, resolved_at=str(now_datetime()), evidence=evidence,
		provider_version=change_key, connection=row.connection_digest, approval=row.approval_digest,
	)
	# No Event mutation, remote write, reservation retirement or independent commit.
	frappe.db.set_value(intent.DOCTYPE, row.name, {
		"resolution": json.dumps({
			**result, "signature": _seal("teams-outcome", row.name, row.creation_proof, result),
		}, sort_keys=True),
		"linked": int(row.linked or outcome == "original"),
	})
	return result


@frappe.whitelist(methods=["POST"])
def references(calendar_name: str, start: int = 0):
	"""Find lost draft references without granting Desk access to the reservation table."""
	user = frappe.session.user
	if user == "Guest" or not frappe.db.get_value("User", user, "enabled", for_update=True):
		_deny()
	if not frappe.db.exists("Microsoft Calendar", {"name": calendar_name, "user": user}):
		_deny()
	calendar = frappe.get_doc("Microsoft Calendar", calendar_name, for_update=True)
	connection = binding.identity(calendar)
	if (
		not connection or not calendar.authorized or calendar.user != user
		or not frappe.has_permission("Microsoft Calendar", "write", doc=calendar)
		or not frappe.has_permission("Event", "create")
	):
		_deny()
	return frappe.db.sql(
		"""select name as reference, creation, linked, resolution is not null as resolved
		from `tabMicrosoft Creation Intent` where owner=%s and connection_digest=%s
		order by creation desc, name limit 50 offset %s""",
		(user, connection, max(0, start)), as_dict=True,
	)


@frappe.whitelist(methods=["POST"])
def review(reference: str):
	return _reconcile(reference)


@frappe.whitelist(methods=["POST"])
def confirm(reference: str, revision: str):
	if not revision:
		_hold()
	return _reconcile(reference, revision)
