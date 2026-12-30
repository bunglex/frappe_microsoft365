"""Mailbox identity for calendar sync. No tokens, email addresses or delta URLs in jobs."""

import hashlib
import json
from contextlib import contextmanager

import frappe
from frappe import _
from frappe.utils import cint, get_datetime

from frappe_microsoft365 import microsoft_graph as graph


def digest(*values):
	return hashlib.sha256(json.dumps(values, sort_keys=True, default=str).encode()).hexdigest()


def identity(calendar):
	"""Stable over refresh. A new record or a switch, including A → B → A, breaks the chain."""
	provider_id = calendar.get("ms_calendar_id")
	if not isinstance(provider_id, str) or not provider_id.strip():
		return None
	return _identity(calendar, provider_id)


def has_generation(calendar):
	return calendar.meta.has_field("sync_generation") and "sync_generation" in vars(calendar)


def _identity(calendar, provider_id):
	account = (calendar.get("microsoft_account_id") or "").strip()
	# Cached metadata may describe a column missing from the actual row.
	if not account or not calendar.name or not calendar.user or not calendar.creation or not has_generation(calendar):
		return None
	# Earlier verified connections signed the empty generation for both SQL
	# NULL and "". Only a present column can represent that original epoch.
	# The first switch rotates it, even if the original account later returns.
	generation = calendar.get("sync_generation")
	if generation is None:
		generation = ""
	if not isinstance(generation, str) or generation != generation.strip():
		return None
	return digest(
		calendar.name, calendar.user, account.lower(), provider_id,
		str(calendar.creation), generation,
	)


def record_default(calendar, provider_id, label):
	"""Upgrade only verified old default-calendar stamps, with the calendar under lock.

	An opaque ID cannot tell us which calendar issued it. Only the existing proof
	for this record, account, generation, owner, ID and origin can be upgraded.
	Unstamped legacy links still need the original legacy checks in matches().
	"""
	if calendar.ms_calendar_id or not provider_id:
		return
	previous = _identity(calendar, "")
	calendar.ms_calendar_id = provider_id
	current = identity(calendar)
	if not previous or not current:
		frappe.throw(_("Verify the Microsoft account before recording the default calendar."))
	frappe.db.savepoint("m365_default")
	try:
		frappe.db.set_value("Microsoft Calendar", calendar.name, {
			"ms_calendar_id": provider_id, "ms_calendar_name": label,
		})
		for event in frappe.qb.get_query(
			"Event", filters={"custom_microsoft_calendar": calendar.name, "owner": calendar.user},
			fields=["name", "custom_microsoft_sync_state", "custom_microsoft_event_id",
				"custom_pulled_from_microsoft"], for_update=True,
		).run(as_dict=True):
			stored = state(event)
			key = event.custom_microsoft_event_id
			imported = bool(cint(event.custom_pulled_from_microsoft))
			if key and stored and stored.get("_binding") == digest(previous, key, imported):
				stored["_binding"] = digest(current, key, imported)
				frappe.db.set_value(
					"Event", event.name, "custom_microsoft_sync_state",
					json.dumps(stored, sort_keys=True), update_modified=False,
				)
	except Exception:
		frappe.db.rollback(save_point="m365_default")
		raise


def stamp(calendar, ms_id, imported):
	connection = identity(calendar)
	return digest(connection, ms_id, bool(cint(imported))) if connection else None


def state(event):
	try:
		value = json.loads(event.get("custom_microsoft_sync_state") or "{}")
	except (TypeError, ValueError):
		return None
	return value if isinstance(value, dict) else None


def matches(event, calendar):
	"""Check the stored link, including the opaque, case-sensitive id and origin."""
	if not (
		identity(calendar)
		and event.owner == calendar.user
		and event.custom_microsoft_calendar == calendar.name
		and event.custom_microsoft_event_id
	):
		return False
	stored = state(event)
	if stored is None:
		return False
	if "_binding" in stored:
		return stored["_binding"] == stamp(
			calendar, event.custom_microsoft_event_id, event.custom_pulled_from_microsoft
		)
	# Before this field existed, the original connection was the link. Only an
	# unswitched, pre-upgrade connection with an already recorded account can
	# still use that link. Never infer identity from a label or an email address.
	return bool(
		not calendar.get("sync_generation")
		and event.get("creation")
		and get_datetime(event.creation) >= get_datetime(calendar.creation)
	)


def locked_calendar(name, expected, *, push=False, pull=False):
	"""Hold the connection through the call and the caller's transaction, bypassing Desk caches."""
	if not name or not expected:
		return None
	try:
		calendar = frappe.get_doc("Microsoft Calendar", name, for_update=True)
	except frappe.DoesNotExistError:
		return None
	if (
		identity(calendar) != expected or not calendar.enabled or not calendar.authorized
		or (push and not calendar.push_to_microsoft_calendar)
		or (pull and not calendar.pull_from_microsoft_calendar)
	):
		return None
	# Frappe's encrypted password reader uses the transaction snapshot. A locking
	# read alone may be newer on MariaDB. Never combine credentials from that old
	# snapshot with the identity of a newly connected account.
	if identity(frappe.get_doc("Microsoft Calendar", name)) != expected:
		return None
	return calendar


def check_incoming(calendar):
	if not locked_calendar(calendar.name, identity(calendar), pull=True):
		raise graph.MsGraphError(_(
			"The Microsoft account or calendar changed, is disabled or cannot be verified. "
			"The sync link was retained. Review the connection."
		))


def check_event(event, calendar):
	if not matches(event, calendar):
		raise graph.MsGraphError(_(
			"Cannot verify the appointment's original mailbox, calendar and owner. "
			"Review the link before synchronising."
		))


@contextmanager
def incoming(calendar):
	check_incoming(calendar)
	previous = frappe.flags.in_microsoft_sync
	frappe.flags.in_microsoft_sync = True
	try:
		with graph.calendar_transaction(calendar.name):
			yield
	finally:
		frappe.flags.in_microsoft_sync = previous
