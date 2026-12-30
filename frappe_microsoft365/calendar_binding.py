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
	account = (calendar.get("microsoft_account_id") or "").strip()
	if not account or not calendar.user or not calendar.creation or not calendar.meta.has_field("sync_generation"):
		return None
	return digest(
		calendar.name, calendar.user, account.lower(), calendar.get("ms_calendar_id") or "",
		str(calendar.creation), calendar.get("sync_generation") or "",
	)


def stamp(calendar, ms_id, imported):
	return digest(identity(calendar), ms_id, bool(cint(imported)))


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
