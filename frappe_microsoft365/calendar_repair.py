"""Administrator-only, inbound-only audit of existing Outlook mirrors (bench execute)."""

import re

import frappe
from frappe.utils.html_utils import sanitize_html

from frappe_microsoft365 import microsoft_calendar_sync as sync
from frappe_microsoft365 import calendar_binding as binding
from frappe_microsoft365 import microsoft_graph as graph


def _eligible(event, calendar):
	return (
		event and binding.matches(event, calendar)
		and event.owner == calendar.user
		and event.custom_pulled_from_microsoft and event.custom_sync_with_microsoft_calendar
		and event.custom_microsoft_event_id and not event.custom_microsoft_orphaned
		and not event.custom_microsoft_pending_changes
		and not event.custom_microsoft_pending_base
		and not event.custom_microsoft_pending_error
	)


_TIMING = ("all_day", "starts_on", "ends_on")


def _historical_all_day(event, remote):
	"""Require the exact result of importing these UTC dates without isAllDay."""
	if event.all_day != 0 or remote["isAllDay"] is not True or remote.get("isCancelled") is not False:
		return False
	for boundary in (remote["start"], remote["end"]):
		if boundary.get("timeZone") != "UTC" or not re.fullmatch(
			r"\d{4}-\d{2}-\d{2}T00:00:00(?:\.0+)?(?:Z|\+00:00)?", boundary["dateTime"]
		):
			return False
	if sync._graph_date(remote["end"]) <= sync._graph_date(remote["start"]):
		return False
	# Reproduce both original conversions independently, including across DST.
	return (event.starts_on, event.ends_on) == sync._ms_times({**remote, "isAllDay": False})


def _proposal(event, calendar, remote, repair_all_day=False):
	values = sync._target_values(calendar, remote, locally_originated=False)
	if isinstance(remote.get("isOrganizer"), bool):
		values["custom_microsoft_is_organizer"] = "Yes" if remote["isOrganizer"] else "No"

	changes = {}
	review = []
	for field in (
		"subject", "location", "description", "custom_microsoft_organizer",
		"custom_microsoft_attendees", "custom_microsoft_my_response", "custom_microsoft_is_organizer",
	):
		if field not in values:
			continue
		old, new = event.get(field) or "", values[field] or ""
		if old == new:
			continue
		if new and (not old or (field == "subject" and old == "(No subject)")):
			changes[field] = sanitize_html(new) if field == "description" else new
		else:
			review.append(field)

	if repair_all_day and _historical_all_day(event, remote):
		# Include even unchanged boundaries in the locked comparison and single UPDATE.
		changes.update({field: values[field] for field in _TIMING})
	else:
		review.extend(field for field in _TIMING if event.get(field) != values.get(field))
		if repair_all_day and not remote["isAllDay"] and values["starts_on"] == values["ends_on"]:
			# Defer zero-duration appointments entirely, including any unrelated gaps.
			review.extend(changes)
			changes.clear()
	return changes, review


def repair(calendar_name, limit=25, after="", apply=0, repair_all_day=0):
	"""Scan one name-ordered batch. Timing repair and writes require separate opt-ins."""
	frappe.only_for("System Manager")
	limit = int(limit)
	if not 1 <= limit <= 100 or str(apply) not in ("0", "1"):
		frappe.throw("Use limit 1–100 and apply 0 or 1.")
	if str(repair_all_day) not in ("0", "1"):
		frappe.throw("Use repair_all_day 0 or 1.")
	include_timing = str(repair_all_day) == "1"
	write = str(apply) == "1"
	with sync._calendar_lock(calendar_name), graph.calendar_transaction(calendar_name):
		calendar = frappe.get_doc("Microsoft Calendar", calendar_name)
		binding.check_incoming(calendar)
		if not (calendar.enabled and calendar.authorized and calendar.pull_from_microsoft_calendar):
			frappe.throw("An enabled, authorized inbound calendar is required.")
		filters = {"custom_microsoft_calendar": calendar.name, "custom_pulled_from_microsoft": 1}
		if after:
			filters["name"] = [">", after]
		rows = frappe.get_all(
			"Event", filters=filters, fields=["*"], order_by="name asc", limit_page_length=limit + 1,
		)
		report = {"dry_run": not write, "records": [], "next_after": None}
		prepared = []
		# Finish network reads before locking the individual Events.
		for index, row in enumerate(rows[:limit]):
			item = {"event": row.name, "status": "protected"}
			report["records"].append(item)
			if not _eligible(row, calendar):
				continue
			try:
				remote = sync._event_details(
					calendar.name, row.custom_microsoft_event_id, row.custom_microsoft_series_master_id,
				)
				changes, review = _proposal(row, calendar, remote, include_timing)
			except (sync.MsGraphThrottled, sync.graph.MsGraphAuthorizationLost) as exc:
				status = "throttled" if isinstance(exc, sync.MsGraphThrottled) else "authorization_lost"
				item.update(status=status, retry_after=getattr(exc, "retry_after", None))
				report["next_after"] = rows[index - 1].name if index else after
				break
			except Exception as exc:
				item.update(status="error", error=type(exc).__name__)
				continue
			item.update(
				status="proposed" if changes else "review" if review else "unchanged",
				fields=sorted(changes), review=review, empty_subject=not remote["subject"],
			)
			if "all_day" in changes:
				item["proposed_timing"] = {
					"all_day": changes["all_day"],
					"starts_on": str(changes["starts_on"]),
					"ends_on": str(changes["ends_on"]),
				}
			if write and changes:
				prepared.append((row, changes, item))
		else:
			if len(rows) > limit:
				report["next_after"] = rows[limit - 1].name

		for row, changes, item in prepared:
			binding.check_incoming(calendar)
			current = frappe.db.get_value("Event", row.name, "*", as_dict=True, for_update=True)
			if (
				not _eligible(current, calendar)
				or current.custom_microsoft_event_id != row.custom_microsoft_event_id
				or current.custom_microsoft_series_master_id != row.custom_microsoft_series_master_id
				or sync._existing_event_map(calendar, [row.custom_microsoft_event_id]).get(row.custom_microsoft_event_id) != row.name
				or current.modified != row.modified
				or any(current.get(field) != row.get(field) for field in changes)
			):
				item["status"] = "changed_since_read"
				continue
			# Existing row only. Bypass Event save hooks, pending-edit capture and outbound jobs.
			frappe.db.set_value("Event", row.name, changes)
			item["status"] = "repaired"
		if prepared:
			# This bench-only command must publish its changes before releasing
			# the sync lock, not on the subsequent bench execute commit.
			frappe.db.commit()  # nosemgrep
		return report
