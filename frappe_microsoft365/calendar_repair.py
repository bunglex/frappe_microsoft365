"""Administrator-only, inbound-only audit of existing Outlook mirrors (bench execute)."""

import frappe
from frappe.utils.html_utils import sanitize_html

from frappe_microsoft365 import microsoft_calendar_sync as sync


def _eligible(event, calendar):
	return (
		event and event.custom_microsoft_calendar == calendar.name
		and event.owner == calendar.user
		and event.custom_pulled_from_microsoft and event.custom_sync_with_microsoft_calendar
		and event.custom_microsoft_event_id and not event.custom_microsoft_orphaned
		and not event.custom_microsoft_pending_changes
		and not event.custom_microsoft_pending_base
		and not event.custom_microsoft_pending_error
	)


def _proposal(event, calendar, remote):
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

	# Never change times independently of the all-day flag, or guess which version won.
	for field in ("all_day", "starts_on", "ends_on"):
		if event.get(field) != values.get(field):
			review.append(field)
	return changes, review


def repair(calendar_name, limit=25, after="", apply=0):
	"""Scan one name-ordered batch. Pass apply=1 explicitly to fill gaps."""
	frappe.only_for("System Manager")
	limit = int(limit)
	if not 1 <= limit <= 100 or str(apply) not in ("0", "1"):
		frappe.throw("Use limit 1–100 and apply 0 or 1.")
	write = str(apply) == "1"
	with sync._calendar_lock(calendar_name):
		calendar = frappe.get_doc("Microsoft Calendar", calendar_name)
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
		# Finish network reads before taking row locks. A token refresh can commit.
		for index, row in enumerate(rows[:limit]):
			item = {"event": row.name, "status": "protected"}
			report["records"].append(item)
			if not _eligible(row, calendar):
				continue
			try:
				remote = sync._event_details(
					calendar.name, row.custom_microsoft_event_id, row.custom_microsoft_series_master_id,
				)
				changes, review = _proposal(row, calendar, remote)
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
			if write and changes:
				prepared.append((row, changes, item))
		else:
			if len(rows) > limit:
				report["next_after"] = rows[limit - 1].name

		for row, changes, item in prepared:
			current = frappe.db.get_value("Event", row.name, "*", as_dict=True, for_update=True)
			if (
				not _eligible(current, calendar)
				or current.custom_microsoft_event_id != row.custom_microsoft_event_id
				or current.custom_microsoft_series_master_id != row.custom_microsoft_series_master_id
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
