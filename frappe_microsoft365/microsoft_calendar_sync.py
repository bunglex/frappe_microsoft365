"""Two-way calendar sync (Frappe Event <-> Microsoft Graph).

How the pull works
------------------
Graph is asked for a *delta* of the user's calendar view
(``/me/calendarView/delta``) rather than a "modified since" filter. That gives us three
things a filter cannot:

  * a stable id space — ``calendarView`` expands recurring series into occurrences, and a
    delta run keeps returning those same occurrence ids, so a recurring meeting is not
    duplicated on every run;
  * deletions — removed events arrive as ``@removed`` entries, so a hard-deleted Microsoft
    event no longer leaves an orphaned Frappe Event behind;
  * a watermark we only advance once every page has been consumed, so a failure mid-run
    means the next run repeats the work instead of skipping it.

The window is renewed about once a month so it always reaches WINDOW_FUTURE_DAYS ahead. A
read of the whole window (a first sync, a renewal, a resync) is the one moment the full list of
what Outlook has is known; mirrors it did not return are flagged Missing From Outlook.

Origin matters
--------------
An Event that originated in Frappe (we pushed it) keeps
``custom_pulled_from_microsoft = 0`` forever. The pull never flips that flag and never
overwrites the description of such an event, because Graph only hands back a truncated
plain-text ``bodyPreview``. Events that originated in Microsoft are mirrors and are fully
overwritten by the pull. Either kind, once somebody unticks Sync with Microsoft Calendar on it,
is left alone by the pull.

The push sends only what changed in Frappe: every Event keeps a sync state of what Outlook was
last sent or last showed (see "what Outlook last saw"), so changes made in Outlook survive an
unrelated edit in Frappe, and a save the pull makes is never echoed back.

Attendees
---------
The pull also brings back the invitation itself: who organised the event, who was invited
and what each of them replied, plus our own ``responseStatus``. Those land on three
read-only Event fields so an Outlook invitation is legible from Frappe; replying to one is
``microsoft_rsvp``. The push sends Frappe's ``event_participants`` back as Graph attendees.

Third-party meeting links (Zoom, Google Meet) are *not* extracted: Microsoft only populates
``onlineMeeting`` for its own providers, and everything else sits as free text in the body.

What waits for Graph, and what does not
--------------------------------------
Saving an Event that asks for a new Teams meeting calls Graph inside the save: the join link
Graph hands back is written onto the very document the browser is waiting for, and a link that
turns up "in a minute" is not one anybody can paste into the invitation they are writing. If
that save rolls back, only a verified new meeting is eligible for cancellation. Every other Graph call a save triggers —
creating an ordinary event, patching one that exists, deleting one — is queued to run once the
save has committed, because nothing on screen depends on the answer, a throttled Graph can
otherwise hold a save open for ten seconds, and a save that rolls back must leave nothing in
Outlook. The scheduled pass queues as well, one job per calendar, so that a slow calendar cannot
spend the budget of the calendars behind it in the list; it commits event by event.

All Graph calls go through ``microsoft_graph`` (auth/refresh/paging/clean errors).
Everything is guarded so an unconfigured / unauthorized site never raises on schedule.
"""

import hashlib
import json
import time
from urllib.parse import quote

import frappe
from frappe import _
from frappe.utils import (
	add_to_date,
	cint,
	get_datetime,
	get_system_timezone,
	now_datetime,
)

from frappe_microsoft365 import background, calendar_binding as binding
from frappe_microsoft365 import microsoft_graph as graph
from frappe_microsoft365.frappe_microsoft_365.doctype.microsoft_creation_intent import microsoft_creation_intent as intent
from frappe_microsoft365.microsoft_graph import (
	MsGraphError,
	MsGraphNotFound,
	MsGraphResyncRequired,
	MsGraphThrottled,
)

EVENT_SELECT = (
	"id,subject,bodyPreview,start,end,location,isAllDay,isCancelled,"
	"onlineMeeting,webLink,type,lastModifiedDateTime,"
	# Graph returns only the properties asked for, so the invitation side of an event —
	# who was invited, who organised it and what we replied — has to be selected explicitly
	# or it never reaches Frappe at all.
	"attendees,organizer,isOrganizer,responseStatus,responseRequested,"
	# Which series an occurrence belongs to. Without it there is no way to tell an occurrence of
	# a series this app pushed from an ordinary Outlook event, and every one of them would be
	# mirrored back as a separate Frappe Event beside the repeating one that created them.
	"seriesMasterId"
)

#: How much of the calendar the delta window covers. Graph fixes the window when the delta
#: is initialised and never moves it, so its far edge comes closer every day.
WINDOW_PAST_DAYS = 30
#: The look-ahead the sync promises: an event starting less than this far ahead is always
#: inside the window. The window used to be re-initialised only 14 days before it ran out, so
#: by then it saw two weeks ahead, and a meeting booked for next quarter was not pulled at all.
WINDOW_FUTURE_DAYS = 180
#: How often the window is re-initialised. It is asked for this much further ahead than the
#: look-ahead, and renewed as soon as the look-ahead would drop below WINDOW_FUTURE_DAYS, so a
#: renewal (one full read of the window) happens about once a month.
WINDOW_RESET_DAYS = 30

#: How many Microsoft ids go into one prefetch query. A delta page can carry thousands of them,
#: and at that size an ``IN`` clause stops behaving like a lookup: the statement grows past what
#: the server wants to parse and the optimiser gives up on the index. Chunking keeps every
#: prefetch a short indexed read, and still costs one query per 500 events rather than one each.
PREFETCH_CHUNK = 500

#: The scheduled pass puts one job per calendar on the long queue. A first sync reads a 210-day
#: window page by page and pushes whatever is waiting, which does not fit the default queue's
#: 300 seconds; 1500 is the long queue's own budget.
SYNC_QUEUE = "long"
SYNC_JOB_TIMEOUT = 1500

#: Past this, a sync is no longer something to make a person sit and watch, so ``Sync Now`` sends
#: it to a worker instead. Chosen well above a warm incremental run (a second or two) and below
#: the point where a browser request starts to look hung rather than slow.
SLOW_SYNC_SECONDS = 20

#: Every event in the push backlog is its own Graph round trip, so a backlog of this size means
#: the run is measured in tens of seconds before it has even started.
LARGE_PUSH_BACKLOG = 25

#: Ask Graph to hand back UTC so we never have to interpret a Windows timezone name.
UTC_PREFER = {"Prefer": 'odata.maxpagesize=50, outlook.timezone="UTC"'}

#: Graph may still echo a Windows timezone id (e.g. on data written by an Outlook client).
#: ZoneInfo cannot parse those, and silently falling back to UTC moves meetings by hours,
#: so the common ones are mapped explicitly.
WINDOWS_TO_IANA = {
	"UTC": "UTC",
	"GMT Standard Time": "Europe/London",
	"Greenwich Standard Time": "Atlantic/Reykjavik",
	"W. Europe Standard Time": "Europe/Berlin",
	"Central Europe Standard Time": "Europe/Budapest",
	"Central European Standard Time": "Europe/Warsaw",
	"Romance Standard Time": "Europe/Paris",
	"E. Europe Standard Time": "Europe/Chisinau",
	"FLE Standard Time": "Europe/Kiev",
	"GTB Standard Time": "Europe/Bucharest",
	"Turkey Standard Time": "Europe/Istanbul",
	"Israel Standard Time": "Asia/Jerusalem",
	"Arabian Standard Time": "Asia/Dubai",
	"Arab Standard Time": "Asia/Riyadh",
	"India Standard Time": "Asia/Kolkata",
	"Sri Lanka Standard Time": "Asia/Colombo",
	"Bangladesh Standard Time": "Asia/Dhaka",
	"SE Asia Standard Time": "Asia/Bangkok",
	"Singapore Standard Time": "Asia/Singapore",
	"China Standard Time": "Asia/Shanghai",
	"Tokyo Standard Time": "Asia/Tokyo",
	"Korea Standard Time": "Asia/Seoul",
	"AUS Eastern Standard Time": "Australia/Sydney",
	"AUS Central Standard Time": "Australia/Darwin",
	"W. Australia Standard Time": "Australia/Perth",
	"New Zealand Standard Time": "Pacific/Auckland",
	"Eastern Standard Time": "America/New_York",
	"US Eastern Standard Time": "America/Indiana/Indianapolis",
	"Central Standard Time": "America/Chicago",
	"Central Standard Time (Mexico)": "America/Mexico_City",
	"Mountain Standard Time": "America/Denver",
	"US Mountain Standard Time": "America/Phoenix",
	"Pacific Standard Time": "America/Los_Angeles",
	"Alaskan Standard Time": "America/Anchorage",
	"Hawaiian Standard Time": "Pacific/Honolulu",
	"Atlantic Standard Time": "America/Halifax",
	"SA Eastern Standard Time": "America/Cayenne",
	"E. South America Standard Time": "America/Sao_Paulo",
	"Argentina Standard Time": "America/Argentina/Buenos_Aires",
	"SA Pacific Standard Time": "America/Bogota",
	"South Africa Standard Time": "Africa/Johannesburg",
	"W. Central Africa Standard Time": "Africa/Lagos",
	"E. Africa Standard Time": "Africa/Nairobi",
	"Egypt Standard Time": "Africa/Cairo",
	"Morocco Standard Time": "Africa/Casablanca",
	"Russian Standard Time": "Europe/Moscow",
}


# --- datetime helpers ----------------------------------------------------------------

def _zone(tz_name):
	"""Resolve a Graph timezone name (IANA or Windows) to a ZoneInfo, defaulting to UTC."""
	from zoneinfo import ZoneInfo

	name = (tz_name or "UTC").strip()
	try:
		return ZoneInfo(name)
	except Exception:
		pass
	mapped = WINDOWS_TO_IANA.get(name)
	if mapped:
		try:
			return ZoneInfo(mapped)
		except Exception:
			pass
	# Unknown zone: log once per name so a wrong-by-hours event is traceable, not silent.
	frappe.log_error(title=f"MS Calendar: unknown timezone '{name}', assuming UTC")
	return ZoneInfo("UTC")


def _ms_dt_to_system(dt):
	"""Convert a Graph dateTimeTimeZone dict to a naive datetime in the system timezone."""
	from zoneinfo import ZoneInfo

	from dateutil import parser

	if not dt or not dt.get("dateTime"):
		return None
	parsed = parser.parse(dt["dateTime"])
	if parsed.tzinfo is None:
		parsed = parsed.replace(tzinfo=_zone(dt.get("timeZone")))
	return parsed.astimezone(ZoneInfo(get_system_timezone())).replace(tzinfo=None)


def _system_dt_to_ms(dt):
	"""Format a Frappe datetime as a Graph dateTimeTimeZone dict in the system timezone."""
	dt = get_datetime(dt)
	return {"dateTime": dt.isoformat(), "timeZone": get_system_timezone()}


# --- all-day events -------------------------------------------------------------------
#
# An all-day event is a run of calendar dates, not a span of time. Graph stores it as
# midnight-to-midnight with an exclusive end (25 Dec is 25 Dec 00:00 to 26 Dec 00:00) and hands
# it back in whatever timezone the request preferred, which for this sync is UTC. Converting
# that midnight into the site's timezone, as a timed event is converted, moved Christmas to
# 05:30 on a Kolkata site and to 19:00 on Christmas Eve on a New York one. So the dates are
# read and written as they are, with no conversion in either direction.
#
# Frappe keeps the end inclusive: its calendar stores an all-day event as 00:00:00 on the first
# day to 23:59:59 on the last, and draws it from those dates.


def _graph_date(dt):
	"""The calendar date of a Graph dateTimeTimeZone dict, read as written (no conversion)."""
	from dateutil import parser

	if not dt or not dt.get("dateTime"):
		return None
	return parser.parse(dt["dateTime"]).date()


def _all_day_to_system(start, end):
	"""Graph's all-day ``start``/``end`` dicts as Frappe's (first day 00:00, last day 23:59:59)."""
	import datetime

	first = _graph_date(start)
	if not first:
		return None, None
	after = _graph_date(end)
	# Graph's end is the midnight after the last day. An end on or before the start would be an
	# event of no days at all, which is read as the one day it starts on.
	last = after - datetime.timedelta(days=1) if after and after > first else first
	return (
		datetime.datetime.combine(first, datetime.time.min),
		datetime.datetime.combine(last, datetime.time(23, 59, 59)),
	)


def _all_day_to_ms(starts_on, ends_on):
	"""A Frappe all-day Event's dates as Graph's midnight ``start`` and exclusive midnight ``end``.

	Graph refuses an all-day event whose start or end is not a midnight, so an end of 23:59:59 —
	what Frappe's own calendar stores — is turned into the midnight after that day. An end that
	is already a later midnight is taken as the exclusive end it looks like.
	"""
	import datetime

	first = get_datetime(starts_on).date()
	end = get_datetime(ends_on) if ends_on else None
	if end and end.time() == datetime.time.min and end.date() > first:
		after = end.date()
	elif end:
		after = end.date() + datetime.timedelta(days=1)
	else:
		after = first + datetime.timedelta(days=1)
	if after <= first:
		after = first + datetime.timedelta(days=1)
	tz = get_system_timezone()
	return (
		{"dateTime": f"{first.isoformat()}T00:00:00", "timeZone": tz},
		{"dateTime": f"{after.isoformat()}T00:00:00", "timeZone": tz},
	)


def _iso_utc(dt):
	"""Render a naive/system datetime as a UTC ISO8601 string for Graph query params."""
	from zoneinfo import ZoneInfo

	dt = get_datetime(dt)
	if dt.tzinfo is None:
		dt = dt.replace(tzinfo=ZoneInfo(get_system_timezone()))
	return dt.astimezone(ZoneInfo("UTC")).strftime("%Y-%m-%dT%H:%M:%SZ")


# --- concurrency ---------------------------------------------------------------------

def _calendar_lock(calendar_name):
	"""Per-calendar lock so a long sync is never overlapped by the next scheduled run."""
	try:
		from frappe.utils.synchronization import filelock

		return filelock(f"microsoft365_sync_{frappe.scrub(calendar_name)}", timeout=1)
	except ImportError:  # pragma: no cover - older Frappe without filelock
		from contextlib import nullcontext

		return nullcontext()


# --- entrypoints ---------------------------------------------------------------------

def sync_all():
	"""Scheduled entry: queue a sync for every enabled+authorized Microsoft Calendar.

	This used to sync them one after another inside the scheduler's own job. The scheduler
	hands a cron hook the default queue's 300 second timeout and skips the tick entirely while
	the previous run is still in flight, so at roughly fifteen seconds a calendar the twentieth
	one is already past the budget and RQ kills the job part-way down the list. The list order
	is stable, which makes it the same calendars at the tail that are cut off every single time
	— they would never sync at all. A job per calendar gives each one its own timeout and lets
	the workers run them in parallel.

	Returns what it queued and what it left alone. Never raises: this is a scheduled hook, and
	redis being unreachable is not a reason to take the whole pass down.
	"""
	try:
		settings = frappe.get_cached_doc("Microsoft Settings")
		if not settings.enabled:
			return
	except Exception:
		return

	names = frappe.get_all(
		"Microsoft Calendar",
		filters={"enabled": 1, "authorized": 1},
		pluck="name",
	)
	queued, skipped = [], []
	for name in names:
		if enqueue_sync(name)["queued"]:
			queued.append(name)
		else:
			# Already in flight from a previous tick, or the queue would not take it. Either
			# way this calendar is somebody else's problem for the next five minutes.
			skipped.append(name)
	return {"queued": queued, "skipped": skipped}


def enqueue_sync(calendar_name):
	"""Queue a full sync for this calendar; returns {"queued": bool, "job_id": str}.

	The job id is per calendar and deduplicated, so "sync this one now" arriving five times —
	a scheduled tick plus somebody pressing the button four times — is one sync rather than
	five jobs racing each other for the same filelock.

	Deliberately not whitelisted: it takes a calendar name and no owner check, and the callers
	that face a browser (the Sync Now button) already do that check on the doc first.
	"""
	job_id = f"m365-sync-{calendar_name}"
	# Who hears about the result: the person who pressed the button, when a person pressed one.
	# The scheduled pass has nobody waiting on it, so its result is addressed to the calendar's
	# owner instead of to whichever account the scheduler happens to run as.
	notify_user = frappe.session.user if getattr(frappe.local, "request", None) else None

	try:
		connection = binding.identity(frappe.get_doc("Microsoft Calendar", calendar_name))
		if not connection:
			return {
				"queued": False, "job_id": job_id,
				"message": _("Sync held. Verify the Microsoft account and connection version."),
			}
		if _sync_job_running(job_id):
			return {"queued": False, "job_id": job_id}
		frappe.enqueue(
			"frappe_microsoft365.microsoft_calendar_sync.run_sync_job",
			queue=SYNC_QUEUE,
			timeout=SYNC_JOB_TIMEOUT,
			job_id=job_id,
			deduplicate=True,
			calendar_name=calendar_name,
			notify_user=notify_user,
			connection=connection,
		)
	except Exception:
		# A queue that is full, a redis that is down, a site with no workers at all: none of
		# those are worth an exception in a scheduled pass or under somebody's button.
		frappe.log_error(title=f"MS Calendar sync could not be queued: {calendar_name}")
		return {"queued": False, "job_id": job_id}

	return {"queued": True, "job_id": job_id}


def _queue_or_do_it_after_commit(method, *, job_id, queue, timeout=None, **kwargs):
	"""Queue this, or — when nothing would ever run it — do it once the transaction commits.

	The Event and its approval must be committed before an ordinary send. Otherwise
	a rolled-back edit could reach Outlook, or a worker could read the previous version.

	Silence is the failure this guards. ``frappe.enqueue`` succeeds perfectly well against a
	Redis with no workers behind it: the save returns, the queue grows, and Outlook quietly
	stops matching Frappe until somebody notices months of drift.
	"""
	if background.is_available():
		frappe.enqueue(
			method, queue=queue, timeout=timeout, job_id=job_id, deduplicate=True,
			enqueue_after_commit=True, **kwargs
		)
		return

	# Same call the worker would have made, just later in this request. Dropped automatically
	# if the transaction rolls back, because the callback registry is reset with it.
	frappe.db.after_commit.add(
		lambda: background.enqueue_or_run(method, job_id=job_id, queue=queue, timeout=timeout, **kwargs)
	)


def sync_blocked_by_dead_queue():
	"""Why a queued sync would never run, or None when the queue is fine.

	Only for the paths with a person waiting on the answer. The scheduled pass is already
	executing inside a worker when it queues, so the question is answered by the fact that it
	is running at all — and refusing there would turn a slow sync into no sync.

	A sync is also the one job that must never quietly fall back to running inline: it is
	queued precisely because it was judged too slow to hold a request open, so doing it here
	anyway would trade a silent failure for a certain gateway timeout. The caller reports this
	and offers to run it anyway, which is the person's decision to make, not ours.
	"""
	state = background.health()
	if state["ok"]:
		return None
	return {"reasons": state["reasons"], "fixes": state["fixes"], "message": state["message"]}


def _sync_job_running(job_id):
	"""True when this calendar's sync job is already queued or running.

	Its own function, and deliberately forgiving: a redis we cannot reach should answer "not
	running" and let ``enqueue_sync`` report the real failure, rather than raise from a check
	that only exists to avoid queueing a duplicate.
	"""
	try:
		from frappe.utils.background_jobs import is_job_enqueued

		return bool(is_job_enqueued(job_id))
	except Exception:
		return False


def run_sync_job(calendar_name, notify_user=None, connection=None):
	"""Background entry: sync one calendar, then tell whoever is waiting that it finished."""
	try:
		if not connection:
			raise MsGraphError(_("Legacy sync job held. Request a new sync on the original connection."))
		result = sync_calendar(calendar_name, connection=connection)
	except Exception as e:
		frappe.log_error(title=f"MS Calendar sync job failed: {calendar_name}")
		result = {
			"ok": False,
			"pulled": 0,
			"deleted": 0,
			"pushed": 0,
			"message": _("Sync failed: {0}").format(str(e)),
		}

	_publish_sync_done(calendar_name, result, notify_user)
	return result


def _publish_sync_done(calendar_name, result, notify_user=None):
	"""Tell one person their queued sync is done, so an open form can stop saying "queued".

	Addressed to a user rather than broadcast: this says what happened to one person's mailbox,
	and every other browser on the site has no use for it. The recipient is whoever asked, and
	failing that the calendar's own owner — the only user with a reason to have that form open
	when the scheduler is what started the run.
	"""
	user = notify_user or frappe.db.get_value("Microsoft Calendar", calendar_name, "user")
	if not user:
		return

	try:
		frappe.publish_realtime(
			"microsoft365_sync_done",
			{
				"calendar": calendar_name,
				"pulled": result.get("pulled") or 0,
				"deleted": result.get("deleted") or 0,
				"pushed": result.get("pushed") or 0,
				"message": result.get("message") or "",
			},
			user=user,
		)
	except Exception:
		# The sync itself has already been done and committed. Failing to announce it is a
		# missing toast, not a failed sync, and must not be reported as one.
		frappe.log_error(title=f"MS Calendar sync result could not be published: {calendar_name}")


def sync_calendar(calendar_name=None, *, connection=None):
	"""Pull then push for a single Microsoft Calendar. Returns a JSON-serializable summary."""
	if not calendar_name:
		return {"ok": False, "pulled": 0, "deleted": 0, "pushed": 0, "message": "No calendar specified."}

	doc = frappe.get_doc("Microsoft Calendar", calendar_name)
	if not binding.identity(doc) or (connection and binding.identity(doc) != connection):
		return {
			"ok": False, "pulled": 0, "deleted": 0, "pushed": 0,
			"message": _("Sync held. The original Microsoft account or connection cannot be verified."),
		}
	if not doc.enabled or not doc.authorized:
		return {
			"ok": False,
			"pulled": 0,
			"deleted": 0,
			"pushed": 0,
			"message": "Calendar is disabled or not authorized.",
		}

	from frappe.utils.file_lock import LockTimeoutError

	try:
		with _calendar_lock(calendar_name):
			return _sync_locked(doc)
	except LockTimeoutError:
		return {
			"ok": False,
			"pulled": 0,
			"deleted": 0,
			"pushed": 0,
			"message": "Another sync is already running for this calendar.",
		}


def _sync_locked(doc):
	calendar_name = doc.name
	started = time.monotonic()
	pulled = deleted = pushed = 0
	messages = []
	pull_ok = True

	if doc.pull_from_microsoft_calendar:
		try:
			pulled, deleted = _pull(doc)
		except Exception as e:
			pull_ok = False
			messages.append(f"Pull failed: {e}")
			frappe.log_error(title=f"MS Calendar pull failed: {calendar_name}")
		if doc.flags.pull_warning:
			messages.append(doc.flags.pull_warning)
		# The pull's writes are committed before the push starts. Left open, they held their row
		# locks through every Graph call the push makes — minutes, on a busy calendar — and
		# anybody saving one of those Events waited on the sync, or timed out.
		frappe.db.commit()  # nosemgrep

	if doc.push_to_microsoft_calendar:
		try:
			pushed = _push(doc)
		except Exception as e:
			messages.append(f"Push failed: {e}")
			frappe.log_error(title=f"MS Calendar push failed: {calendar_name}")
		if doc.flags.push_warning:
			messages.append(doc.flags.push_warning)

	# The watermark only moves when the pull actually completed. Advancing it after a
	# failure would silently skip every change made inside the failed window.
	updates = {"last_error": "; ".join(messages)[:500] or ""}
	current = binding.locked_calendar(calendar_name, binding.identity(doc))
	if not current or (
		current.push_to_microsoft_calendar != doc.push_to_microsoft_calendar
		or current.pull_from_microsoft_calendar != doc.pull_from_microsoft_calendar
	):
		return {
			"ok": False, "pulled": pulled, "deleted": deleted, "pushed": pushed,
			"message": _("The calendar connection changed during sync. Review it before retrying."),
		}
	if pull_ok and not messages:
		updates["last_sync"] = now_datetime()

	# The wall clock, because that is the question being asked: can somebody sit and watch the
	# next one of these. Almost all of it is Graph's latency rather than ours, so counting our
	# own work would answer a different question. Monotonic, so an NTP step mid-sync cannot
	# record a negative run. Written only when the column is there: the field arrived after the
	# rest of this doctype, and on a site that has the app but not yet the migration the
	# watermark still has to land — that part is not optional, a duration for a hint is.
	if frappe.get_meta("Microsoft Calendar").has_field("last_sync_seconds"):
		updates["last_sync_seconds"] = round(time.monotonic() - started, 2)

	frappe.db.set_value("Microsoft Calendar", calendar_name, updates, update_modified=False)
	# Committed here rather than left to the end of the job. The run above may have created
	# meetings in Outlook and stored their ids, and if this job dies after that point — a
	# timeout, a worker restart — an id that never committed makes the next run create the
	# meeting all over again. The watermark belongs with them.
	frappe.db.commit()  # nosemgrep

	summary = f"Pulled {pulled}, deleted {deleted}, pushed {pushed}."
	if doc.flags.orphans_flagged:
		summary += " " + _(
			"{0} events synced with this calendar are no longer in Outlook and were marked Missing "
			"From Outlook; Microsoft Settings > Troubleshoot > Run Diagnostics lists them."
		).format(doc.flags.orphans_flagged)
	if doc.flags.pull_unfinished:
		# Not an error: a large calendar is read over several runs, and this says so.
		summary += " " + _("More changes are waiting in Microsoft; the next sync carries on from here.")

	return {
		"ok": not messages,
		"pulled": pulled,
		"deleted": deleted,
		"pushed": pushed,
		"message": "; ".join(messages) or summary,
	}


# --- inline, or in the background? ----------------------------------------------------

def background_reasons(doc):
	"""Human-readable reasons this sync is likely to be slow, empty if it should run inline.

	Reasons rather than a boolean because the caller puts them on screen: "this will take a
	while" is a far easier thing to accept when it says which of these is true. An empty list
	means an ordinary incremental run, which a person can sit and wait for.
	"""
	if isinstance(doc, str):
		doc = frappe.get_doc("Microsoft Calendar", doc)

	reasons = []
	if doc.pull_from_microsoft_calendar:
		if doc.get("delta_next_link"):
			reasons.append(_("The last sync stopped part-way through a large calendar and carries on from there."))
		elif not doc.delta_link:
			reasons.append(_("This is a first sync, so the whole calendar window is read."))
		elif _delta_window_is_stale(doc):
			reasons.append(_("The sync window is due to be renewed, so the calendar is read again in full."))

	if doc.push_to_microsoft_calendar:
		pending = _pending_push_count(doc)
		if pending >= LARGE_PUSH_BACKLOG:
			reasons.append(_("{0} events are waiting to be sent to Microsoft.").format(pending))

	# Measured rather than guessed. How long a sync takes is decided by the mailbox at the other
	# end — its size, and how hard Microsoft is throttling this tenant today — and the last run
	# is the only evidence anyone has about that.
	last_run = doc.get("last_sync_seconds")
	if last_run and last_run >= SLOW_SYNC_SECONDS:
		reasons.append(_("The last sync took {0} seconds.").format(int(last_run)))

	return reasons


def _pending_push_count(doc):
	"""How many Events the next push would send to Graph.

	The same filters as ``_push``, on purpose: an estimate that counts something other than what
	the push actually does is worse than having no estimate at all.
	"""
	if not doc.user:
		return 0
	return frappe.db.count("Event", _push_filters(doc))


# --- pull (Graph -> Frappe) ----------------------------------------------------------

def _window_settings(doc=None):
	"""Calendar-specific settings, retaining the upstream defaults."""
	doc = doc or {}

	return {
		"mode": doc.get("sync_history_mode") or "Rolling",
		"fixed_start": doc.get("sync_history_start"),
		"past_days": cint(doc.get("sync_past_days")) or WINDOW_PAST_DAYS,
		"future_days": cint(doc.get("sync_future_days")) or WINDOW_FUTURE_DAYS,
		"renewal_days": cint(doc.get("sync_renewal_days")) or WINDOW_RESET_DAYS,
	}


def _window_start_from(now, doc=None):
	"""Calculate the actual historical boundary of a new window."""
	settings = _window_settings(doc)

	if settings["mode"] == "Fixed Start Date":
		if not settings["fixed_start"]:
			frappe.throw(_("Historical Start Date is required."))
		return get_datetime(settings["fixed_start"])

	return add_to_date(now, days=-settings["past_days"])


def _initial_delta_path(now=None, doc=None):
	now = now or now_datetime()
	start = _iso_utc(_window_start_from(now, doc))
	end = _iso_utc(_window_end_from(now, doc))

	return f"/me/calendarView/delta?startDateTime={start}&endDateTime={end}"


def _window_end_from(now, doc=None):
	"""Where a newly initialised window ends."""
	settings = _window_settings(doc)

	return add_to_date(
		now,
		days=settings["future_days"] + settings["renewal_days"],
	)


def _window_start_of(window_end):
	"""Historical boundary of a legacy window using upstream defaults."""
	return add_to_date(
		get_datetime(window_end),
		days=-(WINDOW_PAST_DAYS + WINDOW_FUTURE_DAYS + WINDOW_RESET_DAYS),
	)


def _window_end_is_stale(window_end, doc=None):
	"""Whether the window still covers the configured future period."""
	if not window_end:
		return True

	settings = _window_settings(doc)

	return get_datetime(window_end) < add_to_date(
		now_datetime(),
		days=settings["future_days"],
	)


def _window_config_signature(doc=None):
	"""Stable signature of the effective window configuration."""
	import json

	settings = _window_settings(doc)

	if settings["mode"] == "Rolling":
		settings["fixed_start"] = None
	else:
		settings["fixed_start"] = str(settings["fixed_start"])
		settings["past_days"] = None

	return json.dumps(settings, sort_keys=True, separators=(",", ":"))


def _window_config_matches(doc, stored):
	"""Legacy tokens are compatible only with the original defaults."""
	if not stored:
		stored = _window_config_signature()

	return stored == _window_config_signature(doc)


def _delta_window_is_stale(doc):
	"""Renew when coverage or configuration has changed."""
	return (
		not _window_config_matches(doc, doc.get("delta_window_config"))
		or _window_end_is_stale(doc.delta_window_end, doc)
	)


def _has_resume_point_fields():
	"""Whether this site has migrated the resume-point columns yet.

	The sync is scheduled, so it can run between the code update and `bench migrate`. Writing a
	column that does not exist yet would fail the whole pull; without it the pull simply behaves
	as it did before — each run reads as far as the page cap allows.
	"""
	return frappe.get_meta("Microsoft Calendar").has_field("delta_next_link")


def _start_of_pull(doc):
	"""Where this run's pull starts: ``(path, round_window_end)``.

	A *round* is one full delta read, from its first page to the page that carries the
	deltaLink. A large calendar can take several runs to get through one, so where it stopped
	is kept as a resume point and the next run carries on from there instead of starting over.

	``round_window_end`` is set when the round re-initialises the window, and is the end of the
	window it asked Graph for — stored as ``delta_window_end`` once the round completes. It is
	None for an incremental round, which keeps the window the stored deltaLink already has.
	"""
	resume = doc.get("delta_next_link")
	resume_window_end = doc.get("delta_next_window_end")
	if resume:
		if resume_window_end:
			# Carrying on with a first read. Only worth it while that window is still good.
			if (
				_window_config_matches(doc, doc.get("delta_next_window_config"))
				and not _window_end_is_stale(resume_window_end, doc)
			):
				return resume, get_datetime(resume_window_end)
		elif doc.delta_link and not _delta_window_is_stale(doc):
			return resume, None

	if doc.delta_link and not _delta_window_is_stale(doc):
		return doc.delta_link, None
	return _new_round(doc)


def _new_round(doc=None):
	# The window end doubles as the round's key (see _mark_seen). Datetime columns keep the
	# microseconds, so it round-trips exactly and two rounds a moment apart still differ.
	now = now_datetime()
	return _initial_delta_path(now, doc), _window_end_from(now, doc)


def _round_window_start(doc, path, window_end):
	"""Recover the actual start of a new or resumed full round."""
	if not window_end:
		return None

	if path == doc.get("delta_next_link"):
		stored = doc.get("delta_next_window_start")
		if stored:
			return get_datetime(stored)
		return _window_start_of(window_end)

	settings = _window_settings(doc)
	round_now = add_to_date(
		get_datetime(window_end),
		days=-(settings["future_days"] + settings["renewal_days"]),
	)
	return _window_start_from(round_now, doc)


def _window_state_fields(prefix, start, config):
	"""Write additional state only on sites that have migrated."""
	meta = frappe.get_meta("Microsoft Calendar")
	values = {
		f"{prefix}_window_start": start,
		f"{prefix}_window_config": config,
	}
	return {
		key: value for key, value in values.items()
		if meta.has_field(key)
	}


def _pull(doc):
	"""Keep the page, all detail reads and its checkpoint on the same connection."""
	with binding.incoming(doc):
		doc.flags.held_changes = False
		return _pull_bound(doc)


def _pull_bound(doc):
	"""Pull changes from Microsoft into Frappe. Returns (upserted, deleted).

	Reads a bounded number of pages per run. When that is not enough the round is left
	unfinished: the link to the next page is stored as the resume point and the next run
	carries on from it, so a large calendar catches up over a few runs instead of re-reading
	the same first pages forever. ``doc.flags.pull_unfinished`` tells the caller this happened.

	A round that reads the whole window (a first sync, a renewal, a resync after Graph refused
	the old link) is also the one moment the full list of what Outlook still has is known, so it
	ends by settling the mirrors it did not see: see _settle_unseen_mirrors.
	"""
	path, round_window_end = _start_of_pull(doc)
	round_window_start = _round_window_start(doc, path, round_window_end)
	round_config = _window_config_signature(doc)
	# The watermark of the last completed round. A renewal reads the window afresh, and the
	# changes still waiting behind this link — deletions above all — would otherwise be lost.
	previous_link = doc.delta_link
	# Each of the 50 items per page may need a GET. Keep retries bounded on
	# migrated sites that can resume, including when a stale token restarts a read.
	resumable = _has_resume_point_fields()
	page_limit = min(4, graph.MAX_PAGES) if resumable else graph.MAX_PAGES

	try:
		items, delta_link, next_link = graph.graph_delta(path, doc.name, headers=UTC_PREFER, max_pages=page_limit)
	except MsGraphResyncRequired:
		# Token expired or the mailbox was moved: start the window again from scratch. A resume
		# point belongs to the round Graph has just refused, so it goes with it.
		if path == previous_link:
			previous_link = None
		path, round_window_end = _new_round(doc)
		round_window_start = _round_window_start(doc, path, round_window_end)
		items, delta_link, next_link = graph.graph_delta(path, doc.name, headers=UTC_PREFER, max_pages=page_limit)

	# One query per 500 events instead of one per event. Asking "do I already have this one?"
	# separately for every incoming event meant 500 round trips for a 500-event page, all of
	# them answering a question the database can answer in a single indexed read.
	existing_map = _existing_event_map(doc, (ev.get("id") for ev in items))
	renewing = bool(round_window_end and doc.delta_link)
	if renewing:
		# Pages from this response can arrive in either order. A contradictory
		# renewal must not delete and then recreate the same appointment.
		for ev in items:
			if ev.get("id") and not _is_removed(ev):
				for confirmed_id in _confirmed_ids(ev):
					existing_map.seen[confirmed_id] = round_window_end

	frappe.flags.in_microsoft_sync = True
	upserted = removed = 0
	failed = []
	try:
		for index, ev in enumerate(items):
			if round_window_end and _is_removed(ev) and existing_map.seen.get(ev.get("id")) == round_window_end:
				raise MsGraphError(_("Conflicting Outlook window changes. The sync link was retained."))
			ev = items[index] = _prepare_event(doc, ev, existing_map, renewing=renewing)
			if round_window_end and not _is_removed(ev):
				for confirmed_id in _confirmed_ids(ev):
					existing_map.seen[confirmed_id] = round_window_end
			frappe.db.savepoint("m365_pull_event")
			try:
				outcome = _upsert_event(doc, ev, existing_map, prepared=True)
				if outcome == "deleted":
					removed += 1
				elif outcome in ("created", "updated"):
					upserted += 1
			except Exception:
				frappe.db.rollback(save_point="m365_pull_event")
				failed.append(ev.get("id"))
				frappe.log_error(title=f"MS event upsert failed: {ev.get('id')}")
	finally:
		frappe.flags.in_microsoft_sync = False

	if failed:
		raise MsGraphError(
			_("Calendar import failed for {0} appointment(s). "
			  "The synchronisation link has been retained for retry.").format(len(failed))
		)

	if round_window_end:
		_mark_seen(doc, items, round_window_end)

	# Only store the new watermark once every page of the round was consumed without raising.
	# Until then the old deltaLink stays exactly as it was: a round that never finishes repeats
	# work, but never skips any.
	if delta_link:
		if round_window_end:
			# The whole window has just been read. First what the old link still had to say, then
			# whatever Outlook no longer has that nothing said was deleted.
			removed += _drain_previous_round(doc, previous_link, round_window_end)
			removed += _settle_unseen_mirrors(
				doc, round_window_end, round_window_start
			)
		removed += _finish_page(doc, round_window_end)
		updates = {"delta_link": delta_link}
		if round_window_end:
			updates["delta_window_end"] = round_window_end
			updates.update(_window_state_fields(
				"delta", round_window_start, round_config
			))
		if resumable:
			updates.update({"delta_next_link": None, "delta_next_window_end": None})
			updates.update(_window_state_fields("delta_next", None, None))
		frappe.db.set_value("Microsoft Calendar", doc.name, updates, update_modified=False)
	elif next_link and resumable:
		removed += _finish_page(doc, round_window_end)
		if next_link == path:
			# Graph handed back the very page this run started from, so carrying on from it would
			# read the same pages forever. Said out loud rather than repeated in silence.
			raise MsGraphError(
				_("Microsoft returned the same page again, so the calendar read is not moving forward.")
			)
		frappe.db.set_value(
			"Microsoft Calendar",
			doc.name,
			{
				"delta_next_link": next_link,
				"delta_next_window_end": round_window_end,
				**_window_state_fields(
					"delta_next", round_window_start, round_config
				),
			},
			update_modified=False,
		)
		doc.flags.pull_unfinished = True
	elif next_link:
		# Not migrated yet: nowhere to keep the resume point, so a calendar this large cannot
		# move past its first pages until the site is migrated. Reported, not hidden.
		doc.flags.pull_warning = _(
			"The calendar has more changes than one sync reads. Run bench migrate so the sync can "
			"carry on where it stopped."
		)
	else:
		# Graph ended the read with neither a next page nor a deltaLink. Nothing is lost — the
		# next run reads the same changes again — but it can never move forward like this.
		raise MsGraphError(
			_("Microsoft ended the calendar read without a sync link, so the next run reads it again.")
		)

	return upserted, removed


def _finish_page(doc, round_key=None):
	"""No checkpoint before reconciliation, including old-window and series removals."""
	removed = _settle_our_series(doc, round_key)
	binding.check_incoming(doc)
	if doc.flags.held_changes:
		raise MsGraphError(_("Local edits await review. The Outlook sync link was retained."))
	return removed


def _has_event_field(fieldname):
	"""Whether this site's Event already has one of the app's newer custom fields.

	The sync is scheduled, so it can run between the code update and `bench migrate`, before the
	fields exist. What needs them is skipped until then rather than failing the whole pull.
	"""
	return frappe.get_meta("Event").has_field(fieldname)


def _has_round_fields():
	return _has_event_field("custom_microsoft_seen_in_round") and _has_event_field("custom_microsoft_orphaned")


def _confirmed_ids(ev):
	"""A live occurrence also witnesses the series it belongs to."""
	yield ev["id"]
	if ev.get("seriesMasterId"):
		yield ev["seriesMasterId"]


def _mark_seen(doc, items, round_key):
	"""Keep positive evidence across resumed pages, for either Event origin."""
	if not _has_round_fields():
		return
	mapping = _existing_event_map(doc, (
		ms_id for ev in items if not _is_removed(ev) for ms_id in _confirmed_ids(ev)
	))
	names = [name for name in mapping.values() if name not in mapping.unticked]
	for start in range(0, len(names), PREFETCH_CHUNK):
		frappe.db.sql(
			"""
			update `tabEvent`
			set custom_microsoft_seen_in_round = %(round)s, custom_microsoft_orphaned = 0
			where name in %(names)s and custom_microsoft_calendar = %(calendar)s and owner = %(user)s
				and custom_sync_with_microsoft_calendar = 1
			""",
			{"round": round_key, "names": tuple(names[start : start + PREFETCH_CHUNK]),
			 "calendar": doc.name, "user": doc.user},
		)


def _drain_previous_round(doc, link, round_key=None):
	"""Apply the deletions still waiting behind the link a renewal is about to replace.

	Read only for its deletions: what still exists has just been read afresh with the new window.
	An expired link is superseded by the full read. An interrupted or incomplete read
	must not silently discard the remaining changes at the next checkpoint.
	"""
	if not link or not graph.is_graph_url(link):
		return 0
	binding.check_incoming(doc)
	try:
		items, _delta, _next = graph.graph_delta(link, doc.name, headers=UTC_PREFER)
	except MsGraphResyncRequired:
		return 0
	if _next or not _delta:
		raise MsGraphError(_("The previous Outlook read was incomplete. The sync link was retained."))

	gone = [ev for ev in items if _is_removed(ev)]
	existing_map = _existing_event_map(doc, (ev.get("id") for ev in gone))

	if round_key and existing_map:
		if not _has_round_fields():
			raise MsGraphError(_("Cannot verify the new Outlook window. The sync link was retained."))
		# A move out of the old window can look like a deletion. Use the
		# locked, connection-verified rows from the new read, including earlier pages.
		gone = [ev for ev in gone if existing_map.seen.get(ev.get("id")) != round_key]
	removed = 0
	frappe.flags.in_microsoft_sync = True
	try:
		for index, ev in enumerate(gone):
			ev = gone[index] = _prepare_event(doc, ev, existing_map, previous_window=True)
			try:
				if _upsert_event(doc, ev, existing_map, prepared=True) == "deleted":
					removed += 1
			except Exception:
				frappe.log_error(title=f"MS event upsert failed: {ev.get('id')}")
				raise
	finally:
		frappe.flags.in_microsoft_sync = False
	# A fixed-window tombstone may have resolved to a live appointment.
	# Protect that confirmed mirror from the immediately following orphan sweep.
	if round_key:
		_mark_seen(doc, gone, round_key)
	return removed


def _unseen_mirrors(calendar_name, round_key, window_start=None):
	"""Mirrors in the window of the full read ``round_key`` that the read did not return."""
	return frappe.db.sql(
		"""
		select name from `tabEvent`
		where custom_microsoft_calendar = %(calendar)s
			and custom_pulled_from_microsoft = 1
			and custom_sync_with_microsoft_calendar = 1
			and coalesce(custom_microsoft_event_id, '') != ''
			and starts_on >= %(start)s and starts_on < %(end)s
			and (custom_microsoft_seen_in_round is null or custom_microsoft_seen_in_round != %(round)s)
		order by starts_on for update
		""",
		{
			"calendar": calendar_name,
			"start": window_start or _window_start_of(round_key),
			"end": round_key,
			"round": round_key,
		},
		pluck=True,
	)


def _settle_unseen_mirrors(doc, round_key, window_start=None):
	"""Mark the mirrors a full read of the window did not return as Missing From Outlook.

	A full read lists everything Outlook has in the window, so a mirror it did not return is one
	whose event was deleted without the deletion ever reaching us — in the gap a resync or a
	window renewal leaves. They are flagged, and listed by the doctor, rather than deleted:
	other records may link to these Events. Deleting them is the admin's choice, made with
	Microsoft Settings' "Delete events missing from Outlook". Returns how many were deleted.
	"""
	if not _has_round_fields():
		return 0

	binding.check_incoming(doc)
	names = []
	deletable = []
	for name in _unseen_mirrors(doc.name, round_key, window_start):
		event = _locked_mirror(doc, name)
		if not event:
			continue
		names.append(name)
		if _pending_edit(event):
			_mark_pending_removal(event)
			doc.flags.held_changes = True
		else:
			deletable.append(name)
	if not names:
		return 0

	frappe.db.sql(
		"update `tabEvent` set custom_microsoft_orphaned = 1 where name in %(names)s",
		{"names": tuple(names)},
	)
	if not _delete_orphans():
		doc.flags.orphans_flagged = (doc.flags.orphans_flagged or 0) + len(names)
		return 0

	deleted = 0
	frappe.flags.in_microsoft_sync = True
	try:
		for name in deletable:
			# A savepoint each, so one Event that cannot go takes nothing else with it.
			frappe.db.savepoint("m365_orphan")
			try:
				# Not forced: an Event another record still links to stays, flagged, rather than
				# leaving that record pointing at nothing.
				frappe.delete_doc("Event", name, ignore_permissions=True)
				deleted += 1
			except Exception:
				frappe.db.rollback(save_point="m365_orphan")
				frappe.log_error(title=f"MS Calendar: event missing from Outlook could not be deleted: {name}")
	finally:
		frappe.flags.in_microsoft_sync = False
	if deleted < len(names):
		doc.flags.orphans_flagged = (doc.flags.orphans_flagged or 0) + len(names) - deleted
	return deleted


def _delete_orphans():
	"""The admin's choice: delete mirrors missing from Outlook, or only flag them (the default)."""
	if not frappe.get_meta("Microsoft Settings").has_field("delete_orphaned_calendar_events"):
		return False
	return bool(cint(frappe.db.get_single_value("Microsoft Settings", "delete_orphaned_calendar_events")))


def _is_removed(ev):
	return bool(ev.get("@removed")) or bool(ev.get("isCancelled"))


class _EventMap(dict):
	"""One scoped delta page, never an index across mailboxes."""

	def __init__(self, doc):
		super().__init__()
		self.connection = binding.identity(doc)
		self.unticked = set()
		self.seen = {}
		self.local_ids = set()


def _scoped_event_query(calendar_name, ms_ids):
	"""Read current links without locking every other candidate on this calendar."""
	filters = {"custom_microsoft_event_id": ["in", ms_ids]}
	if calendar_name is not None:
		filters["custom_microsoft_calendar"] = calendar_name
	fields = [
		"name", "creation", "owner", "custom_microsoft_calendar", "custom_microsoft_event_id",
		"custom_sync_with_microsoft_calendar", "custom_microsoft_sync_state", "custom_pulled_from_microsoft",
	]
	if _has_event_field("custom_microsoft_seen_in_round"):
		fields.append("custom_microsoft_seen_in_round")
	query = frappe.qb.get_query(
		"Event", filters=filters, fields=fields, for_update=True,
	)
	if frappe.db.db_type == "mariadb":
		# InnoDB locks rows scanned by FOR UPDATE even if another predicate
		# rejects them. A calendar-index scan can block the owner's opt-out of
		# the *next* Event throughout this one's network call. Use the existing
		# search index defined in setup.py, retaining the requested scope.
		query = query.force_index(frappe.db.get_index_name(["custom_microsoft_event_id"]))
	return query


def _existing_event_map(doc, ms_ids):
	"""Lock scoped rows in bounded chunks. Duplicate or unverifiable links need review."""
	mapping = _EventMap(doc)
	ids = [ms_id for ms_id in dict.fromkeys(ms_ids) if ms_id]
	for start in range(0, len(ids), PREFETCH_CHUNK):
		chunk = ids[start : start + PREFETCH_CHUNK]
		rows = _scoped_event_query(doc.name, chunk).run(as_dict=True)
		for row in rows:
			ms_id = row.custom_microsoft_event_id
			if ms_id in mapping or ms_id not in chunk:
				raise MsGraphError(_("Ambiguous Outlook appointment links. Review duplicates before continuing."))
			binding.check_event(row, doc)
			mapping[ms_id] = row.name
			mapping.seen[ms_id] = row.get("custom_microsoft_seen_in_round")
			if not row.custom_pulled_from_microsoft:
				mapping.local_ids.add(ms_id)
			if not cint(row.custom_sync_with_microsoft_calendar):
				mapping.unticked.add(row.name)
	return mapping


def _locked_mirror(doc, name, series_id=None):
	"""Recheck a sweep candidate by both local name and scoped provider id."""
	row = frappe.get_doc("Event", name, for_update=True)
	if not row.custom_sync_with_microsoft_calendar:
		return None
	binding.check_event(row, doc)
	if (
		not row.custom_pulled_from_microsoft
		or (series_id and row.custom_microsoft_series_master_id != series_id)
		or _existing_event_map(doc, [row.custom_microsoft_event_id]).get(row.custom_microsoft_event_id) != name
	):
		raise MsGraphError(_("The Outlook mirror changed during reconciliation. Review its link."))
	return row


# --- attendees (Graph -> Frappe) -----------------------------------------------------

#: Graph's documented responseStatus.response values, which are also the options of the
#: custom_microsoft_my_response Select. Anything outside this set would fail Frappe's
#: Select validation and take the whole event's sync down with it over a display field,
#: so an unrecognised value is dropped instead of stored.
RESPONSE_STATUSES = (
	"none",
	"organizer",
	"tentativelyAccepted",
	"accepted",
	"declined",
	"notResponded",
)


def _response_labels():
	"""Graph ``responseStatus`` values in plain words.

	Built inside a function, never at module level: ``frappe._()`` evaluated at import time
	resolves once, in whatever language the worker booted with, and would then freeze that
	language into every site's summaries.
	"""
	return {
		"none": _("no response"),
		"organizer": _("organizer"),
		"notResponded": _("not responded"),
		"tentativelyAccepted": _("tentative"),
		"accepted": _("accepted"),
		"declined": _("declined"),
	}


def _attendee_line(attendee, labels):
	"""One Graph attendee as a single readable line, or None if it carries no address."""
	email_address = attendee.get("emailAddress") or {}
	address = (email_address.get("address") or "").strip()
	name = (email_address.get("name") or "").strip()

	# Angle brackets would be the conventional way to write this, but Frappe sanitises HTML
	# on save and silently eats "<asha@x.com>" as an unknown tag, losing the address
	# entirely. Parentheses survive.
	#
	# Outlook also fills `name` with the address itself for people outside the tenant, and
	# printing "asha@x.com (asha@x.com)" helps nobody.
	if name and address and name.lower() != address.lower():
		who = f"{name} ({address})"
	else:
		who = address or name
	if not who:
		return None

	# Rooms and equipment are invited exactly like people (type "resource"), and a decline
	# from a room means something different from a decline from a person, so the type is
	# worth showing whenever it is not the ordinary "required". It rides with the response
	# rather than after the address, to avoid a second bracketed group.
	kind = (attendee.get("type") or "").strip()
	suffix = kind if kind and kind != "required" else ""

	label = labels.get(((attendee.get("status") or {}).get("response") or "").strip())
	trailer = ", ".join(part for part in (suffix, label) if part)
	return f"{who} — {trailer}" if trailer else who


def _attendee_summary(ev):
	"""Everyone on the Microsoft invitation, one per line, with their reply."""
	labels = _response_labels()
	lines = []
	for attendee in ev.get("attendees") or []:
		line = _attendee_line(attendee, labels)
		if line:
			lines.append(line)
	return "\n".join(lines)


def _people_values(ev):
	"""Organizer / attendees / our own response as Frappe Event field values.

	Kept apart from the rest of the mapping so the caller can apply the origin rule: an
	empty value here means "Graph did not carry this" just as readily as "nobody is
	invited", and the payload does not distinguish the two.
	"""
	from frappe.utils import validate_email_address

	organizer = ((ev.get("organizer") or {}).get("emailAddress") or {}).get("address") or ""
	organizer = organizer.strip()
	attendees = _attendee_summary(ev)

	# Older Exchange appointments may carry legacy X.500 addresses.
	# Preserve the original identifier without failing Email validation.
	if organizer and (
		len(organizer) > 254
		or validate_email_address(organizer, throw=False) != organizer
	):
		attendees = "\n".join(
			part for part in (f"Original organizer: {organizer}", attendees) if part
		)
		organizer = ""

	my_response = ((ev.get("responseStatus") or {}).get("response") or "").strip()
	return {
		"custom_microsoft_organizer": organizer,
		"custom_microsoft_attendees": attendees,
		"custom_microsoft_my_response": my_response if my_response in RESPONSE_STATUSES else "",
	}


def _ms_times(ev):
	"""A Graph event's start and end as Frappe datetimes: floating dates when it is all day."""
	if ev.get("isAllDay"):
		return _all_day_to_system(ev.get("start"), ev.get("end"))
	return _ms_dt_to_system(ev.get("start")), _ms_dt_to_system(ev.get("end"))


def _target_values(doc, ev, locally_originated):
	"""The Frappe Event field values a Microsoft event maps to."""
	values = {
		"subject": ev.get("subject") or "(No subject)",
		"all_day": 1 if ev.get("isAllDay") else 0,
		"custom_microsoft_calendar": doc.name,
	}
	starts_on, ends_on = _ms_times(ev)
	if starts_on:
		values["starts_on"] = starts_on
	if ends_on:
		values["ends_on"] = ends_on

	location = (ev.get("location") or {}).get("displayName")
	if "location" in ev:
		values["location"] = location or ""

	# A meeting organised in Outlook keeps its join link when it lands in Frappe.
	join_url = (ev.get("onlineMeeting") or {}).get("joinUrl")
	if join_url:
		values["custom_teams_join_url"] = join_url
		values["custom_add_teams_meeting"] = 1
	if ev.get("webLink"):
		values["custom_microsoft_web_link"] = ev["webLink"]

	# bodyPreview is a truncated plain-text preview. Writing it onto an Event that
	# originated in Frappe would destroy the real description, so mirrors only.
	if not locally_originated and "bodyPreview" in ev:
		values["description"] = ev.get("bodyPreview") or ""

	# Even a direct GET may omit invitation fields. Only an explicit value
	# can clear one, and local events retain their existing origin rule.
	people = _people_values(ev)
	for key, field in (
		("organizer", "custom_microsoft_organizer"),
		("attendees", "custom_microsoft_attendees"),
		("responseStatus", "custom_microsoft_my_response"),
	):
		if key in ev and (people[field] or not locally_originated):
			values[field] = people[field]

	return values


def _protect_pending_imported_edits(doc, event, values, remote):
	"""Keep outstanding properties and retain the checkpoint on a competing edit."""
	if not event.get("custom_pulled_from_microsoft"):
		return values

	pending = _pending_imported_changes(event)

	if not pending:
		if event.get("custom_microsoft_pending_base"):
			raise MsGraphError(_("An imported appointment has an incomplete pending edit. Review the Event."))
		return values

	try:
		_check_imported_revision(event, pending)
		_imported_patch_body(pending, _pending_imported_base(event), remote)
	except frappe.ValidationError:
		_hold(event, _("Conflicting Outlook edit. Review both versions of this appointment."))
		doc.flags.held_changes = True

	values = dict(values)

	if "subject" in pending:
		values.pop("subject", None)

	if "location" in pending:
		values.pop("location", None)

	if any(key in pending for key in ("start", "end", "isAllDay")):
		for field in ("starts_on", "ends_on", "all_day"):
			values.pop(field, None)

	return values


# These fields drive destructive assignments, time conversion or invitation permissions.
# Optional links only ever populate values and need not trigger another request.
_IMPORT_FIELDS = frozenset({
	"subject", "bodyPreview", "location", "start", "end", "isAllDay", "isCancelled",
	"type", "isOrganizer", "organizer", "attendees", "responseStatus",
})


def _usable_details(ev):
	return (
		{"subject", "type", "isAllDay", "start", "end"}.issubset(ev)
		and ev["type"] in ("singleInstance", "occurrence", "exception")
		and (ev["type"] == "singleInstance" or bool(ev.get("seriesMasterId")))
		and isinstance(ev["isAllDay"], bool)
		and isinstance(ev.get("isCancelled", False), bool)
		and all(isinstance(ev[key], dict) and ev[key].get("dateTime") for key in ("start", "end"))
	)


def _event_details(calendar_name, ms_id, series_id=None):
	"""Read a single current version. Never blend fields from different ETags."""
	try:
		remote = graph.graph_request(
			"GET", f"/me/events/{quote(ms_id, safe='')}", calendar_name, headers=UTC_PREFER,
		)
	except (MsGraphThrottled, graph.MsGraphAuthorizationLost, MsGraphNotFound):
		raise
	except Exception as exc:
		raise MsGraphError(f"Outlook detail request failed ({type(exc).__name__}).") from exc
	if (
		not isinstance(remote, dict)
		or remote.get("id") != ms_id
		or (series_id and remote.get("seriesMasterId") != series_id)
		or _is_removed(remote)
		or not _usable_details(remote)
	):
		raise MsGraphError(_("Outlook returned incomplete or inconsistent appointment details."))
	return remote


def _prepare_event(doc, ev, existing_map, *, previous_window=False, renewing=False):
	"""Resolve partial deltas only for the page's original connection."""
	if not isinstance(existing_map, _EventMap) or existing_map.connection != binding.identity(doc):
		raise MsGraphError(_("The calendar page belongs to a different connection."))
	ms_id = ev.get("id")
	if not isinstance(ms_id, str) or not ms_id.strip():
		raise MsGraphError(_("Missing Outlook appointment identifier."))

	existing = existing_map.get(ms_id)
	if existing and existing in existing_map.unticked:
		return ev

	removed = _is_removed(ev)
	if removed:
		# A resumed full read can predate local round stamps. An old-window
		# removal alone does not prove that the appointment was deleted.
		verify_local = previous_window and ms_id in existing_map.local_ids
		# On renewal an early tombstone can precede a live result on a page
		# that will only arrive after a restart. Check it before any deletion.
		verify_window = (
			(renewing or doc.get("sync_history_mode") == "Fixed Start Date")
			and ev.get("@removed") and not ev.get("isCancelled")
		)
		if not existing or not (verify_local or verify_window):
			return ev
	elif ev.get("type") == "seriesMaster" or (_IMPORT_FIELDS.issubset(ev) and _usable_details(ev)):
		return ev

	try:
		return _event_details(doc.name, ms_id, ev.get("seriesMasterId"))
	except (MsGraphThrottled, graph.MsGraphAuthorizationLost):
		raise
	except MsGraphError as exc:
		# Only an explicit removal plus a 404 confirms the deletion.
		if removed and isinstance(exc, MsGraphNotFound):
			return ev
		ref = hashlib.sha256(ms_id.encode()).hexdigest()[:12]
		reason = "404" if isinstance(exc, MsGraphNotFound) else str(exc)
		raise MsGraphError(
			f"Outlook appointment {ref} (Event {existing or 'unimported'}): {reason} "
			"Sync link retained for retry."
		) from exc


def _upsert_event(doc, ev, existing_map=None, *, prepared=False):
	"""Standalone lookups use exactly the same binding and hook guards as a page."""
	if not prepared:
		with binding.incoming(doc):
			ms_id = ev.get("id")
			fresh = _existing_event_map(doc, [ms_id])
			if existing_map is not None and (
				not isinstance(existing_map, _EventMap) or existing_map.connection != fresh.connection
				or existing_map.get(ms_id) != fresh.get(ms_id)
			):
				raise MsGraphError(_("The calendar page is stale or belongs to a different connection."))
			existing_map = fresh
			ev = _prepare_event(doc, ev, existing_map)
			return _upsert_event(doc, ev, existing_map, prepared=True)

	if not isinstance(existing_map, _EventMap) or existing_map.connection != binding.identity(doc):
		raise MsGraphError(_("The calendar page belongs to a different connection."))
	ms_id = ev["id"]
	existing = existing_map.get(ms_id)
	if existing:
		event = frappe.get_doc("Event", existing, for_update=True)
		binding.check_event(event, doc)
		if event.custom_microsoft_event_id != ms_id:
			raise MsGraphError(_("The appointment link changed during the Outlook read."))
		if not event.custom_sync_with_microsoft_calendar:
			return "skipped"
		if not event.custom_pulled_from_microsoft and _outstanding_local_edit(event):
			doc.flags.held_changes = True
			if _is_removed(ev):
				_mark_pending_removal(event)
			return "skipped"

	series_id = ev.get("seriesMasterId")

	if existing and series_id and event.get("custom_microsoft_series_master_id") not in (None, "", series_id):
		raise MsGraphError(_("The appointment belongs to a different series. Review the link."))

	if _is_removed(ev):
		if existing:
			binding.check_incoming(doc)
			if _pending_edit(event) or (
				not event.custom_pulled_from_microsoft and event.repeat_this_event
				and _series_exceptions(doc, ms_id) is None
			):
				_mark_pending_removal(event)
				doc.flags.held_changes = True
				return "skipped"

			if not series_id and _has_event_field("custom_microsoft_series_master_id"):
				# A removal carries no seriesMasterId; a mirrored exception remembers its series.
				series_id = event.get("custom_microsoft_series_master_id")
			frappe.delete_doc("Event", existing, ignore_permissions=True, force=True)
			# The map is this page's picture of what exists, so it has to follow what the page
			# does to it. One delta page can carry the same id twice — an event changed twice
			# between runs — and a stale entry would then have the second copy update an Event
			# that has just been deleted.
			if existing_map is not None:
				existing_map.pop(ms_id, None)
			_note_series_change(doc, series_id)
			return "deleted"
		# A removal for an event we hold nothing for. Deleting a whole series in Outlook arrives
		# exactly like this — calendarView only ever names the occurrences, never the master —
		# so it is the cue to ask Graph whether the series this app pushed still exist.
		_note_series_change(doc, series_id, unknown=True)
		return "skipped"

	# calendarView returns occurrences; a seriesMaster would duplicate all of them.
	if ev.get("type") == "seriesMaster":
		return "skipped"

	# An occurrence of a series this app pushed is already represented in Frappe — by the
	# repeating Event that created it. Mirroring it back would put a separate Event beside the
	# repeating one for every occurrence, forever, and the two models do not even disagree:
	# Frappe keeps one record with a repeat rule, exactly as Graph keeps one series master.
	#
	# calendarView never returns that master, so this is the only place the relationship is
	# visible at all.
	#
	# An occurrence that was changed on its own in Outlook (moved, renamed: type "exception") is
	# the one exception. The repeating Event cannot say "this one is different", so the changed
	# occurrence is mirrored beside it, tied to its series by custom_microsoft_series_master_id.
	if series_id and not existing:
		series_event = _is_ours(doc, series_id, include_unticked=True)
		if series_event:
			if not series_event.custom_sync_with_microsoft_calendar:
				return "skipped"
			_note_series_master(series_event, series_id)
			if ev.get("type") != "exception":
				return "skipped"

	if existing:
		locally_originated = not event.custom_pulled_from_microsoft
	else:
		event = frappe.new_doc("Event")
		event.custom_microsoft_event_id = ms_id
		event.custom_microsoft_sync_state = json.dumps({"_binding": binding.stamp(doc, ms_id, True)})
		event.custom_pulled_from_microsoft = 1
		# Ticked once, when the mirror is made. After that the tickbox is the person's: the pull
		# used to tick it again on every change, so unticking an Event never stuck.
		event.custom_sync_with_microsoft_calendar = 1
		event.event_type = "Private"
		if series_id and _has_event_field("custom_microsoft_series_master_id"):
			event.custom_microsoft_series_master_id = series_id
		locally_originated = False

	values = _target_values(doc, ev, locally_originated)

	if _has_event_field("custom_microsoft_is_organizer"):
		if ev.get("isOrganizer") is True:
			values["custom_microsoft_is_organizer"] = "Yes"
		elif ev.get("isOrganizer") is False:
			values["custom_microsoft_is_organizer"] = "No"
		elif not existing:
			values["custom_microsoft_is_organizer"] = ""

	if existing and event.get("custom_microsoft_orphaned"):
		# Outlook has just said something about it, so it is not missing after all.
		values["custom_microsoft_orphaned"] = 0
	# Read before the save moves it: an Event edited in Frappe since the last sync has changes
	# of its own still to send.
	edited_locally = locally_originated and _edited_since(event, doc.last_sync)
	if existing and not locally_originated:
		values = _protect_pending_imported_edits(doc, event, values, ev)

	changed = _apply(event, values)
	if not existing:
		changed = True
	if locally_originated:
		_record_what_outlook_has(event, edited_locally, changed)
	if not changed:
		# Nothing moved. Saving anyway would bump `modified` and make the push step
		# re-patch this event on the next run, forever.
		return "skipped"

	event.flags.ignore_permissions = True
	event.flags.ignore_mandatory = True
	event.save()

	if existing:
		return "updated"

	# Same reason as the delete above: a second copy of this id later in the page must update
	# the Event this call just created instead of creating another one beside it.
	if existing_map is not None:
		existing_map[ms_id] = event.name
	_give_it_to_its_owner(event.name, doc.user)
	return "created"


def _pending_edit(event):
	return bool(
		event.get("custom_microsoft_pending_changes") or event.get("custom_microsoft_pending_base")
		or event.get("custom_microsoft_pending_error")
	)


def _outstanding_local_edit(event):
	if _pending_edit(event):
		return True
	state = _stored_sync_state(event)
	if not state:
		return True
	return _sync_state_of(_event_to_graph_body(event)) != state or _wants_new_teams_meeting(event)


def _mark_pending_removal(event):
	frappe.db.set_value(
		"Event", event.name,
		{
			"custom_microsoft_orphaned": 1,
			"custom_microsoft_pending_error": _("Outlook reported this appointment removed while local edits were pending."),
		},
		update_modified=False,
	)


def _edited_since(event, last_sync):
	"""True when the Event may hold Frappe edits that have not been pushed yet."""
	if not last_sync or not event.modified:
		return True
	return get_datetime(event.modified) > get_datetime(last_sync)


def _record_what_outlook_has(event, edited_locally, changed):
	"""Bring a Frappe-originated Event's sync state up to what the pull has just read.

	The properties the pull wrote are, by definition, what Outlook has, so they are not Frappe
	changes for the push to send back. Preserve confirmed properties outside the pull's scope.
	"""
	state = _stored_sync_state(event)
	if state is None and edited_locally:
		return
	if state is not None and not changed:
		return
	current = _sync_state_of(_event_to_graph_body(event))
	if state is None:
		state = current
	else:
		state.update({key: current[key] for key in PULLED_STATE_KEYS})
	_write_sync_state(event.name, state, event)


def _give_it_to_its_owner(event_name, user):
	"""A pulled event belongs to the person whose calendar it came from.

	Frappe stamps owner with whoever is running, and set_user_and_timestamp does it
	unconditionally on insert, so it cannot simply be assigned beforehand. The scheduled pass
	runs as Administrator, so every event pulled on a schedule was owned by Administrator —
	while the same event pulled by somebody pressing Sync Now was owned by them.

	The ownership is not cosmetic. These are created Private, and Frappe shows a private event
	to its owner, to people it is shared with, and to its participants — so an event owned by
	Administrator is invisible to the one person whose calendar it came out of. On a
	single-admin site nothing looks wrong; on the second connection the feature quietly stops
	working for everybody but the admin.
	"""
	if not user:
		return
	frappe.db.set_value("Event", event_name, "owner", user, update_modified=False)


def _is_ours(doc, series_master_id, *, include_unticked=False):
	"""A series master must belong to this calendar, this mailbox and this owner."""
	mapping = _existing_event_map(doc, [series_master_id])
	name = mapping.get(series_master_id)
	if not name or (not include_unticked and name in mapping.unticked):
		return None
	event = frappe.get_doc("Event", name, for_update=True)
	if event.custom_pulled_from_microsoft:
		return None
	if not event.repeat_this_event or event.get("custom_microsoft_series_master_id") not in (None, "", series_master_id):
		raise MsGraphError(_("The Outlook series link is ambiguous. Review the original appointment."))
	return event


# --- series this app pushed -------------------------------------------------------------
#
# Graph keeps a recurring event as one series master plus occurrences; calendarView, and so the
# delta, only ever returns the occurrences. A series this app pushed is a repeating Frappe Event
# whose custom_microsoft_event_id is that master's id, and custom_microsoft_series_master_id
# records that Graph has confirmed it is one: set when the create returns a series master, or
# filled in lazily the first time the pull sees one of its occurrences (series pushed before
# 1.2.0). Only a confirmed master is ever checked, and one Outlook no longer has is flagged
# Missing From Outlook rather than deleted (see _settle_our_series).

#: Each check needs a GET. A truncated scan cannot authorise a checkpoint.
SERIES_CHECKS_PER_RUN = 25


def _note_series_master(event, series_id):
	"""Record that ``series_id`` is a confirmed series master (see the section comment)."""
	if not _has_event_field("custom_microsoft_series_master_id"):
		return
	if not event.get("custom_microsoft_series_master_id"):
		frappe.db.set_value(
			"Event", event.name, "custom_microsoft_series_master_id", series_id, update_modified=False
		)


def _note_series_change(doc, series_id, unknown=False):
	"""Collect, on the calendar doc, which of our series this pull has to ask Graph about."""
	pending = doc.flags.series_to_check
	if pending is None:
		pending = doc.flags.series_to_check = set()
	if series_id and _is_ours(doc, series_id):
		pending.add(series_id)
	elif unknown:
		doc.flags.unknown_removals = True


def _series_exceptions(doc, master):
	"""Return only verified mirrors. An outstanding edit protects the whole series."""
	exceptions = []
	held = False
	for exception in frappe.db.get_values(
		"Event",
		filters={
			"custom_microsoft_calendar": doc.name, "custom_microsoft_series_master_id": master,
			"custom_pulled_from_microsoft": 1, "custom_sync_with_microsoft_calendar": 1,
		},
		pluck=True, for_update=True,
	):
		mirror = _locked_mirror(doc, exception, master)
		if not mirror:
			continue
		if _pending_edit(mirror):
			_mark_pending_removal(mirror)
			held = doc.flags.held_changes = True
		else:
			exceptions.append(exception)
	return None if held else exceptions


def _verified_master(doc, master, expected_name):
	"""Recheck after the lookup and before using its result to change local history."""
	binding.check_incoming(doc)
	event = _is_ours(doc, master)
	if not event or event.name != expected_name or event.custom_microsoft_series_master_id != master:
		raise MsGraphError(_("The Outlook series link changed during verification. Review the series."))
	return event


def _settle_our_series(doc, round_key=None):
	"""Flag the Frappe series whose master Outlook no longer has. Returns how many were deleted.

	Asked only when this pull brought a removal that may have been one of their occurrences. A
	GET of the master answering 404 most likely means the series was deleted in Outlook — but
	it is also what every old series answers once the connection has been re-authorised as a
	different Microsoft account, so it is not proof enough to delete somebody's Events. Such a
	series is marked Missing From Outlook, like a mirror a full read did not find, and listed by
	Run Diagnostics; it is deleted (with its mirrored occurrences) only when the admin has ticked
	Delete events missing from Outlook. A master that answers again clears the mark; anything
	else (throttling, an outage) leaves it as it is for another run.
	"""
	if not _has_event_field("custom_microsoft_series_master_id"):
		return 0
	masters = set(doc.flags.series_to_check or ())
	if doc.flags.unknown_removals:
		for row in frappe.db.get_values(
			"Event",
			filters={
				"custom_microsoft_calendar": doc.name,
				"custom_pulled_from_microsoft": 0,
				"custom_sync_with_microsoft_calendar": 1,
				"custom_microsoft_series_master_id": ["is", "set"],
			},
			fieldname=["custom_microsoft_event_id", "custom_microsoft_series_master_id"],
			as_dict=True, for_update=True, limit=SERIES_CHECKS_PER_RUN + 1,
		):
			if row.custom_microsoft_event_id != row.custom_microsoft_series_master_id:
				raise MsGraphError(_("An Outlook series refers to another master. Review the series link."))
			masters.add(row.custom_microsoft_series_master_id)
	if len(masters) > SERIES_CHECKS_PER_RUN:
		raise MsGraphError(_(
			"Too many possible Outlook series removals to verify in one read. "
			"The sync link was retained. Review the affected series."
		))
	doc.flags.series_to_check = None
	doc.flags.unknown_removals = False
	can_flag = _has_event_field("custom_microsoft_orphaned")

	missing = []
	for master in sorted(masters):
		binding.check_incoming(doc)
		event = _is_ours(doc, master)
		if not event or event.custom_microsoft_series_master_id != master:
			raise MsGraphError(_("Cannot verify the Outlook series master. Review the appointment link."))
		name = event.name
		try:
			result = graph.graph_request("GET", f"/me/events/{quote(master, safe='')}?$select=id", doc.name)
		except MsGraphNotFound:
			if round_key and event.get("custom_microsoft_seen_in_round") == round_key:
				raise MsGraphError(_(
					"A current Outlook occurrence conflicts with a missing series. The sync link was retained."
				))
			missing.append((name, master))
			continue
		if result.get("id") != master:
			raise MsGraphError(_("The Outlook series could not be verified. Review its link."))
		if can_flag:
			_verified_master(doc, master, name)
			frappe.db.set_value("Event", name, "custom_microsoft_orphaned", 0, update_modified=False)

	if not missing or not can_flag:
		return 0
	delete_missing = _delete_orphans()
	deleted = 0
	frappe.flags.in_microsoft_sync = True
	try:
		for name, master in missing:
			event = _verified_master(doc, master, name)
			if _outstanding_local_edit(event):
				_mark_pending_removal(event)
				doc.flags.held_changes = True
				continue
			frappe.db.set_value("Event", name, "custom_microsoft_orphaned", 1, update_modified=False)
			exceptions = _series_exceptions(doc, master)
			if exceptions is None or not delete_missing:
				continue
			frappe.db.savepoint("m365_orphan_series")
			try:
				for exception in exceptions:
					frappe.delete_doc("Event", exception, ignore_permissions=True)
				# Not forced, as for any Event missing from Outlook: one another record links to
				# stays, flagged.
				frappe.delete_doc("Event", name, ignore_permissions=True)
				deleted += 1
			except Exception:
				frappe.db.rollback(save_point="m365_orphan_series")
				frappe.log_error(title=f"MS Calendar: series missing from Outlook could not be deleted: {name}")
	finally:
		frappe.flags.in_microsoft_sync = False
	if deleted < len(missing):
		doc.flags.orphans_flagged = (doc.flags.orphans_flagged or 0) + len(missing) - deleted
	return deleted


def _apply(doc, values):
	"""Set values on a doc, returning True if anything actually changed."""
	changed = False
	for field, value in values.items():
		current = doc.get(field)
		if isinstance(value, str) or value is None:
			same = (current or "") == (value or "")
		elif field in ("starts_on", "ends_on"):
			same = bool(current) and get_datetime(current) == get_datetime(value)
		else:
			same = current == value
		if not same:
			doc.set(field, value)
			changed = True
	return changed


# --- push (Frappe -> Graph) ----------------------------------------------------------

IMPORTED_EDIT_GROUPS = (
	("subject",),
	("location",),
	("start", "end", "isAllDay"),
)


def _normalise_imported_properties(body, keys):
	"""Compare appointment properties using their Frappe representations."""
	result = {}

	if "subject" in keys:
		result["subject"] = body.get("subject") or "(No subject)"

	if "location" in keys:
		result["location"] = (
			(body.get("location") or {}).get("displayName") or ""
		)

	if "start" in keys:
		start, end = _ms_times(body)

		if not start or not end:
			frappe.throw(_("Cannot safely compare Outlook appointment times."))

		result.update({
			"start": get_datetime(start).isoformat(),
			"end": get_datetime(end).isoformat(),
			"isAllDay": bool(body.get("isAllDay")),
		})

	return result


def _imported_patch_body(pending, base, remote):
	"""Three-way comparison; never silently overwrite competing changes."""
	if not set(pending).issubset(base):
		frappe.throw(_("Pending Outlook edits have no verified original values."))

	body = {}
	conflicts = []

	for keys in IMPORTED_EDIT_GROUPS:
		if not any(key in pending for key in keys):
			continue

		if not all(key in pending and key in base for key in keys):
			frappe.throw(_("Incomplete pending appointment property group."))

		if not all(key in remote for key in keys):
			frappe.throw(_("Outlook did not return enough information for a safe comparison."))
		original = _normalise_imported_properties(base, keys)
		wanted = _normalise_imported_properties(pending, keys)
		current = _normalise_imported_properties(remote, keys)

		if current == wanted:
			continue

		if current != original:
			conflicts.append(
				"appointment times" if "start" in keys else keys[0]
			)
			continue

		body.update({key: pending[key] for key in keys})

	if conflicts:
		frappe.throw(
			_("Outlook edit conflict: {0}. Local changes retained; "
			  "review both versions before synchronising.").format(
				", ".join(conflicts)
			)
		)

	if body and _attempt_version_changed(base, remote):
		frappe.throw(_("Outlook changed after an unconfirmed update. Review both versions."))

	return body


def _patch_imported_event(calendar, event):
	"""Read the current pending edit and connection under the same locks as local pushes."""
	if not calendar.get("sync_edit_imported_events"):
		return False
	locked = _locked_outbound(
		calendar.name, event.name, event.custom_microsoft_event_id, binding.identity(calendar), imported=True
	)
	if not locked or not event.custom_microsoft_event_id:
		return False
	cal, current = locked
	if current.get("custom_microsoft_pending_changes") != event.get("custom_microsoft_pending_changes"):
		return False
	with graph.calendar_transaction(cal.name):
		return _send_imported_edit(cal, current)


def _check_imported_revision(event, pending):
	"""An older approval cannot send over a later edit, including one made while opted out."""
	allowed = {key for keys in IMPORTED_EDIT_GROUPS for key in keys}
	if not set(pending).issubset(allowed):
		frappe.throw(_("Unsupported pending appointment properties."))
	current = _imported_edit_base(event)
	for keys in IMPORTED_EDIT_GROUPS:
		if any(key in pending for key in keys) and (
			not all(key in pending for key in keys)
			or _normalise_imported_properties(current, keys) != _normalise_imported_properties(pending, keys)
		):
			frappe.throw(_("The appointment has changed since this edit was approved. Review it before sending."))


def _verify_patch_response(calendar, path, ms_id, result, body):
	"""A successful status and ID identify the target, not the applied values."""
	def valid(row):
		return isinstance(row, dict) and row.get("id") == ms_id and not _is_removed(row)

	if not valid(result):
		raise MsGraphError(_("Outlook did not confirm the original appointment. The edit is still pending."))
	if not body.keys() <= result.keys() or ("isOnlineMeeting" in body and not result.get("onlineMeeting")):
		result = graph.graph_request("GET", path, calendar.name, headers=UTC_PREFER)
	if not valid(result) or not body.keys() <= result.keys() or result.get("isOrganizer") is False:
		raise MsGraphError(_("Outlook did not confirm all requested changes. The edit is still pending."))
	if "isOnlineMeeting" in body and (
		result["isOnlineMeeting"] is not True or result["onlineMeetingProvider"] != body["onlineMeetingProvider"]
	):
		raise MsGraphError(_("Outlook did not confirm the requested Teams meeting."))
	if "attendees" in body:
		def recipients(row):
			return sorted((_attendee_address(a), a.get("type") or "required") for a in row["attendees"])

		if recipients(result) != recipients(body):
			raise MsGraphError(_("Outlook did not confirm the requested attendees."))
	return result


def _send_imported_edit(calendar, event):
	pending = _pending_imported_changes(event)

	if not pending:
		return False

	_check_imported_revision(event, pending)

	path = f"/me/events/{quote(event.custom_microsoft_event_id, safe='')}"

	remote = graph.graph_request(
		"GET", path, calendar.name,
		headers=UTC_PREFER,
	)

	if remote.get("id") != event.custom_microsoft_event_id:
		frappe.throw(_("Outlook returned another appointment. Review the link."))
	if remote.get("isOrganizer") is not True:
		frappe.throw(_("You are not the organiser of this Outlook appointment."))

	if _is_removed(remote):
		frappe.throw(_("This Outlook appointment has been cancelled."))

	if remote.get("seriesMasterId") or remote.get("type") != "singleInstance":
		frappe.throw(_("Editing imported recurring appointments is not supported."))

	etag = remote.get("@odata.etag")

	if not etag:
		frappe.throw(_("Microsoft did not provide an event version for a safe update."))

	base = _pending_imported_base(event)
	body = _imported_patch_body(pending, base, remote)
	if not _prepare_patch(calendar, event, base, remote, body, imported=True):
		return False

	# An identical remote edit, or a previously successful PATCH
	# whose acknowledgement was interrupted, needs no second write.
	if body:
		result = graph.graph_request(
			"PATCH", path, calendar.name, json=body, headers={"If-Match": etag},
		)
		result = _verify_patch_response(calendar, path, event.custom_microsoft_event_id, result, body)
		if result.get("seriesMasterId") or result.get("type", "singleInstance") != "singleInstance":
			frappe.throw(_("Editing imported recurring appointments is not supported."))
		for keys in IMPORTED_EDIT_GROUPS:
			if keys[0] in body and (
				_normalise_imported_properties(result, keys) != _normalise_imported_properties(body, keys)
			):
				frappe.throw(_("Outlook did not confirm the requested changes. The edit is still pending."))

	return True


def _pending_imported_filters(doc):
	return {
		"custom_microsoft_calendar": doc.name,
		"custom_pulled_from_microsoft": 1,
		"custom_sync_with_microsoft_calendar": 1,
		"custom_microsoft_event_id": ["is", "set"],
		"custom_microsoft_pending_changes": ["is", "set"],
		"custom_microsoft_orphaned": 0,
		"owner": doc.user,
	}


def _acknowledge_imported_edit(event, sent):
	"""Clear only the pending properties that were successfully sent."""
	row = frappe.get_doc("Event", event.name, for_update=True)
	calendar = frappe.get_doc("Microsoft Calendar", event.custom_microsoft_calendar, for_update=True)
	if (
		not row.custom_pulled_from_microsoft or not row.custom_sync_with_microsoft_calendar
		or row.custom_microsoft_event_id != event.custom_microsoft_event_id
		or row.custom_microsoft_calendar != event.custom_microsoft_calendar
		or row.custom_microsoft_sync_state != event.custom_microsoft_sync_state
	):
		raise MsGraphError(_("The imported Event changed before acknowledgement."))
	binding.check_event(row, calendar)

	current = json.loads(row.custom_microsoft_pending_changes or "{}")
	base = json.loads(row.custom_microsoft_pending_base or "{}")
	base.pop("attempt", None)

	for keys in IMPORTED_EDIT_GROUPS:
		if not all(key in sent for key in keys):
			continue

		if all(current.get(key) == sent[key] for key in keys):
			for key in keys:
				current.pop(key, None)
				base.pop(key, None)

		elif all(key in current for key in keys):
			# A newer local edit remains pending. The acknowledged
			# values are now its original Outlook values.
			for key in keys:
				base[key] = sent[key]

	_save_acknowledgement(event.name, {
		"custom_microsoft_pending_changes": json.dumps(current, sort_keys=True) if current else None,
		"custom_microsoft_pending_base": json.dumps(base, sort_keys=True) if current else None,
		"custom_microsoft_pending_error": "",
	})


def _push_pending_imported_events(doc):
	"""Retry durable imported appointment edits independently of last_sync."""
	if not doc.get("sync_edit_imported_events"):
		return 0

	if not _has_event_field("custom_microsoft_pending_changes"):
		return 0

	count = 0

	candidates = frappe.get_all(
		"Event", filters=_pending_imported_filters(doc), fields=["name", "custom_microsoft_event_id"]
	)
	for row in candidates:
		event = None
		try:
			locked = _locked_outbound(
				doc.name, row.name, row.custom_microsoft_event_id, binding.identity(doc), imported=True
			)
			if locked:
				cal, event = locked
				pending = _pending_imported_changes(event)
				with graph.calendar_transaction(cal.name):
					if pending and _send_imported_edit(cal, event):
						_acknowledge_imported_edit(event, pending)
						count += 1
		except MsGraphThrottled as exc:
			doc.flags.push_warning = str(exc)
			frappe.db.commit()  # nosemgrep
			break
		except Exception:
			doc.flags.push_warning = _("An imported appointment edit was held. Review the Event.")
			if event:
				_hold(event, doc.flags.push_warning)
			frappe.log_error(title=f"MS imported appointment patch failed: {row.name}")
		frappe.db.commit()  # nosemgrep

	return count


def _push_filters(doc):
	"""The Events this calendar sends to Microsoft: its own user's, and nobody else's.

	The owner is part of the filter because linking an Event to a calendar proves nothing about
	who may write to it, and the scheduled push runs as Administrator — so without it, an Event
	anyone linked to this calendar would be sent from this person's mailbox.
	"""
	return {
		"custom_sync_with_microsoft_calendar": 1,
		"custom_microsoft_calendar": doc.name,
		"custom_pulled_from_microsoft": 0,
		"custom_microsoft_pending_changes": ["is", "set"],
		"owner": doc.user,
	}


def _push(doc):
	"""Scan durable approvals. Each candidate is read again under lock before sending."""
	connection = binding.identity(doc)
	if not connection or not doc.push_to_microsoft_calendar:
		return 0

	candidates = frappe.get_all(
		"Event", filters=_push_filters(doc), fields=["name", "custom_microsoft_event_id"]
	)
	count = 0
	for row in candidates:
		try:
			if row.custom_microsoft_event_id:
				sent = _patch_in_graph(doc.name, row.name, row.custom_microsoft_event_id, connection)
			else:
				sent = _create_in_graph(doc.name, row.name, connection=connection)
			if sent:
				count += 1
		except _DraftIndexError as exc:
			doc.flags.push_warning = str(exc)
			frappe.log_error(title=f"MS creation held: {row.name}", message=str(exc))
		except MsGraphThrottled as exc:
			doc.flags.push_warning = str(exc)
			frappe.db.commit()  # nosemgrep
			return count
		except Exception:
			doc.flags.push_warning = _("A calendar change was held. Review the Event and Error Log.")
			frappe.log_error(title=f"MS event push failed: {row.name}")
		# Includes skips so the next item never inherits stale locks.
		frappe.db.commit()  # nosemgrep
	return count + _push_pending_imported_events(doc)


def _locked_outbound(calendar_name, event_name, ms_id, connection, *, imported=False, actor=None):
	"""The scan, queued arguments and previously loaded documents are only hints."""
	if not connection or not event_name:
		return None
	try:
		event = frappe.get_doc("Event", event_name, for_update=True)
	except frappe.DoesNotExistError:
		return None
	if (
		not event.get("custom_sync_with_microsoft_calendar")
		or (actor is not None and actor != event.owner)
		or event.get("custom_microsoft_calendar") != calendar_name
		or bool(event.get("custom_pulled_from_microsoft")) != imported
		or (event.get("custom_microsoft_event_id") or None) != (ms_id or None)
		or event.get("custom_microsoft_orphaned")
	):
		return None
	cal = binding.locked_calendar(calendar_name, connection, push=True)
	if not cal or event.owner != cal.user or (imported and not cal.get("sync_edit_imported_events")):
		return None
	if imported and (
		not ms_id or event.get("custom_microsoft_is_organizer") != "Yes"
		or event.get("custom_microsoft_series_master_id") or event.repeat_this_event
	):
		return None
	if ms_id:
		binding.check_event(event, cal)
		if _existing_event_map(cal, [ms_id]).get(ms_id) != event.name:
			raise MsGraphError(_("The Outlook appointment link is ambiguous. Review the Event."))
	if not frappe.db.get_value("User", event.owner, "enabled", for_update=True) or not frappe.has_permission(
		"Event", "write", doc=event, user=event.owner
	):
		return None
	return cal, event


def _still_approved(cal, event, *, imported=False, actor=None):
	"""Recheck the exact pending revision after a read and before a conditional write."""
	connection = binding.identity(cal)
	locked = _locked_outbound(
		cal.name, event.name, event.custom_microsoft_event_id, connection, imported=imported, actor=actor,
	)
	if not locked:
		return False
	_cal, current = locked
	if any(current.get(field) != event.get(field) for field in (
		"custom_microsoft_pending_changes", "custom_microsoft_pending_base", "custom_microsoft_sync_state",
	)):
		return False
	if imported:
		_check_imported_revision(current, _pending_imported_changes(current))
	else:
		_approved_body(current, connection)
	return True


def _approved_body(event, connection):
	body = _event_to_graph_body(event)
	if event.get("custom_microsoft_pending_changes") != _approval(event, connection, body):
		raise MsGraphError(_("The current Event differs from the owner's approved change. Review it before sending."))
	return body


def _attempt_version_changed(base, remote):
	return bool(
		base.get("attempt") and base["attempt"] != binding.digest(remote.get("id"), remote.get("@odata.etag"))
	)


def _prepare_patch(cal, event, base, remote, body, *, imported=False, actor=None):
	"""Record the observed version before a worker can lose the PATCH response.

	These updates run only after the Event save commits. A rollback, process
	exit or database failure after dispatch must leave the pre-write version
	available. Otherwise an Outlook edit reverting to the original value looks
	like permission to replay. The marker never advances confirmed state.
	"""
	if not _still_approved(cal, event, imported=imported, actor=actor):
		return False
	if base.get("attempt"):
		if not imported and base.get("revision") != binding.digest(event.custom_microsoft_pending_changes):
			raise MsGraphError(_("The local revision changed after an unconfirmed update. Review both versions."))
		if body and _attempt_version_changed(base, remote):
			raise MsGraphError(_("Outlook changed after an unconfirmed update. Review both versions."))
		return True
	if not body:
		return True

	base["attempt"] = binding.digest(remote["id"], remote["@odata.etag"])
	if not imported:
		base["revision"] = binding.digest(event.custom_microsoft_pending_changes)
	event.custom_microsoft_pending_base = json.dumps(base, sort_keys=True)
	frappe.db.set_value(
		"Event", event.name, "custom_microsoft_pending_base", event.custom_microsoft_pending_base,
		update_modified=False,
	)
	frappe.db.commit()  # nosemgrep
	graph.clear_token_cache(cal.name)
	# Reacquire both locks, verify the committed marker and refuse a superseded
	# approval. If-Match protects the provider side of the same interval.
	return _still_approved(cal, event, imported=imported, actor=actor)


class _DraftIndexError(MsGraphError):
	"""No creation request was made. Preserve the approval for later review."""


def _require_draft_index():
	"""Inspect on the Event writer. Its FOR UPDATE holds the metadata lock through dispatch."""
	message = _(
		"Microsoft creation held. Ask your administrator to verify MariaDB unique checks and "
		"the full single-column unique index on Event.custom_microsoft_creation_attempt. "
		"Review the pending invitation before resuming sync."
	)
	try:
		if frappe.db.db_type == "mariadb" and frappe.db.sql("SELECT @@SESSION.unique_checks")[0][0] == 1:
			# Filtering by column first could hide the rest of a composite key.
			indexes = {}
			for row in frappe.db.sql("SHOW INDEX FROM `tabEvent`", as_dict=True):
				indexes.setdefault(row["Key_name"], []).append(
					(row["Non_unique"], row["Seq_in_index"], row["Column_name"], row["Sub_part"])
				)
			if any(name and parts == [(0, 1, intent.ATTEMPT, None)] for name, parts in indexes.items()):
				return
	except Exception as exc:
		raise _DraftIndexError(message) from exc
	raise _DraftIndexError(message)


def _create_in_graph(calendar_name, event_name, live_doc=None, *, connection=None, actor=None):
	"""Only a still-unlinked, owner-approved Event can enter the POST path."""
	locked = _locked_outbound(calendar_name, event_name, None, connection, actor=actor)
	if not locked:
		if live_doc is not None:
			live_doc.custom_microsoft_event_id = frappe.db.get_value(
				"Event", event_name, "custom_microsoft_event_id", for_update=True
			)
		return False
	cal, event = locked
	if event.get("custom_microsoft_sync_state") or event.get("custom_microsoft_pending_error"):
		raise MsGraphError(_("Creation held. Review the previous Microsoft result before sending again."))
	body = _approved_body(event, connection)
	if not graph.integration_enabled():
		return False
	graph._raise_if_paused(calendar_name)
	with graph.calendar_transaction(calendar_name):
		_require_draft_index()
		attempt = event.get(intent.ATTEMPT) or None
		unconfirmed = _("Creation unconfirmed. Check the original mailbox before retrying.")
		try:
			transaction_id = intent.reserve(event, connection)
		except Exception:
			_hold(event, unconfirmed)
			raise
		try:
			_require_draft_index()
		except _DraftIndexError:
			# Only our new, definitely unsent transaction can be released.
			intent.retire(event_name, transaction_id, attempt=attempt)
			raise
		try:
			response = graph.graph_request(
				"POST", "/me/events", calendar_name, json={**body, "transactionId": transaction_id},
				raw=live_doc is not None,
			)
			created = response.json() if live_doc is not None else response
			ms_id = created.get("id") if isinstance(created, dict) else None
			if not isinstance(ms_id, str) or not ms_id.strip():
				raise MsGraphError(_("Microsoft creation could not be confirmed."))
			proof = None
			if body.get("isOnlineMeeting") and (live_doc is None or response.status_code == 201):
				from frappe_microsoft365.teams_reconciliation import creation_proof

				proof = creation_proof(event, connection, transaction_id, created)
			intent.remember(event.name, transaction_id, ms_id, attempt=attempt, proof=proof)
			if live_doc is not None and response.status_code != 201:
				raise MsGraphError(_("Microsoft creation could not be confirmed."))
			if created.get("transactionId", transaction_id) != transaction_id:
				raise MsGraphError(_("Microsoft returned an unexpected creation attempt."))
			if not _store_graph_response(
				event_name, created, calendar_name, live_doc=live_doc,
				state=_sync_state_of(body), connection=connection, transaction_id=transaction_id,
			):
				raise MsGraphError(_("Microsoft creation could not be confirmed."))
			frappe.db.after_commit.add(
				lambda: intent.retire(event_name, transaction_id, linked_id=ms_id, attempt=attempt)
			)
			if (
				live_doc is not None and created.get("transactionId") == transaction_id
				and created.get("isOrganizer") is not False and created.get("isOnlineMeeting") is not False
				and isinstance(live_doc.get("custom_teams_join_url"), str) and live_doc.custom_teams_join_url.strip()
				and ms_id == ms_id.strip() and ms_id not in (".", "..")
			):
				_undo_if_rolled_back(live_doc, event, connection, transaction_id, ms_id)
		except graph.MsGraphDisabled:
			# No request was sent or the only response was an explicit refusal.
			intent.retire(event_name, transaction_id, attempt=attempt)
			return False
		except MsGraphThrottled as exc:
			if getattr(exc, "refused", False):
				intent.retire(event_name, transaction_id, attempt=attempt)
			else:
				_hold(event, unconfirmed)
			raise
		except Exception:
			_hold(event, unconfirmed)
			raise
	return True


def _patch_in_graph(calendar_name, event_name, ms_id, connection, *, actor=None):
	"""Reconcile first, including after a timeout, worker loss or failed acknowledgement."""
	if not ms_id:
		return False
	locked = _locked_outbound(calendar_name, event_name, ms_id, connection, actor=actor)
	if not locked:
		return False
	cal, event = locked
	if not event.get("custom_microsoft_pending_changes"):
		return False
	full = _approved_body(event, connection)
	pending_base = _pending_local_base(event)
	state = _stored_sync_state(event) or pending_base.get("baseline")
	if not state:
		_hold(event, _("Update held. No confirmed Outlook baseline is available."))
		raise MsGraphError(event.custom_microsoft_pending_error)

	current = _sync_state_of(full)
	changes = _changed_properties(full, current, state)
	path = f"/me/events/{quote(ms_id, safe='')}"
	try:
		with graph.calendar_transaction(calendar_name):
			remote = graph.graph_request("GET", path, calendar_name, headers=UTC_PREFER)
			if (
				not isinstance(remote, dict) or remote.get("id") != ms_id or _is_removed(remote)
				or not remote.get("@odata.etag") or remote.get("isOrganizer") is False
			):
				raise MsGraphError(_("Cannot verify the original Outlook meeting and its version."))
			body = _reconcile_patch(changes, state, current, remote)
			if not _prepare_patch(cal, event, pending_base, remote, body, actor=actor):
				return False
			result = remote
			if body:
				result = graph.graph_request(
					"PATCH", path, calendar_name, json=body, headers={"If-Match": remote["@odata.etag"]},
				)
				result = _verify_patch_response(cal, path, ms_id, result, body)
				if _reconcile_patch(body, state, current, result):
					raise MsGraphError(_("Outlook returned different values for this update."))
			_acknowledge_patch(cal, event, result, current)
			return bool(body)
	except MsGraphThrottled:
		raise
	except Exception:
		_hold(event, _("Outlook update unconfirmed. Local changes retained. Review both versions before retrying."))
		raise


# --- what Outlook last saw (sync state) ---------------------------------------------------
#
# A push can only send "what changed" if it knows what Outlook already has. The sync state is
# that knowledge: per property a fingerprint of the value last sent to Outlook or last read from
# it, and for attendees the addresses themselves, because merging needs to know who Frappe
# removed. A missing or inconsistent baseline never authorises a whole-Event replacement.

#: The properties the push writes, in the form _sync_state_of keys them.
SYNC_STATE_KEYS = ("subject", "body", "start", "end", "isAllDay", "location", "recurrence", "attendees")

#: What the pull writes onto an Event that originated in Frappe, as sync-state keys: these come
#: from Outlook, so after a pull they are what Outlook has and are not Frappe's changes to send.
PULLED_STATE_KEYS = ("subject", "start", "end", "isAllDay", "location")


def _fingerprint(value):
	if value is None:
		return None
	return hashlib.sha1(json.dumps(value, sort_keys=True, default=str).encode()).hexdigest()[:16]


def _attendee_address(attendee):
	return ((attendee.get("emailAddress") or {}).get("address") or "").strip().lower()


def _sync_state_of(body):
	"""The sync state of a full Graph body, as _event_to_graph_body builds it."""
	state = {key: _fingerprint(body.get(key)) for key in ("subject", "body", "start", "end", "location", "recurrence")}
	state["isAllDay"] = bool(body.get("isAllDay"))
	state["attendees"] = sorted({_attendee_address(a) for a in body.get("attendees") or []} - {""})
	return state


def _stored_sync_state(event):
	"""Only confirmed properties participate in change detection."""
	state = binding.state(event)
	if state:
		state.pop("_binding", None)
	return state or None


def _write_sync_state(event_name, state, live_doc=None):
	if not _has_event_field("custom_microsoft_sync_state"):
		return
	event = live_doc or frappe.get_doc("Event", event_name)
	previous = binding.state(event) or {}
	if "_binding" in previous:
		state = {**state, "_binding": previous["_binding"]}
	raw = json.dumps(state, sort_keys=True)
	frappe.db.set_value("Event", event_name, "custom_microsoft_sync_state", raw, update_modified=False)
	if live_doc is not None:
		live_doc.set("custom_microsoft_sync_state", raw)


def _changed_properties(full, current, state):
	"""The part of ``full`` that differs from ``state``: what a PATCH has to send.

	A missing key counts as changed and must pass _reconcile_patch before it can be sent.
	Attendee membership changes are merged with the current Outlook list.
	"""
	body = {}
	for key in ("subject", "body"):
		if current[key] != state.get(key, "?"):
			body[key] = full[key]
	# Start, end and all-day travel together: Graph checks them against each other, and moving
	# a start past the old end on its own would be refused.
	if any(current[key] != state.get(key, "?") for key in ("start", "end", "isAllDay")):
		body["start"], body["end"] = full["start"], full["end"]
		body["isAllDay"] = current["isAllDay"]
	if current["location"] != state.get("location", "?"):
		body["location"] = full.get("location") or {"displayName": ""}
	# Re-sending a recurrence can reset the exceptions made to single occurrences in Outlook, so
	# it goes only when the series itself changed. Turning a series back into a one-off is not
	# something Graph does with a PATCH, so a removed recurrence is not sent at all.
	if current["recurrence"] != state.get("recurrence", "?") and full.get("recurrence"):
		body["recurrence"] = full["recurrence"]
	if current["attendees"] != state.get("attendees"):
		body["attendees"] = full.get("attendees") or []
	if full.get("isOnlineMeeting"):
		body["isOnlineMeeting"] = full["isOnlineMeeting"]
		body["onlineMeetingProvider"] = full["onlineMeetingProvider"]
	return body


def _reconcile_patch(changes, state, current, remote):
	"""Compare only locally changed groups. Never replay a PATCH over competing edits."""
	if state.get("recurrence") and not current["recurrence"]:
		raise MsGraphError(_("Removing an Outlook recurrence is not supported. Review the series."))
	body = dict(changes)
	for keys in (("subject",), ("location",), ("body",), ("recurrence",), ("start", "end", "isAllDay")):
		if keys[0] not in body:
			continue
		if any(key not in remote or key not in state for key in keys):
			raise MsGraphError(_("Outlook did not return enough information for a safe comparison."))
		observed = dict(remote)
		if "location" in keys:
			location = (remote["location"] or {}).get("displayName")
			observed["location"] = {"displayName": location} if location else None
		if "body" in keys and isinstance(remote["body"], dict):
			content = remote["body"]
			observed["body"] = {
				"contentType": (content.get("contentType") or "").upper(), "content": content.get("content"),
			}
		if "start" in keys:
			start, end = _ms_times(remote)
			if not start or not end or not isinstance(remote["isAllDay"], bool):
				raise MsGraphError(_("Cannot verify the Outlook appointment times."))
			if remote["isAllDay"]:
				observed["start"], observed["end"] = _all_day_to_ms(start, end)
			else:
				observed["start"], observed["end"] = _system_dt_to_ms(start), _system_dt_to_ms(end)
		seen = _sync_state_of(observed)
		if all(seen[key] == current[key] for key in keys):
			for key in keys:
				body.pop(key)
		elif any(seen[key] != state[key] for key in keys):
			raise MsGraphError(_("Outlook also changed {0}. Review both versions.").format(keys[0]))

	if "isOnlineMeeting" in body:
		if (remote.get("onlineMeeting") or {}).get("joinUrl"):
			body.pop("isOnlineMeeting")
			body.pop("onlineMeetingProvider", None)
		elif remote.get("isOnlineMeeting") is not False:
			raise MsGraphError(_("Cannot verify whether a Teams meeting already exists."))
	if "attendees" in body:
		merged = _merged_attendees(remote, body["attendees"], state)
		if merged is None:
			body.pop("attendees")
		else:
			body["attendees"] = merged
	return body


def _merged_attendees(remote, wanted, state):
	"""Apply only local membership deltas to the Outlook list read with this ETag."""
	if not isinstance(remote.get("attendees"), list) or not isinstance(state.get("attendees"), list):
		raise MsGraphError(_("Cannot verify the Outlook attendee list."))
	previous = set(state["attendees"])
	removed = previous - {_attendee_address(a) for a in wanted}
	in_outlook = remote["attendees"]
	merged = []
	seen = set()
	for attendee in in_outlook:
		address = _attendee_address(attendee)
		if not address or address in seen:
			raise MsGraphError(_("Review the ambiguous Outlook attendee list."))
		seen.add(address)
		if address not in removed:
			merged.append({"emailAddress": attendee["emailAddress"], "type": attendee.get("type") or "required"})
	# Someone removed in Outlook must not be re-invited by a different local addition.
	added = [a for a in wanted if _attendee_address(a) not in seen | previous]
	if not added and len(merged) == len(in_outlook):
		return None
	return merged + added


def _email_fields(doctype):
	"""Data fields on a doctype declared as an Email, in field order.

	Resolved by fieldtype rather than from a hardcoded doctype list: an Event participant
	is a Dynamic Link and can point at anything — Contact, Lead, Employee, something from
	an app this one has never heard of — and a fixed list would quietly stop resolving the
	moment somebody links a doctype that is not on it.
	"""
	try:
		meta = frappe.get_meta(doctype)
	except Exception:
		return []
	return [f.fieldname for f in meta.fields if f.fieldtype == "Data" and (f.options or "") == "Email"]


def _participant_email(participant):
	"""Resolve one Event Participants row to an email address, or None.

	The row has its own ``email`` column, but Frappe only fills it in for links it can
	resolve to a Contact, rows written by other apps routinely leave it blank, and older
	Frappe does not populate it at all — so the referenced document is the fallback.
	"""
	email = (participant.get("email") or "").strip()
	if email:
		return email

	doctype = participant.get("reference_doctype")
	docname = participant.get("reference_docname")
	if not doctype or not docname:
		return None

	# A Frappe User is named by its email address, so the link itself is the answer.
	if doctype == "User":
		return (frappe.db.get_value("User", docname, "email") or docname or "").strip() or None

	fields = _email_fields(doctype)
	if not fields:
		return None
	row = frappe.db.get_value(doctype, docname, fields, as_dict=True) or {}
	for fieldname in fields:
		value = (row.get(fieldname) or "").strip()
		if value:
			return value
	return None


def _participant_name(participant):
	"""A display name for an attendee. Graph treats emailAddress.name as optional."""
	doctype = participant.get("reference_doctype")
	docname = participant.get("reference_docname")
	if not doctype or not docname:
		return None
	if doctype == "User":
		return frappe.db.get_value("User", docname, "full_name") or None
	try:
		title_field = frappe.get_meta(doctype).get_title_field()
	except Exception:
		return None
	if not title_field or title_field == "name":
		return docname
	return frappe.db.get_value(doctype, docname, title_field) or docname


def _graph_attendees(event):
	"""Frappe's Event Participants as Graph attendees, skipping any that cannot be addressed."""
	attendees = []
	seen = set()
	for participant in event.get("event_participants") or []:
		email = _participant_email(participant)
		if not email:
			# Graph rejects an attendee with no address, and guessing one would send a real
			# invitation to the wrong person. An unresolvable participant is left out.
			continue
		key = email.lower()
		if key in seen:
			# Two participant rows can point at different records with the same address
			# (a Contact and the User behind it); Outlook would show the person twice.
			continue
		seen.add(key)
		entry = {"emailAddress": {"address": email}, "type": "required"}
		name = _participant_name(participant)
		if name and name != email:
			entry["emailAddress"]["name"] = name
		attendees.append(entry)
	return attendees


def _end_after_start(starts_on, ends_on):
	"""Graph rejects an event whose end is not after its start, with ErrorPropertyValidationFailure.

	Frappe does not enforce the ordering, and its Event form pre-fills both from "now", so a
	record saved without touching the times can end a few seconds before it starts. Rather
	than fail the push over that, fall back to a half hour from the start, which is what an
	empty end already does.
	"""
	ends_on = get_datetime(ends_on) if ends_on else None
	if ends_on and ends_on > starts_on:
		return ends_on
	return add_to_date(starts_on, minutes=30)


#: Frappe's repeat_on -> Graph's recurrence pattern. Quarterly and Half Yearly have no Graph
#: equivalent and are expressed as an absoluteMonthly pattern with a wider interval, which is
#: what they are.
REPEAT_PATTERNS = {
	"Daily": ("daily", 1),
	"Weekly": ("weekly", 1),
	"Monthly": ("absoluteMonthly", 1),
	"Quarterly": ("absoluteMonthly", 3),
	"Half Yearly": ("absoluteMonthly", 6),
	"Yearly": ("absoluteYearly", 1),
}

WEEKDAYS = ("monday", "tuesday", "wednesday", "thursday", "friday", "saturday", "sunday")


def _recurrence(event):
	"""A Frappe repeating Event as a Graph recurrence, or None when it does not repeat.

	Graph wants the pattern (how often) and the range (until when) separately, and it validates
	them against the event's own start — a weekly series whose daysOfWeek does not include the
	start day is rejected outright, so the start day is always included.
	"""
	if not getattr(event, "repeat_this_event", 0):
		return None

	mapped = REPEAT_PATTERNS.get(getattr(event, "repeat_on", None))
	if not mapped:
		# An unmapped frequency is better sent as a single event than as a wrong series: a
		# wrong recurrence writes itself across somebody's real calendar for months.
		return None

	kind, interval = mapped
	starts_on = get_datetime(event.starts_on)
	pattern = {"type": kind, "interval": interval}

	if kind == "weekly":
		days = [day for day in WEEKDAYS if getattr(event, day, 0)]
		# Graph rejects a weekly series that does not repeat on its own start day.
		start_day = WEEKDAYS[starts_on.weekday()]
		if start_day not in days:
			days.append(start_day)
		pattern["daysOfWeek"] = days
	elif kind == "absoluteMonthly":
		pattern["dayOfMonth"] = starts_on.day
	elif kind == "absoluteYearly":
		pattern["dayOfMonth"] = starts_on.day
		pattern["month"] = starts_on.month

	range_ = {"type": "noEnd", "startDate": starts_on.strftime("%Y-%m-%d")}
	if getattr(event, "repeat_till", None):
		range_ = {
			"type": "endDate",
			"startDate": starts_on.strftime("%Y-%m-%d"),
			"endDate": get_datetime(event.repeat_till).strftime("%Y-%m-%d"),
		}
	range_["recurrenceTimeZone"] = get_system_timezone()

	return {"pattern": pattern, "range": range_}


def _event_to_graph_body(event):
	starts_on = get_datetime(event.starts_on)
	body = {
		"subject": event.subject or "(No subject)",
		"body": {"contentType": "HTML", "content": event.description or ""},
	}
	if getattr(event, "all_day", 0):
		body["start"], body["end"] = _all_day_to_ms(starts_on, event.ends_on)
		body["isAllDay"] = True
	else:
		body["start"] = _system_dt_to_ms(starts_on)
		body["end"] = _system_dt_to_ms(_end_after_start(starts_on, event.ends_on))
	if getattr(event, "location", None):
		body["location"] = {"displayName": event.location}

	# Sent only while the event does not yet have a meeting — never again afterwards.
	#
	# Microsoft treats isOnlineMeeting on a PATCH as "make one", not "keep one": it mints a
	# fresh Teams meeting and throws the old one away, with a new join URL and a new online
	# meeting id. Re-asserting it on every save therefore did two silent kinds of damage —
	# everybody holding the invitation's join link was left with a dead one, and the meeting
	# that was actually held, with its transcript and its recording, was orphaned where nothing
	# could find it again. Observed on a real meeting: three saves, three different meetings,
	# and a recording sitting in Teams that Graph could not match to any of them.
	#
	# The condition is the join URL rather than the tickbox, because that is the thing that
	# answers "does a meeting already exist" — true on create, true when somebody ticks the box
	# on an event Outlook already knows about, false on every ordinary edit thereafter.
	# Microsoft does not support turning an online meeting back into a plain event either, so
	# there is nothing to send in the other direction.
	if getattr(event, "custom_add_teams_meeting", 0) and not getattr(event, "custom_teams_join_url", None):
		body["isOnlineMeeting"] = True
		body["onlineMeetingProvider"] = "teamsForBusiness"

	# Only sent when at least one participant resolved to an address. Graph reads an empty
	# attendees array as "remove everyone", and "this Event has no participants in Frappe"
	# is indistinguishable from "its attendees were added in Outlook", so sending [] would
	# quietly uninvite people nobody asked to uninvite.
	attendees = _graph_attendees(event)
	if attendees:
		body["attendees"] = attendees

	# A repeating Frappe Event used to reach Outlook as a single one-off: the series was simply
	# dropped, with nothing to say so. Sent only when it maps to something Graph understands.
	recurrence = _recurrence(event)
	if recurrence:
		body["recurrence"] = recurrence

	return body


def _graph_links(response):
	values = {"custom_microsoft_event_id": response["id"]}
	join_url = (response.get("onlineMeeting") or {}).get("joinUrl")
	if join_url:
		values.update(custom_teams_join_url=join_url, custom_add_teams_meeting=1)
	if response.get("webLink"):
		values["custom_microsoft_web_link"] = response["webLink"]
	return values


def _confirmed_values(state, connection, ms_id):
	return {
		"custom_microsoft_sync_state": json.dumps(
			{**state, "_binding": binding.digest(connection, ms_id, False)}, sort_keys=True
		),
		"custom_microsoft_pending_changes": None,
		"custom_microsoft_pending_base": None,
		"custom_microsoft_pending_error": "",
	}


def _save_acknowledgement(event_name, values):
	"""Make the links, confirmed state and acknowledgement one verified local write."""
	frappe.db.savepoint("m365_ack")
	try:
		frappe.db.set_value("Event", event_name, values, update_modified=False)
		stored = frappe.db.get_value("Event", event_name, list(values), as_dict=True, for_update=True)
		if not stored or any(stored.get(key) != value for key, value in values.items()):
			raise MsGraphError(_("The Microsoft acknowledgement did not round-trip."))
	except Exception:
		frappe.db.rollback(save_point="m365_ack")
		raise


def _acknowledge_patch(calendar, event, result, current):
	"""A PATCH can only acknowledge its original meeting. It has no compensation path."""
	ms_id = event.custom_microsoft_event_id
	if not isinstance(result, dict) or result.get("id") != ms_id or _is_removed(result):
		raise MsGraphError(_("Microsoft did not confirm the original appointment."))
	values = _graph_links(result)
	if _wants_new_teams_meeting(event) and not values.get("custom_teams_join_url"):
		raise MsGraphError(_("The Teams link has not yet been confirmed."))
	values.update(_confirmed_values(current, binding.identity(calendar), ms_id))
	_save_acknowledgement(event.name, values)


def _store_graph_response(
	event_name, created, calendar_name, live_doc=None, *, state, connection, transaction_id=None,
):
	"""Link a new POST only. Never replace or compensate an existing meeting."""
	ms_id = created.get("id")
	if not isinstance(ms_id, str) or not ms_id.strip() or _is_removed(created):
		return False
	locked = _locked_outbound(calendar_name, event_name, None, connection)
	if not locked:
		return False
	cal, event = locked
	if event.get("custom_microsoft_sync_state") or _existing_event_map(cal, [ms_id]):
		return False
	if _sync_state_of(_approved_body(event, connection)) != state:
		return False
	values = _graph_links(created)
	values.update(_confirmed_values(state, connection, ms_id))
	if created.get("type") == "seriesMaster":
		values["custom_microsoft_series_master_id"] = ms_id
	try:
		_save_acknowledgement(event_name, values)
	except Exception:
		frappe.log_error(title=f"MS event link could not be stored: {event_name}")
		# A reserved creation has durable recovery evidence. Preserve it and
		# the appointment for review. Only unreserved responses need cleanup.
		if not transaction_id:
			_undo_orphaned_graph_event(cal, ms_id, event_name)
		return False
	if live_doc is not None:
		live_doc.update(values)
	return True


def _has_surviving_link(calendar, ms_id):
	"""Lock every claim before DELETE, including independently connected copies.

	/me/events/{id} addresses a mailbox. Two connections to it can have different
	names and generations. Even conflicting provider calendar IDs are ambiguous
	because the DELETE does not specify a calendar. Only a proven different
	mailbox can be excluded.
	"""
	for row in _scoped_event_query(None, [ms_id]).run(as_dict=True):
		name = row.custom_microsoft_calendar
		if not name or name == calendar.name or row.custom_microsoft_event_id != ms_id:
			return True
		try:
			other = frappe.get_doc("Microsoft Calendar", name, for_update=True)
		except frappe.DoesNotExistError:
			return True
		if not binding.matches(row, other):
			return True
		if other.microsoft_account_id.strip().lower() == calendar.microsoft_account_id.strip().lower():
			return True
	return False


def _undo_orphaned_graph_event(calendar, ms_id, event_name):
	"""Compensate a proven new POST only if no surviving link claims it."""
	try:
		if not binding.locked_calendar(calendar.name, binding.identity(calendar), push=True):
			return
		if _has_surviving_link(calendar, ms_id):
			return
		graph.graph_request("DELETE", f"/me/events/{quote(ms_id, safe='')}", calendar.name)
	except Exception:
		frappe.log_error(title=f"MS orphaned event could not be removed: {event_name}")


# --- whose calendar is it? -------------------------------------------------------------

def _calendar_user(calendar_name):
	"""The Frappe user a Microsoft Calendar belongs to, or None.

	Read from the database rather than the document cache: this answers a permission question,
	and a cached copy can lag a change of user by the rest of the request.
	"""
	if not calendar_name:
		return None
	return frappe.db.get_value("Microsoft Calendar", calendar_name, "user")


def _event_owner(doc):
	"""Who the Event belongs to, as stored — not whatever owner a client sent with the save.

	On insert Frappe stamps the owner itself, so the value on the document is trustworthy. On
	an update the document carries whatever the request sent, so the stored owner is used.
	"""
	before = doc.get_doc_before_save() if hasattr(doc, "get_doc_before_save") else None
	return (before.owner if before else None) or doc.owner


def _is_owners_calendar(owner, calendar_name):
	"""True when ``calendar_name`` is the Microsoft Calendar of ``owner``.

	An Event is only ever written to its owner's own mailbox. There is no exception for System
	Managers: they can repair, re-authorise or disconnect any connection, but sending an Event
	from somebody else's mailbox — with invitations going out in that person's name — is not
	something any role is allowed to do.
	"""
	user = _calendar_user(calendar_name)
	return bool(owner) and bool(user) and owner == user


# --- doc_events (single Frappe Event lifecycle -> Graph) -----------------------------

def _imported_edit_changes(before, event):
	"""Only capture explicitly changed, supported appointment properties."""
	old = _event_to_graph_body(before)
	new = _event_to_graph_body(event)

	changes = {}

	if old["subject"] != new["subject"]:
		changes["subject"] = new["subject"]

	if old.get("location") != new.get("location"):
		changes["location"] = new.get("location") or {"displayName": ""}

	if any(old.get(key) != new.get(key) for key in ("start", "end", "isAllDay")):
		changes.update({
			"start": new["start"],
			"end": new["end"],
			"isAllDay": bool(new.get("isAllDay")),
		})

	return changes


def _pending_imported_changes(event):
	raw = event.get("custom_microsoft_pending_changes")
	if not raw:
		return {}

	value = json.loads(raw)
	if not isinstance(value, dict):
		frappe.throw(_("Invalid pending Microsoft calendar changes."))

	return value


def _pending_imported_base(event):
	"""Original property values retained until a pending edit is acknowledged."""
	raw = event.get("custom_microsoft_pending_base")
	if not raw:
		return {}

	value = json.loads(raw)
	if not isinstance(value, dict):
		frappe.throw(_("Invalid pending Microsoft calendar baseline."))

	return value


def _imported_edit_base(event):
	"""Supported properties using the existing Graph conversion rules."""
	body = _event_to_graph_body(event)

	return {
		"subject": body["subject"],
		"location": body.get("location") or {"displayName": ""},
		"start": body["start"],
		"end": body["end"],
		"isAllDay": bool(body.get("isAllDay")),
	}


def _capture_imported_edit(doc):
	"""Persist local edits in the same transaction as the Event save."""
	if not doc.get("custom_pulled_from_microsoft"):
		return
	if not doc.get("custom_sync_with_microsoft_calendar"):
		return
	if not _has_event_field("custom_microsoft_pending_changes"):
		return

	before = doc.get_doc_before_save()
	if not before:
		return

	if before.get("custom_pulled_from_microsoft"):
		if before.get("custom_microsoft_calendar") != doc.get("custom_microsoft_calendar"):
			frappe.throw(_("An imported appointment cannot be moved to another Microsoft calendar."))

	changes = _imported_edit_changes(before, doc)
	if not changes:
		return

	calendar_name = doc.get("custom_microsoft_calendar")
	if not calendar_name:
		return

	cal = frappe.get_doc("Microsoft Calendar", calendar_name)

	if not cal.get("sync_edit_imported_events"):
		return
	if not cal.push_to_microsoft_calendar:
		return

	if before.custom_microsoft_calendar != calendar_name:
		frappe.throw(_("An imported appointment cannot be moved to another Microsoft calendar."))

	if not _is_owners_calendar(_event_owner(doc), calendar_name):
		frappe.throw(_("This is not your Microsoft calendar."), frappe.PermissionError)

	if frappe.session.user != _event_owner(doc):
		frappe.throw(_("Only the appointment owner may send imported edits to Outlook."), frappe.PermissionError)

	binding.check_event(before, cal)
	if doc.get("custom_microsoft_is_organizer") != "Yes":
		frappe.throw(_("Outlook has not confirmed that you organise this appointment."))

	if doc.get("custom_microsoft_series_master_id") or doc.repeat_this_event:
		frappe.throw(_("Editing imported recurring appointments is not yet supported."))

	if not doc.get("custom_microsoft_event_id"):
		frappe.throw(_("The original Microsoft event ID is missing."))

	if doc.get("custom_microsoft_orphaned"):
		frappe.throw(_("This appointment is marked as missing from Outlook."))

	pending = _pending_imported_changes(doc)
	base = _pending_imported_base(doc)
	original = _imported_edit_base(before)

	# Never invent a baseline for legacy pending edits.
	if not set(pending).issubset(base):
		frappe.throw(_("Existing pending edits have no verified baseline."))

	# Preserve the first original value across repeated local saves.
	for key in changes:
		if key not in pending:
			base[key] = original[key]

	pending.update(changes)

	doc.custom_microsoft_pending_base = json.dumps(
		base, sort_keys=True
	)

	doc.custom_microsoft_pending_changes = json.dumps(
		pending, sort_keys=True
	)
	doc.custom_microsoft_pending_error = ""


def _connected_change(doc, before):
	"""Fields consumed by the outbound mapper and the user's choice to connect."""
	if not before:
		return True
	for field in (
		"custom_microsoft_calendar", "custom_sync_with_microsoft_calendar", "custom_add_teams_meeting",
		"subject", "description", "location", "starts_on", "ends_on", "all_day",
		"repeat_this_event", "repeat_on", "repeat_till", *WEEKDAYS,
	):
		if (doc.get(field) or before.get(field)) and doc.has_value_changed(field):
			return True

	def participants(event):
		return [
			(row.reference_doctype, row.reference_docname, row.get("email") or "")
			for row in event.get("event_participants") or []
		]

	return participants(doc) != participants(before)


@frappe.whitelist(methods=["POST"])
def prepare_teams_draft(draft: str, calendar_name: str):
	"""Issue evidence for this unsaved Desk Event, never authority to dispatch."""
	frappe.has_permission("Event", "create", throw=True)
	return intent.prepare(draft, calendar_name)


def validate_teams_draft(doc, method=None):
	"""Serialise simultaneous submissions before either can contend for an Event number."""
	if not frappe.flags.in_microsoft_sync:
		intent.validate_draft(doc)


def guard_event_binding(doc, method=None):
	"""Run before even an ignore_validate save can clear a link or change the sender."""
	if frappe.flags.in_microsoft_sync:
		return
	before = doc.get_doc_before_save()
	if not before and any(doc.get(field) for field in (
		"custom_microsoft_event_id", "custom_pulled_from_microsoft", "custom_microsoft_sync_state",
		"custom_microsoft_pending_changes", "custom_microsoft_pending_base",
	)):
		frappe.throw(_("Only Microsoft synchronisation can assign an Outlook appointment link."))
	_keep_server_managed_fields(doc)
	if not before:
		if doc.get("custom_sync_with_microsoft_calendar"):
			if doc.get("custom_add_teams_meeting") and doc.get(intent.ATTEMPT) != intent.draft_key(doc.get("localname")):
				frappe.throw(_("This Teams draft could not be verified. Check the original mailbox."))
			if doc.owner != frappe.session.user:
				frappe.throw(_("Only the Event owner can connect this appointment."), frappe.PermissionError)
			_validate_calendar_owner(doc)
		return

	old_calendar = before.get("custom_microsoft_calendar")
	linked = (
		before.get("custom_microsoft_event_id") or before.get("custom_pulled_from_microsoft")
		or before.get("custom_microsoft_sync_state")
	)
	if linked and old_calendar != doc.get("custom_microsoft_calendar"):
		frappe.throw(
			_("This meeting is already linked to Outlook. Keep the original Microsoft Calendar. "
			  "To stop synchronising, untick Sync with Microsoft Calendar without changing the calendar."),
			title=_("Moving a linked meeting is not supported"),
		)
	if linked and not old_calendar and doc.get("custom_sync_with_microsoft_calendar"):
		frappe.throw(_("A detached historical appointment cannot be reconnected to Microsoft."))

	if not (linked or before.get("custom_sync_with_microsoft_calendar") or doc.get("custom_sync_with_microsoft_calendar")):
		return
	if doc.owner != before.owner or (
		frappe.session.user != before.owner and _connected_change(doc, before)
	):
		frappe.throw(
			_("Only the Event owner can change Outlook meeting details, participants or sync settings. "
			  "You can still edit local fields."),
			frappe.PermissionError,
			title=_("Meeting owner's permission required"),
		)
	if doc.get("custom_sync_with_microsoft_calendar"):
		_validate_calendar_owner(doc)
		if before.get(intent.ATTEMPT) and not linked and before.get("custom_microsoft_pending_changes"):
			# An initial save can commit while dispatch is paused. Never transfer
			# that draft to a replacement mailbox before its first POST.
			previous = frappe.parse_json(before.custom_microsoft_pending_changes)
			cal = frappe.get_doc("Microsoft Calendar", doc.custom_microsoft_calendar, for_update=True)
			if not isinstance(previous, dict) or previous.get("connection") != binding.identity(cal):
				frappe.throw(_("This Teams draft belongs to the original Microsoft Calendar. Check that mailbox."))


def event_validate(doc, method=None):
	"""Refuse a time range Microsoft will reject, while the person can still fix it.

	Frappe does not enforce that an Event ends after it starts, and its form pre-fills both
	from the current moment, so an event saved without touching the times can end seconds
	before it begins. Graph answers ErrorPropertyValidationFailure, by which point the save
	has succeeded and the failure is buried in the Error Log.

	Only events actually bound for Microsoft are checked: this app has no business dictating
	what an unrelated Event may contain.
	"""
	# Never applied to data arriving FROM Microsoft. Outlook is authoritative during a pull,
	# and refusing what it sends would stall the sync on a record we cannot fix from here.
	# This is a guard on what a person types into Frappe, nothing else.
	if frappe.flags.in_microsoft_sync:
		return
	if not getattr(doc, "custom_sync_with_microsoft_calendar", 0):
		return

	_capture_imported_edit(doc)

	if not doc.starts_on or not doc.ends_on:
		return

	if get_datetime(doc.ends_on) <= get_datetime(doc.starts_on):
		frappe.throw(
			_("This event ends before it starts, and Microsoft will not accept it. Set an end time after {0}.").format(
				frappe.utils.format_datetime(doc.starts_on)
			),
			title=_("Check the times"),
		)


#: Event fields only the sync writes. The form shows them read-only, but Frappe does not enforce
#: read_only on a save, and a form opened before the sync filled them in sends them back empty.
EVENT_SERVER_MANAGED_FIELDS = (
	intent.ATTEMPT,
	"custom_microsoft_is_organizer",
	"custom_microsoft_pending_changes",
	"custom_microsoft_pending_base",
	"custom_microsoft_pending_error",
	"custom_microsoft_event_id",
	"custom_pulled_from_microsoft",
	"custom_teams_join_url",
	"custom_microsoft_web_link",
	"custom_microsoft_online_meeting_id",
	"custom_microsoft_sync_state",
	"custom_microsoft_series_master_id",
	"custom_microsoft_seen_in_round",
	"custom_microsoft_orphaned",
)


def _keep_server_managed_fields(doc):
	"""Put the link to Microsoft back to what is stored, whatever the save carried.

	Creating an event in Outlook mostly happens just after the save that asked for it, so the
	form that made the save does not have the id yet. Its next save sent the id back empty; the
	link was gone, and the following push created the meeting in Outlook a second time. Restored
	rather than refused, as with the calendar's own sync state: a stale form is no reason to fail
	a save. A new Event keeps what it was created with.
	"""
	if doc.is_new():
		return
	before = doc.get_doc_before_save() if hasattr(doc, "get_doc_before_save") else None
	if not before:
		return
	meta = frappe.get_meta("Event")
	for fieldname in EVENT_SERVER_MANAGED_FIELDS:
		if meta.has_field(fieldname):
			doc.set(fieldname, before.get(fieldname))


def _validate_calendar_owner(doc):
	"""Refuse to link an Event to a Microsoft calendar that is not its owner's.

	Frappe's Link check only proves the calendar exists, not that the person saving may write to
	it; and Microsoft Calendar names are whatever their owners typed, so they are easy to guess.
	Without this, anybody could have an Event created in a colleague's Outlook — invitations and
	all, in the colleague's name.

	Mirrors pulled from Microsoft are left alone: saving one never sends anything, and they
	belong to the calendar's own user already.
	"""
	calendar_name = getattr(doc, "custom_microsoft_calendar", None)
	if not calendar_name or getattr(doc, "custom_pulled_from_microsoft", 0):
		return
	if _is_owners_calendar(_event_owner(doc), calendar_name):
		return
	frappe.throw(
		_(
			"The Microsoft Calendar {0} does not belong to the owner of this event. An event can "
			"only be synced with its owner's own Microsoft calendar."
		).format(frappe.bold(calendar_name)),
		frappe.PermissionError,
		title=_("Not your Microsoft Calendar"),
	)


def _approval(event, connection, body):
	"""An owner authorised these exact outbound values on this connection.

	For local Events the existing pending field stores only a digest, never a
	second copy of the invitation. Imported appointments keep their own format.
	"""
	approval = {
		"connection": connection,
		"revision": binding.digest(event.name, event.owner, event.custom_microsoft_event_id, body),
	}
	if event.get(intent.ATTEMPT) and not event.get("custom_microsoft_event_id"):
		approval["attempt"] = event.get(intent.ATTEMPT)
	return json.dumps(approval, sort_keys=True)


def _pending_local_base(event):
	"""A legacy comparison or an uncertain PATCH version is never a confirmed sync."""
	try:
		base = json.loads(event.get("custom_microsoft_pending_base") or "{}")
	except (TypeError, ValueError):
		base = None
	if not isinstance(base, dict) or set(base) - {"baseline", "attempt", "revision"}:
		raise MsGraphError(_("Invalid pending Outlook comparison. Review the Event."))
	return base


def _hold(event, message):
	# A failure while re-locking must not attach an old diagnostic to a
	# replacement link or a later user's revision.
	fields = [
		"owner", "custom_microsoft_calendar", "custom_microsoft_event_id",
		"custom_microsoft_pending_changes", "custom_pulled_from_microsoft",
	]
	current = frappe.db.get_value("Event", event.name, fields, for_update=True, as_dict=True)
	if current and all(current.get(field) == event.get(field) for field in fields):
		frappe.db.set_value("Event", event.name, "custom_microsoft_pending_error", message, update_modified=False)
		event.custom_microsoft_pending_error = message


def event_on_update(doc, method=None):
	"""Record the approved revision with the Event, even if the queue or calendar is paused."""
	if frappe.flags.in_microsoft_sync:
		return
	if doc.flags.in_insert and doc.get(intent.ATTEMPT):
		# The unique INSERT may have waited for another save that reserved
		# independently and then rolled back. Recheck while we own the key,
		# before even a local-only save can commit or an approval can be made.
		intent.check_unreserved(doc.get(intent.ATTEMPT))
	if (
		not doc.get("custom_sync_with_microsoft_calendar")
		or not doc.get("custom_microsoft_calendar") or doc.get("custom_pulled_from_microsoft")
	):
		return
	owner = _event_owner(doc)
	if owner != frappe.session.user or owner != doc.owner or not _connected_change(doc, doc.get_doc_before_save()):
		return

	cal = frappe.get_doc("Microsoft Calendar", doc.custom_microsoft_calendar)
	if owner != cal.user:
		return
	connection = binding.identity(cal)
	ms_id = doc.get("custom_microsoft_event_id")
	if not connection or (ms_id and not binding.matches(doc, cal)):
		_hold(doc, _("Sync held. Verify the original Microsoft account and appointment link."))
		return
	if ms_id:
		_remember_state_before_this_edit(doc, cal)
	# Read the saved child rows too. Event.before_save fills in participant addresses.
	saved = frappe.get_doc("Event", doc.name, for_update=True)
	approval = _approval(saved, connection, _event_to_graph_body(saved))
	values = {"custom_microsoft_pending_changes": approval}
	if not ms_id and not saved.get("custom_microsoft_pending_changes"):
		# No previous approved POST. An owner can now connect an Event which
		# was saved before the mailbox was verified.
		values["custom_microsoft_pending_error"] = ""
	doc.update(values)
	frappe.db.set_value("Event", doc.name, values, update_modified=False)
	if not (cal.enabled and cal.authorized and cal.push_to_microsoft_calendar):
		return

	try:
		if not ms_id and _wants_new_teams_meeting(doc):
			_create_in_graph(cal.name, doc.name, connection=connection, live_doc=doc, actor=owner)
			return
		operation = "patch" if ms_id else "create"
		_queue_or_do_it_after_commit(
			f"frappe_microsoft365.microsoft_calendar_sync.{operation}_event_in_graph",
			queue="short", job_id=f"m365-event-{operation}-{doc.name}-{connection[:16]}",
			event_name=doc.name, calendar_name=cal.name, event_owner=owner,
			connection=connection, ms_event_id=ms_id,
		)
	except _DraftIndexError as exc:
		frappe.log_error(title=f"MS creation held: {doc.name}", message=str(exc))
		frappe.msgprint(str(exc), indicator="orange")
	except Exception:
		frappe.log_error(title=f"MS Event on_update sync failed: {doc.name}")
		if doc.get(intent.ATTEMPT) and not ms_id:
			doc.custom_microsoft_pending_error = frappe.db.get_value(
				"Event", doc.name, "custom_microsoft_pending_error"
			)
			frappe.msgprint(
				_("Teams creation could not be confirmed. Check the original mailbox before retrying."),
				indicator="orange",
			)


def _remember_state_before_this_edit(doc, cal):
	"""Keep a legacy comparison pending until Outlook confirms the update.

	Only use a pre-edit version covered by the last completed sync. The worker
	must still compare the affected properties against a fresh Outlook read.
	"""
	if _stored_sync_state(doc) is not None or doc.get("custom_microsoft_pending_base"):
		return
	before = doc.get_doc_before_save()
	if not before or _edited_since(before, cal.last_sync):
		return
	baseline = _sync_state_of(_event_to_graph_body(before))
	doc.custom_microsoft_pending_base = json.dumps({"baseline": baseline}, sort_keys=True)
	frappe.db.set_value(
		"Event", doc.name, "custom_microsoft_pending_base", doc.custom_microsoft_pending_base,
		update_modified=False,
	)


def _wants_new_teams_meeting(doc):
	"""True when this save asks Microsoft for a Teams meeting that does not exist yet."""
	return bool(getattr(doc, "custom_add_teams_meeting", 0)) and not getattr(doc, "custom_teams_join_url", None)


def _undo_if_rolled_back(live_doc, event, connection, transaction_id, ms_id):
	"""Only an absent insert or the exact pre-edit local revision proves rollback."""
	before = live_doc.get_doc_before_save()
	if live_doc.flags.in_insert:
		if before or not event.get(intent.ATTEMPT):
			return
		original = None
	else:
		# Frappe read this revision FOR UPDATE before applying the owner's edit.
		# A Desk reference identifies the draft even on a prior local-only save.
		if (
			not before or not before.creation or not before.modified or before.name != event.name
			or before.owner != event.owner or before.creation != event.creation
			or before.get(intent.ATTEMPT) != event.get(intent.ATTEMPT)
			or before.get("custom_sync_with_microsoft_calendar")
			or any(before.get(field) for field in (
				"custom_microsoft_event_id", "custom_pulled_from_microsoft", "custom_microsoft_sync_state",
				"custom_microsoft_pending_changes", "custom_teams_join_url", "custom_microsoft_orphaned",
			))
		):
			return
		fields = [
			"name", "owner", "creation", "modified", "custom_microsoft_calendar",
			"custom_sync_with_microsoft_calendar", "custom_add_teams_meeting",
		]
		fields.extend(field for field in EVENT_SERVER_MANAGED_FIELDS if before.meta.has_field(field))
		original = {field: before.get(field) for field in fields}

	def cancel():
		return delete_event_in_graph(
			event.custom_microsoft_calendar, ms_id, event.owner, connection, event.name, rollback_cleanup=True,
		)

	checked = False

	def undo_unless_kept():
		# Savepoint rollback leaves commit callbacks in place. Never retry an
		# ambiguous cancellation, even if the same callback is delivered twice.
		nonlocal checked
		if checked:
			return
		checked = True
		current = frappe.db.get_value(
			"Event", event.name, list(original) if original else ["name"], as_dict=True, for_update=True,
		)
		if current == original:
			intent.compensate(event, connection, transaction_id, ms_id, cancel)

	frappe.db.after_rollback.add(undo_unless_kept)
	frappe.db.after_commit.add(undo_unless_kept)


def _run_event_job(event_name, calendar_name, event_owner, connection, ms_event_id=None):
	"""Legacy work without proof of the original connection cannot authorise a send."""
	if not connection or not calendar_name or not event_owner or frappe.session.user != event_owner:
		frappe.log_error(title="Microsoft calendar job held", message=_("Cannot verify the original owner and mailbox."))
		return False
	previous = frappe.flags.in_microsoft_sync
	frappe.flags.in_microsoft_sync = True
	try:
		if ms_event_id:
			sent = _patch_in_graph(calendar_name, event_name, ms_event_id, connection, actor=event_owner)
		else:
			sent = _create_in_graph(calendar_name, event_name, connection=connection, actor=event_owner)
	except _DraftIndexError as exc:
		frappe.log_error(title=f"MS creation held: {event_name}", message=str(exc))
		sent = False
	except Exception:
		frappe.log_error(title=f"MS Event sync held: {event_name}")
		sent = False
	finally:
		frappe.flags.in_microsoft_sync = previous
	# Inline fallback runs after the original commit. It needs the same durability
	# as a worker, including a hold after a failed acknowledgement.
	frappe.db.commit()  # nosemgrep
	return sent


def create_event_in_graph(event_name, calendar_name=None, event_owner=None, connection=None, ms_event_id=None):
	if ms_event_id:
		return False
	return _run_event_job(event_name, calendar_name, event_owner, connection)


def patch_event_in_graph(event_name, calendar_name=None, event_owner=None, connection=None, ms_event_id=None):
	if not ms_event_id:
		frappe.log_error(title="Microsoft update held", message=_("The original appointment ID is missing."))
		return False
	return _run_event_job(event_name, calendar_name, event_owner, connection, ms_event_id)


def event_on_trash(doc, method=None):
	"""Only a native owner deletion of a still-connected local Event authorises cancellation."""
	if (
		frappe.flags.in_microsoft_sync or doc.get("custom_pulled_from_microsoft")
		or not doc.get("custom_sync_with_microsoft_calendar")
		or not doc.get("custom_microsoft_event_id") or not doc.get("custom_microsoft_calendar")
		or frappe.session.user != doc.owner
	):
		return
	cal = frappe.get_doc("Microsoft Calendar", doc.custom_microsoft_calendar)
	if not (binding.matches(doc, cal) and cal.enabled and cal.authorized and cal.push_to_microsoft_calendar):
		return
	connection = binding.identity(cal)
	ms_id = doc.custom_microsoft_event_id
	_queue_or_do_it_after_commit(
		"frappe_microsoft365.microsoft_calendar_sync.delete_event_in_graph",
		queue="short", job_id=f"m365-event-delete-{binding.digest(connection, ms_id)}",
		calendar_name=cal.name, ms_event_id=ms_id, event_owner=doc.owner,
		connection=connection, event_name=doc.name,
	)


def delete_event_in_graph(
	calendar_name, ms_event_id, event_owner=None, connection=None, event_name=None, *, rollback_cleanup=False
):
	"""A missing owner, version or connection is a hold, including for legacy jobs."""
	if not all((calendar_name, ms_event_id, event_owner, connection, event_name)) or frappe.session.user != event_owner:
		frappe.log_error(title="Microsoft deletion held", message=_("Cannot verify the original owner and mailbox."))
		return False
	cal = binding.locked_calendar(calendar_name, connection, push=True)
	if not cal or cal.user != event_owner or not frappe.db.get_value("User", event_owner, "enabled", for_update=True):
		frappe.log_error(title="Microsoft deletion held", message=_("The original calendar connection is unavailable."))
		return False
	if _has_surviving_link(cal, ms_event_id):
		return False
	if not rollback_cleanup and frappe.db.get_value("Event", event_name, "name", for_update=True):
		return False
	with graph.calendar_transaction(cal.name):
		path = f"/me/events/{quote(ms_event_id, safe='')}"
		if rollback_cleanup:
			result = graph.graph_request("DELETE", path, cal.name, raw=True, single_attempt=True)
			if result.status_code != 204:
				raise MsGraphError(_("Cancellation unconfirmed. Check the original Microsoft mailbox."))
		else:
			graph.graph_request("DELETE", path, cal.name)
	return True


# --- read-only fetch for external consumers (e.g. Bizmap CRM) ------------------------

@frappe.whitelist()
def fetch_events(calendar_name: str, start_datetime: str | None = None, end_datetime: str | None = None):
	"""Return events from Graph (calendarView) as a clean list. Owner-checked, fully paged."""
	doc = frappe.get_doc("Microsoft Calendar", calendar_name)
	_check_owner(doc)

	start = _iso_utc(start_datetime) if start_datetime else _iso_utc(now_datetime())
	end = _iso_utc(end_datetime) if end_datetime else _iso_utc(add_to_date(now_datetime(), days=30))

	path = (
		f"/me/calendarView?startDateTime={start}&endDateTime={end}"
		f"&$select={EVENT_SELECT}&$orderby=start/dateTime"
	)
	items = graph.graph_paged(path, calendar_name, headers=UTC_PREFER)

	out = []
	for ev in items:
		online = ev.get("onlineMeeting") or {}
		start, end = _ms_times(ev)
		out.append(
			{
				"id": ev.get("id"),
				"subject": ev.get("subject"),
				"start": start,
				"end": end,
				"is_all_day": bool(ev.get("isAllDay")),
				"location": (ev.get("location") or {}).get("displayName"),
				"join_url": online.get("joinUrl"),
				"web_link": ev.get("webLink"),
			}
		)
	return out


def _check_owner(doc):
	if frappe.session.user == "Administrator" or "System Manager" in frappe.get_roles():
		return
	if doc.user and doc.user != frappe.session.user:
		frappe.throw(_("You can only manage your own Microsoft Calendar."), frappe.PermissionError)


# --- upgrade checks (read-only, run after migrate) -----------------------------------

#: How many Event names each upgrade finding lists; the count covers the rest.
UPGRADE_SAMPLE_SIZE = 10


def upgrade_check_event_owners():
	"""Events linked to a Microsoft Calendar that belongs to somebody other than their owner.

	Since 1.1.1 an Event is only pushed, patched or deleted in its owner's own Microsoft
	calendar, so these stop syncing and cannot be saved with sync ticked until they are
	re-linked. Nothing is changed here: it reads, counts per calendar and names a few of them.
	"""
	from frappe_microsoft365 import doctor

	if not frappe.db.table_exists("Microsoft Calendar") or not frappe.db.has_column(
		"Event", "custom_microsoft_calendar"
	):
		return []

	rows = _events_of_others()

	by_calendar = {}
	for row in rows:
		by_calendar.setdefault(row.calendar, {"user": row.calendar_user, "events": []})["events"].append(row)

	findings = []
	for calendar, group in by_calendar.items():
		events = group["events"]
		sample = ", ".join(
			f"{row.name} ({row.owner or _('no owner')})" for row in events[:UPGRADE_SAMPLE_SIZE]
		)
		more = len(events) - UPGRADE_SAMPLE_SIZE
		if more > 0:
			sample += " " + _("and {0} more").format(more)
		findings.append(
			doctor.finding(
				"upgrade.calendar_event_owner",
				doctor.WARN,
				_("{0} events on Microsoft Calendar {1} belong to someone else").format(len(events), calendar),
				_(
					"This connection belongs to {0}, but these events are owned by other users: {1}. "
					"Events are now only synced with their owner's own Microsoft calendar, so these "
					"no longer reach Outlook, are not deleted there, and cannot be saved with sync "
					"ticked. Nothing was changed."
				).format(group["user"] or _("no user"), sample),
				_(
					"If they were made for {0} (by an administrator, say), open Microsoft Calendar {1} "
					"and choose Microsoft > Give Linked Events to {0}. Otherwise have each event's owner "
					"link it to their own Microsoft Calendar, or untick Sync with Microsoft Calendar on it."
				).format(group["user"] or _("its user"), calendar),
				target=calendar,
			)
		)
	return findings


def orphaned_event_findings(check="calendar.orphaned_events"):
	"""Doctor findings: Events flagged Missing From Outlook, per calendar.

	Mirrors a full read no longer found (_settle_unseen_mirrors) and series pushed from Frappe
	whose master Outlook answers 404 for (_settle_our_series).

	Read-only. The sync only flags these (see _settle_unseen_mirrors); this is where an admin
	finds them, decides, and learns about the setting that deletes them instead.
	"""
	from frappe_microsoft365 import doctor

	if not frappe.db.has_column("Event", "custom_microsoft_orphaned"):
		return []

	rows = frappe.get_all(
		"Event",
		filters={"custom_microsoft_orphaned": 1},
		fields=["name", "subject", "starts_on", "custom_microsoft_calendar as calendar"],
		order_by="custom_microsoft_calendar, starts_on",
		limit_page_length=0,
	)
	by_calendar = {}
	for row in rows:
		by_calendar.setdefault(row.calendar or _("no calendar"), []).append(row)

	findings = []
	for calendar, events in by_calendar.items():
		sample = ", ".join(f"{row.name} ({row.subject})" for row in events[:UPGRADE_SAMPLE_SIZE])
		more = len(events) - UPGRADE_SAMPLE_SIZE
		if more > 0:
			sample += " " + _("and {0} more").format(more)
		findings.append(
			doctor.finding(
				check,
				doctor.WARN,
				_("{0} events synced with Microsoft Calendar {1} are no longer in Outlook").format(len(events), calendar),
				_(
					"Outlook no longer has these: a full read of the calendar did not find them, or, for a "
					"repeating event, Outlook no longer knows its series. They were most likely deleted "
					"there: {0}. They are marked Missing From Outlook and were not deleted, because other "
					"records may link to them — and because a connection re-authorised as a different "
					"Microsoft account sees none of the old account's events."
				).format(sample),
				_(
					"Check them in Outlook and delete the ones that are gone. To have the sync delete "
					"such events itself, tick Delete events missing from Outlook in Microsoft Settings."
				),
				target=calendar,
			)
		)
	return findings


def upgrade_check_orphaned_events():
	"""Upgrade report: Events flagged Missing From Outlook.

	Events only get flagged by a full read of their calendar, which the first sync after
	upgrading to 1.2.0 does, so right after `bench migrate` this normally has nothing to say;
	Run Diagnostics shows the same list from then on.
	"""
	return orphaned_event_findings("upgrade.calendar_orphaned_events")


def _events_of_others(calendar=None):
	"""Events linked to a Microsoft Calendar whose owner is not that calendar's user.

	Only Events that would ever reach Microsoft: ticked for sync, or already carrying an id —
	deleting one of those is a write to the mailbox even when sync was later unticked.
	"""
	return frappe.db.sql(
		"""
		select e.name, e.owner, e.custom_microsoft_calendar as calendar, c.`user` as calendar_user
		from `tabEvent` e
		inner join `tabMicrosoft Calendar` c on c.name = e.custom_microsoft_calendar
		where (e.custom_sync_with_microsoft_calendar = 1
				or coalesce(e.custom_microsoft_event_id, '') != '')
			and (coalesce(c.`user`, '') = '' or e.owner != c.`user`)
			and (%(calendar)s = '' or c.name = %(calendar)s)
		order by e.custom_microsoft_calendar, e.creation
		""",
		{"calendar": calendar or ""},
		as_dict=True,
	)


@frappe.whitelist(methods=["POST"])
def give_linked_events_to_calendar_user(calendar_name: str, apply: int = 0):
	"""Make the calendar's user the owner of the Events linked to it that someone else owns.

	Events an administrator created for a colleague's calendar stopped syncing in 1.1.1, when
	only an Event's owner's own calendar could be written to, and Frappe offers no way to change
	an owner from the form. This is that way, for System Managers, one calendar at a time. With
	``apply`` unset it only counts, so the form can say what is about to change. Ownership decides
	who sees a private Event, so each one gets a comment naming its previous owner.
	"""
	frappe.only_for("System Manager")
	user = frappe.db.get_value("Microsoft Calendar", calendar_name, "user")
	if not user:
		frappe.throw(_("Microsoft Calendar {0} has no user to give events to.").format(calendar_name))
	events = _events_of_others(calendar_name)
	if not cint(apply):
		return {"user": user, "count": len(events)}
	for row in events:
		frappe.db.set_value("Event", row.name, "owner", user, update_modified=False)
		frappe.get_doc("Event", row.name).add_comment(
			"Info",
			_("Owner changed from {0} to {1} so the event syncs with {1}'s Microsoft calendar.").format(
				row.owner or _("no owner"), user
			),
		)
	return {"user": user, "count": len(events), "changed": [row.name for row in events]}



@frappe.whitelist(methods=["POST"])
def review_imported_edit(event_name):
	"""Return an owner-checked comparison of pending Outlook edits."""
	return _review_imported_edit(event_name)


def _review_imported_edit(event_name, include_remote=False, remote=None):
	event = frappe.get_doc("Event", event_name)
	event.check_permission("write")

	if event.owner != frappe.session.user:
		frappe.throw(_("Only the appointment owner may review pending edits."),
			frappe.PermissionError)

	if not event.get("custom_pulled_from_microsoft"):
		frappe.throw(_("This is not an imported Outlook appointment."))

	if not event.get("custom_sync_with_microsoft_calendar"):
		frappe.throw(_("This appointment is not synchronised."))

	if event.get("custom_microsoft_orphaned"):
		frappe.throw(_("This appointment is missing from Outlook."))

	calendar_name = event.get("custom_microsoft_calendar")

	if not _is_owners_calendar(event.owner, calendar_name):
		frappe.throw(_("This is not your Microsoft calendar."),
			frappe.PermissionError)

	calendar = frappe.get_doc("Microsoft Calendar", calendar_name, for_update=True)
	binding.check_event(event, calendar)

	if not calendar.enabled or not calendar.authorized:
		frappe.throw(_("The Microsoft calendar is not connected."))

	pending = _pending_imported_changes(event)
	base = _pending_imported_base(event)

	if not pending:
		frappe.throw(_("There are no pending Outlook changes."))
	_check_imported_revision(event, pending)

	if not set(pending).issubset(base):
		frappe.throw(_("Pending changes have no verified original values."))

	ms_id = event.get("custom_microsoft_event_id")

	if not ms_id:
		frappe.throw(_("The original Microsoft event ID is missing."))

	if remote is None:
		with graph.calendar_transaction(calendar_name):
			remote = graph.graph_request(
				"GET", f"/me/events/{quote(ms_id, safe='')}", calendar_name, headers=UTC_PREFER,
			)
	if remote.get("id") != ms_id:
		frappe.throw(_("Outlook returned another appointment. Review the link."))

	if remote.get("isOrganizer") is not True:
		frappe.throw(_("You are not the organiser of this appointment."))

	if _is_removed(remote):
		frappe.throw(_("This Outlook appointment has been cancelled."))

	if remote.get("seriesMasterId") or remote.get("type") != "singleInstance":
		frappe.throw(_("Recurring appointment editing is not supported."))

	etag = remote.get("@odata.etag")

	if not etag:
		frappe.throw(_("Microsoft did not provide an appointment version."))

	groups = []

	for keys in IMPORTED_EDIT_GROUPS:
		if not any(key in pending for key in keys):
			continue

		if not all(key in pending and key in base for key in keys):
			frappe.throw(_("Incomplete pending appointment property group."))

		original = _normalise_imported_properties(base, keys)
		local = _normalise_imported_properties(pending, keys)
		outlook = _normalise_imported_properties(remote, keys)

		if outlook == local:
			state = "identical"
		elif outlook == original and not _attempt_version_changed(base, remote):
			state = "local_only"
		else:
			state = "conflict"

		groups.append({
			"property": "times" if "start" in keys else keys[0],
			"original": original,
			"frappe": local,
			"outlook": outlook,
			"state": state,
		})

	result = {
		"event": event.name,
		"etag": etag,
		"modified": str(event.modified),
		"groups": groups,
		"revision": hashlib.sha256(
			json.dumps({
				"calendar": calendar_name,
				"connection": binding.identity(calendar),
				"event_id": ms_id,
				"pending": pending,
				"base": base,
				"etag": etag,
			}, sort_keys=True).encode()
		).hexdigest(),
	}

	if include_remote:
		return result, remote

	return result


@frappe.whitelist(methods=["POST"])
def resolve_imported_edit(event_name, revision, choices):
	"""Resolve reviewed conflicts without bypassing conditional Graph writes."""
	from frappe.utils.file_lock import LockTimeoutError

	if isinstance(choices, str):
		choices = json.loads(choices)

	if not isinstance(choices, dict) or not choices:
		frappe.throw(_("No conflict resolution choices supplied."))

	event = frappe.get_doc("Event", event_name)
	event.check_permission("write")

	if event.owner != frappe.session.user:
		frappe.throw(_("Only the appointment owner may resolve conflicts."),
			frappe.PermissionError)

	calendar_name = event.get("custom_microsoft_calendar")

	if not _is_owners_calendar(event.owner, calendar_name):
		frappe.throw(_("This is not your Microsoft calendar."),
			frappe.PermissionError)

	# Start a fresh transaction before acquiring the calendar lock,
	# rather than reading from an earlier MariaDB snapshot.
	frappe.db.rollback()

	try:
		with _calendar_lock(calendar_name):
			try:
				# Complete all network activity before taking the Event lock.
				review, remote = _review_imported_edit(
					event_name, include_remote=True
				)

				if review["revision"] != revision:
					frappe.throw(_("The appointment changed during review. Review it again."))

				# Discard the read snapshot before locking the current Event.
				frappe.db.rollback()

				result = _resolve_imported_edit_locked(
					event_name, calendar_name, revision, choices,
					remote=remote,
				)
				frappe.db.commit()
				return result
			except Exception:
				frappe.db.rollback()
				raise

	except LockTimeoutError:
		frappe.throw(_("Calendar synchronisation is running. Please try again."))


def _resolve_imported_edit_locked(event_name, calendar_name, revision, choices, remote=None):
	"""Apply an explicit choice while holding the calendar and Event locks."""
	if remote is None:
		_review, remote = _review_imported_edit(
			event_name, include_remote=True
		)

	row = frappe.db.get_value(
		"Event",
		event_name,
		["name", "custom_microsoft_calendar"],
		as_dict=True,
		for_update=True,
	)

	if not row or row.custom_microsoft_calendar != calendar_name:
		frappe.throw(_("The appointment link has changed. Review it again."))

	# Recheck permissions, linkage and pending values under the row lock.
	# Reuse the fetched Graph response: no network request or token refresh.
	review, remote = _review_imported_edit(
		event_name, include_remote=True, remote=remote
	)

	if review["revision"] != revision:
		frappe.throw(_("The appointment changed during review. Review it again."))

	event = frappe.get_doc("Event", event_name)
	calendar = frappe.get_doc("Microsoft Calendar", calendar_name)
	ms_id = event.custom_microsoft_event_id
	if _existing_event_map(calendar, [ms_id]).get(ms_id) != event.name:
		frappe.throw(_("The appointment link changed. Review the Event before resolving."))

	pending = _pending_imported_changes(event)
	base = _pending_imported_base(event)

	conflicts = {
		group["property"]
		for group in review["groups"]
		if group["state"] == "conflict"
	}

	if set(choices) != conflicts:
		frappe.throw(_("Choose a version for every conflicting property."))

	if any(choice not in ("frappe", "outlook") for choice in choices.values()):
		frappe.throw(_("Invalid conflict resolution choice."))

	# This owner explicitly reviewed the latest version and chose how to
	# handle every conflict, including a revert after an uncertain PATCH.
	base.pop("attempt", None)
	values = {}

	for keys in IMPORTED_EDIT_GROUPS:
		group = "times" if "start" in keys else keys[0]

		if group not in choices:
			continue

		if choices[group] == "frappe":
			if not calendar.push_to_microsoft_calendar:
				frappe.throw(_("Outbound synchronisation is disabled."))

			if not calendar.get("sync_edit_imported_events"):
				frappe.throw(_("Imported appointment editing is disabled."))

			# Approve only the remote values just reviewed.
			# Any subsequent competing change will conflict again.
			for key in keys:
				base[key] = remote.get(key)

		else:
			# Accept Outlook's version for this property only.
			if group == "subject":
				values["subject"] = remote.get("subject") or "(No subject)"

			elif group == "location":
				values["location"] = (
					(remote.get("location") or {}).get("displayName") or ""
				)

			else:
				start, end = _ms_times(remote)

				if not start or not end:
					frappe.throw(_("Cannot safely restore appointment times."))

				values.update({
					"starts_on": start,
					"ends_on": end,
					"all_day": int(bool(remote.get("isAllDay"))),
				})

			for key in keys:
				pending.pop(key, None)
				base.pop(key, None)

	values.update({
		"custom_microsoft_pending_changes": (
			json.dumps(pending, sort_keys=True) if pending else None
		),
		"custom_microsoft_pending_base": (
			json.dumps(base, sort_keys=True) if pending else None
		),
		"custom_microsoft_pending_error": "",
	})

	frappe.db.set_value("Event", event_name, values)

	return {
		"resolved": True,
		"pending": bool(pending),
	}
