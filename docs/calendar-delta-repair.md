# Checking imported Outlook appointments

A calendar delta can identify a recurring occurrence and its times while omitting the subject,
location, description, all-day flag and invitation details. The importer now checks for these
properties before mapping. An explicit empty subject still displays as `(No subject)`.
The number of placeholders alone cannot establish how many records need repair.

New delta windows request the date range without `$select`. Existing Graph links remain opaque.
When required properties are absent, the importer reads the occurrence itself with
`GET /me/events/{id}`. It uses the current response as a whole, including any changed times.
A failed, cancelled, mismatched or incomplete detail read stops the pull before it records a
new page or delta link. Earlier rows can already have been written. Replaying the page uses
the existing Event IDs. A persistent failure can hold up this calendar until investigated.
A detail 404 alone never authorizes deletion. Fixed-history verification still requires a
removal notification before treating a 404 as confirmation.

A direct read must identify the event and supply its subject, type, valid start and end
times, all-day status and any required series ID. Missing optional fields such as preview,
location and invitation information leave corresponding mirror fields alone. An explicit
null preview or location can still clear the corresponding field during normal sync.

## Diagnosing a stalled calendar

1. Inspect Last Error and the matching Frappe Error Log. Detail failures identify the
   local Event when available and a reference consisting of the first 12 hex digits of
   SHA-256 of the exact UTF-8 Graph ID. Compare references across runs. Do not share
   access tokens, delta URLs, raw responses or private appointment data.
2. For throttling, respect the reported wait. For repeated timeouts, check network
   health and worker duration. Verify mailbox authorization and access before retrying.
   A 404 can mean an item moved or disappeared after the delta was produced.
3. For a stale delta that repeatedly references an inaccessible occurrence, verify
   the source with the mailbox owner. After approval and backup, check that **Delete
   events missing from Outlook** is disabled. Review pending edits and the existing
   deletion policy first. A full read still processes explicit removal notifications.
   Increasing **Window Renewal Days** by one and saving requests a fresh window on the
   next sync without editing stored tokens. Keep the setting until the read finishes.
   Restoring the original value requests another full read.
4. Verify Last Sync, completion of pagination, local record identities and flagged
   mirrors. If the fresh window still contains the inaccessible item, restore access
   or escalate to Microsoft with the diagnostic reference and timestamps. There is
   no automatic skip or quarantine. Historical repair cannot advance a stalled cursor.

On sites with resume fields, the primary pull requests at most four pages per run,
normally up to 200 items at the requested page size. A fully sparse batch could therefore
add 200 sequential reads before retries. This limits replay work but cannot guarantee
a wall-clock bound. Previous-window deletion reconciliation retains its separate page
cap. Watch worker timeouts and throttling during the first historical read.

## Administrator audit

Run from the bench directory using the Microsoft Calendar document name. Start small.
This is a console procedure restricted to System Managers. The calendar must have inbound
sync enabled and be authorized. Schedule batches between sync runs. Each batch takes the
calendar sync lock and makes up to one detail lookup per eligible Event, plus Graph retries.

```bash
bench --site SITE execute frappe_microsoft365.calendar_repair.repair \
  --kwargs '{"calendar_name":"CALENDAR_NAME","limit":10}'
```

The default is a dry run. It makes real Graph reads and may refresh authentication, but
does not write Events or advance sync links. The report contains local Event names and
field names. Treat it as administrative data. Check representative records in Outlook
and Frappe before approving any writes.

- `fields` lists blank fields that can be filled, including a placeholder subject.
  The scan also checks records with valid subjects. `empty_subject` means Outlook itself
  supplied an empty or null subject.
- `review` lists differences that remain untouched, including unapproved timing changes and
  conflicting nonempty text. These can coexist with proposed repairs to other fields.
- `protected` covers pending changes, saved conflict state, orphan flags, ownership
  mismatches, disabled sync and missing IDs. `changed_since_read` means the locked
  record failed the final checks. Investigate before retrying.
- For `error`, retain the batch's starting cursor and repeat after investigating.
  Missing items are never deleted. For `throttled`, wait at least `retry_after` seconds
  when supplied. For `authorization_lost`, restore authorization before continuing.
- Use `next_after` as the next call's `after` argument. A null cursor ends the scan.
  An empty string restarts at the beginning. Batches contain 1–100 rows, default 25.

## Applying a reviewed batch

Back up the site first. Use the same starting cursor and limit as the dry run.
For the first batch omit `after`. The procedure reads Graph again, so the result may
change between preview and application.

```bash
bench --site SITE execute frappe_microsoft365.calendar_repair.repair \
  --kwargs '{"calendar_name":"CALENDAR_NAME","limit":10,"after":"PREVIOUS_EVENT_NAME","apply":1}'
```

The procedure updates existing Event fields in place, bypassing Event save hooks.
It never issues an Outlook write. Re-run the dry run from the same starting cursor
after each batch or interruption. Already filled values should no longer be proposed.
A second complete scan catches new records inserted before an earlier cursor.

## Optional historical all-day correction

The ordinary audit and apply commands leave timing differences for review. Add
`"repair_all_day":1` to **each** batch to include proven timed-to-all-day corrections.
This option also retains the ordinary gap repairs. Review all proposed fields.
Zero-duration timed appointments, including mirrors with a missing end, are deferred
entirely in this mode.

Start at the beginning with a fresh cursor, including any batches audited previously.
Preview a small batch first.

```bash
bench --site SITE execute frappe_microsoft365.calendar_repair.repair \
  --kwargs '{"calendar_name":"CALENDAR_NAME","limit":10,"repair_all_day":1}'
```

A timing proposal requires a currently timed mirror and a matching, explicitly
non-cancelled all-day Graph event. Both Graph boundaries must be UTC midnights
with a positive date range. Both stored times must exactly match the original timed
conversion in the current site timezone. A timezone configuration change, a moved
appointment, an ambiguous response or another timing pattern may leave records for
manual review. Counts of timing discrepancies are not counts of approved repairs.

Check each `proposed_timing` against Outlook. For example, a London mirror running
from 01:00 on 12 April 2027 to 01:00 on 13 April should show the following values
if Graph confirms a single all-day appointment on 12 April.

```json
{"all_day": 1, "starts_on": "2027-04-12 00:00:00", "ends_on": "2027-04-12 23:59:59"}
```

The importer treats all-day dates as calendar dates. Graph's end is exclusive.
The last included date ends at 23:59:59 even across daylight-saving changes.
The repair checks and writes all three fields together, including a winter start
already at midnight. It retains the existing Event and recurring occurrence IDs.

After backup and approval, apply the same batch with both options enabled.

```bash
bench --site SITE execute frappe_microsoft365.calendar_repair.repair \
  --kwargs '{"calendar_name":"CALENDAR_NAME","limit":10,"repair_all_day":1,"apply":1}'
```

Repeat the preview with the same starting cursor to verify the corrections. Investigate
errors or concurrent changes before advancing. Supply the returned `next_after` as
`after` on the next preview and its corresponding apply call. Stop at a null cursor.
Keep reports private because timing proposals include appointment dates and times.

## Rollout checks

1. Review the branch and test on staging with a dedicated test mailbox. Verify a recurring
   appointment, an exception, a genuine blank subject and a cleared location. Check a
   pending local edit and confirm competing edits still require resolution.
2. After approval, back up production, deploy the reviewed app revision and restart
   workers. No schema change or sync token reset is required.
3. Monitor last sync, errors, duration, throttling and page completion for multiple runs.
   Check new and existing mirrors by exact ID, including case. Check orphan counts
   and pending edits before running the audit.
4. Start with a small reviewed batch. Compare Event names, relationships and field values
   afterward. Stop on unexpected differences or repeated failures. Reverting code does
   not undo data repairs. Restore affected values from backup if necessary.
