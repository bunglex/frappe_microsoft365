# Outlook calendar safety and recovery

## What the owner can do

Choose your Microsoft Calendar when connecting an unlinked Event. Once the Event is
linked, keep that calendar selected. Changing it is refused even when the same save
also changes Teams or sync settings. Untick **Sync with Microsoft Calendar** to stop
syncing. This preserves the appointment ID, web link, Teams link and recurrence.
Withdrawal takes effect before dispatch. It cannot recall a request already sent.

Only the owner of both records can change connected meeting details, participants or
sync choices. A colleague who can edit a Public Event can still change local fields
such as its colour. Ordinary local Events retain Frappe's native permissions. A
System Manager can administer connections without acquiring permission to send a
meeting, reply or cancellation as the owner.

Deleting a connected Frappe-originated Event as its owner can cancel the meeting in
Outlook. The job runs after commit and checks the original connection, push switches
and surviving links. Local removal of an imported Event sends no cancellation.

Calendar sync is scheduled every 5 minutes. Meeting artifacts are checked every
15 minutes. Both depend on a working scheduler and available workers. When
**Microsoft Settings → Enabled** is off, even jobs with cached tokens stop at
dispatch. After re-enabling, review unsent work. The current owner, connection,
approval and sync choices still apply. A failed cancellation needs owner review.

For a **Microsoft creation held** schema warning, see [draft index recovery](draft-index.md).
For an uncertain Teams save, use [owner reconciliation](#owner-reconciliation) before retrying.

## When a change is held

Check **Microsoft Pending Error** on the Event, **Last Sync Error** on its calendar and
the Frappe Error Log. Compare the saved Event and the original mailbox with the owner.
Keep both versions available. Avoid clearing IDs or checkpoints, moving the record,
replaying an old job or creating a second invitation to work around a hold.

| Observation | Connector behaviour and review |
| --- | --- |
| An update timed out or its acknowledgement failed | The original ID, confirmed comparison and owner edit remain. A fresh GET checks the appointment and its version. Each changed property group must match the response or a fresh read. Matching values need no second write. A safe change uses the current ETag in `If-Match`. A conflicting value or changed version after an uncertain write needs review. A PATCH never triggers DELETE or a replacement POST. |
| A new meeting could not be confirmed | Check the original calendar for a possible creation. A committed reservation prevents another POST even after a crash. A failed acknowledgement retains the reported ID for review. A confirmed new Teams meeting can be cancelled if its save rolls back and no surviving link claims it. |
| A delayed operation no longer matches | An absent owner, missing connection proof, replacement account, withdrawn sync or disabled push prevents dispatch. A held legacy deletion needs separate owner verification. There is no automatic transfer. |
| Outlook changes an imported appointment with a pending edit | Supported organiser edits protect the affected properties. Use **Microsoft → Review Outlook Changes** for a supported conflict. A missing appointment, different series, changed local revision or incomplete baseline can require manual review first. |
| A removal or lookup is ambiguous | The connector scopes exact provider IDs to the calendar and mailbox. Duplicate local links in that scope, conflicting ownership or pending removals retain the checkpoint. An appointment seen in the renewed window takes priority over an old-window removal, even across resumed pages. Contradictory evidence can hold the checkpoint. Earlier valid rows can already have been saved. Verify the records before allowing another read. |
| A removal could involve many series | An unidentified removal can require checking every locally created series. If more than 25 masters need checking, the connector holds the checkpoint for review. It cannot prove the rest are unaffected from a partial scan. |

Switching Microsoft accounts detaches previously connected history and unsent work
from the replacement mailbox. IDs, links, comparisons and pending edits stay with the
original records. Switching back does not reconnect them or reactivate old jobs.

Keep connected calendar names unchanged. A connection needs one identified
default calendar before stamping a new link. If discovery was incomplete,
authorise the same account again. On verified discovery the connector updates
only matching previous blank-calendar proofs together with the calendar ID.
Old jobs stay invalid. Review approvals still tied to the earlier proof.
A cancellation checks all local claims to the same provider ID. A second
connection to the same mailbox can protect a meeting even when its local
generation differs. Conflicting calendars or unverifiable claims block deletion.

## Interrupted creation

### Unsaved Teams drafts

Desk requests a signature for a new Teams meeting before sending the first save.
It stays on that document through a failed request. A separate **New Event**
gets its own temporary name and can have exactly the same invitation details.
Do not start another Event to recover a missing reply. Check the original mailbox
and saved Events with the owner first. A browser reload can discard an unsaved
form. The connector cannot identify a retyped invitation as the earlier draft.

If validation stops a new meeting, correct the details on that form. To keep it
local, untick **Add Teams meeting** and **Sync with Microsoft Calendar**. The
unused signature can stay on the form, even after expiry. To send an ordinary
Outlook invitation instead, leave sync selected and untick only Teams. A retained
ticket must still be valid for that owner and connection when syncing.

If Desk says the draft was saved, open the existing Event. If another save is
in progress, wait for it to finish and check saved Events. A unique-reference
error also means you should check for the original before trying again.
Pausing push or Microsoft Settings can leave a saved
invitation waiting for approval checks at dispatch. Editing a stale draft cannot
withdraw that approval. Make any intended change on the saved Event as its owner.

Non-Desk creators of new synchronised Teams Events must also prepare the draft.
As the owner, POST `frappe_microsoft365.microsoft_calendar_sync.prepare_teams_draft`
with the native `new-event-…` name as `draft` and the selected `calendar_name`.
Keep that name and the returned `custom_microsoft_creation_attempt` value for
retries. Native `savedocs` copies the name into `localname`. For a direct insert
supply `localname` explicitly. The signature covers Teams creation, the draft,
the authenticated owner, the verified connection including its generation, and
issue time. A missing, invalid or over-24-hour signature blocks Teams creation. Expiry
or a fresh signature never clears a reservation. Existing Events need no ticket.

On MariaDB a nonblocking lock scoped to this site and draft protects Event
numbering from competing submissions. Commit, rollback or connection closure
releases it. A savepoint alone keeps the lock on that connection. Signed
outbound requests also check the calendar under lock before numbering.
Every valid Desk draft name claims the same unique Event field
for all save choices, including a ticketless local save. The field stores only
the digest of the draft identity. The first successful insert wins. The reference
alone grants no approval and starts no provider work. Ordinary validation rollback
releases the Event claim. After insertion the server checks for an independently
committed **Microsoft Creation Intent** again before approval or local commit.
This covers a competing save that rolled back while this insert was waiting.

The reference also keys the intent, even after rollback frees an Event number.
The intent primary key fences competing sends. The separately committed
reservation precedes POST. Acknowledgement records the returned ID.
After commit, a fresh read checks both the exact appointment ID and reference
before marking the attempt linked. Completed draft rows remain as evidence
against stale submissions, including after deletion. Budget one retained row
per successfully dispatched draft with a reference. No automatic expiry or purge runs.

### When a Teams save rolls back

A person can add Teams to a saved local Event, including one saved after
withdrawing an unused Teams request. If that edit fails, the original Event
normally still exists. Its creation reference alone cannot tell whether the
invitation was saved.

After a full rollback, or after committing an outer transaction that rolled
back the edit to a savepoint, the connector checks the original save again.
For an initial insert the Event number must be unused. For an edit the
original local revision must have returned, including its owner, creation and
modification times, reference and Microsoft fields. A different revision or
a surviving appointment claim stops cancellation.

Cancellation requires a verified local acknowledgement of a new Teams
creation, HTTP 201, the exact Graph transaction ID, appointment ID and join
link. The open intent must still match the owner, Event, connection, approval
and both IDs. Another intent reporting that appointment blocks cleanup.
The original account, calendar generation, owner and dispatch settings are
checked again. A surviving mirror on an equivalent or unidentified connection
also protects the meeting.

Only a confirmed HTTP 204 on that one cancellation releases the reservation.
The owner can then reopen the original Event and request Teams again. There
is no automatic replacement. If cancellation was refused, interrupted or
uncertain, the returned ID and reservation remain available for review.
Do not repeat the cancellation based on that ID alone. A lost response can
mean that Microsoft already cancelled the meeting.

### Operator review

| Evidence for this reference | Action |
| --- | --- |
| Signature only, client validation failure, or server rollback with no Event or intent | Correct the original form or save it locally. |
| Local Event only | Open that Event. A local save has no outbound approval. |
| Saved Event with pending approval and no intent | Review the owner's saved revision and connection before resuming. Catch-up can still send it. |
| Intent committed, request in flight or outcome unknown | Hold retries, even if the Event is absent. Investigate with the owner. |
| Returned ID without a confirmed link | Preserve it for investigation. Never infer a successful local save. |
| Linked appointment, including one later deleted | Keep the completed intent. Do not resubmit the old draft. |

Use the creation reference shown by Desk or stored on the Event to find the
intent on the original site. There are no new Desk permissions. Check owner,
connection digest, approval digest, Graph transaction ID, any returned ID and
the linked flag. An Event number alone is insufficient. A different Event may
now use it. Never attach, clear or cancel anything solely by that number.

### Owner reconciliation

A failing pre-commit callback can discard rollback callbacks before the SQL
transaction commits. An invitation may survive a failed insert or edit.
A retry can even return HTTP 200 with a mailbox warning. If a process has
failed during commit, retire its database connection before resuming work.
A draft lock may survive rollback on that connection. A released lock says
nothing about delivery.

Keep dispatch and submissions paused. Preserve your snapshots and provider
history. Use the original site and the original owner's authenticated Frappe
session. Keep the original connection enabled and authorised for read-only
verification. Calendar push can remain off. No new role or database access
is required. A manager cannot act for another owner.

POST to these methods under `/api/method/frappe_microsoft365.teams_reconciliation.`.
Use separate requests. Read each response's `message` object.

1. **Find** a lost reference with `references`. Pass `calendar_name` as the
   Microsoft Calendar document name. This lists that owner's attempts on
   the current connection, newest first, including older holds. Pass `start`
   in increments of 50 for more pages. Compare creation times and any
   existing reference. A listed attempt alone does not prove delivery.
2. **Review** with `review`, passing only `reference`. Compare the returned
   calendar, exact `appointment_id`, `transaction_id`, local `event` and
   `outcome` with the original mailbox and owner records. An Event number
   may now belong to another meeting. If the evidence disagrees, stop.
3. **Confirm** only the reviewed disposition. POST `reference` and the
   returned `revision` to `confirm`. A stale revision requires fresh review.
   If the response is lost, call `review` again. A response with
   `resolved: true` is the signed historical decision, including the actor,
   time, verified identity, provider version and evidence digests. It does
   not describe subsequent changes in Outlook.

| Outcome | Meaning at confirmation |
| --- | --- |
| `original` | Verified link on the original Event. Continue using that Event. |
| `imported` | Verified Outlook mirror. Keep it separate from any reverted local Event. |
| `remote` | Verified invitation with no matching local link. Use the existing Outlook appointment. A later normal import can supply a mirror. |

Confirmation records the accepted invitation on the reservation. It never
creates, edits or cancels a provider appointment, changes Event content,
or attaches a link. An old pending warning or approval can remain on a
reverted Event. The reservation permanently prevents another creation from
that reference. Keep the original local work separate and leave sync off
on a reverted local copy.

The server checks a signed creation receipt bound to the site, original
owner, reference, Event creation, approval, connection, transaction,
appointment and join link. It verifies the current delegated account,
default calendar and active Teams appointment by exact ID, then checks
competing claims and permissions under lock. A change of generation,
missing receipt, conflicting link, missing transaction ID, cancellation,
empty search or provider failure keeps the reservation held. Preserve
the reference, owner, original mailbox history and request time for joint
review with the administrator and connector maintainer. Never manufacture
approval evidence, delete the hold, cancel by ID alone or send a replacement.

For an older verified calendar, a present version column containing SQL NULL
or empty text represents the original connection. The signed approval and
receipt must still match the calendar record name and creation time, owner,
account, default calendar and that original version. A token refresh preserves
this identity. A switch and return, a replacement record or a missing column
cannot establish it. Keep the hold and check the original records with the
administrator. Never populate or clear a version to make a receipt match.

Reviews and confirmations for one owner run in sequence. If a simultaneous
change invalidates a MariaDB snapshot, HTTP 409 (`TeamsReviewConflict`) asks
for one fresh review of the same reference. If already resolved, use the
signed decision. Otherwise compare the evidence again before confirming.
Stop on a second conflict. Never repeat the Event save to resolve it.

Run the normal migration with dispatch paused. On MariaDB, verify the
non-unique `returned_id_index` (768-character prefix) and
`transaction_id_index` on Microsoft Creation Intent. They limit locking
reads to candidate claims. The checks still compare the entire ID across
all owners. Retain both indexes during a paused rollback.

Saved Events without a draft reference still use their Event key. A known
authentication or rate-limit refusal can retry with the same transaction ID
within the request. A definitive refusal or verified rollback compensation
can retire a reservation. A lost response or ambiguous acceptance cannot.
Historical interrupted drafts have no recoverable draft identity. Inventory
these separately before allowing new submissions.

## Upgrade and operational checks

Run normal migration before starting corrected processes. Verify the two
nullable Microsoft Creation Intent fields `creation_proof` and `resolution`
and the [physical unique index](draft-index.md). No historical receipt or
resolution is backfilled. Keep the site signing key with the protected
recovery set. Reload all processes together. Keep
submissions and outbound workers stopped during a code rollback. Preserve newer
references, intents and pending approvals. Earlier code can miss a saved draft
without a reservation. A database restore cannot undo a provider operation.

The connector requires the hidden, server-managed Data field
`Microsoft Calendar.sync_generation`. The provider object ID and the local record name
can both be the same after an account switches away and back. The record creation time
also survives that switch. A persistent version distinguishes these cases without
invalidating work at every ordinary token refresh. The version is assigned on insert,
first verified identification or account change. It is independent of OAuth secrets.
An interactive sign-in must supply a complete credential pair and a consistent
Microsoft identity. A token refresh for the same account keeps the version.

Use the normal Frappe schema migration for Microsoft Calendar and Microsoft Creation Intent during an approved upgrade.
Load the updated code and metadata in all web and worker processes together. Calendar
dispatch stays on hold while the generation field is unavailable. The install
and migration hooks add the hidden, read-only, non-copying unique Event Data
field `custom_microsoft_creation_attempt`. The intent gains the `linked` check
(default off). No historical IDs or approvals are rewritten. Verify both
columns and the unique index, clear hook and form caches, and refresh Desk.
Pause all dispatch during migration or rollback. Older code cannot enforce the
draft keys. Keep it offline with the extra columns and evidence intact until
all uncertain operations have been reconciled and compatible code is restored.
An existing calendar with a verified account
and no version uses its original record identity until a switch. A legacy unstamped
link also requires the same owner and calendar and cannot predate that connection.
Older queued calls lacking proof stay blocked. Review outstanding pre-upgrade changes
with the owner, including unsent Events without an approved revision.

The existing Event sync state holds the binding digest and confirmed property
fingerprints. For local Events, the pending fields hold the owner's revision digest
and any provisional legacy comparison. Imported Events retain their pending property
values and original comparisons. Before the first conditional PATCH the worker commits
a digest of the observed provider version in the existing pending baseline. It then
locks and verifies the approval, connection and Event again. This extra transaction
keeps the version available after abrupt worker loss, including when an Outlook user
restores an earlier value. A matching read or confirmed write can clear the pending data.
Jobs carry identifiers and a connection digest. Tokens stay in Frappe's encrypted
credential store.

Before deployment, test a representative upgrade and the full account lifecycle in
an approved test tenant. Verify ETags, provider-normalised bodies and recurrence,
attendee changes, Teams links, cancellation, delta pagination and recovery after a
worker interruption. Check lock waits on larger calendars. On MariaDB verify that
the connector's existing `custom_microsoft_event_id_index` is present. Locking
lookups use it to avoid blocking withdrawal of unrelated appointments on the same
calendar. The calendar and relevant Event rows stay locked during each protected
request. Verify the physical ID column is `varchar(768)` with `utf8mb4_bin`
collation and the full index. Check the extra database connections for
dispatch checks, reservations and post-commit cleanup under expected load.

For a future authorised release, pause dispatch before changing code or
schema. Preserve pending work, reservations, account generations and encrypted
credentials in a verified backup. Reload web, worker and scheduling processes
together with the migrated metadata. Check one approved appointment before
resuming. For rollback, stop dispatch again. Preserve newer provider outcomes
and reconcile them separately from the database restore. Older workers cannot
honour open reservations. Keep them stopped until recovery is verified. See also [checking imported appointments](calendar-delta-repair.md).

## Disposable Teams draft regression

Run `frappe_microsoft365.tests.test_teams_draft` with the calendar dispatch,
safeguards, overlap and two-way tests. Use only synthetic users on an isolated
site with email muted and the scheduler stopped. For the HTTP check, intercept
the Graph transport and token lookup in a disposable web process. Append and
flush each acceptance to an independent file before returning a unique ID.
Never deduplicate at the mock.

1. Log in as the owner. Prepare a new draft with an attendee and submit it to
   `frappe.desk.form.save.savedocs`. Exit the server immediately after mock
   acceptance. Repeat separately after storing the ID and before Event commit.
2. Restart, save an unrelated local Event using the released number and retry
   the original request twice. Expect one POST, zero DELETEs, the original
   reservation, a visible review message and no change to the unrelated Event.
   Repeat worker delivery and scheduled catch-up.
3. Race two authenticated submissions. Try altered evidence, another user,
   another connection and an edited invitation. Verify that a successful
   response lost on its way to Desk leaves the original form protected.
   A new form with identical details must receive its own join link.
4. Repeat with calendar push paused, then with Microsoft Settings disabled.
   Lose the successful response. Retry with Teams unticked, both with and
   without the ticket. Race signed and edited saves on separate connections.
   Expect one pending Event and no POST until resumption. Run catch-up and
   worker delivery twice. Expect one creation and no cancellation in total.
5. Fail validation with a missing Subject in Desk and an invalid time through
   savedocs. Correct the details and turn off Teams and sync on the same form.
   Expect one local Event, no pending approval, intent or later dispatch.
