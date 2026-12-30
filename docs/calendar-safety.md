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

A **Microsoft Creation Intent** is a connector reservation, with no Desk write
permissions. An operator can inspect it by Event name on the original site.
Compare its owner, original connection digest, approval digest, Graph
`transactionId` and any returned appointment ID against the original Event
and mailbox. If there is no ID or the Event save rolled back, retain the
reservation and check the calendar with its owner. A missing search result
alone cannot prove rejection. Avoid retrying, clearing the reservation, or
cancelling an appointment on a guess. Uncertain cases require explicit review.
There is no automatic relink or timed expiry.

The reservation commits independently before POST. This is essential for
inline Teams saves whose Event, child rows and approvals may still roll back.
The Event name is unique among open reservations. A later revision cannot
start a second attempt. Even a reused Event number may require review.
Explicit authentication and rate-limit refusals can retry within the same
request using the same transaction ID. A lost response or a service failure
with uncertain acceptance stops creation. A fresh transaction checks the
committed link before retiring the reservation. A confirmed rollback cleanup
or a definite refusal can also retire it. A crash after local acknowledgement
may leave a redundant reservation. Preserve it until reviewed.

## Upgrade and operational checks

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
dispatch stays on hold while the field is unavailable. There is no Event schema change,
data patch or bulk backfill. An existing calendar with a verified account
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
