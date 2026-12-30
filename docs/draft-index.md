# Recovering a held Microsoft creation on MariaDB

A **Microsoft creation held** warning can mean the database cannot prove
draft uniqueness. Desk can still save the Event and its pending approval.
Keep the saved Event. Starting a fresh draft risks sending two invitations.
For queued work check the Frappe Error Log. Scheduled catch-up also reports
the hold on the Microsoft Calendar.

The Event creation check runs in the Event writer after it locks the approved
revision. The transaction holds the table metadata lock through dispatch.
The connector reads the physical indexes before reserving the creation and
again immediately before calling Graph. An unreadable result, disabled
session uniqueness checks or an unsupported database keeps creation on hold.
If the second inspection fails, the connector retires only its own newly
reserved, unsent transaction. Existing reservations continue to block replay.

## Recovery procedure

1. Pause new submissions, outbound workers and scheduling. Preserve the
   database, approval and reservation evidence. Check for other interrupted
   creations with the original owner using [calendar recovery](calendar-safety.md).
2. Ask the database administrator to verify the affected site's schema and
   the settings of the application sessions. The following checks are read-only.

   ```sql
   SELECT DATABASE(), @@SESSION.unique_checks;
   SHOW INDEX FROM `tabEvent`;
   ```

3. Require `unique_checks = 1`. Read **all** rows for each `Key_name`.
   At least one key must have exactly one row with these values.

   | Non_unique | Seq_in_index | Column_name | Sub_part |
   | --- | --- | --- | --- |
   | 0 | 1 | custom_microsoft_creation_attempt | NULL |

   The name may vary. A prefix or composite key fails this check. A unique
   flag in Frappe Custom Field metadata cannot establish physical enforcement.
4. If the check fails, keep dispatch paused. Investigate duplicate references
   and preserve their original claims. Arrange a reviewed schema repair or
   restore with the administrator. Recheck the physical index and session
   settings after repair. Dispatch never changes the schema.
5. Review saved approvals before restarting. The owner can withdraw an
   unneeded pending send by turning off calendar sync on the saved Event.
   A still-approved creation can run at the next catch-up. Existing
   reservations and changed owner, connection, approval or dispatch settings
   can independently prevent a send. Never clear a reservation to bypass a
   hold. Local-only saves and linked appointment updates continue to use
   their existing checks.

## Disposable verification

Run `frappe_microsoft365.tests.test_creation_index` on an isolated synthetic
MariaDB site with scheduling disabled, email muted and external traffic
blocked. The tests use real approvals, provider fakes and independent
reservation reads. They inspect the installed Event index and exercise
damaged and alternative index shapes from connection-local temporary
tables. Only the metadata read is substituted for those variants.

For a separate physical rehearsal, use a disposable clone. Save a queued
approval and a scheduled approval with the correct index first. Remove
only the physical index on the clone, leaving the unique metadata intact.
Try a signed Teams insert, deliver the queued job and run catch-up. Expect
zero provider requests, no new reservation and preserved approvals. Repeat
with non-unique, composite, prefix and wrong-column replacements. Restore a
full unique index under a different name. Verify each still-authorised
approval dispatches once, then redeliver and confirm no further request.
Use a persistent mock ledger that accepts every POST with a distinct ID.
