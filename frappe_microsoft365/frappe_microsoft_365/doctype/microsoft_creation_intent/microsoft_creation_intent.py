"""One committed reservation per Event, independent of a possibly inline Teams save."""

import uuid
from contextlib import closing

import frappe
from frappe import _
from frappe.model.document import Document

from frappe_microsoft365 import calendar_binding, microsoft_graph

DOCTYPE = "Microsoft Creation Intent"


class MicrosoftCreationIntent(Document):
	pass


def reserve(event, connection):
	"""The unique Event key fences later revisions, even on a replacement connection.

	Don't use a Link here. The Event can be uncommitted on the other connection.
	Retirement needs proof of a committed link or a definitive non-delivery.
	"""
	name = calendar_binding.digest(event.name)
	transaction_id = str(uuid.uuid4())
	with closing(microsoft_graph.independent_db()) as db:
		if db.sql("select name from `tabMicrosoft Creation Intent` where name=%s", name):
			raise microsoft_graph.MsGraphError(_("Previous creation unconfirmed. Check the original mailbox."))
		db.sql(
			"""insert into `tabMicrosoft Creation Intent`
				(name, creation, modified, owner, modified_by, docstatus, idx,
				 event_name, connection_digest, approval_digest, transaction_id)
			values (%s, NOW(), NOW(), %s, %s, 0, 0, %s, %s, %s, %s)""",
			(name, event.owner, event.owner, event.name, connection,
			 calendar_binding.digest(event.creation, event.custom_microsoft_pending_changes), transaction_id),
		)
		db.commit()
	return transaction_id


def remember(event_name, transaction_id, ms_id):
	"""An ID for investigation if the Event write fails. Never use it to guess a link."""
	with closing(microsoft_graph.independent_db()) as db:
		db.sql(
			"""update `tabMicrosoft Creation Intent` set returned_id=%s, modified=NOW()
			where name=%s and transaction_id=%s""",
			(ms_id, calendar_binding.digest(event_name), transaction_id),
		)
		db.commit()


def retire(event_name, transaction_id, *, linked_id=None):
	"""After commit, a savepoint rollback may have removed the acknowledgement.

	The caller's snapshot can predate the reservation. Use a fresh connection
	and never release a different attempt, even if an Event number is reused.
	"""
	with closing(microsoft_graph.independent_db()) as db:
		if linked_id is not None:
			rows = db.sql("select custom_microsoft_event_id from `tabEvent` where name=%s", event_name)
			if not rows or rows[0][0] != linked_id:
				return
		db.sql(
			"delete from `tabMicrosoft Creation Intent` where name=%s and transaction_id=%s",
			(calendar_binding.digest(event_name), transaction_id),
		)
		db.commit()
