---
name: month-end
description: Landslide Logic's month-end billing review in the LL CRM - unbilled time by client, overdue and outstanding invoices, drafts waiting, and which clients to invoice. Use for "month end", "what do we need to bill", "billing review".
---

# Month-end review

Follow the `ll-crm` skill's house rules. This is a review; create nothing until asked.
On a schedule, follow its unattended rules: reminders stay Outlook drafts, and invoices go in
the "Ready for you to approve" list.

Period: through the last day of the previous month, unless the person says otherwise.

1. `list_time` with `everyone: true`, `unbilledOnly: true`, `to` = period end. Group by
   client and engagement: hours, $ at each engagement's rate (from `preview_invoice` per
   client, which also lists open milestones).
2. `list_invoices`: drafts not yet sent, sent and outstanding, overdue (with days late).
3. `list_time` for the month (everyone) to spot people or engagements with no time at all.

Report:

```
## Month end - <Month YYYY>
**To invoice:** a table of client · engagements · hours · amount · milestones ready.
**Drafts waiting:** number · client · total · created.
**Overdue:** number · client · amount · days late · last reminder (check get_activity).
**Outstanding (not yet due):** number · client · amount · due.
**Worth a look:** gaps in time, engagements with no activity, anything odd.
```

Then offer: invoice a client now (follow the `invoice` skill, one client at a time), or draft
a reminder for an overdue one. For reminders, reply on the original invoice email thread when
it's in the activity, in this style: "Following up as a reminder that I have not yet received
payment for the invoice below. Please let me know if you need anything from my side to
process the payment." Use the Outlook connector to draft it; never send without a yes.
