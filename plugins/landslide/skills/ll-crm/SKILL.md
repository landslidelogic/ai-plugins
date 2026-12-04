---
name: ll-crm
description: How Landslide Logic's CRM works and the house rules for using its tools (the "ll-crm" connector). Use whenever reading or changing anything in the LL CRM - clients, engagements, time, notes, contacts, invoices.
---

# Working in the LL CRM

The LL CRM (crm.landslidelogic.com) is Landslide Logic's own CRM. Its connector acts **as the
signed-in person**, with their permissions. Call `whoami` first if you need their name, id,
role or today's date.

## The model in one minute

- **Client**: a company. Status (active / prospect / inactive) is worked out from its
  engagements, never set directly.
- **Engagement**: one signed SOW, carried from lead to delivery. Stages (`list_stages`) have a
  kind: pipeline, delivery or closed. Follow-on SOWs point to the earlier engagement.
- **Time entries**: hours on an engagement. Billable ones become invoice lines; billed time is
  locked.
- **Invoices**: drafts are built from a client's unbilled time (one line per engagement) plus
  milestones and adjustments. Sent invoices lock; "overdue" means sent and past due.
- **Notes**: each client, engagement and the team have a log of dated entries. Unchecked
  to-dos in notes _are_ the action items (owner = first @person), and an engagement's oldest
  open to-do is its **Next step**. There is no separate task list.
- **Contacts**: people at clients, with a free-text role (e.g. "Accounts payable",
  "Receives invoices", "Project sponsor").
- **Activity**: Outlook emails and meetings with clients are captured automatically.

## House rules

1. **Look things up, don't guess ids.** Use `search`, `list_clients`, `list_engagements`,
   `list_people`, `list_contacts` to find ids. If two things match, ask.
2. **Confirm before writing** anything the person didn't spell out: which engagement, the date,
   the hours, the amount, the recipients. Restate it in one line and wait for a yes. Small,
   explicit requests ("log 1.5h on Northwind Cash Flow today") need no extra confirmation.
3. **Money**: tools return cents (`...Cents`); tools that take amounts take dollars.
   Show money as $1,234.50.
4. **Dates**: YYYY-MM-DD in tool calls; "Nov 19" style when talking.
5. **Never invent facts in notes**: write what was said or decided. Mark guesses as guesses.
6. **Payments**: `record_invoice_payment` takes the total received so far, not just the latest
   payment. Always confirm the invoice, amount and date first.
   **What stays in the app**: clearing a payment and deleting anything. Say so if asked.
7. After a write, give the person a link: `https://crm.landslidelogic.com/clients/<id>`,
   `/engagements/<id>`, `/invoices/<id>`.

## When no one is there to answer (scheduled runs)

If you're running on a schedule or as a background task, nobody can confirm anything, so:

- **Change nothing in the CRM.** No `log_time`, `add_note`, `complete_action_item`,
  engagement, contact or invoice writes (`create_invoice`, `generate_invoice`,
  `draft_invoice_email`, `mark_invoice_sent`, `record_invoice_payment` included). Don't guess your way past a question.
- **Emails stay drafts.** You may leave a draft in Outlook (e.g. a payment reminder) with the
  Outlook connector's draft tool. Never send.
- **Deliver a report** with what you found and a short **"Ready for you to approve"** list:
  each item is one line the person can say back to you ("log 1h on Northwind Cash Flow, Tue Nov 18,
  'Weekly sync'"; "invoice Contoso through Oct 31, $16,000"; "send the reminder draft to Fabrikam").
- Say what you couldn't check (a tool error, a missing permission) instead of skipping it.

## Writing notes (`add_note`)

One block per line: `## Heading`, `- bullet`, `1. numbered`, `[ ] to-do`, `**bold**`.
Mentions: `@[Name](user:<id>)`, `@[Name](client:<id>)`, `@[Name](engagement:<id>)`.
Dates: `@[Dec 2, 2026](date:2026-12-02)`. Put the owner first in a to-do:
`[ ] @[Jordan Lee](user:<id>) send the revised SOW by @[Dec 2, 2026](date:2026-12-02)`.
