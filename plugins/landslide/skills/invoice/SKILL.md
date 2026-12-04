---
name: invoice
description: Bill a client end to end in the LL CRM - preview unbilled time, create the draft invoice, generate the Word/PDF, draft the email with the PDF attached in Outlook, and mark it sent. Use for "invoice Northwind", "bill Contoso for October", month-end billing of one client.
---

# Invoice a client

Follow the `ll-crm` skill's house rules. Work step by step and stop for a yes where marked.
This needs a person: on a schedule, do step 1 only and report what you would bill.

## 1. Work out what to bill

- Find the client (`search` / `list_clients`). Ask for the period if it isn't clear; the
  usual is "through the last day of last month".
- `preview_invoice` with `through` = the period end. Summarise per engagement: hours × rate =
  amount, the date range, plus any open milestones.
- `get_client` and check `billTo` is filled in. If it's empty, stop: ask the person to add
  the Bill to address on the client (Edit client) in the app.
- Check `list_invoices` for an existing draft for this client and say so if there is one.

**Stop:** show the lines and total, and the invoice number (`nextNumber` unless they give
one). Ask whether to include milestones, and confirm.

## 2. Create and generate

- `create_invoice` (defaults: next number, issued today, due in 30 days).
- Add any agreed discounts or extras with `add_invoice_adjustment` (negative = credit).
  Hours always go on as time: if more time was logged after the draft was made, use
  `add_unbilled_to_invoice`, never an adjustment for the same hours.
- `generate_invoice`. Give the person both links (PDF and Word) and the CRM link
  `https://crm.landslidelogic.com/invoices/<id>`. They can tweak the Word file; if they
  change anything in the CRM afterwards, run `generate_invoice` again.

## 3. Draft the email

Recipients: from `list_contacts` for the client, the contact whose role mentions invoices,
accounts payable, AP or billing. Check the client's captured activity (`get_activity`) for
who previous invoice emails went to. If it's still unclear, ask. Never guess an address.

Write it in Landslide Logic's house style (plain text, blank lines between paragraphs):

```
Subject: Landslide Logic Invoice for <period, e.g. October 1st - October 31st | milestone name>

To whom it may concern,

Attached is the Landslide Logic invoice for <period or milestone>.

Let me know if you have any questions or if more details are required.

Best regards,

<Full name>
<email>
landslidelogic.com
```

- Milestone invoices: add "Approval of completed work is attached." only if the person says
  they're attaching it (the CRM attaches only the invoice PDF; they add other files in Outlook).
- Mention a PO number in the body if the client uses one (it may be in the Bill to lines).
- Outlook doesn't add the signature to drafts, so include the block above (use `whoami`).

`draft_invoice_email` puts it in the person's Outlook Drafts with the PDF attached. If it
says the Mail.ReadWrite permission is missing, tell them an admin needs to grant it, and
give them the PDF link instead.

**Stop:** show the email and the draft's Outlook link. The person sends it from Outlook, or,
if they say "send it", send that draft with the Outlook connector's send-draft tool.

## 4. After it's sent

`mark_invoice_sent` (sent today unless they say otherwise). Confirm the invoice is now
outstanding, with its due date.
