---
name: prep-call
description: Brief the person before a client call using the LL CRM - recent emails and meetings, open action items, engagement status, unbilled time and invoice status, on one page. Use for "prep me for Northwind", "catch me up on Contoso", "what's going on with Fabrikam".
---

# Prep for a client call

Follow the `ll-crm` skill's house rules. Read only; change nothing.

Gather (in parallel where you can):

- `get_client` (contacts with roles, engagements) and `list_engagements` for the client.
- `get_activity` for the client (last ~20 emails and meetings).
- `get_notes` for the client and the active engagement(s) (last few entries).
- `list_action_items`, filtered to this client.
- `list_time` with `clientId` and `unbilledOnly: true` (everyone).
- `list_invoices` for the client.
- Upcoming meetings: `list_meetings` with `clientId` from today.

Then write one page:

```
## <Client> - <date>
**Where things stand:** 2-3 sentences (engagements and stages, what's in flight).
**Since we last spoke:** the last few emails/meetings that matter, newest first, with dates.
**Open items:** our to-dos (owner, due) and anything they owe us.
**Money:** unbilled hours ($), outstanding and overdue invoices.
**People:** who's who on their side (role), and who's on the call if known.
**Suggested talking points:** 3-5 bullets.
```

Say what you couldn't find rather than filling gaps. Link the client:
`https://crm.landslidelogic.com/clients/<id>`.
