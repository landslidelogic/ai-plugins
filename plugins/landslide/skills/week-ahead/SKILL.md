---
name: week-ahead
description: A Monday brief from the LL CRM - this week's client meetings with a short prep for each, to-dos due, deals expected to close, and money to chase. Use for "my week ahead", "what's on this week", or a scheduled Monday run.
---

# Week ahead

Follow the `ll-crm` skill's house rules. Read only; when scheduled, follow its unattended rules.

Period: Monday to Sunday of the current week (or the coming week if run at the weekend).
`whoami` first: the brief is for that person, but include the whole team's client meetings
and flag theirs.

Gather:

- `list_meetings` for the period (skip cancelled ones).
- For each client with a meeting: `get_notes` (last two entries), `get_activity` (last few
  emails), and its open items from `list_action_items`.
- `list_action_items`: to-dos owned by this person, and anything dated this week or earlier.
- `list_engagements` with `stageKind: "pipeline"`: expected close this week or already past.
- `list_invoices`: overdue, and due this week.

Write:

```
## Week of <Mon date>
**Meetings:** by day - time, client, title, who's going; under each, 2-3 prep bullets
(where things stand, open items, anything they asked us for).
**Your to-dos:** due this week or overdue (with the client and note).
**Pipeline:** deals expected to close this week or slipping (value, stage, next step).
**Money:** overdue invoices (days late) and invoices due this week.
**Ready for you to approve:** suggested actions, one line each.
```

Keep it to what's useful on a Monday morning; leave out empty sections.
