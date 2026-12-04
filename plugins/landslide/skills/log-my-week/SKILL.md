---
name: log-my-week
description: Fill gaps in the person's LL CRM timesheet by comparing their client meetings (and optionally their Outlook calendar) with the time they've logged, then logging what they confirm. Use for "log my week", "what time am I missing", "fill in my hours".
---

# Log my week

Follow the `ll-crm` skill's house rules. Never log anything the person hasn't confirmed.
On a schedule, stop after step 5: the proposed table is the report, and each row goes in the
"Ready for you to approve" list.

1. Period: this week (Monday to today) unless they say otherwise. `whoami` for their id.
2. What's logged: `list_time` for the period (their own).
3. What happened:
   - `list_meetings` for the period; keep meetings where they're an attendee or organiser
     (their email in `attendees` / `organizerAddress`, or their name in `mailboxes`).
   - If an Outlook/Microsoft connector is available, their calendar adds context, but only
     client meetings can be logged against an engagement.
4. Match each meeting to an engagement (the meeting's engagement if set, else the client's
   only open engagement; otherwise ask). Skip meetings that already have time that day on
   that engagement.
5. Propose a table: date · client / engagement · hours (meeting length, rounded to 0.25) ·
   note (meeting title) · billable (app default). Ask which rows to log and whether to add
   non-meeting work (e.g. "3h on the model Tuesday").
6. Log the confirmed rows with `log_time`, then show the week's total by day.
