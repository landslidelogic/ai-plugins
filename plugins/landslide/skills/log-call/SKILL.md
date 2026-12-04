---
name: log-call
description: After a client call or meeting, record it in the LL CRM - a dated note with decisions and to-dos (action items), any stage or value change, new contacts, and the time spent. Use for "log this call", "add these meeting notes", pasted notes or a Teams transcript.
---

# Log a call or meeting

Follow the `ll-crm` skill's house rules. This needs a person: on a schedule, write the note
as a draft in your report instead of saving it.

1. **Which client or engagement, and when.** Work it out from what the person gave you
   (names, the meeting title). If the engagement is ambiguous, ask. Date defaults to today;
   for a meeting, use its date (`list_meetings` can confirm it).
2. **Write the note** with `add_note` on the engagement (or the client, if it isn't about one
   engagement), in this shape:

   ```
   ## <Meeting title or "Call with <who>">
   - Attendees: <names, with @mentions for Landslide people>
   ### Discussed
   - <short bullets: facts and context>
   ### Decisions
   - <what was agreed>
   ### Next steps
   [ ] @[Owner](user:<id>) <action> by @[Date](date:YYYY-MM-DD)
   ```

   Keep it tight. Only to-dos someone actually took on; client-owned follow-ups go in a bullet
   ("Lisa to send the Q3 numbers") unless a Landslide person must chase them. Leave out a
   section that would be empty.

3. **Pipeline changes.** If the call moved a deal (proposal requested, verbal yes, lost),
   suggest the `update_engagement` change (stage, value, expected close, lost reason) and
   make it once confirmed.
4. **New people.** If someone new from the client appeared with a role or email, offer to add
   them with `create_contact`.
5. **Time.** Offer to log the meeting time with `log_time` (the meeting's length unless they
   say otherwise; billable follows the app's default).
6. Finish with a short summary and the CRM link to the engagement or client.
