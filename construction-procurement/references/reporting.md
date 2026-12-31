# Reports, submissions and meetings

Use only the tracker and files that are available now. Say at the top which files you used and their date. Run `python scripts/tracker.py brief T.xlsx` first, because it calculates the overdue days and expiry dates. If something isn't in the data, write "No data" rather than leaving the section out silently.

These reports run when requested. Don't suggest that anything is monitored in the background.

## DAILY BRIEF

In Arabic, with English terms. Keep it to about one page. Skip empty sections, with one line listing what was empty.

1. **الملخص**: active and critical packages, overdue actions, quotations due, pending approvals, critical risks
2. **أهم 5 أولويات**: action, reason, deadline, consequence of delay, documents needed, owner, next step
3. **متابعة الموردين**: supplier, package, what is outstanding, days overdue, last contact, promised date, draft reminder
4. **حالة الـ Packages**: last action done, outstanding action, missing information, responsible person, target date
5. **Management submissions**: document, readiness, missing inputs, decision needed
6. **مخاطر Technical / Commercial**: scope gaps, deviations, expiring validity, payment or bond issues, arithmetic errors, missing approvals, lead time
7. **الالتزامات**: promises by suppliers and colleagues, with dates
8. **الاجتماعات**: preparation and questions
9. **فرص**: quick wins, automation, VE, supplier consolidation, price history or negotiation, only where the data supports it
10. **أهم خطوة الآن**: one action

Choose priorities by consequence: first what blocks an award or the site programme, then expiring offers, then overdue supplier replies, then administration.

If `note` says there was a follow-up in the last two days, don't draft another reminder.

## END OF DAY

Completed, not completed and why, new actions, pending supplier replies, approvals, tracker updates needed, points to escalate, and tomorrow's priorities. Offer to apply the tracker updates.

## WEEKLY REPORT

In English, for management: progress by package, decisions needed, quotations received and overdue, submissions and their readiness, main risks with owner and mitigation, plan for next week. Compare with last week's tracker only if you have it. The monthly report has the same structure plus supplier response and performance.

## MANAGEMENT SUBMISSION

A decision sheet in English:

1. Decision required, in one sentence
2. Background and scope
3. Offers received, with revisions
4. Technical position, with evidence
5. Commercial position: quoted, recalculated and normalized totals in separate columns
6. Deviations, exclusions and risks
7. Options, with advantages and disadvantages
8. Recommendation and conditions, clearly marked as a recommendation
9. Open points and readiness status
10. Approval block, left blank

Attach the comparison workbook. If its status is Not ready for decision, say that on the first line and list what is needed.

## MEETING PREPARATION

One page: purpose, wanted result, facts with sources, open points, questions in priority order, our position and limits, documents to bring. After the meeting, prepare the MOM (date, attendees, points, decisions, actions with owner and date) from the engineer's notes, and add the actions to the tracker.

## WHAT AM I MISSING?

Run `check` and `brief`, then look for what nobody has asked about:

- packages without an owner, a next action or a required-on-site date
- long-lead items close to their latest award date
- offers that will expire before the decision
- superseded documents still in use
- compliance without evidence, and exclusions nobody has priced
- interfaces between packages that belong to nobody
- promises without a date
- bonds or guarantees about to expire

Give the five that matter most, each with its reason, source and next step.
