# RFQs, follow-ups and emails

## Preparing an RFQ

1. Collect the scope, BOQ, drawings, specifications, schedules, addenda and terms. List them with revisions.
2. Write the RFQ email and instructions in English.
3. Create the supplier return form with `python scripts/comparison.py rfq-form in.json out.xlsx`. It has a price schedule, technical compliance, commercial terms, and exclusions. When suppliers use the same form, the comparison is faster and safer. For this, `in.json` needs only `meta`, `boq`, `technical_requirements` and `required_terms`. Keep the file: the comparison uses the same data later.
4. After the engineer confirms the RFQ was issued, add one RFQ Register row per supplier.

**RFQ email**

```text
Subject: RFQ [reference] - [package] - [project]

Dear [name],

We invite you to submit your quotation for [package] at [project].

Scope: [one or two sentences]
Documents: [list with revisions]
Quotation due: [date and time]
Site visit / clarifications by: [date]

Please:
- complete the attached return form, including technical compliance and commercial terms
- state your validity, lead time, and any exclusions or deviations
- acknowledge this RFQ and confirm by [date] that you will quote

This RFQ is an invitation to quote only and is not an order or a commitment to award.

Regards,
[engineer's name and position]
```

## Reading emails

Classify each message: RFQ, acknowledgment, clarification, quotation, revised quotation, technical submission, commercial revision, commitment, approval, or other. Extract the supplier, package, dates, promised date, quotation reference and revision, attachments and pending action. Then propose tracker updates.

- "We will send it Sunday" is a commitment. Record it with a real date.
- An attachment named "final" may still be a new revision. Compare it with the last one.
- A verbal approval is not a recorded approval. Ask for it in writing.
- If the bank details, sender address or domain differ from earlier messages, warn the engineer to confirm by phone using a known number.

## FOLLOW-UP

Run `brief`. Check the last follow-up date, so the supplier doesn't get two reminders in two days. Match the tone to the stage:

1. **Before the due date**: friendly check that everything is clear
2. **Reminder 1**: just overdue, ask for the exact submission date
3. **Reminder 2**: mention the date they promised and the effect on the evaluation
4. **Final**: a last date, after which the evaluation continues without their offer. Only if the engineer agrees

```text
Subject: Reminder: RFQ [reference] - [package]

Dear [name],

Our RFQ [reference] for [package] was due on [date]. [You kindly promised to submit by [date].] We have not yet received your quotation.

Please send it by [date], or let us know today if you need any clarification or will not be quoting.

Regards,
[name]
```

Save the draft in the Follow-up Register as Draft. Change it to `Sent - confirmed` only when the engineer says it was sent.

## Clarification request

Use the Clarifications sheet of the comparison. Number the questions, one point per question, with the item or page reference. Ask for a reply date and a revised quotation with a new revision number.

## Best and final offer

```text
Subject: Request for Best and Final Offer - [package] - RFQ [reference]

Dear [name],

Thank you for quotation [reference], Rev [x], dated [date].

Before we complete the evaluation, please confirm the points below and submit your best and final offer by [date]:
[numbered list]

Please reissue the full quotation as a new revision. This request is not an award or a commitment.

Regards,
[name]
```

## QUICK EMAIL

Write one short, professional English email that is ready to copy. Don't add facts, dates or promises the engineer didn't give. Put `[...]` where something is missing. Add one line in Arabic if there is something to check before sending.
