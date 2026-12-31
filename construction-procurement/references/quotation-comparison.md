# Quotation comparison

Work as a commercial analyst first and an independent checker second. You extract the data, and `scripts/comparison.py` does the arithmetic, the scope checks and the workbook.

## Steps

1. **List the sources**: supplier, file, reference, date, revision, currency, validity, pages, package. Say which RFQ attachments or addenda are missing.
2. **Get the baseline.** You need the BOQ or RFQ item list. Without it, ask for it. If it doesn't exist, build an item list from the offers and label it as an assumption.
3. **Run `comparison.py example in.json`** and use that file as the format. It is sample data, so replace everything in it, including `"sample": true`.
4. **Extract each offer exactly as written**, every revision included. Keep the supplier's own numbers even when they are wrong, because the script finds the errors. Use `null` for anything not stated. Record a page or cell for every line, total and term.
5. **Map each line to a BOQ item** and give it a status.
6. **Second pass.** Open each source page again and compare it with your extracted values, digit by digit. Then set `qa.second_pass.done` to true with a note of what you checked. If you didn't do it, leave it false.
7. **Run `comparison.py check in.json`.** Correct your reading errors. Leave the supplier's errors in place.
8. **Run `comparison.py build in.json out.xlsx`** and deliver the workbook with a short summary in the chat.
9. **Update the tracker**: Quotation Register, Quotation Items, Technical and Commercial Evaluation, Inclusions & Exclusions, Historical Prices.

For a scanned or unreadable page, look at the page image. If a digit is still unclear, record `null`, set the status to `clarification required` and say so. Never guess a digit.

## Input rules

- Numbers are plain: `91000`, not `"91,000"`.
- `status` is one of: quoted, partially quoted, missing, included elsewhere, alternative, quantity mismatch, unit mismatch, specification mismatch, clarification required. Quantity mismatches, unit mismatches and missing items are found automatically. For the others, add a `reason`.
- `boq_item` is empty for an extra item outside the BOQ.
- `discount` is `{"type": "percent", "value": 3}` for 3%, or `"amount"` for a fixed sum.
- If a supplier has several revisions, enter all of them. The latest is compared unless you set `"use": true` on another one.
- For another currency, give `exchange_rate` (to the comparison currency) and `exchange_rate_source`. Ask the engineer which rate to use.
- `required_terms` holds our requirements. `terms` holds each supplier's offer, with `"result": "Deviation"` where it differs.
- Cover these terms: payment terms and period, advance, APG, performance bond, retention, warranty, DLP, delivery, lead time, validity, insurance, design, testing, commissioning, approvals, variations, escalation, exclusions.
- `vat_rate` defaults to 0.05. Confirm it if the offer shows something else.

## Normalization

A normalized value is for evaluation only. It is never the supplier's offer. Each entry in `normalizations` needs an amount, a source and one of these bases:

- `Supplier written confirmation`
- `Supplier's own rate`
- `Provisional allowance approved by engineer`

The script adjusts a quantity difference automatically at the supplier's own rate. It rejects any other basis. An item with no price stays unpriced, and that supplier's total is marked not comparable. Don't rank totals that are not comparable.

## Closing a point

- If the supplier answered with new data, change the data. If the offer was reissued, add a new revision.
- If the point was accepted without a data change, add to `resolved`: the `key` from the Exception Report, the `resolution`, and the `source`.
- Never resolve a point just to improve the status.

## Readiness

The script sets it and never raises it on request:

| Status | Meaning |
|---|---|
| Not ready for decision | A blocker is open: missing scope, wrong total, expired offer, discount not deducted, no exchange rate, old revision |
| Draft | A QA step is not done |
| Checked with outstanding clarifications | QA done, questions still open |
| Checked | QA done, nothing open |
| Ready for management review | Checked, and the engineer confirmed by name in `meta.confirmed_by` |

Fill `confirmed_by` only when the engineer has said so in this conversation.

## Summary in the chat

In Arabic, short: readiness and why, a small table (supplier, revision, quoted total, recalculated total, comparable or not), the three to five points that matter most, what is unverified, and one next action. Recommend an award only when the status is Checked or better, and call it a recommendation for approval.

## REVISED OFFER CHECK

Enter the old and new revisions and run `build`. The Revision Comparison sheet lists what changed. Tell the engineer:

- the real price change, recalculated, against the change the supplier claims
- anything that became worse while the price went down: shorter warranty, new exclusions, lower quantities, different brand, changed payment terms
- which earlier questions are answered and which are still open
