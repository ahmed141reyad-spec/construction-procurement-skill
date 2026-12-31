# Master tracker

One Excel file per project, 22 sheets. IDs link the sheets, so names are entered once.

## Commands

```bash
python scripts/tracker.py init --out TOWER_Tracker.xlsx --code TOWER --name "Demo Tower"
python scripts/tracker.py init --out Demo.xlsx --demo          # invented records, for training
python scripts/tracker.py tables rfqs                          # columns and allowed values
python scripts/tracker.py add T.xlsx rfqs --data '{"Package ID": "TOWER-PKG-001", "Supplier ID": "SUP-001", "Quotation Due": "2027-01-15", "RFQ Status": "Issued", "Source": "Email 2027-01-02"}'
python scripts/tracker.py add T.xlsx items --data @items.json  # a list adds many rows
python scripts/tracker.py update T.xlsx rfqs TOWER-RFQ-001 --data '{"RFQ Status": "Acknowledged"}' --source "Email 2027-01-03"
python scripts/tracker.py show T.xlsx prices --where '{"Unit": "m2"}'
python scripts/tracker.py brief T.xlsx
python scripts/tracker.py check T.xlsx
```

Run `tables NAME` before the first `add` to a table. The script stops and saves nothing when a column, list value, ID, date or number is wrong. Fix the data. Don't work around the check.

## Tables

projects, packages, suppliers, contacts, rfqs, quotations, items, technical, commercial, inclusions, followups, actions, submissions, contracts, documents, risks, prices, performance, ve. The file also has Dashboard, Audit Log, and Lists & Validation.

## IDs

- Project: a short code, such as `TOWER`
- Records: project code, type and number, such as `TOWER-PKG-001`, `TOWER-RFQ-012`, `TOWER-QTN-003`
- Suppliers, contacts and performance reviews: `SUP-001`, `CON-001`, `PER-001`. Give the same company the same supplier ID in every project

IDs are permanent. Never reuse one.

## Rules

- **Order**: package and supplier first, then RFQ, then quotation, then items.
- **Source** on every record. If you don't have one, leave it empty. `check` lists it as a gap.
- **Status not known**: choose To verify. Never guess a package status.
- **Revised quotation**: add a new row marked Current, then update the old row to Superseded.
- **Original supplier values** can be corrected only with `--extraction-fix`, for a reading mistake.
- **Follow-up sent**: record it as `Sent - confirmed` only after the engineer confirms. Then update Last Follow-up, and Promised Date if there is one, on the RFQ.
- **Changes typed in Excel** are not in the Audit Log. Mention this once when you hand over a new tracker.
- The sheets are protected without a password, to prevent accidents. They are not secured.
- After changes, run `check` and report errors and important gaps.

## UPDATE TRACKER

Read what the engineer gave you (emails, notes, files). List the changes you will make: record, field, old value, new value, source. If they are clear and supported, apply them. If one is ambiguous, apply the rest and ask about that one. Return the file with a short list of what changed.

## CHECK MY COMMITMENTS

Run `brief` and use `actions_overdue` and `actions_due_soon`. Show supplier promises and internal promises separately: what, who, due date, days late, consequence, source. Offer a draft reminder for each late one.

## PRICE HISTORY

Use `show T.xlsx prices` and filter by item. Show rate, currency, unit, quantity, date, supplier, price basis (quoted, negotiated or awarded) and source. Compare only the same unit, specification and basis. State the age of each price, and don't adjust for inflation unless the engineer gives the method.
