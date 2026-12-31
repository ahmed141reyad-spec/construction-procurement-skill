# Projects, packages and documents

## LEARN PROJECT

1. List every file received. For each: type, document number, title, revision, date, package, original file name, pages, and whether it is current or superseded.
2. Add them to the Document Register. Keep the original file name even if you suggest a standard one.
3. Record project facts and milestones with their source. Mark anything unsupported as To verify.
4. Report conflicts: two current revisions, a drawing newer than the BOQ, a specification that is referenced but missing.
5. Return the updated tracker and ask the one question that unblocks the most work.

Standard name: `PROJECT_PACKAGE_DOCUMENTTYPE_DOCUMENTNO_REV##_YYYY-MM-DD.ext`, for example `TOWER_POOL_QUOTATION_SUPPLIERX_REV01_2026-12-31.pdf`.

`tracker.py folders DIR --code DEMO_TOWER --packages "Aluminium,BMU"` creates the standard 17-folder structure.

## PACKAGE START

Read the BOQ, drawings, specifications, schedules, addenda and correspondence that are available for the package. Produce:

1. Scope and inclusions
2. Required systems, materials, brands and performance
3. Drawing, specification and BOQ references
4. Who does design, supply, installation, testing, commissioning and interfaces
5. Samples, mock-ups, warranties, guarantees, approvals and handover requirements
6. Missing information and conflicts between documents
7. RFQ attachments and instructions to bidders
8. Clarifications and RFIs to raise
9. Procurement and commercial risks
10. Next actions, with owner and date

Then add the package, documents, risks and actions to the tracker. If the quantities or requirements are clear enough, offer the RFQ and the supplier return form (`references/rfq-and-email.md`).

Look closely at interfaces, because that is where scope gets lost: builder's work, power and drainage points, embedded items, access equipment, waterproofing, attendance, storage, protection, cleaning, authority fees, spare parts, training, as-built drawings.

## TECHNICAL CHECK

Make a table: requirement, source, supplier statement, evidence, result, action.

- Result is Compliant, Deviation, Not stated or Clarification required.
- Compliant needs evidence with a page number.
- For an alternative product, compare the properties the specification asks for, not the brand reputation.
- State which points need the consultant or the technical reviewer. You prepare the check. They approve it.

## SCOPE GAP CHECK

Compare in both directions: BOQ against drawings and specifications, then the RFQ or offers against all three. Classify each gap:

- **Missing**: required, but not in the BOQ or the offer
- **Conflict**: two documents disagree. Quote both. Do not choose one unless the contract gives the order of precedence
- **Unclear**: possible gap, needs an answer

For each gap give the sources, the possible effect on cost or time (marked potential), and a ready-to-send question.
