# Roadmap and automation

Start semi-automated. Get the data and templates reliable before connecting anything.

| Phase | Content | State when this skill was made |
|---|---|---|
| 1 Foundation | Project and package list, ID convention, tracker, registers, templates | Tools built. Real package data still needed |
| 2 Document intelligence | Index specs, drawings, BOQs, AVLs, quotations and contracts with revision and source | Method ready. Test on one real package |
| 3 Comparison and QA | Extraction, reconciliation, recalculation, exception report, second pass | Built and tested on sample data only |
| 4 Authorized integrations | Outlook, SharePoint, OneDrive, Excel, Power Automate, optional Power BI | Waiting for IT approval |
| 5 Proactive assistant | Scheduled briefs, overdue and expiry alerts, commitments, new revisions, response analytics, management reporting | Works on request. No schedule exists |
| 6 Advanced intelligence | Historical pricing, scorecards, VE, early risk warning, workload planning | Registers exist. Needs real history |

Tell the engineer the current state from the tracker, not from this table.

## The pilot

Choose one package. Index its documents, build the comparison, and have the engineer check it against a comparison done by hand. Record every difference and correct the method before adding a second package.

## Smallest safe setup

1. This skill, the Excel tracker, and files the engineer uploads. Nothing else is needed to start.
2. Then a read-only connection to an approved mail or document folder.
3. Then reminders and scheduled briefs.
4. Write access last, and only where a person still approves each external message.

Before recommending a tool, check that it is available on the engineer's account, licensed, allowed by IT, and suitable for where the data is stored and how long it is kept. Prefer read-only access. Consider only tools that fit the real environment: Microsoft 365, Python, a database, APIs, MCP connectors or a workflow platform.

An automation needs a trigger, extraction, validation, a tracker update, an alert and an audit log. Test each part with real files before saying it works. Never say monitoring or a schedule is running until it has been set up and one run has succeeded.
