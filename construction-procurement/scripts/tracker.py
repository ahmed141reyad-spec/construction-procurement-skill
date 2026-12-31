#!/usr/bin/env python3
"""Master Procurement Tracker: create it, add/update records safely, and report on it.

  tracker.py init    --out T.xlsx --code TOWER --name "Project name" [--demo]
  tracker.py tables  [TABLE]                       columns and allowed values
  tracker.py add     T.xlsx TABLE --data JSON      one object or a list; IDs are assigned
  tracker.py update  T.xlsx TABLE ID --data JSON --source "why / evidence"
  tracker.py show    T.xlsx TABLE [--where JSON]
  tracker.py brief   T.xlsx [--date YYYY-MM-DD] [--days 7]
  tracker.py check   T.xlsx                        integrity and data-gap report
  tracker.py folders DIR --code DEMO_TOWER [--packages "Aluminium,BMU"]

--data accepts inline JSON or @file.json. Every add/update is written to the Audit Log.
"""
import argparse, json, os, sys, tempfile
from copy import copy
from datetime import date, datetime, timedelta, timezone
from difflib import get_close_matches
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Protection
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

sys.path.insert(0, str(Path(__file__).parent))
import xl_style as s

HEAD, FIRST = 4, 5            # header row, first data row
TODAY = "Dashboard!$C$4"      # every date formula uses this one cell

LISTS = {
    "Package Status": ["To verify", "Not Started", "Document Review", "RFQ Preparation", "RFQ Issued",
                       "Quotations Received", "Technical Evaluation", "Commercial Evaluation", "Negotiation",
                       "Management Submission", "Approved", "LOA Issued", "Contract Signed", "On Hold", "Cancelled"],
    "Priority": ["Critical", "High", "Medium", "Low"],
    "Package Type": ["Supply Only", "Supply & Install", "Subcontract", "Design & Build", "To verify"],
    "Verification": ["Verified", "To verify", "Conflict"],
    "Supplier Type": ["Manufacturer", "Distributor", "Supplier", "Installer", "Specialist Subcontractor",
                      "Design & Build Contractor", "To verify"],
    "AVL Status": ["On AVL", "Not on AVL", "Submitted", "Rejected", "To verify"],
    "Claim Basis": ["Self-declared", "Public reference", "Internal approval", "Personally verified", "Unverified"],
    "RFQ Status": ["Draft", "Issued", "Acknowledged", "Clarification", "Quotation Received", "Declined", "Cancelled"],
    "Revision State": ["Current", "Superseded"],
    "Readiness": ["Draft", "Checked", "Checked with outstanding clarifications",
                  "Ready for management review", "Not ready for decision"],
    "Item Status": ["Quoted", "Partially quoted", "Missing", "Included elsewhere", "Alternative", "Quantity mismatch",
                    "Unit mismatch", "Specification mismatch", "Clarification required"],
    "Evaluation Result": ["Compliant", "Deviation", "Not stated", "Clarification required"],
    "Inclusion Type": ["Inclusion", "Exclusion", "Qualification", "Assumption"],
    "Basis": ["Confirmed", "Potential"],
    "Message Status": ["Draft", "Authorized", "Sent - confirmed"],
    "Action Type": ["Action", "Supplier commitment", "Internal commitment"],
    "Action Status": ["Open", "In Progress", "Done", "Cancelled"],
    "Decision": ["Pending", "Approved", "Approved with comments", "Returned", "Rejected"],
    "Contract Type": ["LOA", "Subcontract", "Purchase Order", "Amendment"],
    "Contract Status": ["Draft", "Under Review", "Issued", "Countersigned", "Signed", "Closed"],
    "Document Type": ["BOQ", "Drawing", "Specification", "Schedule", "Addendum", "AVL", "RFQ", "Quotation",
                      "Technical Submission", "Comparison", "LOA", "Contract", "Correspondence", "Other"],
    "Price Basis": ["Quoted", "Negotiated", "Awarded"],
    "Approval": ["Proposed", "Under Review", "Approved", "Rejected"],
    "Risk Status": ["Open", "Mitigated", "Closed"],
    "Currency": ["AED", "USD", "EUR", "GBP", "SAR", "CNY", "INR"],
    "Yes/No": ["Yes", "No"],
}

SUP = ('IF({Supplier ID}="","",IFERROR(INDEX(\'Supplier Register\'!$B$5:$B$304,'
       'MATCH({Supplier ID},\'Supplier Register\'!$A$5:$A$304,0)),"ID not found"))')
PKG = ('IF({Package ID}="","",IFERROR(INDEX(\'Master Packages\'!$D$5:$D$304,'
       'MATCH({Package ID},\'Master Packages\'!$A$5:$A$304,0)),"ID not found"))')

# column = (header, width, type). type: text|date|num|money|list:<name>|ref:<table>|calc:<date|num|money|text>:<formula>
# A trailing "!" on the header marks a value that must be present for the record to be reliable.
T = {
    "projects": ("Projects", None, 20, "One row per project. Keep one tracker file per project so data never mixes.", [
        ("Project ID!", 13, "text"), ("Project Name!", 32, "text"), ("Client", 24, "text"), ("Main Contractor", 28, "text"),
        ("Consultant", 24, "text"), ("Location", 22, "text"), ("Contract No.", 18, "text"), ("Start Date", 13, "date"),
        ("Completion Date", 13, "date"), ("Verification!", 14, "list:Verification"), ("Source!", 30, "text"), ("Notes", 36, "text")]),
    "packages": ("Master Packages", "PKG", 300, "One row per procurement package.", [
        ("Package ID!", 15, "text"), ("Project ID!", 12, "ref:projects"), ("Package Code", 12, "text"), ("Package Name!", 24, "text"),
        ("Scope Summary", 36, "text"), ("Package Type", 18, "list:Package Type"), ("Priority", 11, "list:Priority"),
        ("Status!", 22, "list:Package Status"), ("Budget (AED)", 16, "money"), ("Required On Site", 13, "date"),
        ("Lead Time (days)", 11, "num"),
        ("Latest Award Date", 13, 'calc:date:IF(OR({Required On Site}="",{Lead Time (days)}=""),"",{Required On Site}-{Lead Time (days)})'),
        ("Days to Award Deadline", 12, 'calc:num:IF({Latest Award Date}="","",{Latest Award Date}-@T)'),
        ("Last Completed Action", 30, "text"), ("Next Action!", 30, "text"), ("Next Action Date", 13, "date"), ("Owner!", 18, "text"),
        ("Missing Information", 32, "text"), ("Source!", 28, "text"), ("Notes", 30, "text")]),
    "suppliers": ("Supplier Register", "SUP", 300, "Record how each claim was verified. A claim on a supplier's own website is self-declared.", [
        ("Supplier ID!", 13, "text"), ("Company Name!", 30, "text"), ("Supplier Type!", 22, "list:Supplier Type"), ("Trade", 24, "text"),
        ("Location", 18, "text"), ("Website", 26, "text"), ("AVL Status!", 14, "list:AVL Status"), ("Experience / References", 36, "text"),
        ("Claim Basis!", 18, "list:Claim Basis"), ("Verified On", 13, "date"), ("Source!", 30, "text"), ("Notes", 30, "text")]),
    "contacts": ("Supplier Contacts", "CON", 300, "Only contacts taken from a real source. Never guess an email address.", [
        ("Contact ID!", 13, "text"), ("Supplier ID!", 13, "ref:suppliers"), ("Supplier", 28, "calc:text:" + SUP), ("Contact Name!", 24, "text"),
        ("Position", 22, "text"), ("Email", 30, "text"), ("Phone", 20, "text"), ("Verification!", 14, "list:Verification"),
        ("Source!", 30, "text"), ("Notes", 28, "text")]),
    "rfqs": ("RFQ Register", "RFQ", 300, "One row per supplier invited. Days Overdue counts from the promised date if there is one, otherwise the due date.", [
        ("RFQ ID!", 14, "text"), ("Package ID!", 15, "ref:packages"), ("Package", 20, "calc:text:" + PKG), ("Supplier ID!", 13, "ref:suppliers"),
        ("Supplier", 28, "calc:text:" + SUP), ("RFQ Reference", 20, "text"), ("RFQ Revision", 10, "text"), ("Date Issued", 13, "date"),
        ("Acknowledged On", 13, "date"), ("Quotation Due!", 13, "date"), ("Promised Date", 13, "date"), ("Received On", 13, "date"),
        ("RFQ Status!", 18, "list:RFQ Status"),
        ("Days Overdue", 10, 'calc:num:IF(OR({RFQ ID}="",{Received On}<>"",{RFQ Status}="Draft",{RFQ Status}="Quotation Received",'
         '{RFQ Status}="Declined",{RFQ Status}="Cancelled",AND({Promised Date}="",{Quotation Due}="")),"",'
         'MAX(0,@T-IF({Promised Date}<>"",{Promised Date},{Quotation Due})))'),
        ("Last Follow-up", 13, "date"), ("Source!", 30, "text"), ("Notes", 30, "text")]),
    "quotations": ("Quotation Register", "QTN", 300, "Every revision gets its own row. Mark old revisions Superseded; never overwrite them.", [
        ("Quotation ID!", 14, "text"), ("RFQ ID", 14, "ref:rfqs"), ("Package ID!", 15, "ref:packages"), ("Package", 20, "calc:text:" + PKG),
        ("Supplier ID!", 13, "ref:suppliers"), ("Supplier", 28, "calc:text:" + SUP), ("Quotation Ref!", 20, "text"), ("Revision!", 9, "text"),
        ("Quotation Date!", 13, "date"), ("Received On", 13, "date"), ("Currency!", 10, "list:Currency"),
        ("Quoted Total excl. VAT", 17, "money"), ("Quoted VAT", 14, "money"), ("Quoted Total incl. VAT", 17, "money"),
        ("Validity (days)", 10, "num"), ("Stated Expiry", 13, "date"),
        ("Valid Until", 13, 'calc:date:IF({Stated Expiry}<>"",{Stated Expiry},IF(OR({Quotation Date}="",{Validity (days)}=""),"",{Quotation Date}+{Validity (days)}))'),
        ("Days to Expiry", 10, 'calc:num:IF({Valid Until}="","",{Valid Until}-@T)'),
        ("Revision State!", 14, "list:Revision State"), ("Readiness!", 24, "list:Readiness"), ("Original File Name!", 34, "text"),
        ("Source!", 28, "text"), ("Notes", 30, "text")]),
    "items": ("Quotation Items", "QIT", 1000, "Values exactly as the supplier wrote them. The recalculated column is the check.", [
        ("Item ID!", 15, "text"), ("Quotation ID!", 14, "ref:quotations"), ("BOQ Item", 10, "text"), ("Supplier Item No.", 11, "text"),
        ("Description (as quoted)!", 44, "text"), ("Manufacturer / Model", 24, "text"), ("Unit", 8, "text"), ("Quantity", 12, "num"),
        ("Unit Rate", 14, "money"), ("Quoted Amount", 16, "money"),
        ("Recalculated Amount", 16, 'calc:money:IF(OR({Quantity}="",{Unit Rate}=""),"",ROUND({Quantity}*{Unit Rate},2))'),
        ("Difference", 13, 'calc:money:IF(OR({Recalculated Amount}="",{Quoted Amount}=""),"",{Quoted Amount}-{Recalculated Amount})'),
        ("Item Status!", 20, "list:Item Status"), ("Source!", 26, "text"), ("Notes", 28, "text")]),
    "technical": ("Technical Evaluation", "TEV", 1000, "Compliant needs evidence: a document and page, not only the supplier's statement.", [
        ("Evaluation ID!", 15, "text"), ("Quotation ID!", 14, "ref:quotations"), ("Requirement!", 42, "text"), ("Requirement Source!", 28, "text"),
        ("Supplier Statement", 36, "text"), ("Evidence", 30, "text"), ("Result!", 20, "list:Evaluation Result"),
        ("Reviewed By", 18, "text"), ("Reviewed On", 13, "date"), ("Notes", 30, "text")]),
    "commercial": ("Commercial Evaluation", "CEV", 1000, "One row per commercial term per quotation.", [
        ("Evaluation ID!", 15, "text"), ("Quotation ID!", 14, "ref:quotations"), ("Term!", 24, "text"), ("RFQ Requirement", 34, "text"),
        ("Supplier Offer", 34, "text"), ("Result!", 20, "list:Evaluation Result"), ("Source!", 28, "text"), ("Notes", 30, "text")]),
    "inclusions": ("Inclusions & Exclusions", "INX", 500, "A cost risk stays Potential until a document confirms it.", [
        ("Record ID!", 15, "text"), ("Quotation ID!", 14, "ref:quotations"), ("Type!", 14, "list:Inclusion Type"), ("Description!", 46, "text"),
        ("Impact", 34, "text"), ("Basis!", 12, "list:Basis"), ("Action", 30, "text"), ("Source!", 28, "text"), ("Notes", 28, "text")]),
    "followups": ("Follow-up Register", "FUP", 500, "Use Sent - confirmed only after the engineer confirms the message went out.", [
        ("Follow-up ID!", 15, "text"), ("RFQ ID!", 14, "ref:rfqs"), ("Follow-up Date!", 13, "date"), ("Channel", 12, "text"), ("Reminder No.", 10, "num"),
        ("Message Summary!", 44, "text"), ("Message Status!", 17, "list:Message Status"), ("Response", 34, "text"),
        ("Promised Date", 13, "date"), ("Source!", 28, "text"), ("Notes", 28, "text")]),
    "actions": ("Commitments & Actions", "ACT", 500, "Internal actions and every promise a supplier or colleague makes.", [
        ("Action ID!", 14, "text"), ("Package ID", 15, "ref:packages"), ("Package", 20, "calc:text:" + PKG), ("Supplier ID", 13, "ref:suppliers"),
        ("Supplier", 28, "calc:text:" + SUP), ("Type!", 19, "list:Action Type"), ("Description!", 44, "text"), ("Owner!", 18, "text"),
        ("Priority!", 11, "list:Priority"), ("Raised On", 13, "date"), ("Due Date!", 13, "date"), ("Status!", 13, "list:Action Status"),
        ("Closed On", 13, "date"),
        ("Days Overdue", 10, 'calc:num:IF(OR({Action ID}="",{Due Date}="",{Status}="Done",{Status}="Cancelled"),"",MAX(0,@T-{Due Date}))'),
        ("Consequence of Delay", 32, "text"), ("Source!", 28, "text"), ("Notes", 28, "text")]),
    "submissions": ("Management Submissions", "MGT", 200, "Decision stays Pending until an authorized person decides.", [
        ("Submission ID!", 15, "text"), ("Package ID!", 15, "ref:packages"), ("Package", 20, "calc:text:" + PKG), ("Document!", 32, "text"),
        ("Decision Required!", 36, "text"), ("Readiness!", 24, "list:Readiness"), ("Missing Inputs", 32, "text"), ("Target Date!", 13, "date"),
        ("Submitted On", 13, "date"), ("Decision!", 20, "list:Decision"), ("Decision Date", 13, "date"), ("Decided By", 18, "text"),
        ("Days Overdue", 10, 'calc:num:IF(OR({Submission ID}="",{Target Date}="",{Submitted On}<>""),"",MAX(0,@T-{Target Date}))'),
        ("Source!", 28, "text"), ("Notes", 28, "text")]),
    "contracts": ("LOA & Contract Register", "LOA", 200, "Legal points go to an authorized legal reviewer.", [
        ("Contract ID!", 14, "text"), ("Package ID!", 15, "ref:packages"), ("Package", 20, "calc:text:" + PKG), ("Supplier ID!", 13, "ref:suppliers"),
        ("Supplier", 28, "calc:text:" + SUP), ("Type!", 16, "list:Contract Type"), ("Reference!", 22, "text"), ("Date", 13, "date"),
        ("Value", 17, "money"), ("Currency", 10, "list:Currency"), ("Payment Terms", 30, "text"), ("Advance", 16, "text"), ("APG", 16, "text"),
        ("Performance Bond", 18, "text"), ("Bond Expiry", 13, "date"), ("Retention", 16, "text"), ("Warranty", 18, "text"), ("DLP", 16, "text"),
        ("Status!", 15, "list:Contract Status"), ("Legal Review Needed!", 12, "list:Yes/No"), ("Approved By", 18, "text"),
        ("Source!", 28, "text"), ("Notes", 28, "text")]),
    "documents": ("Document Register", "DOC", 1000, "Keep the original file name even when a standard name is given.", [
        ("Document ID!", 15, "text"), ("Package ID", 15, "ref:packages"), ("Document Type!", 18, "list:Document Type"), ("Document No.", 24, "text"),
        ("Title!", 38, "text"), ("Revision!", 9, "text"), ("Document Date", 13, "date"), ("Received On", 13, "date"),
        ("Revision State!", 14, "list:Revision State"), ("Original File Name!", 38, "text"), ("Standard File Name", 42, "text"),
        ("Location", 32, "text"), ("Pages", 8, "num"), ("Source!", 26, "text"), ("Notes", 28, "text")]),
    "risks": ("Risk Register", "RSK", 300, "Likelihood and impact from 1 (low) to 5 (high). Score 15 or more is High.", [
        ("Risk ID!", 14, "text"), ("Package ID", 15, "ref:packages"), ("Package", 20, "calc:text:" + PKG), ("Risk Description!", 44, "text"),
        ("Category", 18, "text"), ("Likelihood!", 10, "num"), ("Impact!", 10, "num"),
        ("Score", 9, 'calc:num:IF(OR({Likelihood}="",{Impact}=""),"",{Likelihood}*{Impact})'),
        ("Rating", 10, 'calc:text:IF({Score}="","",IF({Score}>=15,"High",IF({Score}>=8,"Medium","Low")))'),
        ("Basis!", 12, "list:Basis"), ("Mitigation", 38, "text"), ("Owner!", 18, "text"), ("Due Date", 13, "date"),
        ("Status!", 12, "list:Risk Status"), ("Source!", 28, "text"), ("Notes", 28, "text")]),
    "prices": ("Historical Prices", "HPR", 1000, "Each price needs a source and a date. A quoted price is not an awarded price.", [
        ("Price ID!", 15, "text"), ("Package ID", 15, "ref:packages"), ("Supplier ID!", 13, "ref:suppliers"), ("Supplier", 28, "calc:text:" + SUP),
        ("Item Description!", 42, "text"), ("Specification", 32, "text"), ("Unit!", 8, "text"), ("Unit Rate!", 14, "money"),
        ("Currency!", 10, "list:Currency"), ("Quantity Basis", 12, "num"), ("Price Date!", 13, "date"), ("Price Basis!", 13, "list:Price Basis"),
        ("Quotation ID", 14, "ref:quotations"), ("Source!", 28, "text"), ("Notes", 28, "text")]),
    "performance": ("Supplier Performance", "PER", 300, "Scores from 1 (poor) to 5 (excellent), each supported by evidence.", [
        ("Review ID!", 14, "text"), ("Supplier ID!", 13, "ref:suppliers"), ("Supplier", 28, "calc:text:" + SUP), ("Package ID", 15, "ref:packages"),
        ("Review Date!", 13, "date"), ("Response", 10, "num"), ("Technical", 10, "num"), ("Commercial", 11, "num"), ("Delivery", 10, "num"),
        ("Average", 10, 'calc:num:IF(COUNT({Response},{Technical},{Commercial},{Delivery})=0,"",ROUND(AVERAGE({Response},{Technical},{Commercial},{Delivery}),1))'),
        ("Evidence!", 40, "text"), ("Assessed By!", 18, "text"), ("Notes", 28, "text")]),
    "ve": ("VE Register", "VEN", 200, "A saving stays Potential until a quotation confirms it and the alternative is approved.", [
        ("VE ID!", 14, "text"), ("Package ID!", 15, "ref:packages"), ("Package", 20, "calc:text:" + PKG), ("Original Requirement!", 36, "text"),
        ("Proposed Alternative!", 36, "text"), ("Proposed By", 20, "text"), ("Estimated Saving", 16, "money"), ("Currency", 10, "list:Currency"),
        ("Basis!", 12, "list:Basis"), ("Technical Impact!", 34, "text"), ("Programme Impact", 28, "text"),
        ("Approval Status!", 15, "list:Approval"), ("Approved By", 18, "text"), ("Source!", 28, "text"), ("Notes", 28, "text")]),
}
AUDIT = ["Timestamp", "Sheet", "Record ID", "Action", "Field", "Old Value", "New Value", "Source / Reason"]
# What the supplier offered. A new offer is a new revision, so these change only to fix a reading mistake.
ORIGINAL = {
    "quotations": {"Quotation Ref", "Revision", "Quotation Date", "Currency", "Quoted Total excl. VAT", "Quoted VAT",
                   "Quoted Total incl. VAT", "Validity (days)", "Stated Expiry", "Original File Name"},
    "items": {"Description (as quoted)", "Manufacturer / Model", "Unit", "Quantity", "Unit Rate", "Quoted Amount", "Supplier Item No."},
}
DUPLICATE = {  # fields that together identify the same real-world thing
    "suppliers": ["Company Name"], "rfqs": ["Package ID", "Supplier ID", "RFQ Revision"], "packages": ["Package Name"],
    "quotations": ["Supplier ID", "Quotation Ref", "Revision"], "documents": ["Document No.", "Revision", "Original File Name"],
}


def cols(key):
    return [(h.rstrip("!"), w, t, h.endswith("!")) for h, w, t in T[key][4]]


def die(msg):
    sys.exit(f"ERROR: {msg}")


def table(name):
    n = name.lower().strip()
    for k, v in T.items():
        if n in (k, v[0].lower(), k.rstrip("s")):
            return k
    die(f"unknown table '{name}'. Tables: {', '.join(T)}")


def dubai_today():
    return datetime.now(timezone(timedelta(hours=4))).date()


# ---------------------------------------------------------------- build
def build(code, name, demo):
    plain, padded = s.Alignment(wrap_text=True, vertical="top"), s.Alignment(wrap_text=True, vertical="top", horizontal="left", indent=1)
    wb = Workbook()
    dash = wb.active
    dash.title = "Dashboard"
    for key, (sheet, _, rows, note, _) in T.items():
        ws = wb.create_sheet(sheet)
        s.title(ws, sheet, note, demo)
        cs = cols(key)
        letter = {c[0]: L(i + 1) for i, c in enumerate(cs)}
        s.header(ws, HEAD, [c[0] for c in cs], colors=[s.GREY if c[2].startswith("calc") else s.NAVY for c in cs])
        s.widths(ws, [max(c[1], 16) if 'date' in c[2].split(':')[:2] else max(c[1], 12) for c in cs])
        last = FIRST + rows - 1
        for i, (h, _, typ, req) in enumerate(cs, 1):
            kind = typ.split(":")
            fmt = {"date": s.DATE, "money": s.MONEY, "num": s.QTY}.get(kind[1] if kind[0] == "calc" else kind[0])
            hc = ws.cell(HEAD, i)
            tip = "Calculated. Do not type here." if kind[0] == "calc" else ("Needed for a reliable record." if req else "Optional.")
            if kind[0] == "list":
                tip += " Pick from the list."
            if kind[0] == "ref":
                tip += f" Use an ID from {T[kind[1]][0]}."
            hc.comment = Comment(tip, "Tracker", width=220, height=60)
            first = ws.cell(FIRST, i)      # style one cell, then copy it down: styling each cell is slow
            first.font, first.border = s.font(), s.BORDER
            first.alignment = plain if fmt else padded
            if fmt:
                first.number_format = fmt
            if kind[0] == "calc":
                first.fill = s.fill(s.LIGHT)
            else:
                first.protection = Protection(locked=False)
            for r in range(FIRST, last + 1):
                c = ws.cell(r, i)
                c._style = copy(first._style)
                if kind[0] == "calc":
                    f = typ.split(":", 2)[2].replace("@T", TODAY)
                    for col, lt in letter.items():
                        f = f.replace("{" + col + "}", f"${lt}{r}")
                    c.value = "=" + f
            rng = f"{L(i)}{FIRST}:{L(i)}{last}"
            dv = None
            if kind[0] == "list":
                k = list(LISTS).index(kind[1]) + 1
                dv = DataValidation(type="list", formula1=f"'Lists & Validation'!${L(k)}${FIRST}:${L(k)}${FIRST + len(LISTS[kind[1]]) - 1}", allow_blank=True)
            elif kind[0] == "ref":
                rs, _, rrows, _, _ = T[kind[1]]
                dv = DataValidation(type="list", formula1=f"'{rs}'!$A${FIRST}:$A${FIRST + rrows - 1}", allow_blank=True)
            elif kind[0] == "date":
                dv = DataValidation(type="date", operator="greaterThan", formula1="36526", allow_blank=True)
            elif key == "risks" and h in ("Likelihood", "Impact") or key == "performance" and kind[0] == "num":
                dv = DataValidation(type="whole", operator="between", formula1="1", formula2="5", allow_blank=True)
            if dv:
                dv.showErrorMessage, dv.errorTitle, dv.error = True, "Check this value", "Use a listed value, a valid ID or a real date."
                ws.add_data_validation(dv)
                dv.add(rng)

        def rule(col, expr, color):
            lt = letter[col]
            ws.conditional_formatting.add(f"{lt}{FIRST}:{lt}{last}", FormulaRule(formula=[expr.format(c=f"${lt}{FIRST}")], fill=s.fill(color)))
        if "Days Overdue" in letter:
            rule("Days Overdue", 'AND(ISNUMBER({c}),{c}>0)', s.RED)
        for col, warn in (("Days to Expiry", 14), ("Days to Award Deadline", 30)):
            if col in letter:
                rule(col, "AND(ISNUMBER({c}),{c}<0)", s.RED)
                rule(col, f"AND(ISNUMBER({{c}}),{{c}}<={warn})", s.AMBER)
        if key == "items":
            rule("Difference", "AND(ISNUMBER({c}),ABS({c})>0.01)", s.RED)
        if key == "risks":
            rule("Rating", '{c}="High"', s.RED)
            rule("Rating", '{c}="Medium"', s.AMBER)
        if "Verification" in letter:
            rule("Verification", 'OR({c}="To verify",{c}="Conflict")', s.AMBER)
        ws.freeze_panes = ws.cell(FIRST, 2)
        ws.auto_filter.ref = f"A{HEAD}:{L(len(cs))}{last}"
        p = ws.protection
        p.sheet = True
        p.formatColumns = p.formatRows = p.autoFilter = p.sort = False
        s.page(ws, repeat_row=HEAD)

    ws = wb.create_sheet("Audit Log")
    s.title(ws, "Audit Log", "Written by the assistant on every add or update. Changes typed directly in Excel are not captured here: add a line yourself.", demo)
    s.header(ws, HEAD, AUDIT)
    s.widths(ws, [20, 24, 16, 12, 24, 34, 34, 44])
    ws.freeze_panes = "A5"
    s.page(ws, repeat_row=HEAD)

    ws = wb.create_sheet("Lists & Validation")
    s.title(ws, "Lists & Validation", "Drop-down values used by the other sheets.", demo)
    s.header(ws, HEAD, list(LISTS))
    for i, vals in enumerate(LISTS.values(), 1):
        ws.column_dimensions[L(i)].width = max(16, min(38, max(map(len, vals)) + 3))
        for j, v in enumerate(vals):
            s.cell(ws, FIRST + j, i, v)
    ws.freeze_panes = "A5"
    dashboard(dash, name, demo)
    wb["Projects"].cell(FIRST, 1).value = code
    return wb


def dashboard(ws, name, demo):
    s.title(ws, "Master Procurement Tracker", name, demo)
    s.widths(ws, [4, 34, 16, 20, 13, 16, 15, 16, 15, 40])
    ws["B4"], ws["C4"] = "Report date", "=TODAY()"
    ws["B4"].font, ws["C4"].font = s.font(True), s.font(True, "0000FF")
    ws["C4"].number_format, ws["C4"].fill = s.DATE, s.fill(s.YELLOW)
    ws["D4"] = "Type a date here to view the tracker as of another day."
    ws["D4"].font = s.font(color=s.GREY, size=9, italic=True)
    ws["C4"].protection = Protection(locked=False)

    def rng(key, col):
        i = [c[0] for c in cols(key)].index(col) + 1
        return f"'{T[key][0]}'!${L(i)}${FIRST}:${L(i)}${FIRST + T[key][2] - 1}"
    done = "".join(f'-COUNTIFS({rng("packages","Status")},"{x}")' for x in ("Contract Signed", "Cancelled"))
    exp, state = rng("quotations", "Days to Expiry"), rng("quotations", "Revision State")
    rows = [
        ("Active packages", f'=COUNTA({rng("packages","Package ID")}){done}', None),
        ("Quotations overdue", f'=COUNTIF({rng("rfqs","Days Overdue")},">0")', s.RED),
        ("Current quotations expired", f'=COUNTIFS({exp},"<0",{state},"Current")', s.RED),
        ("Current quotations expiring in 14 days", f'=COUNTIFS({exp},">=0",{exp},"<=14",{state},"Current")', s.AMBER),
        ("Actions and commitments overdue", f'=COUNTIF({rng("actions","Days Overdue")},">0")', s.RED),
        ("Management decisions pending", f'=COUNTIFS({rng("submissions","Decision")},"Pending")', s.AMBER),
        ("Open high risks", f'=COUNTIFS({rng("risks","Rating")},"High",{rng("risks","Status")},"Open")', s.RED),
        ("Packages past latest award date", f'=COUNTIF({rng("packages","Days to Award Deadline")},"<0")', s.RED),
    ]
    s.header(ws, 6, ["Measure", "Count"], col=2, height=22)
    for r, (label, f, color) in enumerate(rows, 7):
        s.cell(ws, r, 2, label)
        s.cell(ws, r, 3, f, "0", True, align="center")
        if color:
            ws.conditional_formatting.add(f"C{r}", FormulaRule(formula=[f"C{r}>0"], fill=s.fill(color)))
    s.header(ws, 6, ["How to use"], col=5, height=22)
    ws.merge_cells("E6:J6")
    tips = ["White cells are for data. Shaded cells calculate themselves and are locked (no password).",
            "Every record needs a source: file and page, email date, or spreadsheet cell.",
            "Not sure? Choose 'To verify'. Do not guess.",
            "A revised offer is a new row. Mark the old one Superseded.",
            "Send this file to the assistant, then save the updated copy it returns. It is the project memory."]
    for r, t in enumerate(tips, 7):
        ws.merge_cells(f"E{r}:J{r}")
        ws[f"E{r}"], ws[f"E{r}"].font = t, s.font()
    heads = ["#", "Package", "Priority", "Status", "RFQs", "Quotations in", "Overdue", "Latest award", "Owner", "Next action"]
    s.header(ws, 17, heads)
    for n in range(40):
        r, src = 18 + n, FIRST + n
        pid = f"'Master Packages'!$A${src}"

        def g(col):
            return f"'Master Packages'!${L([c[0] for c in cols('packages')].index(col) + 1)}${src}"

        def blank(ref):
            return f'=IF({pid}="","",IF({ref}="","-",{ref}))'
        rp = rng("rfqs", "Package ID")
        vals = [f'=IF({pid}="","",{n + 1})', blank(g("Package Name")), blank(g("Priority")), blank(g("Status")),
                f'=IF({pid}="","",COUNTIFS({rp},{pid}))',
                f'=IF({pid}="","",COUNTIFS({rp},{pid},{rng("rfqs","RFQ Status")},"Quotation Received"))',
                f'=IF({pid}="","",COUNTIFS({rp},{pid},{rng("rfqs","Days Overdue")},">0"))',
                blank(g("Latest Award Date")), blank(g("Owner")), blank(g("Next Action"))]
        for i, v in enumerate(vals, 1):
            s.cell(ws, r, i, v, s.DATE if i == 8 else None, align="center" if i in (1, 5, 6, 7, 8) else None)
    ws.conditional_formatting.add("G18:G57", FormulaRule(formula=["AND(ISNUMBER($G18),$G18>0)"], fill=s.fill(s.RED)))
    ws.freeze_panes = "A5"
    ws.protection.sheet = True
    ws.protection.formatColumns = ws.protection.formatRows = False
    s.page(ws)


# ---------------------------------------------------------------- read / write
def load(path):
    if not Path(path).exists():
        die(f"file not found: {path}")
    wb = load_workbook(path)
    missing = [v[0] for v in T.values() if v[0] not in wb.sheetnames]
    if missing:
        die(f"not a tracker made by this script; missing sheets: {', '.join(missing)}")
    for key in T:
        ws, want = wb[T[key][0]], [c[0] for c in cols(key)]
        have = [ws.cell(HEAD, i + 1).value for i in range(len(want))]
        if have != want:
            die(f"columns in '{T[key][0]}' were renamed, moved or deleted. Restore row {HEAD} to: {want}")
    return wb


def save(wb, path):
    wb.calculation.fullCalcOnLoad = True
    path = Path(path)
    fd, tmp = tempfile.mkstemp(suffix=".xlsx", dir=path.parent or ".")
    os.close(fd)
    wb.save(tmp)
    os.chmod(tmp, 0o644)
    os.replace(tmp, path)


def as_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    try:
        return date.fromisoformat(str(v).strip()[:10])
    except ValueError:
        return None


def records(wb, key):
    ws, cs, out = wb[T[key][0]], cols(key), []
    for r in range(FIRST, FIRST + T[key][2]):
        rec = {}
        for i, (h, _, t, _) in enumerate(cs, 1):
            v = ws.cell(r, i).value
            if t.startswith("calc") or v in (None, ""):
                continue
            rec[h] = as_date(v) or v if t == "date" else v
        if rec:
            rec["_row"] = r
            out.append(rec)
    return out


def idcol(key):
    return cols(key)[0][0]


def convert(wb, key, data, pending=()):
    """Validate a record against the column types. Returns clean values or stops with every problem listed."""
    known, clean, bad = {c[0]: c[2] for c in cols(key)}, {}, []
    for h, v in data.items():
        if h not in known:
            near = get_close_matches(h, known, 1)
            bad.append(f"unknown column '{h}'" + (f", did you mean '{near[0]}'?" if near else ""))
            continue
        t = known[h]
        if t.startswith("calc"):
            bad.append(f"'{h}' is calculated, leave it out")
        elif v in (None, ""):
            clean[h] = None
        elif t == "date":
            d = as_date(v)
            clean[h] = d
            if not d:
                bad.append(f"'{h}' must be YYYY-MM-DD, got '{v}'")
        elif t in ("num", "money"):
            if isinstance(v, bool) or not isinstance(v, (int, float)):
                bad.append(f"'{h}' must be a plain number, got '{v}'")
            clean[h] = v
        elif t.startswith("list:"):
            hit = [x for x in LISTS[t[5:]] if x.lower() == str(v).lower()]
            clean[h] = hit[0] if hit else v
            if not hit:
                bad.append(f"'{h}' = '{v}' is not allowed. Use: {', '.join(LISTS[t[5:]])}")
        elif t.startswith("ref:"):
            clean[h] = v
            if v not in {x.get(idcol(t[4:])) for x in records(wb, t[4:])}:
                bad.append(f"'{h}' = '{v}' does not exist in {T[t[4:]][0]}")
        else:
            clean[h] = str(v)
            if str(v).startswith("="):
                bad.append(f"'{h}' starts with '=', which Excel would run as a formula")
    if key in ("risks", "performance"):
        for h in ("Likelihood", "Impact", "Response", "Technical", "Commercial", "Delivery"):
            if isinstance(clean.get(h), (int, float)) and known.get(h) == "num" and clean[h] not in (1, 2, 3, 4, 5):
                bad.append(f"'{h}' must be a whole number from 1 to 5")
    if bad:
        die(f"nothing was saved for {T[key][0]}:\n  - " + "\n  - ".join(bad))
    return clean


def log(wb, sheet, rid, action, field="", old="", new="", source=""):
    ws = wb["Audit Log"]
    r = max(ws.max_row + 1, FIRST)
    stamp = datetime.now(timezone(timedelta(hours=4))).strftime("%Y-%m-%d %H:%M")
    for i, v in enumerate([stamp, sheet, rid, action, field, old, new, source], 1):
        s.cell(ws, r, i, "" if v is None else str(v))


def code_of(wb):
    return str(wb["Projects"].cell(FIRST, 1).value or "PRJ")


def next_id(wb, key):
    prefix = T[key][1]
    stem = f"{prefix}-" if key in ("suppliers", "contacts", "performance") else f"{code_of(wb)}-{prefix}-"
    used = [str(r.get(idcol(key), "")) for r in records(wb, key)]
    nums = [int(u[len(stem):]) for u in used if u.startswith(stem) and u[len(stem):].isdigit()]
    return f"{stem}{max(nums, default=0) + 1:03d}"


def add(wb, key, data):
    data, warn = dict(data), []
    clean = convert(wb, key, data)
    ident, existing = idcol(key), records(wb, key)
    if key == "projects" and not clean.get(ident):
        die("Project ID is required")
    rid = clean.get(ident) or next_id(wb, key)
    row = None
    for rec in existing:
        if rec.get(ident) == rid:
            if key == "projects" and len(rec) == 2:   # the placeholder row made by init
                row = rec["_row"]
            else:
                die(f"{rid} already exists. Use update.")
    same = DUPLICATE.get(key)
    if same and any(clean.get(f) for f in same):
        for rec in existing:
            if all(str(rec.get(f) or "").strip().lower() == str(clean.get(f) or "").strip().lower() for f in same):
                die(f"looks like a duplicate of {rec.get(ident)} (same {', '.join(same)}). Nothing was saved.")
    clean[ident] = rid
    taken = {r["_row"] for r in existing}
    row = row or next((r for r in range(FIRST, FIRST + T[key][2]) if r not in taken), None)
    if row is None:
        die(f"{T[key][0]} is full ({T[key][2]} rows)")
    ws = wb[T[key][0]]
    for i, (h, _, t, req) in enumerate(cols(key), 1):
        if t.startswith("calc"):
            continue
        if clean.get(h) is not None:
            ws.cell(row, i).value = clean[h]
        elif req:
            warn.append(h)
    log(wb, T[key][0], rid, "Added", source=clean.get("Source") or clean.get("Evidence") or "")
    msg = []
    if warn:
        msg.append(f"gaps to fill: {', '.join(warn)}")
    if key == "quotations" and clean.get("Revision State") == "Current":
        old = [r[ident] for r in existing if r.get("Supplier ID") == clean.get("Supplier ID")
               and r.get("Package ID") == clean.get("Package ID") and r.get("Revision State") == "Current"]
        if old:
            msg.append(f"earlier revision(s) still marked Current: {', '.join(old)}. Update them to Superseded")
    return rid, msg


def update(wb, key, rid, data, source, fix):
    clean, ident = convert(wb, key, data), idcol(key)
    rec = next((r for r in records(wb, key) if r.get(ident) == rid), None)
    if not rec:
        die(f"{rid} not found in {T[key][0]}")
    if ident in clean and clean[ident] != rid:
        die("IDs are permanent and cannot be changed")
    locked = ORIGINAL.get(key, set()) & {h for h, v in clean.items() if rec.get(h) is not None and rec.get(h) != v}
    if locked and not fix:
        die(f"{', '.join(sorted(locked))} is original supplier data. If the supplier changed the offer, add a new revision. "
            "If it was read wrongly from the document, repeat with --extraction-fix.")
    ws, names, changes = wb[T[key][0]], [c[0] for c in cols(key)], []
    for h, v in clean.items():
        if rec.get(h) != v:
            ws.cell(rec["_row"], names.index(h) + 1).value = v
            log(wb, T[key][0], rid, "Corrected" if h in locked else "Updated", h, rec.get(h), v, source)
            changes.append(f"{h}: {rec.get(h)} -> {v}")
    return changes


# ---------------------------------------------------------------- reports
def brief(wb, today, days):
    R = {k: records(wb, k) for k in T}
    names = {r.get("Supplier ID"): r.get("Company Name") for r in R["suppliers"]}
    packs = {r.get("Package ID"): r.get("Package Name") for r in R["packages"]}

    def who(r):
        return " / ".join(x for x in (packs.get(r.get("Package ID")), names.get(r.get("Supplier ID"))) if x)
    out = {k: [] for k in ("quotations_overdue", "quotations_due_soon", "rfqs_not_acknowledged", "quotations_expired", "quotations_expiring",
                           "actions_overdue", "actions_due_soon", "submissions_pending", "packages_needing_attention",
                           "high_risks", "contracts_attention", "drafts_not_sent")}
    fus = {}
    for f in R["followups"]:
        fus.setdefault(f.get("RFQ ID"), []).append(f)
        if f.get("Message Status") in ("Draft", "Authorized"):
            out["drafts_not_sent"].append({"id": f.get("Follow-up ID"), "rfq": f.get("RFQ ID"), "status": f.get("Message Status")})
    for r in R["rfqs"]:
        if r.get("Received On") or r.get("RFQ Status") in ("Draft", "Quotation Received", "Declined", "Cancelled"):
            continue
        due = r.get("Promised Date") or r.get("Quotation Due")
        sent = [f for f in fus.get(r.get("RFQ ID"), []) if f.get("Message Status") == "Sent - confirmed" and isinstance(f.get("Follow-up Date"), date)]
        last = max([f["Follow-up Date"] for f in sent] + ([r["Last Follow-up"]] if isinstance(r.get("Last Follow-up"), date) else []), default=None)
        info = {"id": r.get("RFQ ID"), "for": who(r), "original_due": r.get("Quotation Due"), "promised": r.get("Promised Date"),
                "last_follow_up": last, "reminders_sent": len(sent), "source": r.get("Source")}
        if isinstance(due, date):
            late = (today - due).days
            if late > 0:
                info["days_overdue"] = late
                info["note"] = "Followed up in the last 2 days: avoid a duplicate reminder" if last and (today - last).days < 2 else "Follow-up can be drafted"
                out["quotations_overdue"].append(info)
            elif late >= -days:
                out["quotations_due_soon"].append({**info, "days_left": -late})
        if not r.get("Acknowledged On") and isinstance(r.get("Date Issued"), date) and (today - r["Date Issued"]).days >= 2:
            out["rfqs_not_acknowledged"].append({"id": r.get("RFQ ID"), "for": who(r), "issued": r["Date Issued"]})
    for q in R["quotations"]:
        if q.get("Revision State") == "Superseded":
            continue
        end = q.get("Stated Expiry")
        if not end and isinstance(q.get("Quotation Date"), date) and isinstance(q.get("Validity (days)"), (int, float)):
            end = q["Quotation Date"] + timedelta(days=int(q["Validity (days)"]))
        if isinstance(end, date) and (end - today).days <= 14:
            k = "quotations_expired" if end < today else "quotations_expiring"
            out[k].append({"id": q.get("Quotation ID"), "for": who(q), "ref": q.get("Quotation Ref"), "valid_until": end, "days_left": (end - today).days})
    for a in R["actions"]:
        if a.get("Status") in ("Done", "Cancelled") or not isinstance(a.get("Due Date"), date):
            continue
        late = (today - a["Due Date"]).days
        info = {"id": a.get("Action ID"), "type": a.get("Type"), "for": who(a), "what": a.get("Description"), "owner": a.get("Owner"),
                "priority": a.get("Priority"), "due": a["Due Date"], "consequence": a.get("Consequence of Delay"), "source": a.get("Source")}
        if late > 0:
            out["actions_overdue"].append({**info, "days_overdue": late})
        elif late >= -days:
            out["actions_due_soon"].append(info)
    for m in R["submissions"]:
        if m.get("Decision", "Pending") == "Pending":
            out["submissions_pending"].append({"id": m.get("Submission ID"), "for": who(m), "document": m.get("Document"), "decision": m.get("Decision Required"),
                                               "readiness": m.get("Readiness"), "missing": m.get("Missing Inputs"), "target": m.get("Target Date"),
                                               "submitted": m.get("Submitted On")})
    closed = ("LOA Issued", "Contract Signed", "Cancelled")
    for p in R["packages"]:
        if p.get("Status") in closed:
            continue
        why = []
        if isinstance(p.get("Required On Site"), date) and isinstance(p.get("Lead Time (days)"), (int, float)):
            left = (p["Required On Site"] - timedelta(days=int(p["Lead Time (days)"])) - today).days
            if left < 0:
                why.append(f"latest award date passed {-left} days ago")
            elif left <= 30:
                why.append(f"{left} days to latest award date")
        if isinstance(p.get("Next Action Date"), date) and p["Next Action Date"] < today:
            why.append("next action date passed")
        why += [f"no {f.lower()}" for f in ("Next Action", "Owner", "Required On Site") if not p.get(f)]
        if p.get("Missing Information"):
            why.append(f"missing: {p['Missing Information']}")
        if why:
            out["packages_needing_attention"].append({"id": p.get("Package ID"), "package": p.get("Package Name"), "priority": p.get("Priority"),
                                                      "status": p.get("Status"), "last": p.get("Last Completed Action"), "next": p.get("Next Action"),
                                                      "owner": p.get("Owner"), "why": why})
    for r in R["risks"]:
        if r.get("Status") == "Open" and (r.get("Likelihood") or 0) * (r.get("Impact") or 0) >= 15:
            out["high_risks"].append({"id": r.get("Risk ID"), "for": who(r), "risk": r.get("Risk Description"), "basis": r.get("Basis"), "mitigation": r.get("Mitigation")})
    for c in R["contracts"]:
        b = c.get("Bond Expiry")
        if isinstance(b, date) and (b - today).days <= 30:
            out["contracts_attention"].append({"id": c.get("Contract ID"), "for": who(c), "issue": f"bond expiry {b} ({(b - today).days} days)"})
        if c.get("Legal Review Needed") == "Yes" and c.get("Status") in ("Draft", "Under Review"):
            out["contracts_attention"].append({"id": c.get("Contract ID"), "for": who(c), "issue": "legal review outstanding"})
    out["quotations_overdue"].sort(key=lambda x: -x["days_overdue"])
    out["actions_overdue"].sort(key=lambda x: (LISTS["Priority"].index(x["priority"]) if x["priority"] in LISTS["Priority"] else 9, -x["days_overdue"]))
    return {"report_date": today, "tracker_records": {k: len(v) for k, v in R.items() if v}, **out}


def check(wb):
    errors, gaps = [], []
    for key in T:
        recs, ident, seen = records(wb, key), idcol(key), {}
        for r in recs:
            rid, where = r.get(ident), f"{T[key][0]} row {r['_row']}"
            if not rid:
                errors.append(f"{where}: no {ident}")
                continue
            if rid in seen:
                errors.append(f"{where}: duplicate ID {rid} (also row {seen[rid]})")
            seen[rid] = r["_row"]
            miss = []
            for h, _, t, req in cols(key):
                v = r.get(h)
                if v is None:
                    if req:
                        miss.append(h)
                elif t.startswith("list:") and v not in LISTS[t[5:]]:
                    errors.append(f"{where}: {h} '{v}' is not in the list")
                elif t.startswith("ref:") and v not in {x.get(idcol(t[4:])) for x in records(wb, t[4:])}:
                    errors.append(f"{where}: {h} '{v}' does not exist")
                elif t == "date" and not isinstance(v, date):
                    errors.append(f"{where}: {h} '{v}' is not a date")
                elif t in ("num", "money") and not isinstance(v, (int, float)):
                    errors.append(f"{where}: {h} '{v}' is not a number")
            if miss:
                gaps.append(f"{rid} ({T[key][0]}): {', '.join(miss)}")
            if key == "items" and all(isinstance(r.get(x), (int, float)) for x in ("Quantity", "Unit Rate", "Quoted Amount")):
                d = r["Quoted Amount"] - round(r["Quantity"] * r["Unit Rate"], 2)
                if abs(d) > 0.01:
                    errors.append(f"{rid}: quoted amount differs from quantity x rate by {d:,.2f}")
            if key == "technical" and r.get("Result") == "Compliant" and not r.get("Evidence"):
                errors.append(f"{rid}: marked Compliant without evidence")
    current = {}
    for q in records(wb, "quotations"):
        if q.get("Revision State") == "Current":
            current.setdefault((q.get("Package ID"), q.get("Supplier ID")), []).append(q.get("Quotation ID"))
    errors += [f"more than one Current quotation for {k[1]} on {k[0]}: {', '.join(v)}" for k, v in current.items() if len(v) > 1]
    for key in T:   # formulas typed over, e.g. by pasting values
        ws = wb[T[key][0]]
        for i, (h, _, t, _) in enumerate(cols(key), 1):
            if t.startswith("calc"):
                lost = [r["_row"] for r in records(wb, key) if not str(ws.cell(r["_row"], i).value or "").startswith("=")]
                if lost:
                    errors.append(f"{T[key][0]}: formula missing in '{h}' at rows {lost[:5]}")
    return {"errors": errors, "gaps": gaps}


FOLDERS = ["01_General_Information", "02_IFC_Drawings", "03_Specifications", "04_BOQ", "05_Approved_Vendor_Lists", "06_Procurement_Packages",
           "07_RFQs", "08_Supplier_Quotations", "09_Technical_Comparisons", "10_Commercial_Comparisons", "11_Contracts_LOAs", "12_Approvals",
           "13_Correspondence", "14_Procurement_Tracker", "15_Risk_and_Action_Registers", "16_Lessons_Learned", "17_Supplier_Database"]


def demo_rows(d):
    """Invented records. Dates are relative to d so the alerts always have something to show."""
    def x(n):
        return (d + timedelta(days=n)).isoformat()
    S = "[SAMPLE] invented record"
    return [
        ("projects", {"Project ID": "DEMO", "Project Name": "[SAMPLE] Demo Tower", "Client": "[SAMPLE] Client", "Location": "Abu Dhabi", "Verification": "To verify", "Source": S}),
        ("packages", {"Project ID": "DEMO", "Package Code": "POOL", "Package Name": "[SAMPLE] Swimming Pools", "Package Type": "Design & Build", "Priority": "Critical", "Status": "Commercial Evaluation",
                      "Required On Site": x(140), "Lead Time (days)": 150, "Last Completed Action": "Three quotations received", "Next Action": "Close clarifications", "Next Action Date": x(1), "Owner": "Procurement Engineer", "Source": S}),
        ("packages", {"Project ID": "DEMO", "Package Code": "LTG", "Package Name": "[SAMPLE] Lighting", "Package Type": "Supply Only", "Priority": "High", "Status": "RFQ Issued",
                      "Required On Site": x(200), "Lead Time (days)": 90, "Next Action": "Chase quotations", "Owner": "Procurement Engineer", "Missing Information": "Final fixture schedule", "Source": S}),
        ("suppliers", {"Company Name": "[SAMPLE] Alpha Pools", "Supplier Type": "Specialist Subcontractor", "Trade": "Swimming pools", "AVL Status": "To verify", "Claim Basis": "Self-declared", "Source": S}),
        ("suppliers", {"Company Name": "[SAMPLE] Beta Lighting", "Supplier Type": "Distributor", "Trade": "Lighting", "AVL Status": "On AVL", "Claim Basis": "Internal approval", "Source": S}),
        ("contacts", {"Supplier ID": "SUP-001", "Contact Name": "[SAMPLE] Contact", "Position": "Sales Manager", "Email": "sample@example.com", "Verification": "To verify", "Source": S}),
        ("rfqs", {"Package ID": "DEMO-PKG-001", "Supplier ID": "SUP-001", "RFQ Reference": "DEMO/RFQ/POOL/01", "RFQ Revision": "0", "Date Issued": x(-30), "Acknowledged On": x(-29), "Quotation Due": x(-12), "Received On": x(-13), "RFQ Status": "Quotation Received", "Source": S}),
        ("rfqs", {"Package ID": "DEMO-PKG-002", "Supplier ID": "SUP-002", "RFQ Reference": "DEMO/RFQ/LTG/01", "RFQ Revision": "0", "Date Issued": x(-20), "Acknowledged On": x(-18), "Quotation Due": x(-6), "Promised Date": x(-3), "RFQ Status": "Acknowledged", "Last Follow-up": x(-5), "Source": S}),
        ("quotations", {"RFQ ID": "DEMO-RFQ-001", "Package ID": "DEMO-PKG-001", "Supplier ID": "SUP-001", "Quotation Ref": "AP-1001", "Revision": "0", "Quotation Date": x(-25), "Received On": x(-25), "Currency": "AED", "Quoted Total excl. VAT": 510000, "Quoted VAT": 25500, "Quoted Total incl. VAT": 535500, "Validity (days)": 30, "Revision State": "Superseded", "Readiness": "Draft", "Original File Name": "AP-1001.pdf", "Source": S}),
        ("quotations", {"RFQ ID": "DEMO-RFQ-001", "Package ID": "DEMO-PKG-001", "Supplier ID": "SUP-001", "Quotation Ref": "AP-1001", "Revision": "1", "Quotation Date": x(-21), "Received On": x(-13), "Currency": "AED", "Quoted Total excl. VAT": 485000, "Quoted VAT": 24250, "Quoted Total incl. VAT": 509250, "Validity (days)": 30, "Revision State": "Current", "Readiness": "Checked with outstanding clarifications", "Original File Name": "AP-1001 Rev 1.pdf", "Source": S}),
        ("items", {"Quotation ID": "DEMO-QTN-002", "BOQ Item": "1.1", "Description (as quoted)": "[SAMPLE] Pool filtration system", "Unit": "set", "Quantity": 2, "Unit Rate": 95000, "Quoted Amount": 190000, "Item Status": "Quoted", "Source": "AP-1001 Rev 1.pdf p.2"}),
        ("items", {"Quotation ID": "DEMO-QTN-002", "BOQ Item": "1.2", "Description (as quoted)": "[SAMPLE] Mosaic tile", "Unit": "m2", "Quantity": 640, "Unit Rate": 185, "Quoted Amount": 118000, "Item Status": "Clarification required", "Source": "AP-1001 Rev 1.pdf p.2", "Notes": "Quantity x rate = 118,400"}),
        ("technical", {"Quotation ID": "DEMO-QTN-002", "Requirement": "[SAMPLE] Turnover period 4 hours or less", "Requirement Source": "[SAMPLE] Spec 13 11 00 cl. 2.4", "Supplier Statement": "Complies", "Result": "Clarification required", "Notes": "No calculation submitted"}),
        ("commercial", {"Quotation ID": "DEMO-QTN-002", "Term": "Performance bond", "RFQ Requirement": "10%", "Supplier Offer": "5%", "Result": "Deviation", "Source": "AP-1001 Rev 1.pdf p.5"}),
        ("inclusions", {"Quotation ID": "DEMO-QTN-002", "Type": "Exclusion", "Description": "[SAMPLE] Authority approval fees", "Impact": "Possible added cost", "Basis": "Potential", "Action": "Ask supplier to include or price", "Source": "AP-1001 Rev 1.pdf p.6"}),
        ("followups", {"RFQ ID": "DEMO-RFQ-002", "Follow-up Date": x(-5), "Channel": "Email", "Reminder No.": 1, "Message Summary": "[SAMPLE] First reminder", "Message Status": "Sent - confirmed", "Response": "Promised to submit", "Promised Date": x(-3), "Source": S}),
        ("actions", {"Package ID": "DEMO-PKG-002", "Supplier ID": "SUP-002", "Type": "Supplier commitment", "Description": "[SAMPLE] Submit lighting quotation", "Owner": "Beta Lighting", "Priority": "High", "Raised On": x(-5), "Due Date": x(-3), "Status": "Open", "Consequence of Delay": "Technical evaluation cannot start", "Source": S}),
        ("actions", {"Package ID": "DEMO-PKG-001", "Type": "Action", "Description": "[SAMPLE] Prepare clarification list", "Owner": "Procurement Engineer", "Priority": "Critical", "Raised On": x(-2), "Due Date": x(1), "Status": "In Progress", "Consequence of Delay": "Award delayed", "Source": S}),
        ("submissions", {"Package ID": "DEMO-PKG-001", "Document": "[SAMPLE] Pools comparison", "Decision Required": "Approve negotiation with two suppliers", "Readiness": "Not ready for decision", "Missing Inputs": "Clarification replies", "Target Date": x(4), "Decision": "Pending", "Source": S}),
        ("contracts", {"Package ID": "DEMO-PKG-001", "Supplier ID": "SUP-001", "Type": "LOA", "Reference": "[SAMPLE] DRAFT-01", "Status": "Draft", "Legal Review Needed": "Yes", "Source": S}),
        ("documents", {"Package ID": "DEMO-PKG-001", "Document Type": "Quotation", "Document No.": "AP-1001", "Title": "[SAMPLE] Pools quotation", "Revision": "1", "Document Date": x(-21), "Received On": x(-13), "Revision State": "Current", "Original File Name": "AP-1001 Rev 1.pdf", "Standard File Name": "DEMO_POOL_QUOTATION_ALPHA_REV01.pdf", "Pages": 6, "Source": S}),
        ("risks", {"Package ID": "DEMO-PKG-001", "Risk Description": "[SAMPLE] Late award affects MEP coordination", "Category": "Programme", "Likelihood": 4, "Impact": 4, "Basis": "Potential", "Mitigation": "Close clarifications this week", "Owner": "Procurement Engineer", "Status": "Open", "Source": S}),
        ("prices", {"Package ID": "DEMO-PKG-001", "Supplier ID": "SUP-001", "Item Description": "[SAMPLE] Mosaic tile", "Unit": "m2", "Unit Rate": 185, "Currency": "AED", "Quantity Basis": 640, "Price Date": x(-21), "Price Basis": "Quoted", "Quotation ID": "DEMO-QTN-002", "Source": "AP-1001 Rev 1.pdf p.2"}),
        ("performance", {"Supplier ID": "SUP-002", "Review Date": x(-1), "Response": 2, "Evidence": "[SAMPLE] Missed the due date and the promised date", "Assessed By": "Procurement Engineer"}),
        ("ve", {"Package ID": "DEMO-PKG-002", "Original Requirement": "[SAMPLE] Specified downlight", "Proposed Alternative": "[SAMPLE] Equivalent downlight", "Proposed By": "Beta Lighting", "Basis": "Potential", "Technical Impact": "Photometric check needed", "Approval Status": "Proposed", "Source": S}),
    ]


# ---------------------------------------------------------------- cli
def js(text):
    try:
        return json.loads(Path(text[1:]).read_text(encoding="utf-8") if text.startswith("@") else text)
    except (OSError, ValueError) as e:
        die(f"could not read --data: {e}")


def dump(o):
    print(json.dumps(o, indent=2, ensure_ascii=False, default=str))


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("init"); p.add_argument("--out", required=True); p.add_argument("--code"); p.add_argument("--name"); p.add_argument("--demo", action="store_true")
    p = sub.add_parser("tables"); p.add_argument("table", nargs="?")
    p = sub.add_parser("add"); p.add_argument("file"); p.add_argument("table"); p.add_argument("--data", required=True)
    p = sub.add_parser("update"); p.add_argument("file"); p.add_argument("table"); p.add_argument("id"); p.add_argument("--data", required=True)
    p.add_argument("--source", required=True); p.add_argument("--extraction-fix", action="store_true")
    p = sub.add_parser("show"); p.add_argument("file"); p.add_argument("table"); p.add_argument("--where")
    p = sub.add_parser("brief"); p.add_argument("file"); p.add_argument("--date"); p.add_argument("--days", type=int, default=7)
    p = sub.add_parser("check"); p.add_argument("file")
    p = sub.add_parser("folders"); p.add_argument("dir"); p.add_argument("--code", required=True); p.add_argument("--packages", default="")
    a = ap.parse_args()

    if a.cmd == "init":
        if Path(a.out).exists():
            die(f"{a.out} already exists. Choose another name so existing records are not lost.")
        if not a.demo and not (a.code and a.name):
            die("--code and --name are required")
        code = "DEMO" if a.demo else a.code.strip().upper()
        wb = build(code, "[SAMPLE] Demo Tower" if a.demo else a.name, a.demo)
        if a.demo:
            for key, row in demo_rows(dubai_today()):
                add(wb, key, row)
        else:
            add(wb, "projects", {"Project ID": code, "Project Name": a.name, "Verification": "To verify"})
        save(wb, a.out)
        print(f"created {a.out} ({len(wb.sheetnames)} sheets, project {code})")
    elif a.cmd == "tables":
        for k in [table(a.table)] if a.table else T:
            print(f"\n{k}  ->  sheet '{T[k][0]}'")
            if a.table:
                for h, _, t, req in cols(k):
                    kind = "calculated" if t.startswith("calc") else t
                    extra = f": {', '.join(LISTS[t[5:]])}" if t.startswith("list:") else ""
                    print(f"  {'*' if req else ' '} {h}  [{kind}]{extra}")
        if a.table:
            print("\n* needed for a reliable record. The first column (ID) is assigned automatically.")
    elif a.cmd == "folders":
        root = Path(a.dir) / "PROJECTS" / a.code
        for f in FOLDERS:
            (root / f).mkdir(parents=True, exist_ok=True)
        for k in filter(None, (x.strip().replace(" ", "_") for x in a.packages.split(","))):
            (root / "06_Procurement_Packages" / k).mkdir(exist_ok=True)
        print(f"created {root}")
    else:
        wb = load(a.file)
        if a.cmd == "add":
            key, data = table(a.table), js(a.data)
            for rec in data if isinstance(data, list) else [data]:
                rid, notes = add(wb, key, rec)
                print(f"added {rid}" + "".join(f"\n  note: {n}" for n in notes))
            save(wb, a.file)
        elif a.cmd == "update":
            ch = update(wb, table(a.table), a.id, js(a.data), a.source, a.extraction_fix)
            if ch:
                save(wb, a.file)
            print(f"updated {a.id}\n  " + "\n  ".join(ch) if ch else "no change")
        elif a.cmd == "show":
            want = js(a.where) if a.where else {}
            dump([{k: v for k, v in r.items() if k != "_row"} for r in records(wb, table(a.table))
                  if all(str(r.get(k, "")).lower() == str(v).lower() for k, v in want.items())])
        elif a.cmd == "brief":
            d = as_date(a.date) if a.date else dubai_today()
            dump(brief(wb, d or die("--date must be YYYY-MM-DD"), a.days))
        elif a.cmd == "check":
            res = check(wb)
            dump(res)
            sys.exit(1 if res["errors"] else 0)


if __name__ == "__main__":
    main()
