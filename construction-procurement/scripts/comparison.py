#!/usr/bin/env python3
"""Quotation comparison: checks the arithmetic and scope of supplier offers and builds the comparison workbook.

  comparison.py example  out.json              worked example of the input format (sample data)
  comparison.py check    in.json               exceptions and readiness, as JSON
  comparison.py build    in.json out.xlsx      full comparison workbook
  comparison.py rfq-form in.json out.xlsx      blank return form for suppliers (price, compliance, terms)

The input format is described in references/quotation-comparison.md.
"""
import json, sys
from datetime import date, timedelta
from decimal import Decimal as D, ROUND_HALF_UP
from pathlib import Path
from statistics import median

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Protection
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

sys.path.insert(0, str(Path(__file__).parent))
import xl_style as s

CENT, ROUNDING = D("0.01"), D("1.00")   # above CENT is reported; above ROUNDING is a discrepancy
STATUSES = ["quoted", "partially quoted", "missing", "included elsewhere", "alternative", "quantity mismatch",
            "unit mismatch", "specification mismatch", "clarification required"]
RESULTS = ["Compliant", "Deviation", "Not stated", "Clarification required"]
# Where a normalization amount may come from. Another supplier's price is deliberately not an option.
BASES = ["Supplier written confirmation", "Supplier's own rate", "Provisional allowance approved by engineer"]
TERMS = ["Payment terms", "Advance payment", "Advance Payment Guarantee (APG)", "Performance bond", "Retention", "Payment period", "Warranty",
         "Defects Liability Period (DLP)", "Delivery", "Lead time", "Validity", "Insurance", "Design responsibility", "Testing", "Commissioning",
         "Authority approvals", "Variations", "Price escalation", "Exclusions"]
READY = ["Draft", "Checked", "Checked with outstanding clarifications", "Ready for management review", "Not ready for decision"]
QA_MANUAL = {"documents": "Document completeness and revision check", "scope": "Item and scope reconciliation",
             "technical": "Technical compliance evidence", "commercial": "Commercial terms review", "second_pass": "Independent second pass"}
UNITS = {"sqm": "m2", "sq.m": "m2", "m²": "m2", "cum": "m3", "cu.m": "m3", "m³": "m3", "lm": "m", "rm": "m", "l.m": "m", "nos": "no", "no.": "no", "nr": "no",
         "each": "no", "ea": "no", "pcs": "no", "pc": "no", "ls": "lot", "l.s": "lot", "l.s.": "lot", "lump sum": "lot", "item": "lot", "sets": "set", "kgs": "kg"}


def die(m):
    sys.exit(f"ERROR: {m}")


def d(v):
    return None if v in (None, "") else D(str(v))


def r2(v):
    return v.quantize(CENT, ROUND_HALF_UP)


def m(v):
    return f"{v:,.2f}"


def unit(u):
    u = str(u or "").strip().lower()
    return UNITS.get(u, u)


def day(v):
    try:
        return date.fromisoformat(str(v)) if v else None
    except ValueError:
        return None


# ---------------------------------------------------------------- validate
def load(path, need_quotes=True):
    try:
        x = json.loads(Path(path).read_text(encoding="utf-8"))
    except (OSError, ValueError) as e:
        die(f"could not read {path}: {e}")
    bad, meta = [], x.setdefault("meta", {})
    for k in ("project", "package", "comparison_date", "currency"):
        if not meta.get(k):
            bad.append(f"meta.{k} is required")
    if not day(meta.get("comparison_date")):
        bad.append("meta.comparison_date must be YYYY-MM-DD")
    for k in ("boq", "quotations", "technical_requirements", "clarifications", "risks", "resolved"):
        x.setdefault(k, [])
    for k in ("required_terms", "qa", "recommendation"):
        x.setdefault(k, {})
    items = [str(b.get("item", "")) for b in x["boq"]]
    if not items:
        bad.append("boq is empty: a comparison needs the RFQ/BOQ items as its baseline")
    if len(set(items)) != len(items):
        bad.append(f"duplicate BOQ item numbers: {sorted({i for i in items if items.count(i) > 1})}")
    for b in x["boq"]:
        b["item"] = str(b.get("item", ""))
        num(b, ("qty",), f"boq {b['item']}", bad)
    ids = [q.get("id") for q in x["quotations"]]
    if need_quotes and not ids or None in ids or len(set(ids)) != len(ids):
        bad.append("each quotation needs a unique id")
    for q in x["quotations"]:
        w = f"quotation {q.get('id')}"
        for k in ("supplier", "file", "revision"):
            if q.get(k) in (None, ""):
                bad.append(f"{w}: {k} is required")
        q["revision"] = str(q.get("revision", ""))
        q.setdefault("currency", meta.get("currency"))
        for k in ("items", "inclusions", "exclusions", "qualifications", "normalizations"):
            q.setdefault(k, [])
        q.setdefault("terms", {})
        num(q, ("subtotal", "total_ex_vat", "vat_amount", "total_incl_vat", "validity_days", "exchange_rate"), w, bad)
        for k in ("date", "valid_until"):
            if q.get(k) and not day(q[k]):
                bad.append(f"{w}: {k} must be YYYY-MM-DD")
        disc = q.get("discount")
        if disc:
            num(disc, ("value",), f"{w} discount", bad)
            if disc.get("type") not in ("amount", "percent") or disc.get("value") is None:
                bad.append(f"{w}: discount needs type 'amount' or 'percent' and a value (5 means 5%)")
        for i in q["items"]:
            i["boq_item"] = str(i.get("boq_item") or "")
            iw = f"{w} item {i.get('supplier_item') or i['boq_item']}"
            num(i, ("qty", "rate", "amount"), iw, bad)
            if i["boq_item"] and i["boq_item"] not in items:
                bad.append(f"{iw}: boq_item '{i['boq_item']}' is not in the BOQ. Leave boq_item empty for extra items")
            i["status"] = str(i.get("status") or "quoted").lower()
            if i["status"] not in STATUSES:
                bad.append(f"{iw}: status '{i['status']}' must be one of {STATUSES}")
        for n in q["normalizations"]:
            num(n, ("amount",), f"{w} normalization", bad)
            if n.get("basis") not in BASES:
                bad.append(f"{w} normalization '{n.get('description')}': basis must be one of {BASES}. Another supplier's price cannot be used")
            if n.get("amount") is None or not n.get("source"):
                bad.append(f"{w} normalization '{n.get('description')}': amount and source are required")
    for t in x["technical_requirements"]:
        if not need_quotes:      # an RFQ form has no supplier answers yet
            continue
        for qid, r in t.setdefault("responses", {}).items():
            if qid not in ids:
                bad.append(f"requirement {t.get('id')}: unknown quotation '{qid}'")
            if r.get("result") not in RESULTS:
                bad.append(f"requirement {t.get('id')} / {qid}: result must be one of {RESULTS}")
    for r in x["resolved"]:
        if not (r.get("key") and r.get("resolution") and r.get("source")):
            bad.append("each entry in resolved needs key, resolution and source")
    if meta.get("readiness", "Draft") not in READY:
        bad.append(f"meta.readiness must be one of {READY}")
    if bad:
        die("the input needs fixing:\n  - " + "\n  - ".join(bad))
    return x


def num(o, keys, where, bad):
    for k in keys:
        if o.get(k) is not None and (isinstance(o[k], bool) or not isinstance(o[k], (int, float))):
            bad.append(f"{where}: {k} must be a plain number or null, got '{o[k]}'")
            o[k] = None


# ---------------------------------------------------------------- analyse
def analyse(x):
    meta, today, ex, props = x["meta"], day(x["meta"]["comparison_date"]), [], []
    vat, cur = d(meta.get("vat_rate", 0.05)), meta["currency"]
    boq = {b["item"]: b for b in x["boq"]}
    done = {r["key"]: r for r in x["resolved"]}

    def flag(key, sev, cat, q, ref, text, action, source="", ask=""):
        rs = done.get(key)
        ex.append({"key": key, "severity": sev, "category": cat, "quotation": q["id"] if q else "", "supplier": q["supplier"] if q else "", "ref": ref,
                   "issue": text, "action": action, "source": source, "state": "Resolved" if rs else "Open",
                   "resolution": f"{rs['resolution']} ({rs['source']})" if rs else ""})
        if ask and not rs:
            props.append({"quotation": q["id"], "supplier": q["supplier"], "question": ask, "status": "Proposed - not sent", "source": source, "raised": "", "reply": ""})

    # which revision is compared
    groups = {}
    for q in x["quotations"]:
        groups.setdefault(q["supplier"].strip().lower(), []).append(q)
    used = []
    for g in groups.values():
        chosen = [q for q in g if q.get("use")]
        if len(chosen) > 1:
            die(f"{g[0]['supplier']}: more than one quotation has use=true. Pick one revision")
        ranked = sorted(g, key=lambda q: (str(q.get("date") or ""), rev_key(q["revision"])))
        q = chosen[0] if chosen else ranked[-1]
        used.append(q)
        g[:] = ranked
        if q is not ranked[-1]:
            flag(f"{q['id']}|revision", "Blocker", "Revision", q, f"Rev {q['revision']}", f"Rev {q['revision']} is compared, but Rev {ranked[-1]['revision']} is later",
                 "Use the latest revision or record why not", q["file"])
    used.sort(key=lambda q: [k["id"] for k in x["quotations"]].index(q["id"]))

    calc = {}
    for q in x["quotations"]:
        live = q in used
        c = calc[q["id"]] = {"lines": {}, "checks": []}

        def chk(label, stated, computed, key, sev="Blocker", ask=""):
            if stated is None or computed is None:
                c["checks"].append((label, stated, computed, None, "Not stated" if stated is None else "Not computable"))
                return
            diff = stated - computed
            res = "OK" if abs(diff) <= CENT else "Rounding" if abs(diff) <= ROUNDING else "DISCREPANCY"
            c["checks"].append((label, stated, computed, diff, res))
            if res == "DISCREPANCY" and live:
                flag(f"{q['id']}|{key}", sev, "Arithmetic", q, label, f"{label}: quoted {m(stated)}, recalculated {m(computed)}, difference {m(diff)} {q['currency']}",
                     "Ask the supplier to confirm the correct figure", q.get("totals_source") or q["file"],
                     ask or f"{label} is shown as {m(stated)}, but our calculation gives {m(computed)}. Please confirm the correct figure and reissue.")
        total, stated_sum = D(0), D(0)
        for n, i in enumerate(q["items"]):
            qty, rate, amt = d(i.get("qty")), d(i.get("rate")), d(i.get("amount"))
            rec = r2(qty * rate) if qty is not None and rate is not None else amt
            i["_rec"], i["_qty"], i["_rate"], i["_amt"] = rec, qty, rate, amt
            priced = i["status"] not in ("missing", "included elsewhere")
            if priced:
                total += rec or 0
                stated_sum += amt if amt is not None else (rec or 0)
            if qty is not None and rate is not None and amt is not None and priced:
                chk(f"Item {i.get('supplier_item') or i['boq_item']} quantity x rate", amt, rec, f"line|{i.get('supplier_item') or i['boq_item'] or n}", "Major")
            c["lines"].setdefault(i["boq_item"], []).append(i)
        sub, disc = d(q.get("subtotal")), q.get("discount")
        chk("Subtotal (sum of quoted lines)", sub, stated_sum, "subtotal")
        dval = D(0)
        if disc:
            base = sub if sub is not None else stated_sum
            v = d(disc["value"])
            dval = r2(base * v / 100) if disc["type"] == "percent" else v
        base, ex_vat = sub if sub is not None else stated_sum, d(q.get("total_ex_vat"))
        label = "Total excluding VAT" + (" after discount" if disc else "")
        if disc and ex_vat is not None and abs(ex_vat - base) <= ROUNDING and dval > ROUNDING:
            c["checks"].append((label, ex_vat, base - dval, dval, "DISCREPANCY"))
            c["discount_open"] = f"{q['id']}|discount" not in done
            if live:
                flag(f"{q['id']}|discount", "Blocker", "Discount", q, "Discount", f"A discount of {m(dval)} {q['currency']} is offered but the total does not include it",
                     "Get a corrected total in writing", disc.get("source") or q["file"],
                     f"Your offer states a discount of {m(dval)} {q['currency']}, but the total has not been reduced. Please confirm the discount and reissue the total.")
        else:
            chk(label, ex_vat, base - dval, "total")
        rate = d(q.get("vat_rate")) if q.get("vat_rate") is not None else vat
        net = ex_vat if ex_vat is not None else base - dval
        chk(f"VAT at {float(rate * 100):g}%", d(q.get("vat_amount")), r2(net * rate), "vat", "Major")
        chk("Total including VAT", d(q.get("total_incl_vat")), net + (d(q.get("vat_amount")) if q.get("vat_amount") is not None else r2(net * rate)), "grand")
        # the recalculated total uses corrected lines and applies the discount
        rd = r2(total * d(disc["value"]) / 100) if disc and disc["type"] == "percent" else dval
        c.update(gross=total, discount=rd, net=total - rd, stated=ex_vat, vat_rate=rate)
        fx = D(1) if q["currency"] == cur else d(q.get("exchange_rate"))
        c["fx"] = fx if fx and (q["currency"] == cur or q.get("exchange_rate_source")) else None
        until = day(q.get("valid_until")) or (day(q["date"]) + timedelta(days=int(q["validity_days"])) if q.get("date") and q.get("validity_days") else None)
        c["until"] = until

        if not live:
            continue
        if rate != vat:
            flag(f"{q['id']}|vatrate", "Major", "Commercial", q, "VAT", f"VAT is {float(rate * 100):g}%, expected {float(vat * 100):g}%", "Confirm the VAT treatment", q.get("totals_source", ""))
        if c["fx"] is None:
            flag(f"{q['id']}|currency", "Blocker", "Commercial", q, q["currency"], f"Quoted in {q['currency']} with no sourced exchange rate to {cur}", "Agree the exchange rate and its date")
        if until is None:
            flag(f"{q['id']}|validity", "Major", "Validity", q, "Validity", "Validity period is not stated", "Ask for the validity period", q["file"], "Please state the validity period of your offer.")
        elif until < today:
            flag(f"{q['id']}|validity", "Blocker", "Validity", q, "Validity", f"Offer expired on {until}", "Get a written extension", q["file"], f"Your offer expired on {until}. Please confirm in writing that prices and terms remain valid, and until what date.")
        elif (until - today).days <= 14:
            flag(f"{q['id']}|validity", "Major", "Validity", q, "Validity", f"Offer expires on {until} ({(until - today).days} days)", "Request an extension now", q["file"])
        # scope against the BOQ
        c["norm"], c["unpriced"], c["status"] = [], [], {}
        manual = {str(n.get("boq_item") or "") for n in q["normalizations"]}
        for item, b in boq.items():
            lines, notes = c["lines"].get(item, []), []
            want, bu = d(b.get("qty")), unit(b.get("unit"))
            if not lines or all(i["status"] == "missing" for i in lines):
                notes.append("missing")
                if item not in manual:
                    c["unpriced"].append(item)
                    flag(f"{q['id']}|missing|{item}", "Blocker", "Missing scope", q, item, f"Item {item} ({b.get('description', '')}) is not priced", "Get the supplier's own price", b.get("source", ""),
                         f"Item {item} ({b.get('description', '')}) is not priced in your offer. Please price it or confirm where it is included.")
                c["status"][item] = notes
                continue
            for i in lines:
                if i["status"] != "quoted" and i["status"] not in notes:
                    notes.append(i["status"])
            same = all(unit(i.get("unit")) == bu for i in lines if i["status"] != "included elsewhere")
            priced = [i for i in lines if i["status"] != "included elsewhere"]
            if priced and not same:
                if "unit mismatch" not in notes:
                    notes.append("unit mismatch")
                flag(f"{q['id']}|unit|{item}", "Major", "Scope", q, item, f"Item {item} is quoted in '{priced[0].get('unit')}', BOQ unit is '{b.get('unit')}'", "Ask for a price in the BOQ unit",
                     priced[0].get("source", ""), f"Item {item}: please requote using the BOQ unit ({b.get('unit')}).")
            elif priced and want is not None and all(i["_qty"] is not None for i in priced):
                have = max(i["_qty"] for i in priced) if len({i["_rate"] for i in priced}) > 1 and all(i["_qty"] == want for i in priced) else sum(i["_qty"] for i in priced)
                if have != want:
                    if "quantity mismatch" not in notes:
                        notes.append("quantity mismatch")
                    flag(f"{q['id']}|qty|{item}", "Major", "Scope", q, item, f"Item {item}: quoted quantity {have:g} {b.get('unit')}, BOQ quantity {want:g} {b.get('unit')}", "Confirm the BOQ quantity is covered",
                         priced[0].get("source", ""), f"Item {item}: your quantity is {have:g} {b.get('unit')}, the BOQ quantity is {want:g} {b.get('unit')}. Please confirm the full quantity at your quoted rate.")
                    if len(priced) == 1 and priced[0]["_rate"] is not None and item not in manual and have:
                        c["norm"].append({"boq_item": item, "description": f"Adjust quantity from {have:g} to {want:g} {b.get('unit')} at the supplier's quoted rate (before discount)",
                                          "amount": r2((want - have) * priced[0]["_rate"]), "basis": "Supplier's own rate", "source": priced[0].get("source", ""), "auto": True})
            for i in lines:
                st = i["status"]
                if st in ("alternative", "specification mismatch", "partially quoted", "clarification required"):
                    flag(f"{q['id']}|{st}|{item}", "Major", "Scope", q, item, f"Item {item}: {st}. {i.get('reason', '')}".strip(), "Technical review and supplier clarification", i.get("source", ""),
                         f"Item {item}: please clarify. {i.get('reason') or 'Submit full technical details against the specification.'}")
                if st == "included elsewhere" and not (i.get("reason") and i.get("source")):
                    flag(f"{q['id']}|included|{item}", "Major", "Scope", q, item, f"Item {item} is said to be included elsewhere, without a reference", "Get written confirmation", i.get("source", ""),
                         f"Item {item}: please confirm in which priced item it is included.")
                if not i.get("source"):
                    flag(f"{q['id']}|source|{item}", "Major", "Traceability", q, item, f"Item {item} has no source page or cell", "Add the source reference")
            c["status"][item] = notes or ["quoted"]
        for i in c["lines"].get("", []):
            flag(f"{q['id']}|extra|{i.get('supplier_item') or i.get('description')}", "Minor", "Scope", q, i.get("supplier_item") or "extra", f"Item outside the BOQ: {i.get('description')}", "Decide whether it is needed", i.get("source", ""))
        for n in q["normalizations"]:
            c["norm"].append({**n, "amount": d(n["amount"]), "auto": False})
            if n["basis"].startswith("Provisional"):
                flag(f"{q['id']}|provisional|{n.get('boq_item') or n.get('description')}", "Major", "Provisional", q, str(n.get("boq_item") or ""), f"Provisional amount {m(d(n['amount']))}: {n.get('description')}",
                     "Replace with the supplier's own price", n["source"])
        c["block"] = ", ".join(w for w, hit in ((f"{len(c['unpriced'])} item(s) not priced", c["unpriced"]), ("discount not confirmed", c.get("discount_open")), ("no exchange rate", not c["fx"])) if hit)
        c["adjust"] = sum((n["amount"] for n in c["norm"]), D(0))
        c["normal"] = r2((c["net"] + c["adjust"]) * c["fx"]) if c["fx"] else None
        # terms
        for t, req in x["required_terms"].items():
            off = q["terms"].get(t)
            if not off or not off.get("offer"):
                flag(f"{q['id']}|term|{t}", "Major", "Commercial", q, t, f"{t} is not stated (required: {req.get('requirement', '')})", "Ask the supplier to state it", req.get("source", ""),
                     f"Please confirm your {t} against our requirement: {req.get('requirement', '')}.")
            elif off.get("result") == "Deviation":
                flag(f"{q['id']}|term|{t}", "Major", "Commercial", q, t, f"{t}: offered '{off['offer']}', required '{req.get('requirement', '')}'", "Negotiate or accept formally", off.get("source", ""),
                     f"{t}: your offer is '{off['offer']}'. Our requirement is '{req.get('requirement', '')}'. Please confirm compliance.")
            elif not off.get("source"):
                flag(f"{q['id']}|source|term {t}", "Major", "Traceability", q, t, f"{t} has no source reference", "Add the source reference")
        for t in x["technical_requirements"]:
            r = t["responses"].get(q["id"])
            res = r["result"] if r else "Not stated"
            if res == "Compliant" and not r.get("evidence"):
                r["_shown"] = "Claimed - no evidence"
                flag(f"{q['id']}|tech|{t['id']}", "Major", "Technical", q, t["id"], f"Compliance claimed without evidence: {t['requirement']}", "Get the data sheet, calculation or certificate", t.get("source", ""),
                     f"Please submit evidence (data sheet, calculation, test report or certificate) for: {t['requirement']}.")
            elif res != "Compliant":
                flag(f"{q['id']}|tech|{t['id']}", "Major", "Technical", q, t["id"], f"{res}: {t['requirement']}" + (f". Supplier: {r['statement']}" if r and r.get("statement") else ""), "Technical review", t.get("source", ""),
                     f"Please confirm compliance, with evidence, for: {t['requirement']}.")
        for e in q["exclusions"]:
            flag(f"{q['id']}|excl|{e['text'][:40]}", "Major", "Exclusion", q, "Exclusion", f"Excluded: {e['text']}. {e.get('impact', 'Potential added cost')}", "Ask for it to be included or priced", e.get("source", ""),
                 f"Your offer excludes: {e['text']}. Please include it, or give a separate price.")
    # unusual rates, compared with the other suppliers on the same unit
    lim = float(meta.get("unusual_rate_pct", 30))
    for item, b in boq.items():
        rates = {}
        for q in used:
            ls = [i for i in calc[q["id"]]["lines"].get(item, []) if i["_rate"] and unit(i.get("unit")) == unit(b.get("unit"))]
            if len(ls) == 1 and calc[q["id"]]["fx"]:
                rates[q["id"]] = float(ls[0]["_rate"] * calc[q["id"]]["fx"])
        for q in used:
            others = [v for k, v in rates.items() if k != q["id"]]
            if q["id"] in rates and others:
                gap = (rates[q["id"]] / median(others) - 1) * 100
                if abs(gap) > lim:
                    flag(f"{q['id']}|rate|{item}", "Minor", "Unusual rate", q, item, f"Item {item}: rate {rates[q['id']]:,.2f} is {abs(gap):.0f}% {'above' if gap > 0 else 'below'} the other offers", "Check scope and specification. This may be a real price difference")
    if x["qa"].get("documents", {}).get("done") is not True:
        flag("qa|documents", "Minor", "QA", None, "", "Document completeness check is not recorded", "Confirm all RFQ attachments and addenda were reviewed")
    order = {"Blocker": 0, "Major": 1, "Minor": 2}
    ex.sort(key=lambda e: (e["state"] == "Resolved", order[e["severity"]]))
    opened = [e for e in ex if e["state"] == "Open"]
    asked = [c for c in x["clarifications"] if c.get("status", "Open") != "Closed"]
    unsourced = [e for e in opened if e["category"] == "Traceability"]
    qa = [(v, "Done" if x["qa"].get(k, {}).get("done") else "Not done", x["qa"].get(k, {}).get("note", "")) for k, v in QA_MANUAL.items()]
    qa[2:2] = [("Arithmetic recalculation", "Done", "Calculated by script for every quotation")]
    qa[5:5] = [("Revision change analysis", "Done", f"{sum(len(g) - 1 for g in groups.values())} revision change(s) compared")]
    qa += [("Exception report", "Done", f"{len(opened)} open, {len(ex) - len(opened)} resolved"),
           ("Source traceability", "Not done" if unsourced else "Done", f"{len(unsourced)} value(s) without a source"), ("Readiness status", "Done", "Set by the rules below")]
    # readiness: the script can lower the requested status, never raise it
    pending = [q[0] for q in qa if q[1] != "Done"]
    if any(e["severity"] == "Blocker" for e in opened):
        ready, why = "Not ready for decision", f"{sum(e['severity'] == 'Blocker' for e in opened)} blocker(s) open"
    elif pending:
        ready, why = "Draft", "QA not complete: " + ", ".join(pending)
    elif props or asked or any(e["severity"] == "Major" for e in opened):
        ready, why = "Checked with outstanding clarifications", f"{len(props) + len(asked)} clarification(s) outstanding"
    elif meta.get("readiness") == "Ready for management review" and meta.get("confirmed_by"):
        ready, why = "Ready for management review", f"Confirmed by {meta['confirmed_by']}"
    else:
        ready, why = "Checked", "Needs confirmation by the engineer (meta.confirmed_by) before management review"
    return {"used": used, "groups": groups, "calc": calc, "exceptions": ex, "proposed": props, "qa": qa, "readiness": ready, "why": why, "boq": boq}


def rev_key(r):
    digits = "".join(ch for ch in r if ch.isdigit())
    return (int(digits) if digits else -1, r)


# ---------------------------------------------------------------- workbook
def build(x, a, out):
    wb, meta, used, calc = Workbook(), x["meta"], a["used"], a["calc"]
    sample, cur = bool(meta.get("sample")), meta["currency"]
    names = ["Executive Summary", "Exception Report", "Supplier Register", "Original Quotation Data", "Detailed Item Comparison", "Normalized Comparison", "Technical Compliance",
             "Commercial Terms", "Inclusions & Exclusions", "Missing Items", "Deviations", "Revision Comparison", "Arithmetic Checks", "Clarifications", "Risk Register", "Recommendation",
             "Source References", "QA Checklist"]
    W = {n: (wb.active if i == 0 else wb.create_sheet()) for i, n in enumerate(names)}
    for n, ws in W.items():
        ws.title = n
    sub = f"{meta['project']} | {meta['package']} | {meta['comparison_date']} | {a['readiness']}"
    lab = {q["id"]: f"{q['supplier']} (Rev {q['revision']})" for q in x["quotations"]}
    SEV = {"Blocker": s.RED, "Major": s.AMBER}

    def sheet(n, heads, w, rows, fmts=None, note="", color=None):
        """Simple table sheet starting at row 5. color(row) gives {column: fill}."""
        ws = W[n]
        s.title(ws, n, note or sub, sample)
        s.header(ws, 5, heads)
        s.widths(ws, w)
        for r, row in enumerate(rows, 6):
            bg = color(row) if color else {}
            for c, v in enumerate(row, 1):
                s.cell(ws, r, c, float(v) if isinstance(v, D) else v, (fmts or {}).get(c), bg=bg.get(c))
        if not rows:
            s.cell(ws, 6, 1, "None recorded")
        ws.freeze_panes = "A6"
        s.page(ws, repeat_row=5)
        return ws

    # original data, with every revision kept
    rows, where = [], {}
    for q in x["quotations"]:
        for i in q["items"]:
            where[id(i)] = 6 + len(rows)
            rows.append([q["id"], q["supplier"], q["revision"], i["boq_item"] or "(extra)", i.get("supplier_item"), i.get("description"), i.get("manufacturer_model"), i.get("specification"), i.get("unit"),
                         i["_qty"], i["_rate"], i["_amt"], q["currency"], i["status"].capitalize(), i.get("source")])
    sheet("Original Quotation Data", ["Quotation", "Supplier", "Rev", "BOQ item", "Supplier item", "Description as quoted", "Manufacturer / model", "Specification", "Unit", "Quantity", "Unit rate", "Amount", "Currency", "Status", "Source"],
          [11, 26, 6, 9, 9, 44, 24, 26, 8, 12, 14, 16, 9, 18, 26], rows, {10: s.QTY, 11: s.MONEY, 12: s.MONEY}, "Exactly as the supplier wrote it. Corrections and normalization are on other sheets.")
    O = "'Original Quotation Data'!"

    sheet("Supplier Register", ["Quotation", "Supplier", "Type", "Reference", "Rev", "Date", "Currency", "Valid until", "Compared", "File", "Pages"], [11, 30, 22, 20, 7, 13, 10, 13, 11, 40, 9],
          [[q["id"], q["supplier"], q.get("supplier_type"), q.get("reference"), q["revision"], day(q.get("date")), q["currency"], calc[q["id"]]["until"], "Yes" if q in used else "Earlier revision", q["file"], q.get("pages")] for q in x["quotations"]],
          {6: s.DATE, 8: s.DATE}, color=lambda r: {8: s.RED} if r[8] == "Yes" and r[7] and r[7] < day(meta["comparison_date"]) else {})

    # detailed item comparison
    ws = W["Detailed Item Comparison"]
    s.title(ws, "Detailed Item Comparison", "Original quoted values, in each supplier's own currency.", sample)
    s.header(ws, 5, ["BOQ item", "Description", "Unit", "BOQ quantity", "BOQ source"])
    s.widths(ws, [9, 42, 8, 12, 22])
    for k, q in enumerate(used):
        c0 = 6 + k * 4
        ws.merge_cells(start_row=4, start_column=c0, end_row=4, end_column=c0 + 3)
        s.header(ws, 4, [f"{lab[q['id']]} - {q['currency']}"], col=c0, height=20)
        s.header(ws, 5, ["Quantity", "Unit rate", "Amount", "Status"], col=c0)
        s.widths(ws, [11, 13, 15, 20], col=c0)
    for r, (item, b) in enumerate(a["boq"].items(), 6):
        for c, v in enumerate([item, b.get("description"), b.get("unit"), b.get("qty"), b.get("source")], 1):
            s.cell(ws, r, c, v, s.QTY if c == 4 else None)
        for k, q in enumerate(used):
            c0, ls, st = 6 + k * 4, [i for i in calc[q["id"]]["lines"].get(item, []) if i["status"] != "missing"], calc[q["id"]]["status"][item]
            for j, (col, f) in enumerate((("J", s.QTY), ("K", s.MONEY), ("L", s.MONEY))):
                refs = [f"{O}{col}{where[id(i)]}" for i in ls if i[("_qty", "_rate", "_amt")[j]] is not None]
                v = "=" + "+".join(refs) if refs and (len(refs) == 1 or col == "L") else ("Several" if refs else None)
                s.cell(ws, r, c0 + j, v, f)
            bad = s.RED if "missing" in st else None if st == ["quoted"] else s.AMBER
            s.cell(ws, r, c0 + 3, ", ".join(st).capitalize(), bg=bad)
    ws.freeze_panes = "C6"
    s.page(ws, repeat_row=5)

    # arithmetic, live formulas against the original data
    ws = W["Arithmetic Checks"]
    s.title(ws, "Arithmetic Checks", "Recalculated from the original data. Over 0.01 is reported as rounding, over 1.00 as a discrepancy.", sample)
    s.header(ws, 5, ["Quotation", "Supplier", "Rev", "Check", "Quoted", "Recalculated", "Difference", "Result"])
    s.widths(ws, [11, 28, 7, 46, 18, 18, 16, 16])
    r, gross = 6, {}
    for q in x["quotations"]:
        first, c = r, calc[q["id"]]
        for i in q["items"]:
            if i["_rec"] is None or i["status"] in ("missing", "included elsewhere"):
                continue
            o = where[id(i)]
            f = f"=ROUND({O}J{o}*{O}K{o},2)" if i["_qty"] is not None and i["_rate"] is not None else f"={O}L{o}"
            arow(ws, r, q, f"Item {i.get('supplier_item') or i['boq_item']}: quantity x rate" if "ROUND" in f else f"Item {i.get('supplier_item') or i['boq_item']}: lump sum", f"={O}L{o}" if i["_amt"] is not None else None, f)
            r += 1
        last = r - 1
        best = lambda n: f'IF(E{n}="",F{n},E{n})'   # the quoted figure if there is one, otherwise ours
        disc, sub_r = q.get("discount"), r
        off = "" if not disc else f"-ROUND({best(sub_r)}*{float(disc['value'])}/100,2)" if disc["type"] == "percent" else f"-{float(disc['value'])}"
        live = [f'=SUMIF(E{first}:E{last},"<>",E{first}:E{last})+SUMIF(E{first}:E{last},"",F{first}:F{last})' if last >= first else 0,
                f"={best(sub_r)}{off}", f"=ROUND({best(sub_r + 1)}*{float(c['vat_rate'])},2)", f"={best(sub_r + 1)}+{best(sub_r + 2)}"]
        for f, (label, st, *_) in zip(live, [k for k in c["checks"] if not k[0].startswith("Item ")], strict=True):
            arow(ws, r, q, label, float(st) if st is not None else None, f, True)
            r += 1
        s.cell(ws, r, 1, q["id"]); s.cell(ws, r, 2, q["supplier"]); s.cell(ws, r, 3, q["revision"])
        s.cell(ws, r, 4, "Sum of recalculated lines, before discount", bold=True)
        s.cell(ws, r, 5, None)
        s.cell(ws, r, 6, f"=SUM(F{first}:F{last})" if last >= first else 0, s.MONEY, True, s.LIGHT)
        s.cell(ws, r, 7, None); s.cell(ws, r, 8, "Used in evaluation" if q in used else "")
        gross[q["id"]] = f"'Arithmetic Checks'!$F${r}"
        r += 1
    ws.conditional_formatting.add(f"H6:H{r}", FormulaRule(formula=['$H6="DISCREPANCY"'], fill=s.fill(s.RED)))
    ws.conditional_formatting.add(f"H6:H{r}", FormulaRule(formula=['$H6="Rounding"'], fill=s.fill(s.AMBER)))
    ws.freeze_panes = "A6"
    s.page(ws, repeat_row=5)

    # normalized
    ws = W["Normalized Comparison"]
    s.title(ws, "Normalized Comparison", "PROVISIONAL evaluation values, not supplier offers. Excluding VAT.", sample)
    s.header(ws, 5, ["Step"] + [lab[q["id"]] for q in used], height=34)
    s.widths(ws, [50] + [24] * len(used))
    steps = ["Recalculated lines", "Less discount offered", "Recalculated offer", "Adjustments (listed below)", "Offer currency", f"Exchange rate to {cur}", f"Normalized total ({cur})", "BOQ items not priced", "Comparable?"]
    n0 = 6 + len(steps) + 3
    adj = [(q, n) for q in used for n in calc[q["id"]]["norm"]]
    n1 = n0 + max(len(adj), 1) - 1
    for r, st in enumerate(steps, 6):
        s.cell(ws, r, 1, st, bold=st.startswith("Normalized") or st == "Recalculated offer")
    for k, q in enumerate(used, 2):
        c, l = calc[q["id"]], L(k)
        disc = q.get("discount") or {}
        vals = [("=" + gross[q["id"]], s.MONEY), (f"=-ROUND({l}6*{float(disc['value'])}/100,2)" if disc.get("type") == "percent" else -float(c["discount"]), s.MONEY), (f"={l}6+{l}7", s.MONEY),
                (f'=SUMIFS($D${n0}:$D${n1},$A${n0}:$A${n1},"{q["id"]}")', s.MONEY), (q["currency"], None), (float(c["fx"]) if c["fx"] else "Not agreed", "0.0000"),
                (f"=ROUND(({l}8+{l}9)*{l}11,2)" if c["fx"] else "Not available", s.MONEY), (len(c["unpriced"]), "0"),
                (f"NO: {c['block']}" if c["block"] else "Yes", None)]
        for r, (v, f) in enumerate(vals, 6):
            s.cell(ws, r, k, v, f, r in (8, 12), s.LIGHT if r == 12 else (s.RED if r == 14 and v != "Yes" else None), align="right")
    s.header(ws, n0 - 1, ["Quotation", "BOQ item", "Adjustment and method", "Amount", "Basis", "Source"])
    if len(used) < 5:
        s.widths(ws, [24] * (5 - len(used)), col=2 + len(used))
    for r, (q, n) in enumerate(adj, n0):
        for c, v in enumerate([q["id"], n.get("boq_item"), ("Automatic: " if n["auto"] else "") + str(n.get("description")), float(n["amount"]), n["basis"], n["source"]], 1):
            s.cell(ws, r, c, v, s.MONEY if c == 4 else None)
    if not adj:
        s.cell(ws, n0, 1, "No adjustments")
    ws.freeze_panes = "B6"
    s.page(ws)

    # technical and commercial matrices
    ws = W["Technical Compliance"]
    s.title(ws, "Technical Compliance", "Compliant is shown only where evidence is recorded. Final technical approval stays with the authorized reviewer.", sample)
    s.header(ws, 5, ["ID", "Requirement", "Source"] + [h for q in used for h in (f"{q['supplier']}: result", "Statement and evidence")], height=34)
    s.widths(ws, [7, 44, 28] + [22, 36] * len(used))
    for r, t in enumerate(x["technical_requirements"], 6):
        for c, v in enumerate([t["id"], t["requirement"], t.get("source")], 1):
            s.cell(ws, r, c, v)
        for k, q in enumerate(used):
            p = t["responses"].get(q["id"], {})
            res = p.get("_shown") or p.get("result") or "Not stated"
            s.cell(ws, r, 4 + 2 * k, res, bg=s.GREEN if res == "Compliant" else s.RED if res == "Deviation" else s.AMBER)
            s.cell(ws, r, 5 + 2 * k, ". ".join(v for v in (p.get("statement"), f"Evidence: {p['evidence']}" if p.get("evidence") else "") if v))
    ws.freeze_panes = "C6"
    s.page(ws, repeat_row=5)
    ws = W["Commercial Terms"]
    s.title(ws, "Commercial Terms", sub, sample)
    s.header(ws, 5, ["Term", "Our requirement"] + [h for q in used for h in (lab[q["id"]], "Source")], height=34)
    s.widths(ws, [30, 34] + [34, 18] * len(used))
    allt = TERMS + [t for t in list(x["required_terms"]) + [t for q in used for t in q["terms"]] if t not in TERMS]
    for r, t in enumerate(dict.fromkeys(allt), 6):
        req = x["required_terms"].get(t, {})
        s.cell(ws, r, 1, t, bold=True)
        s.cell(ws, r, 2, req.get("requirement"))
        for k, q in enumerate(used):
            o = q["terms"].get(t) or {}
            if t == "Validity" and not o and calc[q["id"]]["until"]:
                o = {"offer": f"Until {calc[q['id']]['until']}", "source": "Supplier Register"}
            if t == "Exclusions" and not o:
                o = {"offer": f"{len(q['exclusions'])} listed" if q["exclusions"] else "None listed", "source": "Inclusions & Exclusions"}
            s.cell(ws, r, 3 + 2 * k, o.get("offer") or "Not stated", bg=s.RED if o.get("result") == "Deviation" else (s.AMBER if req and not o.get("offer") else None))
            s.cell(ws, r, 4 + 2 * k, o.get("source"))
    ws.freeze_panes = "B6"
    s.page(ws, repeat_row=5)

    sheet("Inclusions & Exclusions", ["Quotation", "Supplier", "Type", "Description", "Possible impact", "Source"], [11, 28, 14, 56, 44, 26],
          [[q["id"], q["supplier"], t, e["text"], e.get("impact"), e.get("source")] for q in used for t, k in (("Inclusion", "inclusions"), ("Exclusion", "exclusions"), ("Qualification", "qualifications")) for e in q[k]],
          note="Impacts are potential until a document confirms them.", color=lambda r: {3: s.AMBER} if r[2] == "Exclusion" else {})
    sheet("Missing Items", ["Quotation", "Supplier", "BOQ item", "Description", "Unit", "BOQ quantity", "Treatment", "BOQ source"], [11, 28, 10, 48, 8, 13, 44, 24],
          [[q["id"], q["supplier"], i, a["boq"][i].get("description"), a["boq"][i].get("unit"), a["boq"][i].get("qty"), "NOT PRICED. Total is not comparable" if i in calc[q["id"]]["unpriced"] else "Normalized. See Normalized Comparison", a["boq"][i].get("source")]
           for q in used for i, st in calc[q["id"]]["status"].items() if "missing" in st], {6: s.QTY}, "No other supplier's price has been used to fill a gap.")
    exrow = [[e["severity"], e["state"], e["supplier"] or "General", e["category"], e["ref"], e["issue"], e["action"], e["source"], e["resolution"], e["key"]] for e in a["exceptions"]]
    eh, ew = ["Severity", "State", "Supplier", "Category", "Reference", "Issue", "Action", "Source", "Resolution", "Key"], [11, 11, 26, 16, 16, 60, 38, 26, 34, 30]
    paint = lambda r: {1: SEV[r[0]]} if r[0] in SEV and r[1] == "Open" else {}
    sheet("Exception Report", eh, ew, exrow, note="Everything a person needs to look at, most serious first. Potential costs are not confirmed costs.", color=paint)
    sheet("Deviations", eh[:9], ew[:9], [r[:9] for r in exrow if r[3] in ("Technical", "Commercial", "Exclusion") or r[3] == "Scope" and "outside" not in r[5]], color=paint)

    # revisions
    rows = []
    for g in a["groups"].values():
        for old, new in zip(g, g[1:]):
            tag = [new["supplier"], f"Rev {old['revision']} to {new['revision']}"]
            for item in dict.fromkeys(list(calc[old["id"]]["lines"]) + list(calc[new["id"]]["lines"])):
                o, n = calc[old["id"]]["lines"].get(item, []), calc[new["id"]]["lines"].get(item, [])
                if not item:
                    continue
                for f, k in (("Quantity", "_qty"), ("Unit rate", "_rate"), ("Amount", "_amt")):
                    ov, nv = tot(o, k), tot(n, k)
                    if ov != nv:
                        rows.append(tag + [f"Item {item}", f, ov, nv, nv - ov if ov is not None and nv is not None else None, "Item added" if not o else "Item removed" if not n else "Changed"])
                for f, k in (("Description", "description"), ("Manufacturer / model", "manufacturer_model"), ("Unit", "unit")):
                    if o and n and o[0].get(k) != n[0].get(k):
                        rows.append(tag + [f"Item {item}", f, o[0].get(k), n[0].get(k), None, "Changed"])
            for f, k in (("Subtotal", "subtotal"), ("Total excluding VAT", "total_ex_vat"), ("Total including VAT", "total_incl_vat")):
                ov, nv = d(old.get(k)), d(new.get(k))
                if ov != nv:
                    rows.append(tag + ["Totals", f, ov, nv, nv - ov if ov is not None and nv is not None else None, "Changed"])
            for t in dict.fromkeys(list(old["terms"]) + list(new["terms"])):
                ov, nv = old["terms"].get(t, {}).get("offer"), new["terms"].get(t, {}).get("offer")
                if ov != nv:
                    rows.append(tag + ["Terms", t, ov, nv, None, "No longer stated" if nv is None else "Newly stated" if ov is None else "Changed"])
            for k in ("inclusions", "exclusions"):
                ot, nt = {e["text"] for e in old[k]}, {e["text"] for e in new[k]}
                rows += [tag + [k.capitalize(), "Added", None, t, None, "Added"] for t in sorted(nt - ot)] + [tag + [k.capitalize(), "Removed", t, None, None, "Removed"] for t in sorted(ot - nt)]
    ws = sheet("Revision Comparison", ["Supplier", "Revisions", "Section", "Field", "Earlier value", "Later value", "Change", "Note"], [28, 14, 14, 26, 32, 32, 16, 20], rows, {5: s.MONEY, 6: s.MONEY, 7: s.MONEY}, "Only what changed between revisions.")
    for r, row in enumerate(rows, 6):
        if row[3] == "Quantity":
            for c in (5, 6, 7):
                ws.cell(r, c).number_format = s.QTY

    clar = [[c.get("quotation"), next((q["supplier"] for q in x["quotations"] if q["id"] == c.get("quotation")), ""), c.get("question"), c.get("status", "Open"), c.get("raised"), c.get("reply"), c.get("source")] for c in x["clarifications"]]
    clar += [[c["quotation"], c["supplier"], c["question"], c["status"], "", "", c["source"]] for c in a["proposed"]]
    sheet("Clarifications", ["Quotation", "Supplier", "Question", "Status", "Raised", "Reply", "Source"], [11, 28, 74, 20, 13, 44, 26], clar, note="Proposed questions are drafts. Nothing has been sent.")
    sheet("Risk Register", ["Risk", "Basis", "Impact", "Mitigation", "Owner", "Source"], [52, 13, 40, 44, 20, 26], [[k.get("description"), k.get("basis", "Potential"), k.get("impact"), k.get("mitigation"), k.get("owner"), k.get("source")] for k in x["risks"]])

    ws = W["Recommendation"]
    s.title(ws, "Recommendation", "Prepared for review. This is not an award or an approval.", sample)
    s.widths(ws, [30, 90])
    rec = x["recommendation"]
    final = a["readiness"] in ("Checked", "Ready for management review")
    rows = [("Readiness", f"{a['readiness']}. {a['why']}"), ("Recommendation", (rec.get("text") if final else f"No award recommendation at this stage. {rec.get('text', '')}".strip()) or "Not written yet"),
            ("Conditions", "\n".join(rec.get("conditions", [])) or "None recorded"), ("Next action", rec.get("next_action") or "Close the open items in the Exception Report")]
    for r, (k, v) in enumerate(rows, 5):
        s.cell(ws, r, 1, k, bold=True)
        s.cell(ws, r, 2, v)
        ws.row_dimensions[r].height = max(18, 14 * sum(1 + len(p) // 95 for p in str(v).split("\n")))
    s.header(ws, 11, ["Approval (to be signed)", "Name, decision and date"], height=20)
    for r, k in enumerate(("Technical approval", "Commercial approval", "Award authority"), 12):
        s.cell(ws, r, 1, k, bold=True); s.cell(ws, r, 2, None, bg=s.YELLOW)
        ws.row_dimensions[r].height = 26
    s.page(ws, landscape=False)

    src = [["BOQ", f"Item {b['item']}", b.get("description"), b.get("source")] for b in x["boq"]] + [["Technical requirement", t["id"], t["requirement"], t.get("source")] for t in x["technical_requirements"]]
    src += [["Commercial requirement", t, v.get("requirement"), v.get("source")] for t, v in x["required_terms"].items()]
    for q in x["quotations"]:
        src += [[lab[q["id"]], f"Item {i.get('supplier_item') or i['boq_item']}", i.get("description"), f"{q['file']}, {i.get('source') or 'MISSING'}"] for i in q["items"]]
        src += [[lab[q["id"]], "Totals", "Subtotal, discount, VAT and total", f"{q['file']}, {q.get('totals_source') or 'MISSING'}"]]
        src += [[lab[q["id"]], t, v.get("offer"), f"{q['file']}, {v.get('source') or 'MISSING'}"] for t, v in q["terms"].items()]
    sheet("Source References", ["Document", "Item", "Value", "Source"], [32, 28, 64, 52], src, color=lambda r: {4: s.RED} if not r[3] or "MISSING" in str(r[3]) else {})
    ws = sheet("QA Checklist", ["Check", "State", "Note"], [48, 14, 80], [list(q) for q in a["qa"]], note="Layered checks reduce errors. They do not guarantee perfect accuracy.", color=lambda r: {2: s.GREEN if r[1] == "Done" else s.AMBER})
    s.cell(ws, 18, 1, "Readiness", bold=True); s.cell(ws, 18, 2, ""); s.cell(ws, 18, 3, f"{a['readiness']}. {a['why']}")

    # executive summary last, so it can point at finished cells
    ws = W["Executive Summary"]
    s.title(ws, f"Quotation Comparison: {meta['package']}", f"{meta['project']} | RFQ {meta.get('rfq_reference') or 'not stated'} | {meta['comparison_date']} | prepared by {meta.get('prepared_by') or 'not stated'}", sample)
    s.widths(ws, [40] + [27] * max(len(used), 3))
    good = a["readiness"] in ("Checked", "Ready for management review")
    s.cell(ws, 4, 1, "Readiness", bold=True)
    end = 1 + max(len(used), 3)
    ws.merge_cells(start_row=4, start_column=2, end_row=4, end_column=end)
    s.cell(ws, 4, 2, f"{a['readiness']}. {a['why']}", bold=True, bg=s.GREEN if good else s.RED if a["readiness"].startswith("Not") else s.AMBER)
    s.header(ws, 6, ["Supplier"] + [q["supplier"] for q in used], height=30)
    N = "'Normalized Comparison'!"
    openex = [e for e in a["exceptions"] if e["state"] == "Open"]
    total_items = len(a["boq"])
    body = [("Quotation reference", [q.get("reference") for q in used], None), ("Revision compared", [q["revision"] for q in used], None), ("Quotation date", [day(q.get("date")) for q in used], s.DATE), ("Valid until", [calc[q["id"]]["until"] or "Not stated" for q in used], s.DATE),
            ("Currency", [q["currency"] for q in used], None), ("Quoted total, excl. VAT (original)", [float(calc[q["id"]]["stated"]) if calc[q["id"]]["stated"] is not None else "Not stated" for q in used], s.MONEY),
            ("Recalculated total, excl. VAT", [f"={N}{L(k)}8" for k in range(2, 2 + len(used))], s.MONEY), ("Quoted minus recalculated", [f'=IF(ISNUMBER({L(k)}12),{L(k)}12-{L(k)}13,"-")' for k in range(2, 2 + len(used))], s.MONEY),
            (f"Normalized total, provisional ({cur})", [f"={N}{L(k)}12" for k in range(2, 2 + len(used))], s.MONEY), ("Comparable?", [f"={N}{L(k)}14" for k in range(2, 2 + len(used))], None),
            ("BOQ items priced", [f"{total_items - len(calc[q['id']]['unpriced'])} of {total_items}" for q in used], None), ("Open blockers", [sum(e["quotation"] == q["id"] and e["severity"] == "Blocker" for e in openex) for q in used], "0"),
            ("Open major points", [sum(e["quotation"] == q["id"] and e["severity"] == "Major" for e in openex) for q in used], "0")]
    for r, (k, vals, f) in enumerate(body, 7):
        s.cell(ws, r, 1, k, bold=True)
        for c, v in enumerate(vals, 2):
            s.cell(ws, r, c, v, f, "total" in k.lower(), align="right")
    for r in (18, 19):
        ws.conditional_formatting.add(f"B{r}:{L(1 + len(used))}{r}", FormulaRule(formula=[f"B{r}>0"], fill=s.fill(s.RED if r == 18 else s.AMBER)))
    ws.conditional_formatting.add(f"B16:{L(1 + len(used))}16", FormulaRule(formula=['LEFT(B16,2)="NO"'], fill=s.fill(s.RED)))
    ws["A21"], ws["A21"].font = "The lowest total is not automatically the best offer. Do not rank totals that are marked not comparable.", s.font(color=s.GREY, italic=True, size=9)
    s.header(ws, 23, ["Main points to resolve", "Issue"], height=20)
    ws.merge_cells(start_row=23, start_column=2, end_row=23, end_column=end)
    for r, e in enumerate([e for e in openex if e["severity"] != "Minor"][:12], 24):
        s.cell(ws, r, 1, f"{e['severity']}: {e['supplier']}", bg=SEV.get(e["severity"]))
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=end)
        s.cell(ws, r, 2, e["issue"])
        ws.row_dimensions[r].height = 28 if len(e["issue"]) > 85 else 16
    more = len([e for e in openex if e["severity"] != "Minor"]) - 12
    if more > 0:
        ws["A37"], ws["A37"].font = f"Plus {more} more in the Exception Report.", s.font(color=s.GREY, italic=True, size=9)
    s.page(ws)
    ws.page_setup.fitToHeight = 1
    wb.save(out)


def tot(lines, k):
    v = [i[k] for i in lines if i.get(k) is not None]
    return (sum(v) if k == "_amt" else v[0]) if v else None


def arow(ws, r, q, label, quoted, calc, bold=False):
    s.cell(ws, r, 1, q["id"]); s.cell(ws, r, 2, q["supplier"]); s.cell(ws, r, 3, q["revision"])
    s.cell(ws, r, 4, label, bold=bold)
    s.cell(ws, r, 5, quoted, s.MONEY, bold); s.cell(ws, r, 6, calc, s.MONEY, bold)
    s.cell(ws, r, 7, f'=IF(OR(E{r}="",F{r}=""),"",ROUND(E{r}-F{r},2))', s.MONEY, bold)
    s.cell(ws, r, 8, f'=IF(E{r}="","Not stated",IF(G{r}="","Not computable",IF(ABS(G{r})<=0.01,"OK",IF(ABS(G{r})<=1,"Rounding","DISCREPANCY"))))')


# ---------------------------------------------------------------- supplier return form
def rfq_form(x, out):
    meta, wb = x["meta"], Workbook()
    ws, sample, cur = wb.active, bool(meta.get("sample")), meta["currency"]
    ws.title = "Instructions"
    s.title(ws, f"Quotation Return Form: {meta['package']}", f"{meta['project']} | RFQ {meta.get('rfq_reference') or ''}", sample)
    s.widths(ws, [34, 80])
    for r, (k, v) in enumerate([("Supplier name", None), ("Quotation reference and revision", None), ("Quotation date", None), ("Validity", None), ("Contact name, email and phone", None)], 5):
        s.cell(ws, r, 1, k, bold=True); entry(s.cell(ws, r, 2, v))
    for r, t in enumerate(["Fill in the yellow cells only. Please do not change item numbers, units or quantities.", f"Prices in {cur}, excluding VAT. VAT is added at the end of the Price Schedule.",
                           "If an item is included in another item, enter 0 and say where in the Remarks column. Do not leave it blank.", "Support every technical statement with a document name and page number.",
                           "List every exclusion, assumption and deviation. Items not listed are taken as included."], 12):
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        ws.cell(r, 1, f"{r - 11}. {t}").font = s.font()
    p = wb.create_sheet("Price Schedule")
    s.title(p, "Price Schedule", f"All amounts in {cur}", sample)
    s.header(p, 5, ["Item", "Description", "Unit", "Quantity", "Unit rate", "Amount", "Manufacturer / model", "Remarks"])
    s.widths(p, [9, 56, 8, 12, 15, 17, 28, 40])
    for r, b in enumerate(x["boq"], 6):
        for c, v in enumerate([b["item"], b.get("description"), b.get("unit"), b.get("qty")], 1):
            s.cell(p, r, c, v, s.QTY if c == 4 else None)
        entry(s.cell(p, r, 5, None, s.MONEY))
        s.cell(p, r, 6, f'=IF(E{r}="","",ROUND(D{r}*E{r},2))', s.MONEY)
        entry(s.cell(p, r, 7, None)); entry(s.cell(p, r, 8, None))
    e = 5 + len(x["boq"])
    vat = float(meta.get("vat_rate", 0.05))
    for r, (k, f) in enumerate([("Subtotal", f"=SUM(F6:F{e})"), ("Discount (enter as a positive amount)", None), ("Total excluding VAT", f"=F{e + 1}-F{e + 2}"), (f"VAT at {float(vat * 100):g}%", f"=ROUND(F{e + 3}*{vat},2)"), ("Total including VAT", f"=F{e + 3}+F{e + 4}")], e + 1):
        s.cell(p, r, 5, k, bold=True)
        c = s.cell(p, r, 6, f, s.MONEY, True)
        if f is None:
            entry(c)
    p.column_dimensions["E"].width = 26
    t = wb.create_sheet("Technical Compliance")
    s.title(t, "Technical Compliance", "Evidence means a document name and page number.", sample)
    s.header(t, 5, ["ID", "Requirement", "Reference", "Comply / Deviate", "Supplier statement", "Evidence"])
    s.widths(t, [7, 52, 30, 18, 42, 36])
    dv = DataValidation(type="list", formula1='"Comply,Deviate"', allow_blank=True)
    t.add_data_validation(dv)
    for r, q in enumerate(x["technical_requirements"], 6):
        for c, v in enumerate([q["id"], q["requirement"], q.get("source")], 1):
            s.cell(t, r, c, v)
        for c in (4, 5, 6):
            entry(s.cell(t, r, c, None))
        dv.add(f"D{r}")
    c_ = wb.create_sheet("Commercial Terms")
    s.title(c_, "Commercial Terms", "", sample)
    s.header(c_, 5, ["Term", "Our requirement", "Your offer", "Remarks"])
    s.widths(c_, [34, 44, 44, 36])
    for r, k in enumerate(dict.fromkeys([t for t in TERMS if t != "Exclusions"] + list(x["required_terms"])), 6):
        s.cell(c_, r, 1, k, bold=True); s.cell(c_, r, 2, x["required_terms"].get(k, {}).get("requirement"))
        entry(s.cell(c_, r, 3, None)); entry(s.cell(c_, r, 4, None))
    g = wb.create_sheet("Exclusions & Deviations")
    s.title(g, "Exclusions, Assumptions and Deviations", "", sample)
    s.header(g, 5, ["No.", "Type", "Description", "BOQ or spec reference", "Extra cost if required"])
    s.widths(g, [7, 18, 64, 28, 24])
    dv = DataValidation(type="list", formula1='"Exclusion,Assumption,Deviation"', allow_blank=True)
    g.add_data_validation(dv)
    for r in range(6, 26):
        s.cell(g, r, 1, r - 5)
        for c in range(2, 6):
            entry(s.cell(g, r, c, None, s.MONEY if c == 5 else None))
        dv.add(f"B{r}")
    for w in wb.worksheets:
        w.protection.sheet = True
        w.protection.formatColumns = w.protection.formatRows = False
        s.page(w)
    wb.save(out)


def entry(c):
    c.fill, c.protection = s.fill(s.YELLOW), Protection(locked=False)


def main():
    a = sys.argv[1:]
    if not a or a[0] not in ("example", "check", "build", "rfq-form") or len(a) != (2 if a[0] in ("example", "check") else 3):
        sys.exit(__doc__)
    if a[0] == "example":
        Path(a[1]).write_text((Path(__file__).parent.parent / "assets" / "example_comparison.json").read_text(encoding="utf-8"), encoding="utf-8")
        return print(f"wrote {a[1]} (sample data)")
    x = load(a[1], need_quotes=a[0] != "rfq-form")
    if a[0] == "rfq-form":
        rfq_form(x, a[2])
        return print(f"created {a[2]}")
    res = analyse(x)
    if a[0] == "build":
        if any(Path(a[2]).resolve() == Path(p).resolve() for p in (a[1],)):
            die("output would overwrite the input")
        build(x, res, a[2])
    opened = [e for e in res["exceptions"] if e["state"] == "Open"]
    out = {"readiness": res["readiness"], "why": res["why"],
           "suppliers": [{"quotation": q["id"], "supplier": q["supplier"], "revision": q["revision"], "currency": q["currency"], "quoted_total_ex_vat": res["calc"][q["id"]]["stated"], "recalculated_ex_vat": res["calc"][q["id"]]["net"],
                          "normalized_provisional": res["calc"][q["id"]]["normal"], "items_not_priced": res["calc"][q["id"]]["unpriced"], "comparable": f"NO: {res['calc'][q['id']]['block']}" if res["calc"][q["id"]]["block"] else "Yes", "valid_until": res["calc"][q["id"]]["until"]} for q in res["used"]],
           "open_exceptions": [{k: e[k] for k in ("severity", "category", "supplier", "ref", "issue", "key")} for e in opened], "proposed_clarifications": len(res["proposed"])}
    print(json.dumps(out, indent=2, ensure_ascii=False, default=lambda v: float(v) if isinstance(v, D) else str(v)))
    if a[0] == "build":
        print(f"\ncreated {a[2]}")


if __name__ == "__main__":
    main()
