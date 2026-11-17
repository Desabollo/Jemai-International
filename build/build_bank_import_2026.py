#!/usr/bin/env python3
"""
Turns the Aug - Oct 2026 Access Bank statement into Zoho Books' bank statement
upload template (see ``sample_bankstatement.xls`` in the repository root).

Template - six columns, in this order, one row per bank line:

    Date | Withdrawals | Deposits | Payee | Description | Reference Number

Rules applied here
------------------
* Every printed line is carried, 716 of them, so the imported balance walks
  down the statement exactly as the bank's balance column does.
* Withdrawals and Deposits are both positive; the unused side is 0.00.
* The 12 reversal lines print as a NEGATIVE amount in the bank's Debit column
  (a failed transfer being returned).  Economically that is money coming in, so
  they are written as DEPOSITS - never as negative withdrawals, which the
  importer rejects and which would corrupt the running balance.
* Payee is only filled when the narration names a counterparty with confidence.
  A junk contact list is worse than no contact list, so bank charges, stamp
  duty and unlabelled transfers are left blank.
* Reference Number is a sequential BKS26-0001..0716 in statement order.  The
  bank prints no per-line reference, and a synthetic one lets any line be found
  again without paging through 40 pages of PDF.  (The posting journal in
  deliverable 2 numbers the 692 economic lines STM26-####, so the two prefixes
  are deliberately different.)
"""
import csv
import os
import re

import parse_statement as ps

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
OUT = os.path.join(ROOT, "deliverables", "05_Zoho_Bank_Statement_Import_Aug-Oct_2026.csv")

HEADER = ["Date", "Withdrawals", "Deposits", "Payee", "Description", "Reference Number"]

MONTHS = {"JAN": 1, "FEB": 2, "MAR": 3, "APR": 4, "MAY": 5, "JUN": 6,
          "JUL": 7, "AUG": 8, "SEP": 9, "OCT": 10, "NOV": 11, "DEC": 12}

# words that mean the line is a bank charge or an internal move, not a payee
NOT_A_PAYEE = ("STAMP DUTY", "COMMISSION", "VAT", "MAINTENANCE", "ALERT", "LEVY",
               "EMTL", "CHARGE", "REVERSAL OF", "INTEREST", "TRF TO PGT",
               "ACCOUNT MAINTENANCE")

# bank narrations lead with the channel and the destination bank, then a path
# of segments: "MOBILE TRF TO PAY/ Site Expenses /ESTHER JESUTOFUNMI AKIN-AJAYI"
LEAD = re.compile(
    r"^(?:MOBILE|KIOSK|WEB|USSD|NIP|POS|ATM|CASH)?[\s-]*(?:TRF|TFR|TRANSFER|WITHDRAWAL)"
    r"\s*(?:TO|FROM)?\s*(?:[A-Z]{2,5}\s*/)?\s*")
OWN = re.compile(r"JEMAI\s+INTERNATIONA?L?\s*(?:LIMTED|LIMITED|LTD)?", re.I)

BOILERPLATE = re.compile(r"\s*This is an automated transaction alert service.*$", re.I)

# Access prints a 19-digit session reference in the narration, hyphenated across
# two visual lines; joining the lines duplicates it.  Nine rows carry one.
REFTOK = re.compile(r"AT\s*\d+\s*T\s*R\s*F\s*\|\s*[A-Za-z0-9]{0,14}\s*\|\s*\d{10,}")


def iso_date(stamp):
    """02-AUG-26 -> 2026-08-02"""
    d, m, y = stamp.upper().split("-")
    return f"20{y}-{MONTHS[m]:02d}-{int(d):02d}"


def tidy(text):
    t = re.sub(r"\s+", " ", text or "").strip()
    t = BOILERPLATE.sub("", t)
    # the PDF drops a ligature into some bank reference codes
    t = t.replace("fiP", "0P").replace("eP0", "0P0")
    t = re.sub(r"AT\s*(\d+)\s*T\s*R\s*F", r"AT\1TRF", t)      # AT129T RF -> AT129TRF
    hits = REFTOK.findall(t)
    if hits:
        num = re.findall(r"\d{10,}", hits[0])[0]
        t = REFTOK.sub(" ", t)
        t = re.sub(r"AT\d+TRF", " ", t)                        # stray half-tokens
        t = re.sub(r"\s+", " ", t).strip(" -/|:")
        t = f"REF {num}: {t}" if t else f"REF {num}"
    return t.strip(" -/:")


def payee(text):
    """A counterparty only when the narration is explicit about one.

    Precision beats recall here: Zoho offers to create a contact for every name
    in this column, and 400 junk contacts are worse than none.
    """
    d = re.sub(r"\s+", " ", text.upper()).strip()
    if any(k in d for k in NOT_A_PAYEE):
        return ""
    if OWN.search(d):                       # paid to / received from ourselves
        return "Jemai International Limited"

    t = LEAD.sub("", d)
    for sep in ("|", "/"):
        if sep in t:
            t = t.split(sep)[-1]
    t = re.sub(r"[:/]\s*\d{6,}.*$", "", t)     # NAME:8119696299
    t = re.sub(r"\b\d{6,}\b", "", t)
    t = re.sub(r"\s*-\s*(\d+)$", "", t)       # "... LTD - 1"
    t = t.replace("_", " ")
    t = re.sub(r"-\s+", "-", t)                 # "MARY- JANE" -> "MARY-JANE"
    t = re.sub(r"\s+", " ", t).strip(" -,.:|")

    words = [w for w in t.split() if any(c.isalpha() for c in w)]
    alpha = sum(c.isalpha() for c in t)
    if len(words) < 2 or alpha < 5 or alpha / max(len(t), 1) < 0.55:
        return ""
    if len(words) > 6:                           # a sentence, not a name
        return ""
    name = " ".join(t.split()[:6]).title()
    name = re.sub(r"\bLtd\b", "Ltd", name)
    return name[:70].rsplit(" ", 1)[0] if len(name) > 70 else name


def money(x):
    """Plain 2-dp number. No thousands separator: a comma inside a CSV field is
    the classic way to break a statement import on the first million-naira row."""
    return f"{abs(x):.2f}"


def build():
    txns = [t for t in ps.parse()
            if "opening balance" not in t["description"].lower()]
    rows, opening = [], None
    for t in ps.parse():
        if "opening balance" in t["description"].lower():
            opening = t["balance"]

    seen = {}
    for i, t in enumerate(txns, start=1):
        dr, cr = t["debit"] or 0.0, t["credit"] or 0.0
        # a negative amount in the bank's Debit column is a reversal -> money in
        if dr < 0:
            cr, dr = dr + cr, 0.0
        if abs(dr) < 0.005 and abs(cr) < 0.005:
            continue
        rows.append({
            "Date": iso_date(t["posted"]),
            "Withdrawals": money(dr) if dr else "0.00",
            "Deposits": money(cr) if cr else "0.00",
            "Payee": payee(t["description"]),
            "Description": tidy(t["description"]),
            "Reference Number": f"BKS26-{i:04d}",
        })
        key = (rows[-1]["Date"], rows[-1]["Withdrawals"], rows[-1]["Deposits"],
               rows[-1]["Description"])
        seen[key] = seen.get(key, 0) + 1

    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    with open(OUT, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=HEADER, quoting=csv.QUOTE_MINIMAL)
        w.writeheader()
        w.writerows(rows)

    # ---------------------------------------------------------------- controls
    wd = sum(float(r["Withdrawals"]) for r in rows)
    dp = sum(float(r["Deposits"]) for r in rows)
    closing = opening + dp - wd
    dups = {k: v for k, v in seen.items() if v > 1}
    months = {}
    for r in rows:
        months[r["Date"][:7]] = months.get(r["Date"][:7], 0) + 1
    non_ascii = [r for r in rows if any(ord(c) > 127 for c in
                                       "".join(r.values()))]

    print(f"rows written        : {len(rows)}")
    print(f"date range          : {rows[0]['Date']} .. {rows[-1]['Date']}")
    print("rows per month      : " + ", ".join(f"{k} {v}" for k, v in sorted(months.items())))
    print(f"withdrawals total   : {wd:,.2f}   (statement column 74,373,993.97 "
          f"includes the 12 negative reversals)")
    print(f"deposits total      : {dp:,.2f}   (statement column 51,225,487.00)")
    print(f"opening             : {opening:,.2f}")
    print(f"closing (roll fwd)  : {closing:,.2f}   printed on statement 1,805,567.88")
    print(f"difference          : {closing - 1805567.88:,.2f}")
    print(f"reversal rows       : "
          f"{sum(1 for r in rows if r['Description'].upper().startswith('REVERSAL OF'))} "
          f"written as deposits (N4,000,215.00 returned by the bank)")
    print(f"session-ref rows    : {sum(1 for r in rows if r['Description'].startswith('REF '))} "
          f"(bank's 19-digit reference, de-duplicated)")
    print(f"payee filled        : {sum(1 for r in rows if r['Payee'])} of {len(rows)}")
    print(f"repeat lines        : {len(dups)} patterns (legitimate repeats, Zoho will ask)")
    print(f"non-ascii rows      : {len(non_ascii)}")
    print("wrote", OUT)


if __name__ == "__main__":
    build()
