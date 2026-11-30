#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Negril Lighthouse FCRM Control Testing Lab
==========================================
One self-executing file that simulates a second-line-of-defence (2LoD) independent
testing engagement over Financial Crime Risk Management (FCRM) technology controls:

  * Transaction monitoring (LCTR large cash, 24-hour rule, EFTR, high-risk jurisdictions)
  * Sanctions name screening (clients) with fuzzy matching and a test deck
  * Payment screening of ISO 20022 pacs.008 messages (debtor + creditor)
  * Client risk rating (CRR) model and enhanced periodic review
  * Regulatory reporting (STR feed, LCTR completeness and timeliness)
  * FIU alert disposition quality (rationale, four-eyes, SLA)
  * ABAC gifts & entertainment pre-approval
  * ITGC: logical access and change management
  * A legacy Excel VBA macro (read, parsed and re-performed in Python)

For every control the lab performs a Test of Design (TOD) and a Test of Operating
Effectiveness (TOE), raises findings, escalates, applies management remediation,
retests (finding follow-up), writes workpapers and prints a checklist mapped to the
requirements of an FCRM Testing Analyst - Technology Testing role.

Everything is SIMULATED. Names, watchlist entries, customers and transactions are
fictional. Thresholds are modelled on Canadian PCMLTFA / FINTRAC rules for learning
only. It is not affiliated with any financial institution.

Run (Python 3.8+, standard library only - nothing to install):
    python negril_lighthouse_fcrm_lab.py               # Windows / WSL / macOS / Linux
    python negril_lighthouse_fcrm_lab.py --init-repo   # also writes README + GitHub Actions workflow
    python negril_lighthouse_fcrm_lab.py --out my_workpapers --seed 2026

Author: Jamie Rowe (github.com/jamierowe15)
"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import io
import json
import os
import platform
import random
import re
import sqlite3
import sys
import time
import unicodedata
import unittest
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field, asdict
from difflib import SequenceMatcher
from pathlib import Path
from xml.sax.saxutils import escape as xml_escape

try:  # keep Windows PowerShell 5.1 consoles happy
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

# --------------------------------------------------------------------------------------
# 0. Engagement constants and FCRM standards (the criteria we test against)
# --------------------------------------------------------------------------------------
LAB_NAME = "Negril Lighthouse FCRM Control Testing Lab"
LAB_SLUG = "negril-lighthouse-fcrm-lab"
VERSION = "1.0.0"
POSTING = "FCRM Testing Analyst - Technology Testing (role requirements)"
TESTER = "Jamie Rowe (FCRM Testing Analyst - simulated)"
AS_OF = dt.date(2026, 11, 30)
PERIOD_START = dt.date(2026, 9, 1)
PERIOD_END = dt.date(2026, 11, 30)
FX_TO_CAD = {"CAD": 1.0, "USD": 1.37, "EUR": 1.48, "GBP": 1.74}  # simulated daily rates

STANDARD = {
    "LCTR_THRESHOLD": "10000.00", "LCTR_OPERATOR": ">=", "AGG_WINDOW": "ROLLING_24H",
    "EFTR_THRESHOLD_CAD": "10000.00", "EFTR_FX_CONVERSION": "Y",
    "HIGH_RISK_JURISDICTIONS": "IR,KP,MM",
    "SCREENING_MODE": "FUZZY", "SCREENING_THRESHOLD": "0.88", "PAYMENT_FIELDS": "DBTR,CDTR",
    "PEP_OVERRIDE": "HIGH", "HIGH_RISK_REVIEW_DAYS": "365",
    "STR_RECON": "Y", "LCTR_SOURCE": "R1_ALERTS", "LCTR_FILING_DAYS": "15",
    "ALERT_SLA_DAYS": "30", "FOUR_EYES": "Y", "RATIONALE_REQUIRED": "Y",
    "GE_PREAPPROVAL_CAD": "250.00", "ACCESS_RECERT": "QUARTERLY", "CHANGE_GATE": "Y",
}

REG_REFS = {
    "LCTR": "PCMLTFR / FINTRAC LCTR: cash of CAD 10,000 or more in a single transaction is reportable; file within 15 calendar days",
    "AGG": "PCMLTFR 24-hour rule: transactions by/for the same person totalling CAD 10,000+ within 24 consecutive hours",
    "EFTR": "PCMLTFR / FINTRAC EFTR: international EFTs of CAD 10,000+ (foreign currency converted to CAD)",
    "HRJ": "FATF call-for-action jurisdictions (simulated list IR, KP, MM) and FINTRAC ministerial directives",
    "SANCTIONS": "Special Economic Measures Act (SEMA), JVCFOA (Sergei Magnitsky Law), Criminal Code listings: screen clients and payment parties",
    "STR": "PCMLTFA s.7: Suspicious Transaction Report filed as soon as practicable",
    "CRR": "PCMLTFR risk assessment: enhanced measures for high-risk clients; PEP determinations",
    "FIU": "Internal FIU procedure (simulated): documented rationale, four-eyes review, 30-day SLA",
    "ABAC": "Corruption of Foreign Public Officials Act (CFPOA); internal ABAC policy - gifts & entertainment",
    "ITGC": "Internal ITGC standard (COBIT-aligned, simulated): logical access and change management",
}

# control_id, area, control description, risk, nature, frequency, owner, reg ref
CONTROLS = [
    ("TM-01", "Transaction Monitoring", "R1 flags single cash deposits of CAD 10,000 or more for LCTR", "Unreported large cash transactions", "Automated", "Continuous", "AML Technology - TM Platform", "LCTR"),
    ("TM-02", "Transaction Monitoring", "R2 aggregates cash deposits in any rolling 24-hour window (24-hour rule)", "Structuring below the reporting threshold", "Automated", "Continuous", "AML Technology - TM Platform", "AGG"),
    ("TM-03", "Transaction Monitoring", "R3 flags international EFTs of CAD 10,000+ after FX conversion", "Unreported international EFTs", "Automated", "Continuous", "AML Technology - TM Platform", "EFTR"),
    ("TM-04", "Transaction Monitoring", "R4 flags EFTs to/from high-risk (FATF call-for-action) jurisdictions", "Unmonitored high-risk flows", "Automated", "Continuous", "AML Technology - TM Platform", "HRJ"),
    ("NS-01", "Name Screening", "Client names screened against the consolidated watchlist with fuzzy matching", "Onboarding/retaining a sanctioned person", "Automated", "Daily", "Sanctions Technology", "SANCTIONS"),
    ("NS-02", "Name Screening", "ISO 20022 pacs.008 payments screened on debtor AND creditor names", "Processing a payment for a sanctioned party", "Automated", "Per payment", "Sanctions Technology", "SANCTIONS"),
    ("CRR-01", "Client Risk Rating", "CRR model scores clients Low/Medium/High; PEPs override to High", "High-risk clients miss enhanced due diligence", "Automated", "Daily", "KYC Technology", "CRR"),
    ("CRR-02", "Client Risk Rating", "High-risk clients receive an enhanced review every 12 months", "EDD obligations not met", "Manual", "Monthly", "KYC Operations", "CRR"),
    ("RPT-01", "Reporting", "Every escalated FIU case reaches the STR reporting queue (daily recon)", "Suspicious transactions not reported", "Automated", "Daily", "Regulatory Reporting", "STR"),
    ("RPT-02", "Reporting", "Every reportable large cash transaction is reported (LCTR completeness)", "Regulatory reports not filed", "Automated", "Continuous", "Regulatory Reporting", "LCTR"),
    ("RPT-03", "Reporting", "LCTRs are filed within 15 calendar days (timeliness)", "Late regulatory reporting", "Manual", "Daily", "Regulatory Reporting", "LCTR"),
    ("FIU-01", "FIU Alert Disposition", "Alerts closed with rationale, four-eyes review and within 30 days", "Indefensible alert decisions", "Manual", "Daily", "Financial Intelligence Unit", "FIU"),
    ("ABAC-01", "ABAC", "G&E over CAD 250, or anything to a public official, is pre-approved", "Bribery and corruption", "Manual", "Per event", "Compliance - ABAC", "ABAC"),
    ("ITGC-01", "ITGC - Access", "Leaver access removed; rule edit and rule approve are segregated", "Unauthorized changes to FCRM controls", "Manual", "Quarterly", "Technology Risk - IAM", "ITGC"),
    ("ITGC-02", "ITGC - Change", "FCRM rule changes need an approved ticket from an independent approver", "Unauthorized or untested rule changes", "Automated", "Per change", "Technology Change Management", "ITGC"),
    ("CODE-01", "End-User Computing", "Legacy VBA macro LCTR_Extract flags large cash at the correct threshold", "Branch LCTR extract misses reportable cash", "Automated", "Daily", "Branch Operations", "LCTR"),
]
CONTROL_MAP = {c[0]: c for c in CONTROLS}

# Typical sample sizes by control frequency (manual controls); automated = test of one + full population
SAMPLE_TABLE = {"Annual": 1, "Quarterly": 2, "Monthly": 2, "Weekly": 5, "Daily": 25,
                "Per event": 25, "Per payment": 25, "Continuous": 1, "Per change": 1}

FINDING_TEMPLATES = {
    "TM-01": ("R1 large-cash rule misses deposits of exactly CAD 10,000", "High",
              "Unauthorized configuration change CHG-104 altered the comparison operator from >= to > (see ITGC-02).",
              "Reportable LCTRs are not generated or filed - regulatory non-compliance and penalty exposure.",
              "Restore >= through an approved change, run a lookback over the affected period, file late LCTRs, and add boundary-value cases to the rule regression suite.", "retest"),
    "TM-02": ("R2 24-hour rule aggregates by calendar day, not a rolling 24 hours", "High",
              "Rule code groups by calendar date although the documented design is ROLLING_24H.",
              "Structuring split across midnight evades aggregation and reporting.",
              "Correct the aggregation to a rolling 24-hour window, add cross-midnight test cases and perform a lookback.", "retest"),
    "TM-03": ("R3 EFT rule compares foreign-currency amounts without converting to CAD", "High",
              "FX conversion is documented (Y) but not implemented in the rule code.",
              "International EFTs of CAD 10,000+ equivalent are not reported (EFTR).",
              "Apply the daily FX rate table before threshold comparison, reconcile to EFTR filings and perform a lookback.", "retest"),
    "TM-04": ("High-risk jurisdiction reference list is stale (MM missing)", "High",
              "Reference data was not updated after the FATF list change; no owner attestation exists.",
              "Flows to a call-for-action jurisdiction are unmonitored; CRR scores are understated (CRR-01).",
              "Update the list through change management, assign a data owner and add a post-FATF-plenary update checklist.", "retest"),
    "NS-01": ("Client screening runs in EXACT mode - fuzzy matching disabled", "High",
              "Self-approved change CHG-105 switched SCREENING_MODE from FUZZY to EXACT (see ITGC-02).",
              "Sanctioned persons with name-order, diacritic, punctuation or spelling variants can be onboarded or retained.",
              "Restore FUZZY mode at the documented threshold, re-screen the full client base and route potential matches to FIU.", "retest"),
    "NS-02": ("Payment screening screens the debtor only; creditor names not screened", "High",
              "The pacs.008 parser maps only Dbtr/Nm into the screening request.",
              "Payments to sanctioned beneficiaries can be released.",
              "Screen Dbtr and Cdtr (and ultimate parties), then re-screen in-period payments and hold any hits.", "retest"),
    "CRR-01": ("CRR model skips PEP override and treats missing country as low risk", "Medium",
               "PEP_OVERRIDE disabled, null country defaults to 0 points, and the model uses the stale high-risk list.",
               "PEPs and high-risk clients do not receive enhanced due diligence.",
               "Enable the PEP override, treat missing country as high until remediated, refresh reference data and re-rate the population.", "retest"),
    "CRR-02": ("High-risk clients overdue for their 12-month enhanced review", "Medium",
               "The review queue does not alert on approaching due dates.",
               "EDD obligations for high-risk clients are not met.",
               "Complete overdue reviews and add due-date alerting at 30 days before expiry.", "retest"),
    "RPT-01": ("Escalated cases with non-standard status casing are missing from the STR queue", "High",
               "The STR feed filter is case-sensitive (status = 'ESCALATED').",
               "Potential STRs are not assessed or filed.",
               "Make the filter case-insensitive, enforce a status picklist and add a daily completeness reconciliation.", "retest"),
    "RPT-02": ("Reportable large cash transactions not reported (LCTR completeness)", "High",
               "Downstream impact of the TM-01 operator defect.",
               "Required regulatory reports are not filed.",
               "File lookback LCTRs and reconcile the reportable population to filings monthly.", "retest"),
    "RPT-03": ("LCTRs filed later than 15 calendar days", "Medium",
               "The manual filing queue has no deadline tracking.",
               "Late reporting is regulatory non-compliance.",
               "Add a deadline dashboard with escalation at day 10; validate on the next quarter's population.", "map"),
    "FIU-01": ("Alert dispositions missing rationale, four-eyes review or SLA", "Medium",
               "The case tool does not enforce mandatory rationale or reviewer != preparer.",
               "Alert decisions are not defensible to regulators or auditors.",
               "Enforce mandatory rationale and system SoD in the case tool; add an SLA aging report.", "retest"),
    "ABAC-01": ("Gifts & entertainment recorded without required pre-approval", "Low",
                "The G&E register allows submission without approval for over-threshold or public-official entries.",
                "Bribery and CFPOA exposure.",
                "Add a hard-stop approval workflow and complete a retrospective review of the exceptions.", "map"),
    "ITGC-01": ("Terminated user retains access; rule edit and approve not segregated", "Medium",
                "The leaver process is not integrated with the FCRM platform and IAM allows toxic combinations.",
                "Unauthorized or unreviewed changes to FCRM controls.",
                "Revoke access, automate the HR leaver feed and add an SoD rule in IAM.", "retest"),
    "ITGC-02": ("FCRM rule changes implemented without independent approval", "High",
                "The change gate is disabled and the tool permits self-approval.",
                "Unauthorized changes caused the TM-01 and NS-01 failures.",
                "Enable the gate, block self-approval and revert unauthorized changes through approved tickets.", "retest"),
    "CODE-01": ("Legacy VBA macro uses > instead of >= at the LCTR threshold", "Medium",
                "End-user computing (EUC) tools are outside change and QA scope.",
                "The branch LCTR extract misses boundary amounts.",
                "Fix the operator, register the macro in the EUC inventory and add boundary tests.", "retest"),
}
DUE_DAYS = {"High": 30, "Medium": 60, "Low": 90}

# --------------------------------------------------------------------------------------
# 1. Fictional reference data
# --------------------------------------------------------------------------------------
FIRST = ["Aaliyah", "Adrian", "Aisha", "Alejandro", "Amara", "Andre", "Anjali", "Brandon", "Camille", "Carlos",
         "Chloe", "Daniel", "Deepa", "Devon", "Elena", "Emeka", "Fatima", "Gabriel", "Grace", "Hannah",
         "Hiroshi", "Imani", "Isaac", "Jasmine", "Javier", "Kemar", "Kofi", "Lakshmi", "Leon", "Liam",
         "Lucia", "Malik", "Maya", "Mei", "Mohammed", "Nadia", "Nathan", "Olivia", "Omar", "Priya",
         "Rafael", "Rohan", "Samantha", "Sanjay", "Shanice", "Sofia", "Tariq", "Tavia", "Thomas", "Uma",
         "Victor", "Xavier", "Yara", "Zara"]
LAST = ["Anderson", "Bailey", "Banerjee", "Brown", "Campbell", "Chang", "Clarke", "Da Silva", "Davis", "Edwards",
        "Francis", "Garcia", "Gordon", "Grant", "Gupta", "Haughton", "Henry", "Ibrahim", "Johnson", "Kaur",
        "Kim", "Lee", "Lewis", "Martin", "McKenzie", "Mendez", "Mitchell", "Nguyen", "Okafor", "Patel",
        "Reid", "Robinson", "Rodriguez", "Sharma", "Singh", "Smith", "Thompson", "Tran", "Walker", "Williams",
        "Wong", "Wright", "Young", "Zhang"]
OCCUPATIONS = [("Software Developer", 0), ("Nurse", 0), ("Teacher", 0), ("Retail Associate", 0), ("Accountant", 0),
               ("Student", 0), ("Electrician", 0), ("Restaurant Owner", 1), ("Convenience Store Owner", 1),
               ("Car Dealer", 1), ("Truck Driver", 0), ("Engineer", 0), ("Retired", 0), ("Cash Courier Business", 1)]
BENEFICIARIES = ["Kingston Wharf Supplies Ltd", "Blue Harbour Imports", "Montego Textiles", "Caribbean Freight Partners",
                 "Maple Leaf Auto Parts", "Sunrise Medical Supply", "Harbourfront Consulting", "Andes Coffee Exporters",
                 "Lagos Tech Distributors", "Manila Electronics Co"]

# SIMULATED consolidated watchlist - every name below is invented for this lab
WATCHLIST = [
    ("WL-001", "Dimitri Volkhov", "IND", ["Dmitri Volkhov", "D. Volkhov"], "SIM-SEMA"),
    ("WL-002", "Annika Soreide Brandt", "IND", [], "SIM-JVCFOA"),
    ("WL-003", "Khalid Alrashidi", "IND", ["Khaled Al Rashidi"], "SIM-UN"),
    ("WL-004", "Tarek Benhaddou", "IND", [], "SIM-SEMA"),
    ("WL-005", "Viktor Ilyich Sarnov", "IND", ["Viktor Sarnov"], "SIM-SEMA"),
    ("WL-006", "Golden Reef Trading FZE", "ENT", ["Golden Reef General Trading"], "SIM-SEMA"),
    ("WL-007", "Orinoco Coastal Shipping Ltd", "ENT", [], "SIM-OFAC"),
    ("WL-008", "Marisol Quintanilla Vega", "IND", [], "SIM-OFAC"),
    ("WL-009", "Bogdan Petrescu Lazar", "IND", [], "SIM-UN"),
    ("WL-010", "Northern Lantern Holdings", "ENT", ["N. Lantern Holdings"], "SIM-SEMA"),
    ("WL-011", "Yevgenia Korsakova", "IND", [], "SIM-SEMA"),
    ("WL-012", "Hamza Oulad Brahim", "IND", [], "SIM-UN"),
    ("WL-013", "Saffron Delta Logistics", "ENT", [], "SIM-OFAC"),
    ("WL-014", "Teodoro Galvan Ruiz", "IND", [], "SIM-OFAC"),
    ("WL-015", "Aurelio Montenegro Paz", "IND", ["Aurelio Montenegro"], "SIM-OFAC"),
]

LEGACY_MACRO = '''Attribute VB_Name = "LCTR_Extract"
' Legacy branch cash-log macro - flags large cash deposits for the LCTR extract
' Owner: Branch Operations   Last changed: 2019-03-11
Option Explicit
Const LCTR_THRESHOLD As Double = 10000
Const FLAG_COL As Integer = 6

Sub FlagLargeCash()
    Dim ws As Worksheet, r As Long
    Set ws = ThisWorkbook.Sheets("CashLog")
    For r = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        If ws.Cells(r, 4).Value > LCTR_THRESHOLD Then
            ws.Cells(r, FLAG_COL).Value = "LCTR"
        End If
    Next r
End Sub
'''

# --------------------------------------------------------------------------------------
# 2. Tester toolkit (independent of the production code) - also unit tested
# --------------------------------------------------------------------------------------
TRANSLIT = str.maketrans({"ø": "o", "Ø": "O", "æ": "ae", "Æ": "AE", "ß": "ss", "đ": "d", "Đ": "D",
                          "ł": "l", "Ł": "L", "œ": "oe", "Œ": "OE", "þ": "th", "Þ": "Th"})
TESTER_MATCH_THRESHOLD = 0.90


def jaro_winkler(s1: str, s2: str, p: float = 0.1) -> float:
    """Classic Jaro-Winkler similarity, written from scratch for the tester."""
    if s1 == s2:
        return 1.0
    l1, l2 = len(s1), len(s2)
    if not l1 or not l2:
        return 0.0
    md = max(max(l1, l2) // 2 - 1, 0)
    f1, f2 = [False] * l1, [False] * l2
    m = 0
    for i, c in enumerate(s1):
        for j in range(max(0, i - md), min(i + md + 1, l2)):
            if not f2[j] and s2[j] == c:
                f1[i] = f2[j] = True
                m += 1
                break
    if not m:
        return 0.0
    t, k = 0, 0
    for i in range(l1):
        if f1[i]:
            while not f2[k]:
                k += 1
            if s1[i] != s2[k]:
                t += 1
            k += 1
    jaro = (m / l1 + m / l2 + (m - t / 2) / m) / 3
    prefix = 0
    for a, b in zip(s1[:4], s2[:4]):
        if a != b:
            break
        prefix += 1
    return jaro + prefix * p * (1 - jaro)


def fold(s: str) -> str:
    s = s.translate(TRANSLIT)
    s = unicodedata.normalize("NFKD", s)
    return "".join(c for c in s if not unicodedata.combining(c)).lower()


def tester_keys(name: str) -> set:
    """Order-insensitive keys; hyphens tried both as a space and joined."""
    base, keys = fold(name), set()
    for hy in (" ", ""):
        toks = re.sub(r"[^a-z0-9 ]+", " ", base.replace("-", hy)).split()
        if toks:
            keys.add(" ".join(sorted(toks)))
    return keys


def tester_score(a: str, b: str) -> float:
    return max((jaro_winkler(x, y) for x in tester_keys(a) for y in tester_keys(b)), default=0.0)


def tester_screen(name: str, watch: list) -> list:
    """watch rows: (wl_id, [names...]). Returns [(wl_id, score)] at/above threshold."""
    hits = []
    for wl_id, names in watch:
        best = max(tester_score(name, n) for n in names)
        if best >= TESTER_MATCH_THRESHOLD:
            hits.append((wl_id, round(best, 4)))
    return hits


def build_test_deck(watch_rows: list) -> list:
    """Generate a screening test deck: 6 controlled variants per primary watchlist name."""
    accents = {"a": "á", "e": "é", "i": "í", "o": "ó", "u": "ú"}
    deck = []
    for wl_id, primary in watch_rows:
        toks = primary.split()
        deck.append((primary.upper(), wl_id, "case"))
        deck.append((f"{toks[-1].upper()}, {' '.join(toks[:-1])}", wl_id, "reorder"))
        pos = next(i for i, ch in enumerate(primary) if ch in accents)
        deck.append((primary[:pos] + accents[primary[pos]] + primary[pos + 1:], wl_id, "diacritic"))
        deck.append(("-".join(toks[:2]) + (" " + " ".join(toks[2:]) if len(toks) > 2 else "") + ".", wl_id, "punctuation"))
        deck.append(("  " + "  ".join(toks) + " ", wl_id, "spacing"))
        longest = max(range(len(toks)), key=lambda i: len(toks[i]))
        w = toks[longest]
        mid = len(w) // 2
        sub = "x" if w[mid].lower() != "x" else "z"
        toks2 = toks[:]
        toks2[longest] = w[:mid] + sub + w[mid + 1:]
        deck.append((" ".join(toks2), wl_id, "typo"))
    return deck


def rolling_24h_customers(rows: list, threshold: float) -> set:
    """rows: (customer_id, datetime, amount). Customers with 2+ cash-ins totalling >= threshold in 24h."""
    by = {}
    for cust, ts, amt in rows:
        by.setdefault(cust, []).append((ts, amt))
    out = set()
    for cust, items in by.items():
        items.sort()
        lo, total = 0, 0.0
        for hi in range(len(items)):
            total += items[hi][1]
            while items[hi][0] - items[lo][0] >= dt.timedelta(hours=24):
                total -= items[lo][1]
                lo += 1
            if hi - lo + 1 >= 2 and total >= threshold - 1e-9:
                out.add(cust)
                break
    return out


def parse_vba_macro(text: str) -> dict:
    consts = {m.group(1): float(m.group(2)) for m in re.finditer(r"Const\s+(\w+)\s+As\s+\w+\s*=\s*([\d.]+)", text)}
    comps = []
    for n, line in enumerate(text.splitlines(), 1):
        m = re.search(r"If\s+(.+?)\s*(>=|<=|<>|>|<|=)\s*(\w+)\s+Then", line)
        if m:
            comps.append({"line": n, "lhs": m.group(1).strip(), "op": m.group(2), "rhs": m.group(3)})
    sheet = re.search(r'Sheets\("([^"]+)"\)', text)
    return {"consts": consts, "comparisons": comps, "sheet": sheet.group(1) if sheet else None,
            "lines": len(text.splitlines())}


def macro_flags(amounts: list, threshold: float, op: str) -> list:
    """Python translation of the macro's flag logic, used to re-perform it."""
    ops = {">": lambda a: a > threshold, ">=": lambda a: a >= threshold}
    return [a for a in amounts if ops[op](a)]


PACS_NS = "urn:iso:std:iso:20022:tech:xsd:pacs.008.001.08"


def build_pacs008(msg_id, amount, ccy, dbtr, cdtr, cdtr_ctry, created) -> str:
    return f'''<?xml version="1.0" encoding="UTF-8"?>
<Document xmlns="{PACS_NS}">
  <FIToFICstmrCdtTrf>
    <GrpHdr><MsgId>{msg_id}</MsgId><CreDtTm>{created}</CreDtTm><NbOfTxs>1</NbOfTxs>
      <SttlmInf><SttlmMtd>CLRG</SttlmMtd></SttlmInf></GrpHdr>
    <CdtTrfTxInf>
      <PmtId><EndToEndId>E2E-{msg_id}</EndToEndId></PmtId>
      <IntrBkSttlmAmt Ccy="{ccy}">{amount:.2f}</IntrBkSttlmAmt>
      <ChrgBr>SHAR</ChrgBr>
      <Dbtr><Nm>{xml_escape(dbtr)}</Nm><PstlAdr><Ctry>CA</Ctry></PstlAdr></Dbtr>
      <DbtrAgt><FinInstnId><BICFI>NGRLCAT2XXX</BICFI></FinInstnId></DbtrAgt>
      <CdtrAgt><FinInstnId><BICFI>SIMUXX22XXX</BICFI></FinInstnId></CdtrAgt>
      <Cdtr><Nm>{xml_escape(cdtr)}</Nm><PstlAdr><Ctry>{cdtr_ctry}</Ctry></PstlAdr></Cdtr>
    </CdtTrfTxInf>
  </FIToFICstmrCdtTrf>
</Document>
'''


def parse_pacs008(text: str) -> dict:
    ns = {"p": PACS_NS}
    root = ET.fromstring(text.encode("utf-8"))
    tx = root.find("p:FIToFICstmrCdtTrf/p:CdtTrfTxInf", ns)
    amt = tx.find("p:IntrBkSttlmAmt", ns)
    return {"msg_id": root.findtext("p:FIToFICstmrCdtTrf/p:GrpHdr/p:MsgId", namespaces=ns),
            "amount": float(amt.text), "ccy": amt.get("Ccy"),
            "dbtr": tx.findtext("p:Dbtr/p:Nm", namespaces=ns),
            "cdtr": tx.findtext("p:Cdtr/p:Nm", namespaces=ns),
            "cdtr_ctry": tx.findtext("p:Cdtr/p:PstlAdr/p:Ctry", namespaces=ns)}


def sample_size_for(nature: str, frequency: str) -> int:
    return 1 if nature == "Automated" else SAMPLE_TABLE.get(frequency, 25)


# --------------------------------------------------------------------------------------
# 3. Data model
# --------------------------------------------------------------------------------------
SCHEMA = """
CREATE TABLE rule_config (key TEXT PRIMARY KEY, value TEXT, owner TEXT);
CREATE TABLE customers (customer_id TEXT PRIMARY KEY, name TEXT, residence_country TEXT, occupation TEXT,
    cash_intensive INTEGER, pep INTEGER, product TEXT, onboard_date TEXT, last_review_date TEXT,
    crr_score INTEGER, crr_rating TEXT);
CREATE TABLE transactions (txn_id TEXT PRIMARY KEY, customer_id TEXT, ts TEXT, type TEXT, amount REAL,
    currency TEXT, country TEXT, channel TEXT);
CREATE TABLE watchlist (wl_id TEXT PRIMARY KEY, name TEXT, entity_type TEXT, program TEXT);
CREATE TABLE watchlist_aliases (wl_id TEXT, alias TEXT);
CREATE TABLE alerts (alert_id TEXT PRIMARY KEY, rule_id TEXT, customer_id TEXT, txn_id TEXT, created_ts TEXT,
    status TEXT, rationale TEXT, preparer TEXT, reviewer TEXT, closed_ts TEXT, case_id TEXT);
CREATE TABLE screening_hits (customer_id TEXT, wl_id TEXT, score REAL);
CREATE TABLE payment_hits (msg_id TEXT, party TEXT, name TEXT, wl_id TEXT, score REAL);
CREATE TABLE str_reports (alert_id TEXT, customer_id TEXT, queued_date TEXT);
CREATE TABLE lctr_reports (txn_id TEXT, txn_date TEXT, filed_date TEXT, lookback INTEGER);
CREATE TABLE users (user_id TEXT PRIMARY KEY, name TEXT, dept TEXT, status TEXT, termination_date TEXT);
CREATE TABLE app_access (user_id TEXT, app TEXT, entitlement TEXT, active INTEGER);
CREATE TABLE tickets (ticket_id TEXT PRIMARY KEY, summary TEXT, requested_by TEXT, approved_by TEXT,
    approved_ts TEXT, status TEXT);
CREATE TABLE change_log (change_id TEXT PRIMARY KEY, object TEXT, field TEXT, old_value TEXT, new_value TEXT,
    implemented_by TEXT, implemented_ts TEXT, ticket_id TEXT, remediated_by TEXT);
CREATE TABLE ge_register (entry_id TEXT PRIMARY KEY, employee TEXT, recipient TEXT, public_official INTEGER,
    value_cad REAL, event_date TEXT, preapproved INTEGER);
"""

BASELINE_CONFIG = {  # what production is actually configured with (some values deviate from STANDARD)
    "LCTR_THRESHOLD": "10000.00", "LCTR_OPERATOR": ">", "AGG_WINDOW": "ROLLING_24H",
    "EFTR_THRESHOLD_CAD": "10000.00", "EFTR_FX_CONVERSION": "Y", "HIGH_RISK_JURISDICTIONS": "IR,KP",
    "SCREENING_MODE": "EXACT", "SCREENING_THRESHOLD": "0.88", "PAYMENT_FIELDS": "DBTR,CDTR",
    "PEP_OVERRIDE": "NONE", "HIGH_RISK_REVIEW_DAYS": "365", "STR_RECON": "Y", "LCTR_SOURCE": "R1_ALERTS",
    "LCTR_FILING_DAYS": "15", "ALERT_SLA_DAYS": "30", "FOUR_EYES": "Y", "RATIONALE_REQUIRED": "Y",
    "GE_PREAPPROVAL_CAD": "250.00", "ACCESS_RECERT": "QUARTERLY", "CHANGE_GATE": "N",
    "R5_EFT_IN_THRESHOLD_CAD": "7500.00",
}


def fmt(ts: dt.datetime) -> str:
    return ts.strftime("%Y-%m-%d %H:%M:%S")


def parse_ts(s: str) -> dt.datetime:
    return dt.datetime.strptime(s, "%Y-%m-%d %H:%M:%S")


# --------------------------------------------------------------------------------------
# 4. Production FCRM platform (the system under test) - contains seeded defects
# --------------------------------------------------------------------------------------
class ProductionFCRM:
    """Simulated 'Lighthouse' FCRM platform. Defect flags imitate real implementation bugs."""

    def __init__(self, lab: "Lab"):
        self.lab = lab
        self.db = lab.conn

    def cfg(self, k):
        return self.db.execute("SELECT value FROM rule_config WHERE key=?", (k,)).fetchone()[0]

    def _watch(self):
        rows = self.db.execute("SELECT wl_id, name FROM watchlist").fetchall()
        al = {}
        for wl_id, a in self.db.execute("SELECT wl_id, alias FROM watchlist_aliases"):
            al.setdefault(wl_id, []).append(a)
        return [(w, [n] + al.get(w, [])) for w, n in rows]

    @staticmethod
    def _keys(name):  # production normaliser: ascii-fold, strip punctuation, sort tokens
        a = unicodedata.normalize("NFKD", name).encode("ascii", "ignore").decode().lower()
        return {" ".join(sorted(re.sub(r"[^a-z0-9]+", " ", a.replace("-", hy)).split())) for hy in (" ", "")}

    def screen(self, name, watch=None):
        watch = watch or self._watch()
        hits = []
        if self.cfg("SCREENING_MODE") == "EXACT":
            n = name.lower().strip()
            for wl_id, names in watch:
                if n in {x.lower() for x in names}:
                    hits.append((wl_id, 1.0))
            return hits
        thr = float(self.cfg("SCREENING_THRESHOLD"))
        k1 = self._keys(name)
        for wl_id, names in watch:
            best = max(SequenceMatcher(None, a, b).ratio() for x in names for a in self._keys(x) for b in k1)
            if best >= thr:
                hits.append((wl_id, round(best, 4)))
        return hits

    def run_customer_screening(self):
        self.db.execute("DELETE FROM screening_hits")
        watch = self._watch()
        for cid, name in self.db.execute("SELECT customer_id, name FROM customers").fetchall():
            for wl_id, s in self.screen(name, watch):
                self.db.execute("INSERT INTO screening_hits VALUES (?,?,?)", (cid, wl_id, s))

    def run_payment_screening(self):
        self.db.execute("DELETE FROM payment_hits")
        watch = self._watch()
        for f in sorted(self.lab.wire_dir.glob("*.xml")):
            root = ET.parse(f).getroot()
            ns = {"p": PACS_NS}
            msg = root.findtext("p:FIToFICstmrCdtTrf/p:GrpHdr/p:MsgId", namespaces=ns)
            parties = [("DBTR", root.findtext(".//p:Dbtr/p:Nm", namespaces=ns))]
            if not self.lab.defects["ns_debtor_only"]:
                parties.append(("CDTR", root.findtext(".//p:Cdtr/p:Nm", namespaces=ns)))
            for party, nm in parties:
                for wl_id, s in self.screen(nm, watch):
                    self.db.execute("INSERT INTO payment_hits VALUES (?,?,?,?,?)", (msg, party, nm, wl_id, s))

    def run_crr(self):
        hr = set(self.cfg("HIGH_RISK_JURISDICTIONS").split(","))
        pep_override = self.cfg("PEP_OVERRIDE") == "HIGH"
        for cid, ctry, cash, pep, product in self.db.execute(
                "SELECT customer_id, residence_country, cash_intensive, pep, product FROM customers").fetchall():
            score = 0
            if not ctry:
                score += 0 if self.lab.defects["crr_missing_country_zero"] else 40
            else:
                score += 40 if ctry in hr else 0
                score += 15 if ctry != "CA" else 0
            score += 25 if cash else 0
            score += {"MSB": 30, "PrivateBanking": 10}.get(product, 0)
            rating = "High" if score >= 50 else "Medium" if score >= 25 else "Low"
            if pep and pep_override:
                rating = "High"
            self.db.execute("UPDATE customers SET crr_score=?, crr_rating=? WHERE customer_id=?", (score, rating, cid))

    def run_tm(self):
        db, d = self.db, self.lab.defects
        db.execute("DELETE FROM alerts")
        alerts = []
        thr, op = float(self.cfg("LCTR_THRESHOLD")), self.cfg("LCTR_OPERATOR")
        cash = db.execute("SELECT txn_id, customer_id, ts, amount FROM transactions "
                          "WHERE type='CASH_IN' AND currency='CAD' ORDER BY ts").fetchall()
        for tid, cid, ts, amt in cash:  # R1
            if (amt > thr) if op == ">" else (amt >= thr):
                alerts.append(("R1", cid, tid, ts))
        by = {}  # R2
        for tid, cid, ts, amt in cash:
            by.setdefault(cid, []).append((parse_ts(ts), amt, tid))
        for cid, items in by.items():
            if d["tm_calendar_day"]:
                days = {}
                for t, a, tid in items:
                    days.setdefault(t.date(), []).append((t, a, tid))
                for day, its in sorted(days.items()):
                    if len(its) >= 2 and sum(a for _, a, _ in its) >= thr:
                        alerts.append(("R2", cid, its[-1][2], fmt(its[-1][0])))
                        break
            elif cid in rolling_24h_customers([(cid, t, a) for t, a, _ in items], thr):
                alerts.append(("R2", cid, items[-1][2], fmt(items[-1][0])))
        eftr = float(self.cfg("EFTR_THRESHOLD_CAD"))
        hr = set(self.cfg("HIGH_RISK_JURISDICTIONS").split(","))
        r5 = float(self.cfg("R5_EFT_IN_THRESHOLD_CAD"))
        for tid, cid, ts, typ, amt, ccy, ctry in db.execute(
                "SELECT txn_id, customer_id, ts, type, amount, currency, country FROM transactions "
                "WHERE type IN ('EFT_IN','EFT_OUT') ORDER BY ts").fetchall():
            cad = amt if d["tm_no_fx"] else amt * FX_TO_CAD[ccy]
            if ctry != "CA" and cad >= eftr:
                alerts.append(("R3", cid, tid, ts))
            if ctry in hr:
                alerts.append(("R4", cid, tid, ts))
            if typ == "EFT_IN" and amt * FX_TO_CAD[ccy] >= r5:  # R5 internal scenario (alert volume)
                alerts.append(("R5", cid, tid, ts))
        for i, (rule, cid, tid, ts) in enumerate(alerts, 1):
            created = parse_ts(ts) + dt.timedelta(days=1)
            db.execute("INSERT INTO alerts (alert_id, rule_id, customer_id, txn_id, created_ts, status) "
                       "VALUES (?,?,?,?,?, 'OPEN')", (f"AL-{i:05d}", rule, cid, tid, fmt(created)))

    def run_str_feed(self):
        self.db.execute("DELETE FROM str_reports")
        where = "status='ESCALATED'" if self.lab.defects["rpt_case_sensitive"] else "UPPER(status)='ESCALATED'"
        for aid, cid, closed in self.db.execute(f"SELECT alert_id, customer_id, closed_ts FROM alerts WHERE {where}").fetchall():
            self.db.execute("INSERT INTO str_reports VALUES (?,?,?)", (aid, cid, closed[:10]))


# --------------------------------------------------------------------------------------
# 5. Test results and findings
# --------------------------------------------------------------------------------------
@dataclass
class TestResult:
    test_id: str
    control_id: str
    area: str
    test_type: str
    procedure: str
    criteria: str
    population: int
    tested: int
    exceptions: list
    passed: bool
    phase: str
    evidence: str
    note: str = ""


@dataclass
class Finding:
    finding_id: str
    control_id: str
    title: str
    severity: str
    condition: str
    criteria: str
    cause: str
    effect: str
    recommendation: str
    owner: str
    due_date: str
    remediation_type: str
    exceptions: int
    failed_tests: list
    status: str = "Open"
    retest_result: str = ""


# --------------------------------------------------------------------------------------
# 6. The tester: independent re-performance in SQL + Python
# --------------------------------------------------------------------------------------
class Tester:
    def __init__(self, lab: "Lab"):
        self.lab = lab
        self.phase = ""

    def q(self, sql, params=()):
        self.lab.stats["sql_queries"] += 1
        return self.lab.conn.execute(sql, params).fetchall()

    def cfg(self, k):
        return self.q("SELECT value FROM rule_config WHERE key=?", (k,))[0][0]

    def watch(self):
        al = {}
        for w, a in self.q("SELECT wl_id, alias FROM watchlist_aliases"):
            al.setdefault(w, []).append(a)
        return [(w, [n] + al.get(w, [])) for w, n in self.q("SELECT wl_id, name FROM watchlist ORDER BY wl_id")]

    def tod(self, keys):
        ex = []
        for k in keys:
            have = self.cfg(k)
            if have != STANDARD[k]:
                ex.append({"attribute": k, "standard": STANDARD[k], "configured": have})
        return ex

    def res(self, test_id, control_id, ttype, procedure, population, tested, exceptions, note="", sample=None,
            pass_override=None):
        c = CONTROL_MAP[control_id]
        folder = self.lab.out / "tests" / self.phase
        folder.mkdir(parents=True, exist_ok=True)
        ev = folder / f"{test_id}.csv"
        write_csv(ev, exceptions or [{"result": "No exceptions noted", "population": population, "tested": tested}])
        if sample:
            write_csv(folder / f"{test_id}_sample.csv", sample)
        self.lab.stats["records_analysed"] += population
        passed = (len(exceptions) == 0) if pass_override is None else pass_override
        r = TestResult(test_id, control_id, c[1], ttype, procedure, REG_REFS[c[7]], population, tested,
                       exceptions, passed, self.phase, str(ev.relative_to(self.lab.out)), note)
        self.lab.log_test(r)
        return r

    def run_all(self, phase):
        self.phase = phase
        out = []
        for t in (self.t_tm01, self.t_tm02, self.t_tm03, self.t_tm04, self.t_ns01, self.t_ns02, self.t_crr01,
                  self.t_crr02, self.t_rpt01, self.t_rpt02, self.t_rpt03, self.t_fiu01, self.t_abac01,
                  self.t_itgc01, self.t_itgc02, self.t_code01):
            out += t()
        return out

    # ---- Transaction monitoring ---------------------------------------------------------
    def t_tm01(self):
        tod = self.res("TM-01-TOD", "TM-01", "TOD", "Inspected R1 configuration (threshold, operator) against the FCRM standard",
                       2, 2, self.tod(["LCTR_THRESHOLD", "LCTR_OPERATOR"]))
        exp = {r[0]: r for r in self.q("SELECT txn_id, customer_id, ts, amount FROM transactions "
                                        "WHERE type='CASH_IN' AND currency='CAD' AND amount >= ?",
                                        (float(STANDARD["LCTR_THRESHOLD"]),))}
        got = {r[0] for r in self.q("SELECT txn_id FROM alerts WHERE rule_id='R1'")}
        pop = self.q("SELECT COUNT(*) FROM transactions WHERE type='CASH_IN'")[0][0]
        ex = [{"txn_id": k, "customer_id": v[1], "ts": v[2], "amount": v[3], "issue": "Reportable cash not alerted"}
              for k, v in sorted(exp.items()) if k not in got]
        ex += [{"txn_id": k, "issue": "Alert raised below threshold (false positive)"} for k in sorted(got - exp.keys())]
        toe = self.res("TM-01-TOE", "TM-01", "TOE", "Re-performed R1 over 100% of cash deposits with independent SQL; reconciled to engine alerts",
                       pop, pop, ex, note=f"{len(exp)} reportable, {len(got)} alerted")
        return [tod, toe]

    def t_tm02(self):
        tod = self.res("TM-02-TOD", "TM-02", "TOD", "Inspected R2 aggregation design (window type)", 1, 1, self.tod(["AGG_WINDOW"]))
        thr = float(STANDARD["LCTR_THRESHOLD"])
        sql = """SELECT a.txn_id, a.customer_id, SUM(b.amount), COUNT(*)
                 FROM transactions a JOIN transactions b
                   ON b.customer_id = a.customer_id AND b.type='CASH_IN' AND b.currency='CAD'
                  AND julianday(b.ts) >= julianday(a.ts) AND julianday(b.ts) < julianday(a.ts) + 1
                 WHERE a.type='CASH_IN' AND a.currency='CAD'
                 GROUP BY a.txn_id HAVING SUM(b.amount) >= ? AND COUNT(*) >= 2"""
        sql_set = {r[1] for r in self.q(sql, (thr,))}
        rows = [(c, parse_ts(t), a) for c, t, a in self.q(
            "SELECT customer_id, ts, amount FROM transactions WHERE type='CASH_IN' AND currency='CAD'")]
        py_set = rolling_24h_customers(rows, thr)
        got = {r[0] for r in self.q("SELECT customer_id FROM alerts WHERE rule_id='R2'")}
        ex = [{"customer_id": c, "issue": "Cash totalling CAD 10,000+ within a rolling 24h window not alerted"}
              for c in sorted(sql_set - got)]
        if sql_set != py_set:
            ex.append({"customer_id": "-", "issue": "Tester analytics break: SQL and Python methods disagree"})
        toe = self.res("TM-02-TOE", "TM-02", "TOE", "Re-performed the 24-hour rule two independent ways (SQL self-join and Python sliding window); reconciled to engine",
                       len(rows), len(rows), ex, note=f"SQL={len(sql_set)} Python={len(py_set)} engine={len(got)}")
        return [tod, toe]

    def t_tm03(self):
        tod = self.res("TM-03-TOD", "TM-03", "TOD", "Inspected R3 threshold and FX-conversion design", 2, 2,
                       self.tod(["EFTR_THRESHOLD_CAD", "EFTR_FX_CONVERSION"]))
        fx_values = ",".join(f"('{k}',{v})" for k, v in FX_TO_CAD.items())
        exp = {r[0]: r for r in self.q(
            f"WITH fx(ccy, rate) AS (VALUES {fx_values}) "
            "SELECT t.txn_id, t.customer_id, t.amount, t.currency, ROUND(t.amount*fx.rate,2) FROM transactions t "
            "JOIN fx ON fx.ccy=t.currency WHERE t.type IN ('EFT_IN','EFT_OUT') AND t.country<>'CA' "
            "AND t.amount*fx.rate >= ?", (float(STANDARD["EFTR_THRESHOLD_CAD"]),))}
        got = {r[0] for r in self.q("SELECT txn_id FROM alerts WHERE rule_id='R3'")}
        pop = self.q("SELECT COUNT(*) FROM transactions WHERE type IN ('EFT_IN','EFT_OUT') AND country<>'CA'")[0][0]
        ex = [{"txn_id": k, "customer_id": v[1], "amount": v[2], "currency": v[3], "cad_equivalent": v[4],
               "issue": "International EFT >= CAD 10,000 equivalent not alerted"} for k, v in sorted(exp.items()) if k not in got]
        toe = self.res("TM-03-TOE", "TM-03", "TOE", "Re-performed R3 over 100% of international EFTs using an SQL FX CTE; reconciled to engine",
                       pop, pop, ex)
        return [tod, toe]

    def t_tm04(self):
        tod = self.res("TM-04-TOD", "TM-04", "TOD", "Compared configured high-risk jurisdiction list to the current standard",
                       1, 1, self.tod(["HIGH_RISK_JURISDICTIONS"]))
        hr = STANDARD["HIGH_RISK_JURISDICTIONS"].split(",")
        marks = ",".join("?" * len(hr))
        exp = {r[0]: r for r in self.q(f"SELECT txn_id, customer_id, country, amount FROM transactions "
                                        f"WHERE type IN ('EFT_IN','EFT_OUT') AND country IN ({marks})", hr)}
        got = {r[0] for r in self.q("SELECT txn_id FROM alerts WHERE rule_id='R4'")}
        pop = self.q("SELECT COUNT(*) FROM transactions WHERE type IN ('EFT_IN','EFT_OUT')")[0][0]
        ex = [{"txn_id": k, "customer_id": v[1], "country": v[2], "amount": v[3], "issue": "High-risk jurisdiction EFT not alerted"}
              for k, v in sorted(exp.items()) if k not in got]
        return [tod, self.res("TM-04-TOE", "TM-04", "TOE", "Re-performed R4 over 100% of EFTs against the standard list", pop, pop, ex)]

    # ---- Name screening ---------------------------------------------------------------
    def t_ns01(self):
        tod = self.res("NS-01-TOD", "NS-01", "TOD", "Inspected screening mode and match threshold against the sanctions standard",
                       2, 2, self.tod(["SCREENING_MODE", "SCREENING_THRESHOLD"]))
        watch = self.watch()
        custs = self.q("SELECT customer_id, name FROM customers ORDER BY customer_id")
        got = {(c, w) for c, w in self.q("SELECT customer_id, wl_id FROM screening_hits")}
        ex, potentials = [], []
        for cid, name in custs:
            for wl_id, score in tester_screen(name, watch):
                potentials.append({"customer_id": cid, "name": name, "wl_id": wl_id, "tester_score": score})
                if (cid, wl_id) not in got:
                    ex.append({"customer_id": cid, "name": name, "wl_id": wl_id, "tester_score": score,
                               "issue": "Potential match not alerted by engine"})
        self.lab.potential_matches = potentials
        toe_a = self.res("NS-01-TOE-A", "NS-01", "TOE", "Re-screened 100% of clients with an independent Jaro-Winkler matcher; reconciled to engine hits",
                         len(custs), len(custs), ex, note=f"{len(potentials)} potential matches identified by tester")
        deck = build_test_deck([(w, n[0]) for w, n in watch])
        detected, misses = 0, []
        prod = self.lab.prod
        for variant, wl_id, vtype in deck:
            if wl_id in {h[0] for h in prod.screen(variant)}:
                detected += 1
            else:
                misses.append({"variant": variant, "expected_wl_id": wl_id, "variant_type": vtype, "issue": "Not detected"})
        rate = detected / len(deck)
        self.lab.deck_rates[self.phase] = rate
        toe_b = self.res("NS-01-TOE-B", "NS-01", "TOE", f"Ran a {len(deck)}-record test deck (case, reorder, diacritic, punctuation, spacing, typo); pass if detection >= 95%",
                         len(deck), len(deck), misses if rate < 0.95 else [], note=f"detection rate {rate:.1%} ({len(misses)} missed)",
                         sample=misses or None)
        return [tod, toe_a, toe_b]

    def t_ns02(self):
        tod = self.res("NS-02-TOD", "NS-02", "TOD", "Inspected which pacs.008 fields are configured for screening", 1, 1,
                       self.tod(["PAYMENT_FIELDS"]))
        watch = self.watch()
        got = {(m, w) for m, w in self.q("SELECT msg_id, wl_id FROM payment_hits")}
        ex, files = [], sorted(self.lab.wire_dir.glob("*.xml"))
        for f in files:
            msg = parse_pacs008(f.read_text(encoding="utf-8"))
            self.lab.stats["xml_parsed"] += 1
            for party in ("dbtr", "cdtr"):
                for wl_id, score in tester_screen(msg[party], watch):
                    if (msg["msg_id"], wl_id) not in got:
                        ex.append({"msg_id": msg["msg_id"], "party": party.upper(), "name": msg[party], "wl_id": wl_id,
                                   "amount": msg["amount"], "ccy": msg["ccy"], "issue": "Payment party match not alerted"})
        return [tod, self.res("NS-02-TOE", "NS-02", "TOE", "Parsed 100% of pacs.008 XML messages (Dbtr + Cdtr) and re-screened independently",
                              len(files), len(files), ex)]

    # ---- Client risk rating -------------------------------------------------------------
    def tester_crr(self, ctry, cash, pep, product):
        hr = set(STANDARD["HIGH_RISK_JURISDICTIONS"].split(","))
        score = 40 if (not ctry or ctry in hr) else 0
        score += 15 if ctry and ctry != "CA" else 0
        score += 25 if cash else 0
        score += {"MSB": 30, "PrivateBanking": 10}.get(product, 0)
        rating = "High" if score >= 50 else "Medium" if score >= 25 else "Low"
        return score, ("High" if pep else rating)

    def t_crr01(self):
        tod = self.res("CRR-01-TOD", "CRR-01", "TOD", "Inspected CRR model parameters (PEP override, reference high-risk list)",
                       2, 2, self.tod(["PEP_OVERRIDE", "HIGH_RISK_JURISDICTIONS"]))
        rows = self.q("SELECT customer_id, residence_country, cash_intensive, pep, product, crr_score, crr_rating FROM customers")
        ex = []
        missing = [r[0] for r in rows if not r[1]]
        if missing and self.phase == "baseline":
            self.lab.ambiguity.append({"item": "CRR - missing residence country",
                                       "situation": f"{len(missing)} clients ({', '.join(missing)}) have no residence country; the CRR standard is silent on nulls.",
                                       "judgement": "Applied the conservative treatment (score as high-risk jurisdiction, +40) and reported it as a data-quality exception within CRR-01, to be confirmed with the KYC control owner."})
        for cid, ctry, cash, pep, product, score, rating in rows:
            exp_score, exp_rating = self.tester_crr(ctry, cash, pep, product)
            if exp_rating != rating:
                why = "PEP not overridden to High" if pep and rating != "High" else \
                      "Missing country not treated as high risk" if not ctry else \
                      "High-risk jurisdiction not scored" if ctry in STANDARD["HIGH_RISK_JURISDICTIONS"].split(",") else "Score mismatch"
                ex.append({"customer_id": cid, "country": ctry or "(blank)", "pep": pep, "engine_rating": rating,
                           "expected_rating": exp_rating, "engine_score": score, "expected_score": exp_score, "reason": why})
        return [tod, self.res("CRR-01-TOE", "CRR-01", "TOE", "Independently re-calculated the risk rating for 100% of clients and compared to the model output",
                              len(rows), len(rows), ex)]

    def t_crr02(self):
        tod = self.res("CRR-02-TOD", "CRR-02", "TOD", "Inspected the enhanced-review cycle parameter", 1, 1, self.tod(["HIGH_RISK_REVIEW_DAYS"]))
        rows = self.q("SELECT customer_id, residence_country, cash_intensive, pep, product, last_review_date FROM customers")
        highs = [r for r in rows if self.tester_crr(r[1], r[2], r[3], r[4])[1] == "High"]
        ex, sample = [], []
        for cid, *_rest, last in highs:
            age = (AS_OF - dt.date.fromisoformat(last)).days
            sample.append({"customer_id": cid, "last_review_date": last, "days_since_review": age, "within_cycle": age <= 365})
            if age > int(STANDARD["HIGH_RISK_REVIEW_DAYS"]):
                ex.append({"customer_id": cid, "last_review_date": last, "days_since_review": age, "issue": "Enhanced review overdue"})
        return [tod, self.res("CRR-02-TOE", "CRR-02", "TOE", "Tested 100% of high-risk clients (tester-derived rating) for review within 365 days",
                              len(highs), len(highs), ex, sample=sample)]

    # ---- Reporting --------------------------------------------------------------------
    def t_rpt01(self):
        tod = self.res("RPT-01-TOD", "RPT-01", "TOD", "Confirmed a daily STR completeness reconciliation is designed", 1, 1, self.tod(["STR_RECON"]))
        missing = self.q("SELECT alert_id, customer_id, status FROM alerts WHERE UPPER(status)='ESCALATED' "
                         "AND alert_id NOT IN (SELECT alert_id FROM str_reports)")
        pop = self.q("SELECT COUNT(*) FROM alerts WHERE UPPER(status)='ESCALATED'")[0][0]
        ex = [{"alert_id": a, "customer_id": c, "status_value": s, "issue": "Escalated case missing from STR queue"} for a, c, s in missing]
        return [tod, self.res("RPT-01-TOE", "RPT-01", "TOE", "Reconciled 100% of escalated alerts (case-insensitive) to the STR queue",
                              pop, pop, ex)]

    def t_rpt02(self):
        tod = self.res("RPT-02-TOD", "RPT-02", "TOD", "Inspected the LCTR feed source design", 1, 1, self.tod(["LCTR_SOURCE"]),
                       note="Design depends on TM-01 operating correctly")
        exp = self.q("SELECT txn_id, customer_id, ts, amount FROM transactions WHERE type='CASH_IN' AND currency='CAD' "
                     "AND amount >= ? AND txn_id NOT IN (SELECT txn_id FROM lctr_reports)", (float(STANDARD["LCTR_THRESHOLD"]),))
        pop = self.q("SELECT COUNT(*) FROM transactions WHERE type='CASH_IN' AND currency='CAD' AND amount >= ?",
                     (float(STANDARD["LCTR_THRESHOLD"]),))[0][0]
        ex = [{"txn_id": t, "customer_id": c, "ts": ts, "amount": a, "issue": "Reportable large cash with no LCTR"} for t, c, ts, a in exp]
        return [tod, self.res("RPT-02-TOE", "RPT-02", "TOE", "Reconciled the reportable large-cash population (tester SQL) to LCTR filings",
                              pop, pop, ex)]

    def t_rpt03(self):
        tod = self.res("RPT-03-TOD", "RPT-03", "TOD", "Inspected the configured filing deadline", 1, 1, self.tod(["LCTR_FILING_DAYS"]))
        rows = self.q("SELECT txn_id, txn_date, filed_date, lookback, CAST(julianday(filed_date)-julianday(txn_date) AS INTEGER) "
                      "FROM lctr_reports")
        ex = [{"txn_id": t, "txn_date": d1, "filed_date": d2, "days_to_file": n, "lookback": lb, "issue": "Filed after 15 calendar days"}
              for t, d1, d2, lb, n in rows if n > int(STANDARD["LCTR_FILING_DAYS"])]
        return [tod, self.res("RPT-03-TOE", "RPT-03", "TOE", "Tested 100% of LCTR filings for the 15-calendar-day deadline",
                              len(rows), len(rows), ex)]

    # ---- FIU ------------------------------------------------------------------------------
    def t_fiu01(self):
        tod = self.res("FIU-01-TOD", "FIU-01", "TOD", "Inspected the FIU procedure parameters (SLA, four-eyes, mandatory rationale)",
                       3, 3, self.tod(["ALERT_SLA_DAYS", "FOUR_EYES", "RATIONALE_REQUIRED"]))
        rows = self.q("SELECT alert_id, rule_id, status, rationale, preparer, reviewer, created_ts, closed_ts, case_id FROM alerts "
                      "WHERE status <> 'OPEN' ORDER BY alert_id")
        sla = int(STANDARD["ALERT_SLA_DAYS"])

        def attrs(r):
            aid, rule, status, rat, prep, rev, cr, cl, case = r
            days = (parse_ts(cl) - parse_ts(cr)).days
            fails = []
            if not rat or len(rat.strip()) < 20:
                fails.append("Rationale missing/insufficient")
            if prep == rev:
                fails.append("Preparer = reviewer (no four-eyes)")
            if days > sla:
                fails.append(f"Closed in {days} days (> {sla})")
            if status.upper() == "ESCALATED" and not case:
                fails.append("Escalated without case ID")
            return days, fails

        ex = []
        for r in rows:
            days, fails = attrs(r)
            for f in fails:
                ex.append({"alert_id": r[0], "rule_id": r[1], "preparer": r[4], "reviewer": r[5], "days_open": days, "issue": f})
        n = min(SAMPLE_TABLE["Daily"], len(rows))
        picks = random.Random(self.lab.seed + 99).sample(rows, n)
        sample = [{"alert_id": r[0], "rule_id": r[1], "status": r[2], "days_open": attrs(r)[0],
                   "attributes_passed": not attrs(r)[1], "issues": "; ".join(attrs(r)[1])} for r in sorted(picks)]
        return [tod, self.res("FIU-01-TOE", "FIU-01", "TOE", f"Attribute-tested a random sample of {n} dispositions and ran full-population analytics on all {len(rows)}",
                              len(rows), len(rows), ex, sample=sample)]

    # ---- ABAC -----------------------------------------------------------------------------
    def t_abac01(self):
        tod = self.res("ABAC-01-TOD", "ABAC-01", "TOD", "Inspected the G&E pre-approval threshold in the register tool", 1, 1,
                       self.tod(["GE_PREAPPROVAL_CAD"]))
        rows = self.q("SELECT entry_id, employee, recipient, public_official, value_cad, event_date FROM ge_register "
                      "WHERE preapproved=0 AND (value_cad > ? OR public_official=1)", (float(STANDARD["GE_PREAPPROVAL_CAD"]),))
        pop = self.q("SELECT COUNT(*) FROM ge_register")[0][0]
        ex = [{"entry_id": e, "employee": emp, "recipient": rc, "public_official": po, "value_cad": v, "event_date": d,
               "issue": "Required pre-approval missing"} for e, emp, rc, po, v, d in rows]
        return [tod, self.res("ABAC-01-TOE", "ABAC-01", "TOE", "Tested 100% of G&E register entries for required pre-approval",
                              pop, pop, ex)]

    # ---- ITGC -----------------------------------------------------------------------------
    def t_itgc01(self):
        tod = self.res("ITGC-01-TOD", "ITGC-01", "TOD", "Confirmed quarterly access recertification is designed", 1, 1, self.tod(["ACCESS_RECERT"]))
        leavers = self.q("SELECT u.user_id, u.termination_date, a.app, a.entitlement FROM users u JOIN app_access a "
                         "ON a.user_id=u.user_id WHERE u.status='Terminated' AND a.active=1")
        sod = self.q("SELECT user_id FROM app_access WHERE active=1 AND entitlement IN ('RULE_EDIT','RULE_APPROVE') "
                     "GROUP BY user_id HAVING COUNT(DISTINCT entitlement)=2")
        pop = self.q("SELECT COUNT(*) FROM app_access")[0][0]
        ex = [{"user_id": u, "detail": f"terminated {t}; active {app}/{ent}", "issue": "Leaver retains access"} for u, t, app, ent in leavers]
        ex += [{"user_id": u[0], "detail": "RULE_EDIT + RULE_APPROVE", "issue": "SoD conflict"} for u in sod]
        return [tod, self.res("ITGC-01-TOE", "ITGC-01", "TOE", "Matched 100% of FCRM entitlements to HR status and an SoD ruleset",
                              pop, pop, ex)]

    def t_itgc02(self):
        tod = self.res("ITGC-02-TOD", "ITGC-02", "TOD", "Inspected whether the change gate (ticket required) is enforced", 1, 1,
                       self.tod(["CHANGE_GATE"]))
        rows = self.q("SELECT c.change_id, c.object, c.field, c.old_value, c.new_value, c.implemented_by, c.implemented_ts, "
                      "c.ticket_id, c.remediated_by, t.approved_by, t.approved_ts, t.status FROM change_log c "
                      "LEFT JOIN tickets t ON t.ticket_id=c.ticket_id ORDER BY c.change_id")
        ex = []
        for cid, obj, fld, old, new, impl, impl_ts, tkt, remed, appr, appr_ts, st in rows:
            issues = []
            if not tkt:
                issues.append("No change ticket")
            elif st != "Approved":
                issues.append("Ticket not approved")
            else:
                if appr_ts > impl_ts:
                    issues.append("Approved after implementation")
                if appr == impl:
                    issues.append("Self-approved (implementer = approver)")
            if issues and remed and self.phase == "retest":
                self.lab.notes.append(f"ITGC-02 retest: {cid} historical exception remediated via {remed} (approved, independent).")
                continue
            for i in issues:
                ex.append({"change_id": cid, "object": f"{obj}.{fld}", "change": f"{old} -> {new}", "implemented_by": impl,
                           "ticket": tkt or "-", "approved_by": appr or "-", "issue": i})
        return [tod, self.res("ITGC-02-TOE", "ITGC-02", "TOE", "Tested 100% of in-period FCRM rule changes for an approved, independent, prior ticket",
                              len(rows), len(rows), ex)]

    # ---- Legacy code / macro ------------------------------------------------------------
    def t_code01(self):
        text = self.lab.macro_path.read_text(encoding="utf-8")
        info = parse_vba_macro(text)
        self.lab.stats["vba_lines_read"] += info["lines"]
        ex = []
        thr = info["consts"].get("LCTR_THRESHOLD")
        if thr != float(STANDARD["LCTR_THRESHOLD"]):
            ex.append({"item": "LCTR_THRESHOLD constant", "found": thr, "expected": STANDARD["LCTR_THRESHOLD"]})
        comp = [c for c in info["comparisons"] if c["rhs"] == "LCTR_THRESHOLD"]
        op = comp[0]["op"] if comp else None
        if op != ">=":
            ex.append({"item": f"Comparison on line {comp[0]['line'] if comp else '?'}", "found": f"{comp[0]['lhs']} {op} LCTR_THRESHOLD" if comp else "none",
                       "expected": "Value >= LCTR_THRESHOLD"})
        tod = self.res("CODE-01-TOD", "CODE-01", "TOD", f"Read and parsed the VBA macro ({self.lab.macro_path.name}, {info['lines']} lines): constants and comparison logic",
                       info["lines"], info["lines"], ex)
        boundary = [9999.99, 10000.00, 10000.01, 12500.00, 4000.00]
        flagged = macro_flags(boundary, thr or 0, op or ">")
        expected = [a for a in boundary if a >= float(STANDARD["LCTR_THRESHOLD"])]
        ex2 = [{"amount": a, "issue": "Macro does not flag reportable amount"} for a in expected if a not in flagged]
        toe = self.res("CODE-01-TOE", "CODE-01", "TOE", "Translated the macro to Python and re-performed it on boundary values",
                       len(boundary), len(boundary), ex2, sample=[{"amount": a, "macro_flags": a in flagged, "should_flag": a in expected} for a in boundary])
        return [tod, toe]


# --------------------------------------------------------------------------------------
# 7. The lab orchestrator: data, simulation, engagement lifecycle, reporting
# --------------------------------------------------------------------------------------
def write_csv(path: Path, rows: list):
    path.parent.mkdir(parents=True, exist_ok=True)
    keys = []
    for r in rows:
        for k in r:
            if k not in keys:
                keys.append(k)
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=keys)
        w.writeheader()
        w.writerows(rows)


class Lab:
    def __init__(self, out: Path, seed: int):
        self.out, self.seed = out, seed
        self.defects = {k: True for k in ("tm_calendar_day", "tm_no_fx", "ns_debtor_only",
                                          "crr_missing_country_zero", "rpt_case_sensitive", "fiu_quality_gaps")}
        self.results, self.findings, self.escalations, self.ambiguity = {}, [], [], []
        self.remediation_log, self.phases, self.notes, self.potential_matches = [], [], [], []
        self.deck_rates, self.lctr_prior = {}, set()
        self.stats = {"sql_queries": 0, "xml_parsed": 0, "vba_lines_read": 0, "records_analysed": 0}
        self.test_log = []

    # ---------- utilities
    def banner(self, text):
        print("\n" + "=" * 92 + f"\n {text}\n" + "=" * 92)

    def phase(self, name):
        self.phases.append({"phase": name, "started": dt.datetime.now().strftime("%H:%M:%S")})
        self.banner(name)

    def log_test(self, r: TestResult):
        self.test_log.append(r)
        tag = "PASS" if r.passed else "FAIL"
        extra = f" | {r.note}" if r.note else ""
        print(f"  [{tag}] {r.test_id:<12} {r.test_type}  pop={r.population:<5} exceptions={len(r.exceptions):<3}{extra}")

    # ---------- 1. data build
    def build(self):
        marker = self.out / ".negril_lab_output"
        if self.out.exists() and any(self.out.iterdir()):
            if not marker.exists():
                sys.exit(f"Refusing to overwrite {self.out}: it is not empty and was not created by this lab. Use --out with a new folder.")
            for p in sorted(self.out.rglob("*"), reverse=True):
                p.unlink() if p.is_file() else p.rmdir()
        self.out.mkdir(parents=True, exist_ok=True)
        marker.write_text("Workpapers folder created by the Negril Lighthouse FCRM lab. Safe to delete.\n", encoding="utf-8")
        self.conn = sqlite3.connect(self.out / "fcrm_lab.db")
        self.conn.executescript(SCHEMA)
        rng = random.Random(self.seed)
        db = self.conn
        for k, v in BASELINE_CONFIG.items():
            db.execute("INSERT INTO rule_config VALUES (?,?,?)", (k, v, "FCRM Technology"))
        for wl_id, name, typ, aliases, prog in WATCHLIST:
            db.execute("INSERT INTO watchlist VALUES (?,?,?,?)", (wl_id, name, typ, prog))
            for a in aliases:
                db.execute("INSERT INTO watchlist_aliases VALUES (?,?)", (wl_id, a))

        def review_date(lo, hi):
            return (AS_OF - dt.timedelta(days=rng.randint(lo, hi))).isoformat()

        custs = []
        for n in range(1, 401):
            occ, cash = rng.choice(OCCUPATIONS)
            ctry = "CA" if rng.random() < 0.85 else rng.choice(["US", "GB", "JM", "IN", "PH", "NG", "MX", "CN"])
            product = rng.choices(["Retail", "SmallBusiness", "PrivateBanking", "MSB"], [80, 12, 5, 3])[0]
            custs.append((f"C{n:04d}", f"{rng.choice(FIRST)} {rng.choice(LAST)}", ctry, occ, cash, 0, product,
                          review_date(400, 2500), review_date(20, 330)))
        injected = [  # (id, name, country, occupation, cash, pep, product, last_review_days)
            ("C9001", "VOLKHOV, Dimitri", "CA", "Engineer", 0, 0, "Retail", 120),
            ("C9002", "Annika Søreide-Brandt", "GB", "Accountant", 0, 0, "Retail", 90),
            ("C9003", "Khalid Al-Rashidi", "CA", "Car Dealer", 1, 0, "SmallBusiness", 200),
            ("C9004", "Tárek Benhaddou", "CA", "Student", 0, 0, "Retail", 60),
            ("C9005", "Dimitri Volkov", "CA", "Teacher", 0, 0, "Retail", 150),
            ("C9101", "Elena Marchetti", "CA", "Retired", 0, 1, "PrivateBanking", 410),
            ("C9102", "Kwame Asante-Mensah", "CA", "Engineer", 0, 1, "Retail", 200),
            ("C9103", "Olivia Desrosiers", "CA", "Teacher", 0, 1, "Retail", 380),
            ("C9201", "Hannah Whitfield", "", "Nurse", 0, 0, "Retail", 100),
            ("C9202", "Rohan Bhattacharya", "", "Software Developer", 0, 0, "Retail", 420),
            ("C9203", "Grace Okonkwo", "", "Retail Associate", 0, 0, "Retail", 150),
            ("C9301", "Thiri Aung", "MM", "Restaurant Owner", 1, 0, "SmallBusiness", 400),
        ]
        for cid, nm, ctry, occ, cash, pep, prod, days in injected:
            custs.append((cid, nm, ctry, occ, cash, pep, prod, review_date(500, 1500),
                          (AS_OF - dt.timedelta(days=days)).isoformat()))
        tx_customers = {f"C94{n:02d}": f"{rng.choice(FIRST)} {rng.choice(LAST)}" for n in range(1, 12)}
        for cid, nm in tx_customers.items():
            custs.append((cid, nm, "CA", "Retail Associate", 0, 0, "Retail", review_date(400, 1500), review_date(20, 300)))
        db.executemany("INSERT INTO customers VALUES (?,?,?,?,?,?,?,?,?,NULL,NULL)", custs)

        # random transactions for C0001-C0400
        span = (PERIOD_END - PERIOD_START).days + 1
        txns, n = [], 0
        intl = ["US", "GB", "JM", "IN", "PH", "MX", "FR", "CN", "NG"]
        for c in custs[:400]:
            for _ in range(rng.randint(5, 25)):
                n += 1
                ts = dt.datetime.combine(PERIOD_START + dt.timedelta(days=rng.randrange(span)),
                                         dt.time(rng.randint(8, 20), rng.randint(0, 59), rng.randint(0, 59)))
                typ = rng.choices(["POS", "BILLPAY", "CASH_IN", "CASH_OUT", "EFT_OUT", "EFT_IN"], [45, 20, 15, 8, 7, 5])[0]
                ccy, ctry = "CAD", "CA"
                if typ == "POS":
                    amt = rng.uniform(5, 400)
                elif typ == "BILLPAY":
                    amt = rng.uniform(30, 1500)
                elif typ == "CASH_IN":
                    amt = rng.uniform(20, 2500)
                elif typ == "CASH_OUT":
                    amt = rng.uniform(20, 1000)
                else:
                    ctry = "CA" if rng.random() < 0.6 else rng.choice(intl)
                    ccy = "CAD" if ctry == "CA" or rng.random() < 0.6 else rng.choice(["USD", "EUR"])
                    amt = rng.uniform(100, 9500 / FX_TO_CAD[ccy])
                txns.append((f"T{n:06d}", c[0], fmt(ts), typ, round(amt, 2), ccy, ctry, rng.choice(["BRANCH", "ATM", "ONLINE", "MOBILE"])))
        T = lambda i, c, ts, typ, a, ccy="CAD", ctry="CA", ch="BRANCH": (i, c, ts, typ, a, ccy, ctry, ch)
        txns += [
            T("T-LC-01", "C9408", "2026-09-12 10:15:00", "CASH_IN", 12500.00),
            T("T-LC-02", "C9409", "2026-09-20 14:02:00", "CASH_IN", 25000.00),
            T("T-LC-03", "C9401", "2026-10-06 11:30:00", "CASH_IN", 10000.00),
            T("T-LC-04", "C9410", "2026-10-21 09:45:00", "CASH_IN", 11200.00),
            T("T-LC-05", "C9411", "2026-11-03 16:20:00", "CASH_IN", 15000.00),
            T("T-ST-01", "C9402", "2026-10-14 22:30:00", "CASH_IN", 4900.00, ch="ATM"),
            T("T-ST-02", "C9402", "2026-10-15 01:15:00", "CASH_IN", 5300.00, ch="ATM"),
            T("T-ST-03", "C9403", "2026-11-09 10:05:00", "CASH_IN", 9500.00),
            T("T-ST-04", "C9403", "2026-11-09 15:40:00", "CASH_IN", 2000.00),
            T("T-EF-01", "C9404", "2026-10-02 13:00:00", "EFT_OUT", 8000.00, "USD", "US", "ONLINE"),
            T("T-EF-02", "C9405", "2026-10-28 12:10:00", "EFT_OUT", 15000.00, "CAD", "GB", "ONLINE"),
            T("T-HR-01", "C9406", "2026-09-25 15:30:00", "EFT_OUT", 2500.00, "CAD", "MM", "ONLINE"),
            T("T-HR-02", "C9407", "2026-11-17 10:50:00", "EFT_IN", 1200.00, "CAD", "IR", "ONLINE"),
        ]
        db.executemany("INSERT INTO transactions VALUES (?,?,?,?,?,?,?,?)", txns)

        # people, access, change management, ABAC
        users = [("u_aclarke", "A. Clarke", "FIU", "Active", None), ("u_bsingh", "B. Singh", "FIU", "Active", None),
                 ("u_cmendez", "C. Mendez", "FIU", "Active", None), ("u_dokafor", "D. Okafor", "FIU", "Active", None),
                 ("u_tnguyen", "T. Nguyen", "FIU QA", "Active", None), ("u_sali", "S. Ali", "FIU QA", "Active", None),
                 ("u_kpatel", "K. Patel", "AML Technology", "Active", None), ("u_lwhite", "L. White", "AML Technology", "Active", None),
                 ("u_rgordon", "R. Gordon", "Change Management", "Active", None), ("u_hfrancis", "H. Francis", "Sanctions Ops", "Active", None),
                 ("u_mbrooks", "M. Brooks", "FIU", "Terminated", "2026-09-15"), ("u_jtaylor", "J. Taylor", "FIU", "Terminated", "2026-10-30")]
        db.executemany("INSERT INTO users VALUES (?,?,?,?,?)", users)
        access = [(u, "LIGHTHOUSE_TM", "FIU_ANALYST", 1) for u in ("u_aclarke", "u_bsingh", "u_cmendez", "u_dokafor")]
        access += [("u_tnguyen", "LIGHTHOUSE_TM", "FIU_REVIEWER", 1), ("u_sali", "LIGHTHOUSE_TM", "FIU_REVIEWER", 1),
                   ("u_kpatel", "LIGHTHOUSE_TM", "RULE_EDIT", 1), ("u_kpatel", "LIGHTHOUSE_TM", "RULE_APPROVE", 1),
                   ("u_lwhite", "LIGHTHOUSE_TM", "RULE_EDIT", 1), ("u_rgordon", "LIGHTHOUSE_TM", "RULE_APPROVE", 1),
                   ("u_hfrancis", "LIGHTHOUSE_SCREEN", "SCREEN_ANALYST", 1),
                   ("u_mbrooks", "LIGHTHOUSE_TM", "FIU_ANALYST", 1), ("u_jtaylor", "LIGHTHOUSE_TM", "FIU_ANALYST", 0)]
        db.executemany("INSERT INTO app_access VALUES (?,?,?,?)", access)
        db.executemany("INSERT INTO tickets VALUES (?,?,?,?,?,?)", [
            ("T-501", "R2 description wording", "u_lwhite", "u_rgordon", "2026-09-02 16:00:00", "Approved"),
            ("T-507", "Screening performance tuning", "u_kpatel", "u_kpatel", "2026-10-06 09:00:00", "Approved"),
            ("T-512", "R5 threshold tuning", "u_lwhite", "u_rgordon", "2026-10-20 11:00:00", "Approved")])
        db.executemany("INSERT INTO change_log VALUES (?,?,?,?,?,?,?,?,NULL)", [
            ("CHG-101", "R2", "DESCRIPTION", "24h cash agg", "24-hour rule cash aggregation", "u_lwhite", "2026-09-03 10:00:00", "T-501"),
            ("CHG-104", "R1", "LCTR_OPERATOR", ">=", ">", "u_kpatel", "2026-09-18 22:40:00", None),
            ("CHG-105", "SCREENING", "SCREENING_MODE", "FUZZY", "EXACT", "u_kpatel", "2026-10-07 21:15:00", "T-507"),
            ("CHG-106", "R5", "R5_EFT_IN_THRESHOLD_CAD", "7000.00", "7500.00", "u_lwhite", "2026-10-22 20:00:00", "T-512")])
        ge = []
        for i in range(1, 61):
            official = 1 if rng.random() < 0.05 else 0
            value = round(rng.uniform(20, 400), 2)
            ge.append((f"GE-{i:04d}", rng.choice(["u_aclarke", "u_kpatel", "u_hfrancis", "u_rgordon"]),
                       rng.choice(["Client dinner", "Vendor tickets", "Conference gift", "Holiday basket"]), official, value,
                       (PERIOD_START + dt.timedelta(days=rng.randrange(span))).isoformat(), 1 if (value > 250 or official) else rng.choice([0, 1])))
        ge[41] = ("GE-0042", "u_kpatel", "Vendor hockey tickets", 0, 380.00, "2026-10-09", 0)
        ge[50] = ("GE-0051", "u_hfrancis", "Gift to municipal licensing official", 1, 120.00, "2026-11-12", 0)
        db.executemany("INSERT INTO ge_register VALUES (?,?,?,?,?,?,?)", ge)

        # pacs.008 messages
        self.wire_dir = self.out / "wires"
        self.wire_dir.mkdir(parents=True, exist_ok=True)
        names = [c[1] for c in custs[:400]]
        special = {17: ("Lucia Grant", "Golden Reef Trading FZE", "AE"), 23: ("Viktor Sarnov", "Kingston Wharf Supplies Ltd", "JM"),
                   31: ("Malik Henry", "ORINOCO COASTAL SHIPPING LTD.", "VE")}
        for i in range(1, 41):
            dbtr, cdtr, ctry = special.get(i, (rng.choice(names), rng.choice(BENEFICIARIES), rng.choice(intl)))
            ccy = rng.choice(["USD", "CAD", "EUR"])
            msg = f"NGRL{i:04d}"
            created = f"2026-{rng.choice(['09', '10', '11'])}-{rng.randint(1, 28):02d}T{rng.randint(8, 18):02d}:00:00"
            (self.wire_dir / f"{msg}.xml").write_text(build_pacs008(msg, round(rng.uniform(500, 9000), 2), ccy, dbtr, cdtr, ctry, created), encoding="utf-8")

        legacy = self.out / "legacy"
        legacy.mkdir(exist_ok=True)
        self.macro_path = legacy / "LCTR_Extract.bas"
        self.macro_path.write_text(LEGACY_MACRO, encoding="utf-8")
        db.commit()
        self.prod = ProductionFCRM(self)
        self.tester = Tester(self)

        rcm = [{"control_id": c[0], "area": c[1], "control": c[2], "risk": c[3], "nature": c[4], "frequency": c[5],
                "owner": c[6], "criteria": REG_REFS[c[7]], "tod_approach": "Inspect configuration/design vs standard",
                "toe_approach": "Full-population re-performance" if c[4] == "Automated" else "Sample + full-population analytics",
                "min_sample": sample_size_for(c[4], c[5])} for c in CONTROLS]
        write_csv(self.out / "00_risk_control_matrix.csv", rcm)
        print(f"  Customers: {len(custs)}  Transactions: {len(txns)}  Watchlist: {len(WATCHLIST)} (fictional)  "
              f"pacs.008 messages: 40  Controls in scope: {len(CONTROLS)}")
        print(f"  Risk & control matrix written: 00_risk_control_matrix.csv")

    # ---------- business process simulation (the first line doing its work)
    def simulate_fiu(self):
        rng = random.Random(self.seed + 7)
        db = self.conn
        analysts = ["u_aclarke", "u_bsingh", "u_cmendez", "u_dokafor"]
        reviewers = ["u_tnguyen", "u_sali"]
        rows = db.execute("SELECT alert_id, rule_id, customer_id, created_ts FROM alerts ORDER BY alert_id").fetchall()
        closed_idx, esc_idx, case_n = [], [], 0
        for aid, rule, cid, created in rows:
            escalate = rule in ("R2", "R4") or rng.random() < 0.10
            prep, rev = rng.choice(analysts), rng.choice(reviewers)
            closed = parse_ts(created) + dt.timedelta(days=rng.randint(2, 25), hours=rng.randint(0, 6))
            if escalate:
                case_n += 1
                db.execute("UPDATE alerts SET status='ESCALATED', rationale=?, preparer=?, reviewer=?, closed_ts=?, case_id=? WHERE alert_id=?",
                           (f"{rule} alert on {cid}: pattern inconsistent with KYC profile; escalated to FIU case for STR assessment.",
                            prep, rev, fmt(closed), f"CS-{case_n:04d}", aid))
                esc_idx.append(aid)
            else:
                db.execute("UPDATE alerts SET status='CLOSED_NO_ACTION', rationale=?, preparer=?, reviewer=?, closed_ts=? WHERE alert_id=?",
                           (f"{rule} alert on {cid}: activity consistent with profile; KYC and 90-day history reviewed.",
                            prep, rev, fmt(closed), aid))
                closed_idx.append(aid)
        if self.defects["fiu_quality_gaps"]:
            db.execute("UPDATE alerts SET rationale='' WHERE alert_id=?", (closed_idx[2],))
            db.execute("UPDATE alerts SET reviewer=preparer WHERE alert_id=?", (closed_idx[5],))
            ct = db.execute("SELECT created_ts FROM alerts WHERE alert_id=?", (closed_idx[8],)).fetchone()[0]
            db.execute("UPDATE alerts SET closed_ts=? WHERE alert_id=?", (fmt(parse_ts(ct) + dt.timedelta(days=41)), closed_idx[8]))
            for a in esc_idx[:2]:
                db.execute("UPDATE alerts SET status='Escalated' WHERE alert_id=?", (a,))

    def simulate_lctr(self, lookback=False):
        db = self.conn
        delays = {"T-LC-01": 5, "T-LC-02": 18, "T-LC-04": 22, "T-LC-05": 3}
        rng = random.Random(self.seed + 11)
        if not lookback:
            db.execute("DELETE FROM lctr_reports")
        for tid, ts in db.execute("SELECT a.txn_id, t.ts FROM alerts a JOIN transactions t ON t.txn_id=a.txn_id "
                                  "WHERE a.rule_id='R1' ORDER BY a.txn_id").fetchall():
            if lookback and tid in self.lctr_prior:
                continue
            d = dt.date.fromisoformat(ts[:10])
            filed = AS_OF if lookback else d + dt.timedelta(days=delays.get(tid, rng.randint(2, 12)))
            db.execute("INSERT INTO lctr_reports VALUES (?,?,?,?)", (tid, d.isoformat(), filed.isoformat(), int(lookback)))
        self.lctr_prior = {r[0] for r in db.execute("SELECT txn_id FROM lctr_reports")}

    def run_production(self, lookback=False):
        self.prod.run_crr()
        self.prod.run_customer_screening()
        self.prod.run_payment_screening()
        self.prod.run_tm()
        self.simulate_fiu()
        self.prod.run_str_feed()
        self.simulate_lctr(lookback=lookback)
        self.conn.commit()
        counts = dict(self.conn.execute("SELECT rule_id, COUNT(*) FROM alerts GROUP BY rule_id").fetchall())
        hits = self.conn.execute("SELECT COUNT(*) FROM screening_hits").fetchone()[0]
        phits = self.conn.execute("SELECT COUNT(*) FROM payment_hits").fetchone()[0]
        print(f"  Production run - TM alerts by rule: {counts} | client screening hits: {hits} | payment hits: {phits}")

    # ---------- 3. findings & escalation
    def raise_findings(self):
        failed = {}
        for r in self.results["baseline"]:
            if not r.passed:
                failed.setdefault(r.control_id, []).append(r)
        for n, cid in enumerate([c[0] for c in CONTROLS if c[0] in failed], 1):
            title, sev, cause, effect, rec, rtype = FINDING_TEMPLATES[cid]
            tests = failed[cid]
            exc = sum(len(t.exceptions) for t in tests)
            cond = "; ".join(f"{t.test_id}: {len(t.exceptions)} exception(s){' - ' + t.note if t.note else ''}" for t in tests)
            f = Finding(f"F-{n:02d}", cid, title, sev, cond, tests[0].criteria, cause, effect, rec, CONTROL_MAP[cid][6],
                        (AS_OF + dt.timedelta(days=DUE_DAYS[sev])).isoformat(), rtype, exc, [t.test_id for t in tests])
            self.findings.append(f)
            print(f"  {f.finding_id} [{sev:<6}] {cid:<8} {title}")
            if sev == "High":
                to = "FIU / Sanctions Operations + FCRM Testing Manager" if cid.startswith("NS") else "FCRM Testing Manager + control owner"
                self.escalations.append({"date": AS_OF.isoformat(), "ref": f.finding_id, "control": cid, "escalated_to": to,
                                         "reason": f"High-severity finding: {title}", "channel": "Same-day email + testing status call"})
        for p in self.potential_matches:
            self.escalations.append({"date": AS_OF.isoformat(), "ref": p["customer_id"], "control": "NS-01",
                                     "escalated_to": "FIU Sanctions Operations (disposition)",
                                     "reason": f"Potential watchlist match {p['wl_id']} (tester score {p['tester_score']}) not alerted in production - needs true/false match disposition",
                                     "channel": "Same-day secure referral"})
        self.ambiguity += [
            {"item": "Screening - near-miss name", "situation": "C9005 'Dimitri Volkov' scores ~0.97 against WL-001 'Dimitri Volkhov' but may be a different person.",
             "judgement": "Testing does not disposition matches. Treated as a potential match the engine should alert, and referred to FIU for true/false-match decision."},
            {"item": "Scope - EFT 24-hour rule", "situation": "The 24-hour rule also applies to EFTs; the R2 rule in scope covers cash only.",
             "judgement": "Documented as a scope limitation and recommended for the next engagement rather than expanding scope mid-test."},
            {"item": "Screening - fuzzy tolerance", "situation": "The standard gives a threshold (0.88) but not which variants must be caught.",
             "judgement": "Used a 6-variant test deck (case, order, diacritics, punctuation, spacing, 1-character typo) with a 95% detection bar, and recorded it as the tester's criterion."},
            {"item": "LCTR lookback timeliness", "situation": "Lookback filings made during remediation are late by definition.",
             "judgement": "Kept them as RPT-03 timeliness exceptions for transparency and tracked them under the management action plan instead of reopening TM-01."},
        ]
        print(f"  Escalations logged: {len(self.escalations)}  |  Judgement/ambiguity decisions logged: {len(self.ambiguity)}")

    # ---------- 4. management remediation
    def remediate(self):
        db = self.conn
        tickets = [("T-520", "Revert R1 operator to >=", "CHG-110", "R1", "LCTR_OPERATOR", ">", ">="),
                   ("T-521", "Restore fuzzy screening", "CHG-111", "SCREENING", "SCREENING_MODE", "EXACT", "FUZZY"),
                   ("T-522", "Add MM to high-risk list", "CHG-112", "REFDATA", "HIGH_RISK_JURISDICTIONS", "IR,KP", "IR,KP,MM"),
                   ("T-523", "Enable PEP override", "CHG-113", "CRR", "PEP_OVERRIDE", "NONE", "HIGH"),
                   ("T-524", "Enforce change gate", "CHG-114", "PLATFORM", "CHANGE_GATE", "N", "Y")]
        for tkt, summ, chg, obj, key, old, new in tickets:
            db.execute("INSERT INTO tickets VALUES (?,?,?,?,?,?)", (tkt, summ, "u_lwhite", "u_rgordon", "2026-11-30 09:00:00", "Approved"))
            db.execute("INSERT INTO change_log VALUES (?,?,?,?,?,?,?,?,NULL)", (chg, obj, key, old, new, "u_lwhite", "2026-11-30 10:00:00", tkt))
            db.execute("UPDATE rule_config SET value=? WHERE key=?", (new, key))
            self.remediation_log.append({"action": summ, "change": chg, "ticket": tkt, "approved_by": "u_rgordon"})
        db.execute("INSERT INTO tickets VALUES ('T-525','Release 4.2: rolling 24h, FX conversion, Cdtr screening, null-country CRR, case-insensitive STR feed, case-tool mandatory fields','u_lwhite','u_rgordon','2026-11-30 09:00:00','Approved')")
        db.execute("INSERT INTO change_log VALUES ('REL-115','PLATFORM','RELEASE','4.1','4.2','u_lwhite','2026-11-30 11:00:00','T-525',NULL)")
        self.remediation_log.append({"action": "Code release 4.2 (TM-02, TM-03, NS-02, CRR-01, RPT-01, FIU-01 fixes)", "change": "REL-115", "ticket": "T-525", "approved_by": "u_rgordon"})
        for k in self.defects:
            self.defects[k] = False
        db.execute("UPDATE change_log SET remediated_by='CHG-110' WHERE change_id='CHG-104'")
        db.execute("UPDATE change_log SET remediated_by='CHG-111' WHERE change_id='CHG-105'")
        db.execute("UPDATE app_access SET active=0 WHERE user_id='u_mbrooks'")
        db.execute("UPDATE app_access SET active=0 WHERE user_id='u_kpatel' AND entitlement='RULE_APPROVE'")
        self.remediation_log.append({"action": "Revoked leaver access (u_mbrooks) and RULE_APPROVE from u_kpatel", "change": "IAM-3391", "ticket": "IAM", "approved_by": "IAM"})
        v2 = self.out / "legacy" / "LCTR_Extract_v2.bas"
        v2.write_text(LEGACY_MACRO.replace("Value > LCTR_THRESHOLD", "Value >= LCTR_THRESHOLD")
                      .replace("Last changed: 2019-03-11", "Last changed: 2026-11-30 (T-526, EUC inventory EUC-0457)"), encoding="utf-8")
        self.macro_path = v2
        self.remediation_log.append({"action": "Fixed VBA macro operator; registered in EUC inventory", "change": "EUC-0457", "ticket": "T-526", "approved_by": "Branch Ops Manager"})
        db.commit()
        for a in self.remediation_log:
            print(f"  Remediated: {a['action']}  [{a['change']} / {a['ticket']}]")

    def complete_overdue_reviews(self):
        rows = self.conn.execute("SELECT customer_id, residence_country, cash_intensive, pep, product, last_review_date FROM customers").fetchall()
        done = 0
        for cid, ctry, cash, pep, product, last in rows:
            if self.tester.tester_crr(ctry, cash, pep, product)[1] == "High" and (AS_OF - dt.date.fromisoformat(last)).days > 365:
                self.conn.execute("UPDATE customers SET last_review_date=? WHERE customer_id=?", ((AS_OF - dt.timedelta(days=3)).isoformat(), cid))
                done += 1
        self.conn.commit()
        self.remediation_log.append({"action": f"KYC Ops completed {done} overdue enhanced reviews", "change": "KYC-EDD", "ticket": "-", "approved_by": "KYC Ops Manager"})
        print(f"  Remediated: KYC Ops completed {done} overdue enhanced reviews")

    def follow_up(self):
        by_ctl = {}
        for r in self.results["retest"]:
            by_ctl.setdefault(r.control_id, []).append(r)
        for f in self.findings:
            rt = by_ctl[f.control_id]
            ok = all(r.passed for r in rt)
            remaining = sum(len(r.exceptions) for r in rt)
            if f.remediation_type == "retest":
                f.status = "Closed - remediation validated" if ok else "Open - retest failed"
                f.retest_result = "All retest procedures passed" if ok else f"{remaining} exception(s) remain"
            else:
                f.status = "Open - management action plan in progress"
                f.retest_result = f"Historical exceptions cannot be undone ({remaining} remain); validate on next period population by {f.due_date}"
            print(f"  {f.finding_id} {f.control_id:<8} -> {f.status}")
        new = [r for r in self.results["retest"] if not r.passed and r.control_id not in {f.control_id for f in self.findings}]
        for r in new:
            print(f"  NEW ISSUE in retest: {r.test_id} ({len(r.exceptions)} exceptions) - raise new finding")

    # ---------- 6. self tests
    def run_self_tests(self):
        suite = unittest.defaultTestLoader.loadTestsFromTestCase(ToolkitTests)
        buf = io.StringIO()
        res = unittest.TextTestRunner(stream=buf, verbosity=2).run(suite)
        (self.out / "self_tests.txt").write_text(buf.getvalue(), encoding="utf-8")
        self.self_test = {"run": res.testsRun, "failures": len(res.failures), "errors": len(res.errors)}
        print(f"  Tester toolkit unit tests: {res.testsRun} run, {len(res.failures)} failures, {len(res.errors)} errors (self_tests.txt)")
        return res.wasSuccessful()

    # ---------- 7. cloud
    @staticmethod
    def detect_cloud():
        e = os.environ
        if e.get("GITHUB_ACTIONS") == "true":
            return "GitHub Actions (hosted runner)"
        if "cloud-shell" in e.get("AZUREPS_HOST_ENVIRONMENT", "") or e.get("ACC_CLOUD"):
            return "Azure Cloud Shell"
        if e.get("CODESPACES") == "true":
            return "GitHub Codespaces"
        if e.get("CLOUD_SHELL") == "true":
            return "Google Cloud Shell"
        return None

    def write_repo_kit(self, target: Path):
        (target / ".github" / "workflows").mkdir(parents=True, exist_ok=True)
        (target / ".github" / "workflows" / "negril-lighthouse-lab.yml").write_text(WORKFLOW_YML, encoding="utf-8")
        (target / "README.md").write_text(README_MD, encoding="utf-8")
        (target / ".gitignore").write_text("__pycache__/\n*.pyc\nnegril_workpapers/\nworkpapers/\n", encoding="utf-8")
        (target / ".gitattributes").write_text("* text=auto eol=lf\n", encoding="utf-8")
        lic = target / "LICENSE"
        if not lic.exists():
            lic.write_text(MIT_LICENSE, encoding="utf-8")

    # ---------- 5. reporting
    def write_outputs(self, checklist, cloud):
        F = self.findings
        write_csv(self.out / "findings.csv", [{**asdict(f), "failed_tests": ", ".join(f.failed_tests)} for f in F] if F else [{"result": "none"}])
        write_csv(self.out / "escalation_log.csv", self.escalations)
        write_csv(self.out / "ambiguity_judgement_log.csv", self.ambiguity)
        write_csv(self.out / "remediation_log.csv", self.remediation_log)
        summary = {
            "lab": LAB_NAME, "version": VERSION, "posting": POSTING, "as_of": AS_OF.isoformat(), "seed": self.seed,
            "period": f"{PERIOD_START} to {PERIOD_END}", "python": platform.python_version(), "platform": platform.platform(),
            "cloud_environment": cloud, "stats": self.stats, "screening_deck_detection": self.deck_rates,
            "tests": {ph: [{**{k: v for k, v in asdict(r).items() if k != "exceptions"}, "exception_count": len(r.exceptions)}
                           for r in rs] for ph, rs in self.results.items()},
            "findings": [asdict(f) for f in F], "self_tests": self.self_test,
            "checklist": checklist,
        }
        (self.out / "results.json").write_text(json.dumps(summary, indent=2, default=str), encoding="utf-8")
        (self.out / "checklist.md").write_text(checklist_md(checklist), encoding="utf-8")

    def report_md(self, cloud):
        base, rt = self.results["baseline"], self.results["retest"]
        L = []
        a = L.append
        a(f"# {LAB_NAME} - Engagement Report\n")
        a(f"**Engagement:** Independent 2LoD testing of FCRM technology controls (simulated)  ")
        a(f"**Prepared by:** {TESTER}  ")
        a(f"**Period tested:** {PERIOD_START} to {PERIOD_END} | **Report date:** {AS_OF}  ")
        a(f"**Mapped posting:** {POSTING}  ")
        a(f"**Run environment:** {cloud or 'Local workstation'} | Python {platform.python_version()}\n")
        a("> All data, names, watchlist entries and systems are fictional. Thresholds are modelled on PCMLTFA/FINTRAC for learning only.\n")
        a("## 1. Executive summary\n")
        hi = sum(1 for f in self.findings if f.severity == "High")
        closed = sum(1 for f in self.findings if f.status.startswith("Closed"))
        a(f"Testing covered **{len(CONTROLS)} controls** across transaction monitoring, name and payment screening, client risk rating, "
          f"regulatory reporting, FIU disposition, ABAC and ITGC. **{len(base)} procedures** (TOD and TOE) were executed in baseline. "
          f"**{len(self.findings)} findings** were raised ({hi} High), and **{closed}** were closed after the retest. The rest are on management action plans.\n")
        a("The main root cause was **change management**. Two unauthorized or self-approved configuration changes (CHG-104, CHG-105) "
          "disabled the LCTR boundary and fuzzy screening. A stale high-risk jurisdiction reference list affected both monitoring (TM-04) and CRR (CRR-01).\n")
        a("## 2. Scope and approach\n")
        a("- **Test of Design (TOD):** configuration and design parameters inspected against the FCRM standard.")
        a("- **Test of Operating Effectiveness (TOE):** automated controls were re-performed over 100% of the population using independent SQL and Python. "
          "Manual controls were attribute-tested on a random sample, plus full-population analytics.")
        a("- **Follow-up:** management remediation was applied through approved changes, then every retest-type finding was retested.")
        a(f"- **Analytics volume:** {self.stats['sql_queries']} SQL queries, {self.stats['xml_parsed']} ISO 20022 messages parsed, "
          f"{self.stats['vba_lines_read']} VBA lines reviewed, {self.stats['records_analysed']:,} records analysed.\n")
        a("## 3. Results dashboard\n")
        a("| Control | Area | Baseline TOD | Baseline TOE | Retest |")
        a("|---|---|---|---|---|")
        for c in CONTROLS:
            b = [r for r in base if r.control_id == c[0]]
            r2 = [r for r in rt if r.control_id == c[0]]
            sym = lambda rs, t: " / ".join(("Pass" if r.passed else f"**Fail ({len(r.exceptions)})**") for r in rs if r.test_type == t) or "-"
            a(f"| {c[0]} | {c[1]} | {sym(b, 'TOD')} | {sym(b, 'TOE')} | {'Pass' if all(r.passed for r in r2) else 'Exceptions remain'} |")
        a("")
        a(f"Screening test-deck detection rate: baseline **{self.deck_rates.get('baseline', 0):.1%}**, after remediation **{self.deck_rates.get('retest', 0):.1%}** (pass bar 95%).\n")
        a("## 4. Findings\n")
        for f in self.findings:
            a(f"### {f.finding_id} - {f.title} ({f.severity})\n")
            a(f"- **Control:** {f.control_id} - {CONTROL_MAP[f.control_id][2]}")
            a(f"- **Condition:** {f.condition}")
            a(f"- **Criteria:** {f.criteria}")
            a(f"- **Cause:** {f.cause}")
            a(f"- **Effect / risk:** {f.effect}")
            a(f"- **Recommendation:** {f.recommendation}")
            a(f"- **Control owner:** {f.owner} | **Due:** {f.due_date}")
            a(f"- **Follow-up status:** {f.status} - {f.retest_result}\n")
        a("## 5. Escalations\n")
        a("| Date | Ref | Control | Escalated to | Reason |")
        a("|---|---|---|---|---|")
        for e in self.escalations:
            a(f"| {e['date']} | {e['ref']} | {e['control']} | {e['escalated_to']} | {e['reason']} |")
        a("\n## 6. Judgement and ambiguity log\n")
        for x in self.ambiguity:
            a(f"- **{x['item']}:** {x['situation']} *Judgement:* {x['judgement']}")
        a("\n## 7. Memo to control partners\n")
        a("To the AML Technology, Sanctions Technology, KYC, Regulatory Reporting and FIU control owners:\n")
        a("1. Treat FCRM rule configuration as a regulated change. Keep the change gate on and block self-approval in the platform, not by policy alone.")
        a("2. Give each reference dataset, starting with the high-risk jurisdiction list, a named owner and a post-FATF-plenary update checklist.")
        a("3. Add boundary-value and variant test decks to the regression suite (exact thresholds, cross-midnight, FX, name variants) so these defects are caught before release.")
        a("4. Reconcile reportable populations to filings (STR, LCTR) every month, using case-insensitive keys.")
        a("5. Bring end-user computing tools such as the LCTR_Extract macro into the EUC inventory and change scope.\n")
        a("## 8. Workpaper index\n")
        a("- `00_risk_control_matrix.csv` - RCM with criteria and sampling approach")
        a("- `tests/baseline/*.csv`, `tests/retest/*.csv` - evidence and exceptions for every procedure")
        a("- `findings.csv`, `escalation_log.csv`, `ambiguity_judgement_log.csv`, `remediation_log.csv`")
        a("- `wires/*.xml` - ISO 20022 pacs.008 population; `legacy/*.bas` - VBA macro before and after the fix")
        a("- `fcrm_lab.db` - SQLite database (open it with DB Browser for SQLite or `sqlite3`)")
        a("- `results.json`, `checklist.md`, `self_tests.txt`")
        return "\n".join(L) + "\n"

    # ---------- orchestration
    def run(self, init_repo=False):
        t0 = time.time()
        self.banner(f"{LAB_NAME} v{VERSION}\n Backs: {POSTING}\n As-of {AS_OF} | seed {self.seed} | output -> {self.out}")
        self.phase("PHASE 1 - Planning: build simulated FCRM estate + risk & control matrix")
        self.build()
        self.phase("PHASE 2 - Fieldwork (baseline): TOD + TOE over every control")
        self.run_production()
        self.results["baseline"] = self.tester.run_all("baseline")
        self.phase("PHASE 3 - Findings, root cause and escalation")
        self.raise_findings()
        self.phase("PHASE 4 - Management remediation and finding follow-up (retest)")
        self.remediate()
        self.run_production(lookback=True)
        self.complete_overdue_reviews()
        self.results["retest"] = self.tester.run_all("retest")
        self.follow_up()
        self.phase("PHASE 5 - Quality: tester toolkit self-tests")
        self.run_self_tests()
        self.phase("PHASE 6 - Cloud readiness")
        cloud = self.detect_cloud()
        self.write_repo_kit(self.out / "repo_kit")
        if init_repo:
            here = Path(__file__).resolve().parent
            self.write_repo_kit(here)
            print(f"  README.md, .gitignore and .github/workflows/negril-lighthouse-lab.yml written to {here}")
        print(f"  Cloud environment detected: {cloud or 'none (local run)'}")
        print("  GitHub Actions workflow written: repo_kit/.github/workflows/negril-lighthouse-lab.yml")
        self.phase("PHASE 7 - Reporting and requirements checklist")
        (self.out / "engagement_report.md").write_text(self.report_md(cloud), encoding="utf-8")
        checklist = build_checklist(self, cloud)
        self.write_outputs(checklist, cloud)
        self.conn.close()
        print_checklist(checklist)
        fails = sum(1 for c in checklist if c["status"] == "FAIL")
        pend = sum(1 for c in checklist if c["status"] == "PENDING")
        print(f"\n  Workpapers: {self.out}  (engagement_report.md, findings.csv, checklist.md, results.json, tests/...)")
        print(f"  Finished in {time.time() - t0:.1f}s - checklist: {len(checklist) - fails - pend} PASS, {pend} PENDING, {fails} FAIL")
        return 1 if fails else 0


# --------------------------------------------------------------------------------------
# 8. Requirements checklist mapped to the posting
# --------------------------------------------------------------------------------------
def build_checklist(lab: Lab, cloud):
    base, rt = lab.results["baseline"], lab.results["retest"]
    areas = {r.area for r in base}
    tod = [r for r in base if r.test_type == "TOD"]
    toe = [r for r in base if r.test_type == "TOE"]
    F = lab.findings
    st = lab.stats
    evid = all((lab.out / r.evidence).exists() for r in base + rt)
    retest_f = [f for f in F if f.remediation_type == "retest"]
    items = [
        ("Core", "Execute design effectiveness testing (TOD)", f"{len(tod)} TOD procedures over {len(CONTROLS)} controls", len(tod) >= len(CONTROLS)),
        ("Core", "Execute operating effectiveness testing (TOE)", f"{len(toe)} TOE procedures; automated = 100% re-performance, manual = sample + analytics", len(toe) >= len(CONTROLS)),
        ("Core", "Key FCRM technology: transaction monitoring", "TM-01..TM-04 (LCTR, 24-hour rule, EFTR, high-risk jurisdictions)", "Transaction Monitoring" in areas),
        ("Core", "Key FCRM technology: name screening", f"NS-01 client screening + test deck, NS-02 pacs.008 payment screening", "Name Screening" in areas),
        ("Core", "Key FCRM technology: client risk rating", "CRR-01 model re-calculation (100%), CRR-02 enhanced review cycle", "Client Risk Rating" in areas),
        ("Core", "Key FCRM technology: reporting", "RPT-01 STR feed, RPT-02 LCTR completeness, RPT-03 LCTR timeliness", "Reporting" in areas),
        ("Core", "AML/ATF, Sanctions and ABAC controls", "TM/CRR/RPT/FIU (AML/ATF), NS (Sanctions), ABAC-01 (gifts & entertainment)", {"ABAC", "Name Screening", "FIU Alert Disposition"} <= areas),
        ("Req", "Comprehend written codes/macros", f"CODE-01 read {st['vba_lines_read']} VBA lines, extracted constants/operators, re-performed in Python", st["vba_lines_read"] > 0),
        ("Req", "Develop scripts to query in SQL", f"{st['sql_queries']} independent SQL queries (self-joins, CTEs, EXCEPT-style reconciliations)", st["sql_queries"] >= 50),
        ("Req", "Develop scripts to parse in Python", f"{st['xml_parsed']} ISO 20022 XML messages parsed; VBA parsed with regex; name normalisation", st["xml_parsed"] >= 40),
        ("Req", "Basic knowledge of running code in a cloud environment", f"Running in: {cloud}" if cloud else "GitHub Actions workflow generated - push the repo (or run in Azure Cloud Shell) to turn this PASS", bool(cloud)),
        ("Req", "Cloud pipeline definition (CI) written", "repo_kit/.github/workflows/negril-lighthouse-lab.yml uploads workpapers as an artifact", (lab.out / "repo_kit/.github/workflows/negril-lighthouse-lab.yml").exists()),
        ("Req", "Communicate effectively in writing", "engagement_report.md: executive summary, dashboard, findings, control-partner memo", (lab.out / "engagement_report.md").exists()),
        ("Acct", "Independently perform tasks end to end", "Planning -> fieldwork -> findings -> remediation/retest -> QA -> reporting, in one run", len(lab.phases) >= 7),
        ("Acct", "Skilled analytical research and analysis", f"{st['records_analysed']:,} records analysed; two independent methods reconciled for the 24-hour rule", st["records_analysed"] >= 5000),
        ("Acct", "Proactively identify matters for escalation", f"{len(lab.escalations)} escalations (High findings + potential sanctions matches to FIU)", len(lab.escalations) > 0),
        ("Acct", "Support follow-up of findings", f"{sum(1 for f in retest_f if f.status.startswith('Closed'))}/{len(retest_f)} retest-type findings validated; MAP items tracked to due date", bool(F) and all(f.status for f in F) and all(f.status.startswith("Closed") for f in retest_f)),
        ("Acct", "Manage ambiguity and apply judgement", f"{len(lab.ambiguity)} documented judgement calls", len(lab.ambiguity) >= 3),
        ("Acct", "Working knowledge of applicable regulatory requirements", "Every finding cites PCMLTFA/FINTRAC, SEMA/JVCFOA, CFPOA or ITGC criteria", bool(F) and all(f.criteria for f in F)),
        ("Acct", "Objective advice and recommendations to control partners", "Each finding has cause, effect, recommendation, owner and due date; memo in report section 7", bool(F) and all(f.recommendation and f.owner and f.due_date for f in F)),
        ("Acct", "Clearly document research and evidence", f"Evidence CSV for all {len(base) + len(rt)} procedures + RCM + logs", evid),
        ("Acct", "Escalate non-standard, high-risk activity", f"{len(lab.potential_matches)} potential watchlist matches referred to FIU for disposition", len(lab.potential_matches) > 0),
        ("Acct", "Develop reporting, analysis and assessments", "Results dashboard (baseline vs retest), deck detection rates, results.json", bool(lab.deck_rates)),
        ("Acct", "Prioritize workload and meet timelines", "Findings risk-ranked High/Medium/Low with 30/60/90-day due dates", bool(F) and all(f.due_date for f in F)),
        ("Nice", "IT General Controls and control testing", "ITGC-01 access (leavers, SoD), ITGC-02 change management (tickets, independence)", "ITGC - Access" in areas and "ITGC - Change" in areas),
        ("Nice", "AML/ATF, Sanctions, Audit or control-testing approach", "RCM, frequency-based sampling table, TOD/TOE, condition-criteria-cause-effect findings", (lab.out / "00_risk_control_matrix.csv").exists()),
        ("QA", "Tester toolkit is itself tested", f"{lab.self_test['run']} unit tests, {lab.self_test['failures'] + lab.self_test['errors']} failures", lab.self_test["failures"] + lab.self_test["errors"] == 0),
    ]
    out = []
    for grp, req, ev, ok in items:
        status = "PASS" if ok else ("PENDING" if req.startswith("Basic knowledge of running code") else "FAIL")
        out.append({"group": grp, "requirement": req, "evidence": ev, "status": status})
    return out


def print_checklist(cl):
    print("\n  REQUIREMENTS CHECKLIST - " + POSTING)
    print("  " + "-" * 90)
    for c in cl:
        print(f"  [{c['status']:<7}] {c['requirement']}")
        print(f"            {c['evidence']}")


def checklist_md(cl):
    sym = {"PASS": "✅ PASS", "PENDING": "⏳ PENDING", "FAIL": "❌ FAIL"}
    lines = [f"# Requirements checklist - {POSTING}\n", "| Group | Posting requirement | Evidence in this lab | Status |", "|---|---|---|---|"]
    lines += [f"| {c['group']} | {c['requirement']} | {c['evidence']} | {sym[c['status']]} |" for c in cl]
    lines.append("\nGroups: Core = job description scope, Req = job requirements, Acct = key accountabilities, Nice = nice-to-have, QA = lab quality.")
    return "\n".join(lines) + "\n"


# --------------------------------------------------------------------------------------
# 9. Unit tests for the tester toolkit
# --------------------------------------------------------------------------------------
class ToolkitTests(unittest.TestCase):
    def test_jaro_winkler_known_value(self):
        self.assertAlmostEqual(jaro_winkler("martha", "marhta"), 0.9611, places=3)
        self.assertEqual(jaro_winkler("abc", "abc"), 1.0)

    def test_fold_handles_diacritics_and_translit(self):
        self.assertIn("annika brandt soreide", tester_keys("Ánnika Søreide-Brandt"))

    def test_reorder_and_punctuation(self):
        self.assertGreaterEqual(tester_score("VOLKHOV, Dimitri", "Dimitri Volkhov"), 0.99)
        self.assertGreaterEqual(tester_score("Khalid Al-Rashidi", "Khalid Alrashidi"), 0.99)

    def test_unrelated_names_do_not_match(self):
        self.assertLess(tester_score("Grace Campbell", "Dimitri Volkhov"), TESTER_MATCH_THRESHOLD)

    def test_tester_detects_entire_test_deck(self):
        watch = [(w, [n] + a) for w, n, _, a, _ in WATCHLIST]
        deck = build_test_deck([(w, n) for w, n, *_ in WATCHLIST])
        self.assertEqual(len(deck), 6 * len(WATCHLIST))
        for variant, wl_id, _ in deck:
            self.assertIn(wl_id, {h[0] for h in tester_screen(variant, watch)}, variant)

    def test_rolling_window_catches_cross_midnight(self):
        rows = [("X", dt.datetime(2026, 10, 14, 22, 30), 4900.0), ("X", dt.datetime(2026, 10, 15, 1, 15), 5300.0),
                ("Y", dt.datetime(2026, 10, 14, 9, 0), 6000.0), ("Y", dt.datetime(2026, 10, 15, 9, 0), 6000.0)]
        self.assertEqual(rolling_24h_customers(rows, 10000), {"X"})

    def test_vba_parser(self):
        info = parse_vba_macro(LEGACY_MACRO)
        self.assertEqual(info["consts"]["LCTR_THRESHOLD"], 10000.0)
        self.assertEqual(info["comparisons"][0]["op"], ">")
        self.assertEqual(info["sheet"], "CashLog")

    def test_macro_translation_boundary(self):
        self.assertNotIn(10000.0, macro_flags([10000.0], 10000, ">"))
        self.assertIn(10000.0, macro_flags([10000.0], 10000, ">="))

    def test_pacs008_round_trip(self):
        x = build_pacs008("M1", 1234.5, "USD", "A & B Ltd", "Golden Reef Trading FZE", "AE", "2026-10-01T10:00:00")
        p = parse_pacs008(x)
        self.assertEqual((p["dbtr"], p["cdtr"], p["amount"], p["ccy"]), ("A & B Ltd", "Golden Reef Trading FZE", 1234.5, "USD"))

    def test_sample_sizes(self):
        self.assertEqual(sample_size_for("Manual", "Daily"), 25)
        self.assertEqual(sample_size_for("Manual", "Quarterly"), 2)
        self.assertEqual(sample_size_for("Automated", "Continuous"), 1)


# --------------------------------------------------------------------------------------
# 10. Repo kit (README + GitHub Actions) written by the lab
# --------------------------------------------------------------------------------------
WORKFLOW_YML = """name: Negril Lighthouse FCRM Lab
on:
  push:
  workflow_dispatch:
jobs:
  run-lab:
    runs-on: ubuntu-latest
    steps:
      - uses: actions/checkout@v4
      - uses: actions/setup-python@v5
        with:
          python-version: "3.12"
      - name: Run the lab in the cloud
        run: python negril_lighthouse_fcrm_lab.py --out workpapers
      - name: Publish workpapers
        if: always()
        uses: actions/upload-artifact@v4
        with:
          name: negril-lighthouse-workpapers
          path: workpapers/
"""

README_MD = """# Negril Lighthouse FCRM Control Testing Lab

[![Lab run](https://github.com/jamierowe15/negril-lighthouse-fcrm-lab/actions/workflows/negril-lighthouse-lab.yml/badge.svg)](https://github.com/jamierowe15/negril-lighthouse-fcrm-lab/actions/workflows/negril-lighthouse-lab.yml)
![Python](https://img.shields.io/badge/python-3.8%2B-blue)
![Dependencies](https://img.shields.io/badge/dependencies-none-brightgreen)
![License](https://img.shields.io/badge/license-MIT-lightgrey)

A single, self-executing Python lab that simulates an **independent second-line-of-defence (2LoD) testing engagement**
over **Financial Crime Risk Management (FCRM) technology controls**: AML/ATF transaction monitoring, sanctions name
and payment screening, client risk rating, regulatory reporting, FIU alert disposition, ABAC and IT General Controls.

It's named after the Negril Lighthouse in Jamaica. Monitoring and screening controls are a bank's lighthouse: if the light
goes out, nobody notices until something runs aground. This lab checks that the light is on.

## Quick start
```powershell
# Windows PowerShell / WSL / macOS / Linux - Python 3.8+, standard library only
python negril_lighthouse_fcrm_lab.py
```
It runs in about one second, prints every test result, and writes a full set of workpapers to `negril_workpapers/`.
It also runs in the cloud on every push through **GitHub Actions**. Open the **Actions** tab and download the
`negril-lighthouse-workpapers` artifact.

## The engagement, end to end
| Phase | What happens |
|---|---|
| 1. Planning | Builds a simulated FCRM estate in SQLite: 423 clients, 6,000+ transactions, a fictional watchlist, 40 ISO 20022 `pacs.008` payments, users and entitlements, a change log, a gifts & entertainment register and a legacy Excel VBA macro. Writes the risk & control matrix. |
| 2. Fieldwork | A **Test of Design** and a **Test of Operating Effectiveness** for each of 16 controls. Automated controls are re-performed over 100% of the population; manual controls are sampled using a frequency-based table, plus full-population analytics. |
| 3. Findings | Each finding is written up as condition, criteria, cause, effect and recommendation, with an owner, a severity and a due date. High findings and potential sanctions matches are escalated, and judgement calls are logged. |
| 4. Follow-up | Management remediation goes through approved change tickets, and every affected control is retested. Findings are closed as validated or tracked on a management action plan. |
| 5. QA | Unit tests check the tester's own toolkit (Jaro-Winkler, name normalisation, rolling 24-hour window, VBA and XML parsers). |
| 6. Cloud | Detects GitHub Actions or Azure Cloud Shell; the CI workflow publishes the workpapers as an artifact. |
| 7. Reporting | Engagement report, results dashboard, memo to control partners and a requirements checklist. |

## Controls tested
| ID | Area | Control | Criteria (modelled on) |
|---|---|---|---|
| TM-01 | Transaction monitoring | Large cash of CAD 10,000+ flagged for LCTR | PCMLTFR / FINTRAC LCTR |
| TM-02 | Transaction monitoring | 24-hour rule: rolling-window cash aggregation | PCMLTFR 24-hour rule |
| TM-03 | Transaction monitoring | International EFTs of CAD 10,000+ after FX conversion | FINTRAC EFTR |
| TM-04 | Transaction monitoring | Flows to/from FATF call-for-action jurisdictions | FATF / ministerial directives |
| NS-01 | Sanctions screening | Client fuzzy name screening + 90-record test deck | SEMA, JVCFOA |
| NS-02 | Sanctions screening | ISO 20022 payment screening (debtor and creditor) | SEMA, JVCFOA |
| CRR-01 | Client risk rating | Risk model incl. PEP override, re-calculated for 100% of clients | PCMLTFR risk assessment |
| CRR-02 | Client risk rating | 12-month enhanced review for high-risk clients | PCMLTFR enhanced measures |
| RPT-01 | Reporting | Every escalated case reaches the STR queue | PCMLTFA s.7 |
| RPT-02 / 03 | Reporting | LCTR completeness and 15-day timeliness | FINTRAC LCTR |
| FIU-01 | FIU | Rationale, four-eyes review and 30-day SLA on alert dispositions | FIU procedure |
| ABAC-01 | ABAC | Pre-approval of gifts & entertainment and anything to public officials | CFPOA |
| ITGC-01 | ITGC - access | Leaver access removal and edit/approve segregation | ITGC standard |
| ITGC-02 | ITGC - change | Approved, independent ticket before any rule change | ITGC standard |
| CODE-01 | End-user computing | Legacy VBA macro read, parsed and re-performed in Python | LCTR |

## What the lab finds
The simulated platform has realistic defects seeded in it. The baseline test run raises **16 findings (9 High)**, for example:
- A large-cash rule that misses deposits of **exactly** CAD 10,000. It traces back to an **unapproved configuration change**.
- A 24-hour rule that groups by calendar day, so structuring split across midnight gets through.
- Foreign-currency EFTs compared to the threshold without converting to CAD.
- Screening switched to exact match by a **self-approved** change, catching only 16.7% of the test deck (100% after the fix).
- Payment screening that ignores the creditor, letting a payment to a listed entity through.

After remediation and retest, **14 findings close as validated**. Two stay open on management action plans, because
historical late filings and missed approvals can't be undone.

## Workpapers produced
```
negril_workpapers/
  engagement_report.md          executive summary, dashboard, findings, escalations, control-partner memo
  checklist.md                  requirement -> evidence -> status
  00_risk_control_matrix.csv    controls, risks, criteria, sampling approach
  findings.csv  escalation_log.csv  ambiguity_judgement_log.csv  remediation_log.csv
  tests/baseline/*.csv  tests/retest/*.csv     evidence and exceptions for every procedure
  wires/*.xml                   ISO 20022 pacs.008 population
  legacy/*.bas                  VBA macro before and after the fix
  fcrm_lab.db                   SQLite database - query it yourself
  results.json  self_tests.txt
```

## Options
```
python negril_lighthouse_fcrm_lab.py --out my_folder   # choose the workpaper folder
python negril_lighthouse_fcrm_lab.py --seed 7          # different simulated data
python negril_lighthouse_fcrm_lab.py --init-repo       # write README, .gitignore and the CI workflow
```

## Skills demonstrated
**SQL:** self-joins for rolling windows, CTEs for FX conversion, population-to-report reconciliations |
**Python:** XML and VBA parsing, fuzzy matching, analytics, unittest |
**Control testing:** TOD/TOE, sampling, re-performance, root cause, finding follow-up |
**AML/ATF:** LCTR, EFTR, 24-hour rule, STR |
**Sanctions:** screening and test-deck design |
**ABAC** | **ITGC:** access, SoD, change management |
**Cloud:** GitHub Actions

## Author
**Jamie Rowe** - [github.com/jamierowe15](https://github.com/jamierowe15)

> All data, names and watchlist entries are fictional. Thresholds are modelled on Canadian rules for learning only.
> This project is not affiliated with any financial institution or regulator.
"""

MIT_LICENSE = """MIT License

Copyright (c) 2026 Jamie Rowe

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
"""


def main(argv=None):
    ap = argparse.ArgumentParser(description=LAB_NAME)
    ap.add_argument("--out", default="negril_workpapers", help="output folder for workpapers (default: negril_workpapers)")
    ap.add_argument("--seed", type=int, default=2026, help="random seed for the simulated data (default: 2026)")
    ap.add_argument("--init-repo", action="store_true", help="also write README.md, .gitignore and the GitHub Actions workflow next to this script")
    args = ap.parse_args(argv)
    return Lab(Path(args.out).resolve(), args.seed).run(init_repo=args.init_repo)


if __name__ == "__main__":
    sys.exit(main())
