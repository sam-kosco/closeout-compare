#!/usr/bin/env python3
"""
Closeout <-> Debrief Reconciliation
===================================
Foxtrot Aviation Services

When a Commercial Closeout 2.0 webhook (JotForm 222916060752150) is received,
this module extracts the tails and services from the closeout and reconciles
them against the per-program Debrief workbooks
(SharePoint: DataHub > Power Flows > Debriefs > [Program] Debriefs.xlsx).

It checks BOTH directions for the closeout's date + location:
  * every debrief tail/service is reflected in the closeout, and
  * every closeout tail/service is reflected in the debriefs.

Any discrepancies are collected and, if present, an email is drafted via the
Claude API summarizing them.

------------------------------------------------------------------------------
CONFIG FLAGS  (the three decisions you can flip in one line each)
------------------------------------------------------------------------------
"""

import os
import re
import json
import datetime
from collections import defaultdict
import io
import time

from openpyxl import load_workbook

import work_order  # nightly work-order parse + missed/unnecessary/off/invalid checks

# ----- CONFIG -----------------------------------------------------------------

# (1) At CVG a closeout carries both PSA (field 27) and Envoy (field 45) aircraft.
#     True  -> route each fleet to its own debrief sheet and reconcile both.
#     False -> reconcile only the single primary program for the location.
ROUTE_MULTI_PROGRAM = True

# (2) Comparison strictness.
#     False -> tail + services: flag missing/extra tails AND service mismatches.
#     True  -> tail-level only: flag only missing/extra tails, ignore services.
TAIL_LEVEL_ONLY = False

# (3) Locations that must NOT be processed (skip the whole run if matched).
#     STL AD HOC is a distinct location string from STL; STL (GoJet) IS processed.
#     IAH was previously skipped; it is now reconciled via the Mesa debrief
#     workbook off field 298.
SKIP_LOCATIONS = {"DFW", "STL AD HOC"}

# ----- DEBRIEF SOURCE ---------------------------------------------------------
# DEBRIEF_SOURCE = "graph"  -> download workbooks from SharePoint via Microsoft
#                              Graph (production).
# DEBRIEF_SOURCE = "local"  -> read from local file paths (testing / mirrors).
DEBRIEF_SOURCE = os.environ.get("DEBRIEF_SOURCE", "graph")

# Local file paths (used when DEBRIEF_SOURCE == "local"). Overridable via env.
DEBRIEF_PATHS = {
    "GoJet": os.environ.get("GOJET_DEBRIEF",  "/mnt/user-data/uploads/GoJet_Debriefs.xlsx"),
    "PSA":   os.environ.get("PSA_DEBRIEF",    "/mnt/user-data/uploads/PSA_Debriefs.xlsx"),
    "Envoy": os.environ.get("ENVOY_DEBRIEF",  "/mnt/user-data/uploads/Envoy_Debriefs.xlsx"),
    "Mesa":  os.environ.get("MESA_DEBRIEF",   "/mnt/user-data/uploads/Mesa_Debriefs.xlsx"),
    "Ultra": os.environ.get("ULTRA_DEBRIEF",  "/mnt/user-data/uploads/Ultra_Debriefs.xlsx"),
    "Breeze": os.environ.get("BREEZE_DEBRIEF", "/mnt/user-data/uploads/Breeze_Debriefs.xlsx"),
    "JSX":   os.environ.get("JSX_DEBRIEF",    "/mnt/user-data/uploads/JSX_Debriefs.xlsx"),
    # DFW Envoy + Regional share the Envoy workbook's "DFW" sheet (see
    # DEBRIEF_ROW_FILTER); Frontier is its own workbook.
    "DFW_Envoy":    os.environ.get("ENVOY_DEBRIEF", "/mnt/user-data/uploads/Envoy_Debriefs.xlsx"),
    "DFW_Regional": os.environ.get("ENVOY_DEBRIEF", "/mnt/user-data/uploads/Envoy_Debriefs.xlsx"),
    "Frontier": os.environ.get("FRONTIER_DEBRIEF", "/mnt/user-data/uploads/Frontier_Debriefs.xlsx"),
    # DFW widebody turns (Sam, 2026-09-28) — own workbook, one row per turn.
    "Widebody": os.environ.get("WIDEBODY_DEBRIEF", "/mnt/user-data/uploads/Widebody_Debriefs.xlsx"),
    # DFW Ultra, split Cabin/Widebody (Sam, 2026-12-11): the Ultra "Input" sheet's
    # DFW rows mix the Cabin team's Mainline RON / Ultra Cleaning with the Widebody
    # team's AA Disinsection. Each team now files its own closeout, so DFW_Ultra is
    # the Cabin slice (Service != AA Disinsection, see DEBRIEF_ROW_FILTER).
    "DFW_Ultra": os.environ.get("ULTRA_DEBRIEF", "/mnt/user-data/uploads/Ultra_Debriefs.xlsx"),
    "DFW_AADisinsection": os.environ.get("ULTRA_DEBRIEF", "/mnt/user-data/uploads/Ultra_Debriefs.xlsx"),
}

# SharePoint file paths (used when DEBRIEF_SOURCE == "graph"), relative to the
# root of the DataHub Shared Documents drive.
DEBRIEF_SP_PATHS = {
    "PSA":   "Power Flows/Debriefs/PSA Debriefs.xlsx",
    "Envoy": "Power Flows/Debriefs/Envoy Debriefs.xlsx",
    "GoJet": "Power Flows/Debriefs/GoJet Debriefs.xlsx",
    "Mesa":  "Power Flows/Debriefs/Mesa Debriefs.xlsx",
    "Ultra": "Power Flows/Debriefs/Ultra Debriefs.xlsx",
    "Breeze": "Power Flows/Debriefs/Breeze Debriefs.xlsx",
    "JSX":   "Power Flows/Debriefs/JSX Debriefs.xlsx",
    "DFW_Envoy":    "Power Flows/Debriefs/Envoy Debriefs.xlsx",
    "DFW_Regional": "Power Flows/Debriefs/Envoy Debriefs.xlsx",
    "Frontier": "Power Flows/Debriefs/Frontier Debriefs.xlsx",
    "Widebody": "Power Flows/Debriefs/Widebody Debriefs.xlsx",
    "DFW_Ultra": "Power Flows/Debriefs/Ultra Debriefs.xlsx",
    "DFW_AADisinsection": "Power Flows/Debriefs/Ultra Debriefs.xlsx",
}

# Microsoft Graph / Entra credentials. Same Foxtrot Report Automation app used by
# the compliance trackers. Secret comes from the environment, never hard-coded.
GRAPH_TENANT_ID = os.environ.get("TENANT_ID", "ede0c57f-549f-4a90-9f8c-7ea130346f95")
GRAPH_CLIENT_ID = os.environ.get("CLIENT_ID", "58191600-ab56-4141-bff6-806805fcbff4")
GRAPH_CLIENT_SECRET = os.environ.get("CLIENT_SECRET", "")
GRAPH_DRIVE_ID = os.environ.get(
    "DRIVE_ID", "b!_bzXaIx86kOufgJN3ih-BaDIDthKYuxJkJtLi1Bm5irGjCEnK-VHSpBRRm3_SDKU")

# Real-time race mitigation. Debriefs are completed during the shift and the
# closeout is submitted at end of shift, so overlap is not expected; retries are
# kept as a small safety net against transient Graph hiccups.
GRAPH_FETCH_RETRIES = int(os.environ.get("GRAPH_FETCH_RETRIES", "3"))
GRAPH_FETCH_DELAY_SEC = int(os.environ.get("GRAPH_FETCH_DELAY_SEC", "20"))

DEBRIEF_SHEETS = {"GoJet": "Input", "PSA": "Debriefs", "Envoy": "Envoy General",
                  "Mesa": "Debriefs", "Ultra": "Input", "Breeze": "Input",
                  "JSX": "Sheet1",
                  "DFW_Envoy": "DFW", "DFW_Regional": "DFW", "Frontier": "Sheet2",
                  "Widebody": "Sheet1", "DFW_Ultra": "Input",
                  "DFW_AADisinsection": "Input"}

# Per-fleet column layout of each debrief sheet, by 0-based column index — or
# by HEADER NAME (a str), resolved against the sheet's header row each run.
# Most workbooks are Date/Name/Location/Tail at cols 0-3, but some diverge:
#   * Mesa is read BY HEADER (2026-10-19): a Location column was inserted as
#     column C for the IAD launch, and the fixed index read it as the tail.
#     Rows from before the column existed are blank and count as IAH
#     (`blank_location`).
#   * Ultra ("Input" sheet) is Date/Tail/Name/Location — tail at col 1, location
#     at col 3. Its service is a single value in the "Service" column (see
#     DEBRIEF_VALUE_SERVICE), not a set of yes/no service-code columns.
#   * Breeze ("Input" sheet) is Date/Tail/Aircraft Type/Location/Name — tail at
#     col 1, location at col 3 — then two 1/0 service columns "Breeze RON" and
#     "Breeze Ultra" (numeric, see NUMERIC_SERVICE_FLEETS / DEBRIEF_COL_MAP).
#   * JSX ("Sheet1") is Tail/Plane Type/Service Location/Date/Technician — tail at
#     col 0, location at col 2, DATE AT COL 3 (not 0) — then five 1/0 service
#     columns RON/Interior Detail/Exterior Detail/Carpet Extraction/Biohazard.
#   * DFW_Envoy / DFW_Regional share the Envoy workbook "DFW" sheet: Date/Name/
#     Tail/Envoy Aircraft/Regional Carrier/IHC/RRON/ED1/ED2 — tail at col 2, NO
#     location column (every row is DFW). The two fleets are split by a row filter
#     on the Envoy Aircraft / Regional Carrier columns (see DEBRIEF_ROW_FILTER).
#   * Frontier ("Sheet2") is Date/Name/Location/Tail Number/Aircraft Type and
#     Service — tail at col 3, location at col 2; service is the single value in
#     the "Aircraft Type and Service" column (see DEBRIEF_VALUE_SERVICE).
# location = None means the workbook has no Location column (no location filter).
DEBRIEF_LAYOUT = {
    "GoJet": {"date": 0, "location": 2,    "tail": 3},
    "PSA":   {"date": 0, "location": 2,    "tail": 3},
    "Envoy": {"date": 0, "location": 2,    "tail": 3},
    "Mesa":  {"date": "Date", "location": "Location", "tail": "Tail Number",
              "blank_location": "IAH"},
    "Ultra": {"date": 0, "location": 3,    "tail": 1},
    "Breeze": {"date": 0, "location": 3,   "tail": 1},
    "JSX":   {"date": 3, "location": 2,    "tail": 0},
    "DFW_Envoy":    {"date": 0, "location": None, "tail": 2},
    "DFW_Regional": {"date": 0, "location": None, "tail": 2},
    "Frontier":     {"date": 0, "location": 2,    "tail": 3},
    # Widebody Sheet1: Date/Name/Tail Number/Location/Customer/Widebody/...
    "Widebody":     {"date": 0, "location": 3,    "tail": 2},
    # DFW_Ultra / DFW_AADisinsection: same "Input" sheet/columns as Ultra
    # (Date/Tail/Name/Location), split by the Service value in DEBRIEF_ROW_FILTER.
    "DFW_Ultra":           {"date": 0, "location": 3, "tail": 1},
    "DFW_AADisinsection":  {"date": 0, "location": 3, "tail": 1},
}

# Some debrief fleets share a sheet and are told apart by a COLUMN VALUE, not by
# the location column. Maps debrief-fleet -> (column header, predicate); only rows
# where predicate(cell) is True are kept. Envoy vs Regional both live in the DFW
# sheet: an Envoy-mainline row has "Envoy Aircraft" = Yes; a regional row names a
# carrier ("Skywest"/"PSA"/…) in "Regional Carrier".
def _is_regional_carrier(v):
    """True if a 'Regional Carrier' cell names an actual carrier (not blank/N/A/
    0/No/False)."""
    s = str(v or "").strip().lower()
    return s not in ("", "n/a", "0", "none", "no", "false")

DEBRIEF_ROW_FILTER = {
    "DFW_Envoy":    ("Envoy Aircraft", lambda v: str(v or "").strip().lower().startswith("yes")),
    "DFW_Regional": ("Regional Carrier", _is_regional_carrier),
    # DFW Ultra is split by the Service value: the Cabin closeout (DFW_Ultra) owns
    # everything except AA Disinsection; the Widebody closeout owns AA Disinsection
    # (DFW_AADisinsection, added with the widebody reconciliation). Keeping each to
    # its own slice stops a team's rows reading as "missing" on the other's form.
    "DFW_Ultra":    ("Service", lambda v: str(v or "").strip().lower() != "aa disinsection"),
    "DFW_AADisinsection": ("Service", lambda v: str(v or "").strip().lower() == "aa disinsection"),
}

# Some fleets read a DIFFERENT debrief sheet at particular locations. Maps
# (closeout-fleet, LOCATION) -> the debrief-fleet key used to load/compare. At DFW
# the Envoy and Regional closeout arrays reconcile against the Envoy workbook's DFW
# sheet, not the normal "Envoy General" sheet. The report/Program label keeps the
# original closeout-fleet name (Envoy/Regional); only the debrief source changes.
FLEET_LOCATION_OVERRIDE = {
    ("Envoy",    "DFW"): "DFW_Envoy",
    ("Regional", "DFW"): "DFW_Regional",
    # DFW Ultra closeout (the Cabin team's AA Cleans) reconciles against the Ultra
    # debrief minus the Widebody team's AA Disinsection rows. Program label stays
    # "Ultra"; only the debrief slice changes.
    ("Ultra",    "DFW"): "DFW_Ultra",
    # DFW AA Disinsection (Widebody form) reconciles against only the AA
    # Disinsection rows of that same Ultra debrief.
    ("AA Disinsection", "DFW"): "DFW_AADisinsection",
}

# Fleets reconciled at tail level only (services ignored) regardless of the
# global TAIL_LEVEL_ONLY flag. Ultra used to be here (it now compares its
# value-service, see DEBRIEF_VALUE_SERVICE). Widebody is a single-service
# fleet — every row IS a widebody turn — so presence is the whole compare.
TAIL_LEVEL_FLEETS = {"Widebody", "AA Disinsection"}

# Fleets whose debrief service columns hold numeric 1/0 (or booleans) rather than
# "Yes"/"No" strings. Breeze ("Breeze RON"/"Breeze Ultra") and JSX (RON/Interior
# Detail/Exterior Detail/Carpet Extraction/Biohazard) both use 1 = performed,
# 0 = not. See _service_cell_on. Other fleets keep the strict Yes-string reading
# (unaffected), so this can't silently flip an existing fleet's service on from a
# stray number.
NUMERIC_SERVICE_FLEETS = {"Breeze", "JSX"}

# Canonical closeout service codes that the debrief has no column for and so
# cannot be verified. A matched tail whose closeout service is one of these is
# reconciled at tail level (missing-tail checks still apply) but its services are
# NOT compared, avoiding a guaranteed false "service mismatch". Breeze "Other" is
# the first: the Breeze debrief only records "Breeze RON"/"Breeze Ultra".
SERVICE_EXEMPT_CLOSEOUT_CODES = {"Other"}

# Envoy DFW debriefs are explicitly ignored (separate 'DFW' sheet AND DFW rows
# inside 'Envoy General' are both excluded).
ENVOY_IGNORE_LOCATIONS = {"DFW"}

# Email config — the drafted body is generic (no named addressee); these populate
# the to/from envelope. Overridable via EMAIL_TO env (comma-separated).
EMAIL_FROM = os.environ.get("EMAIL_FROM", "foxtrot.automation@foxtrotaviation.com")
EMAIL_TO   = [e.strip() for e in os.environ.get(
    "EMAIL_TO", "clara.lana@foxtrotaviation.com,maren.pinpin@foxtrotaviation.com").split(",") if e.strip()]
CLAUDE_MODEL = "claude-opus-4-7"
ANTHROPIC_API_KEY = os.environ.get("ANTHROPIC_API_KEY", "")

# Discrepancy emails are DETERMINISTIC by default (build_discrepancy_email_
# deterministic) — no API cost and no external dependency on the critical path.
# The reconciler already knows every discrepancy precisely, so drafting the email
# needs no model judgment. Set USE_AI_DISCREPANCY_EMAIL=true to instead draft the
# narrative via the Claude API (the deterministic builder still serves as the
# fallback if that call fails). ANTHROPIC_API_KEY is only needed when this is on.
USE_AI_DISCREPANCY_EMAIL = os.environ.get(
    "USE_AI_DISCREPANCY_EMAIL", "false").lower() == "true"

# IAH dispatch email — a separate per-closeout email that mirrors the existing
# nightly IAH dispatch David Blatt sends. Sent in addition to the reconciliation
# email whenever location == IAH. All three values are overridable via env so the
# sender/recipients can be rotated without code changes.
IAH_DISPATCH_SENDER_NAME  = os.environ.get("IAH_DISPATCH_SENDER_NAME",  "Renel Anthony")
IAH_DISPATCH_SENDER_EMAIL = os.environ.get("IAH_DISPATCH_SENDER_EMAIL", "renel.anthony@foxtrotaviation.com")
IAH_DISPATCH_RECIPIENTS   = [e.strip() for e in os.environ.get(
    "IAH_DISPATCH_RECIPIENTS",
    "samuel.kosco@foxtrotaviation.com,maren.pinpin@foxtrotaviation.com,david.blatt@foxtrotaviation.com,renel.anthony@foxtrotaviation.com,robert.murillo@foxtrotaviation.com,heidi.cromer@foxtrotaviation.com,daniel.digiambattista@foxtrotaviation.com,anthony.pentz@foxtrotaviation.com,clara.lana@foxtrotaviation.com,chris.stump@foxtrotaviation.com,nicholas.thomas@foxtrotaviation.com,jessica.clapper@foxtrotaviation.com,russell.dozier@rjet.com,eric.nation@mesa-air.com,andy.jamison@united.com").split(",") if e.strip()]

# IAH dispatch is once-per-day: the first IAH closeout for a given date (field 4)
# sends the dispatch email; later closeouts for that same date are resubmissions
# (edited values) and must NOT re-send the dispatch — but the reconciliation
# ("comparison") email still runs on every submission. We remember which dates
# already triggered a dispatch in a small JSON file on the DataHub drive, so the
# memory survives across GitHub Actions runs. A bounded recent-date history (not
# just the single latest date) keeps this correct even if submissions arrive out
# of order or span multiple days.
IAH_DISPATCH_STATE_PATH = os.environ.get(
    "IAH_DISPATCH_STATE_PATH",
    "Power Flows/Commercial Closeout/iah_dispatch_state.json")
IAH_DISPATCH_STATE_KEEP = int(os.environ.get("IAH_DISPATCH_STATE_KEEP", "60"))

# Closeout-submission heartbeat for the daily monitor (Foxtrot-Aviation-Services/
# core, jobs/monitor.py). EVERY reconciled closeout stamps its location's
# last-submission time and service date into this Data Hub sidecar (Sam,
# 2026-10-01 — it used to be named-key closeouts only, which left the ten
# general-form stations unwatchable); the monitor reads it and flags any watched
# location that has gone quiet. This drive is the DataHub Shared Documents drive
# — the same one the monitor reads — so the path resolves identically on both
# sides. Best-effort: a write failure here never fails the reconciliation run.
CLOSEOUT_SUBMISSIONS_PATH = os.environ.get(
    "CLOSEOUT_SUBMISSIONS_PATH", "Monitoring/closeout_submissions.json")

# Discrepancy records → Power Automate. For every discrepancy found during
# reconciliation, a JSON packet is POSTed as its own HTTP request to a Power
# Automate "When an HTTP request is received" flow, which appends a row to a
# compliance Excel table so analysts can mark the outcome. This mirrors the
# "PSA Tail Add" flow on the compliance tracker (one POST per item → one Add a
# row). The trigger URL carries its own SAS-style signature; store it as a
# GitHub secret / workflow env var rather than committing it. When unset,
# posting is skipped but the records are still logged to the Actions console.
DISCREPANCY_WEBHOOK_URL = os.environ.get("DISCREPANCY_WEBHOOK_URL", "")

# ----- SERVICE VOCABULARY NORMALIZATION --------------------------------------
# Both systems get mapped to a single canonical code set so they can be compared.
# Canonical codes: I, Ex, CC, DSC, CE, ED1, ED2, ED3, ED4, IHC, RON, LAV,
#                  plus Mesa-specific: EC, ED, FCD, ESS, Flight Deck.
# (Mesa uses EC/ED distinct from Ex/ED1-4 because the JotForm field 298 multi-
# select exposes the Mesa abbreviations directly. Reconciliation is per-fleet so
# the separate codes never compare across fleets.)

# Closeout 'Service Performed' tokens -> canonical
CLOSEOUT_TOKEN_MAP = {
    "I": "I", "INT": "I", "INTERIOR": "I",
    "EX": "Ex", "E": "Ex", "EXTERIOR": "Ex",
    "CC": "CC",
    "DSC": "DSC",
    "CE": "CE",
    "ED1": "ED1", "ED2": "ED2", "ED3": "ED3", "ED4": "ED4",
    "IHC": "IHC",
    "RON": "RON",
    "RRON": "RRON",   # DFW regional-carrier RON (own column in DFW_Debriefs)
    "LAV": "LAV",
    # Mesa (IAH) field 298 abbreviations
    "EC": "EC",
    "ED": "ED",
    "FCD": "FCD",
    "ESS": "ESS",
    "FLIGHT DECK": "Flight Deck",
}

# Debrief column header -> canonical (only service columns; cols 0-3 are
# Date/Name/Location/Tail and the last is Sub ID — except the Mesa workbook,
# which has no Location column so Tail sits at col 2).
DEBRIEF_COL_MAP = {
    "Interior Clean (I)": "I",
    "Exterior Clean (E)": "Ex",
    "Cockpit Cleaning (CC)": "CC",
    "Deep Seat Clean (DSC)": "DSC",
    "Carpet Extraction (CE)": "CE",
    "Exterior Detail (ED1)": "ED1",
    "Exterior Detail (ED2)": "ED2",
    "Exterior Detail (ED3)": "ED3",
    "Exterior Detail (ED4)": "ED4",
    "Exterior Detail #1 (ED1)": "ED1",
    "Exterior Detail #2 (ED2)": "ED2",
    "Lav Tank Pressure Washing": "LAV",
    "Interior Heavy Clean (IHC)": "IHC",
    "RON Clean (RON)": "RON",
    # GoJet "Input" sheet uses bare service-code column headers (IHC, RON, ED1,
    # ED2, CE) rather than the long parenthesized PSA/Envoy form.
    "IHC": "IHC",
    "RON": "RON",
    "RRON": "RRON",   # DFW "DFW_Debriefs" table regional-RON column
    "ED1": "ED1",
    "ED2": "ED2",
    "CE": "CE",
    # Mesa-specific columns
    "Exterior Clean (EC)": "EC",
    "Exterior Detail (ED)": "ED",
    "Fleet Campaign Decal (FCD)": "FCD",
    "Disinfection (ESS)": "ESS",
    "Detailed Flight Deck Clean (Flight Deck)": "Flight Deck",
    # Breeze "Input" sheet: two numeric 1/0 service columns (see
    # NUMERIC_SERVICE_FLEETS). Reconciled per-fleet, so reusing the "RON"
    # canonical code (also used by PSA/Envoy/GoJet) is safe — Breeze only ever
    # compares against the Breeze debrief.
    "Breeze RON": "RON",
    "Breeze Ultra": "Ultra",
    # JSX "Sheet1": five numeric 1/0 service columns (see NUMERIC_SERVICE_FLEETS).
    # "RON" reuses the shared canonical code above; the other four use full-label
    # canonical codes that match _canon_jsx_service on the closeout side. Per-fleet,
    # so no cross-fleet collision.
    "Interior Detail": "Interior Detail",
    "Exterior Detail": "Exterior Detail",
    "Carpet Extraction": "Carpet Extraction",
    "Biohazard": "Biohazard",
}


def _canon_closeout_service(raw_service_string):
    """A closeout 'Service Performed' value -> set of canonical codes.

    Handles three shapes:
      * newline-delimited PSA/Envoy tokens: "I\\nEx\\nCC\\nDSC\\nCE"
      * bare "RON"
      * GoJet language with code in parens:
            "Gojet CLN-02 (IHC)\\nGojet CLN-06 (ED1)\\nGojet CLN-04 (CE)"
    """
    codes = set()
    if not raw_service_string:
        return codes
    for line in str(raw_service_string).replace("\r", "").split("\n"):
        line = line.strip()
        if not line:
            continue
        # GoJet: prefer the code inside parentheses if present
        paren = re.search(r"\(([^)]+)\)", line)
        token = paren.group(1) if paren else line
        key = token.strip().upper()
        if key in CLOSEOUT_TOKEN_MAP:
            codes.add(CLOSEOUT_TOKEN_MAP[key])
    return codes


# Ultra is a "value-service" fleet: rather than a set of yes/no service columns,
# a single value names the service performed. The value appears on the closeout
# (the ultra row's "Ultra" or "Service(s)" key) and in the Ultra debrief's
# "Service" column, so both sides normalize through _canon_ultra_service and
# compare directly. The DFW Ultra closeout says "Ultra Clean"/"Shroud Clean"
# while the debrief writes "Ultra Cleaning"/"Shroud Cleaning" — both fold to the
# same canonical code here. Unknown values are kept as-is (whitespace-collapsed)
# so they still surface as a mismatch rather than vanish.
ULTRA_SERVICE_MAP = {
    "WIDEBODY ULTRA":   "Widebody Ultra",
    "NARROWBODY ULTRA": "Narrowbody Ultra",
    "WIDEBODY":         "Widebody Ultra",
    "NARROWBODY":       "Narrowbody Ultra",
    # DFW Ultra vocabulary (closeout "… Clean" vs debrief "… Cleaning")
    "ULTRA CLEANING":   "Ultra",
    "ULTRA CLEAN":      "Ultra",
    "SHROUD CLEANING":  "Shroud",
    "SHROUD CLEAN":     "Shroud",
    # DFW Mainline RON (Sam, 2026-09-22): new AA mainline service, on the
    # closeout as "American Mainline RON" (field 7), on the Ultra debrief's
    # Service column as "Mainline RON" — both fold to one label so a
    # matched night doesn't read as a service mismatch.
    "MAINLINE RON":          "Mainline RON",
    "AMERICAN MAINLINE RON": "Mainline RON",
}


# "Security Search" is a per-tail MODIFIER the DFW closeout appends as a second
# line ("American Mainline RON\nSecurity Search"); the Ultra debrief records it in
# its own "Security Search" column, NOT in the Service value. It is not a service,
# so dropping it lets the real service ("Mainline RON"/"Ultra") still match the
# debrief instead of reading as a mismatch on every DFW night.
_ULTRA_SERVICE_IGNORE = {"SECURITY SEARCH"}


def _canon_ultra_service(raw):
    """An Ultra service value (closeout 'Ultra'/'Service(s)' key or debrief
    'Service' column) -> set of canonical labels. The closeout value can be
    newline-delimited (a service plus the 'Security Search' modifier): each line
    is canonicalized, the Security Search modifier is dropped, and blanks are
    ignored. The debrief side is a single clean value and folds the same way."""
    out = set()
    for line in str(raw or "").replace("\r", "").split("\n"):
        s = " ".join(line.split())  # trim + collapse internal whitespace
        if not s or s.upper() in _ULTRA_SERVICE_IGNORE:
            continue
        out.add(ULTRA_SERVICE_MAP.get(s.upper(), s))
    return out


def _canon_frontier_service(raw):
    """A Frontier service value (closeout 'Service' key or debrief 'Aircraft Type
    and Service' column) -> a one-element set of the canonical label. Values match
    verbatim ("A320 Heavy Clean"/"A321 Heavy Clean") — just whitespace/case-fold
    so the two sides compare; unknown values are kept (title form) rather than
    dropped."""
    s = " ".join(str(raw or "").split())
    if not s:
        return set()
    return {FRONTIER_SERVICE_MAP.get(s.upper(), s)}


FRONTIER_SERVICE_MAP = {
    "A320 HEAVY CLEAN": "A320 Heavy Clean",
    "A321 HEAVY CLEAN": "A321 Heavy Clean",
}


# "Value-service" fleets: a single debrief column whose VALUE names the service
# performed, instead of one yes/no column per service code. Maps fleet -> (column
# header, canonicalizer). The canonicalizer must match the one used on the
# closeout side for that fleet so the two values compare. Ultra's "Service" column
# holds the ultra/shroud cleaning value; Frontier's "Aircraft Type and Service"
# column holds the A320/A321 Heavy Clean value.
DEBRIEF_VALUE_SERVICE = {
    "Ultra": ("Service", _canon_ultra_service),
    "DFW_Ultra": ("Service", _canon_ultra_service),
    "Frontier": ("Aircraft Type and Service", _canon_frontier_service),
}


# Breeze closeout carries a single "Service" value per aircraft: "RON", "Ultra",
# or "Other". The debrief side encodes RON/Ultra as two 1/0 columns ("Breeze RON"
# /"Breeze Ultra", canonical RON/Ultra), so those compare directly. "Other" has
# no debrief column and is in SERVICE_EXEMPT_CLOSEOUT_CODES — a tail serviced as
# "Other" is verified for presence but not service-compared. Unknown values are
# kept as-is (whitespace-collapsed) so they surface rather than vanish. Breeze is
# a normal multi-column debrief fleet (not a value-service fleet), so this maps
# only the closeout side.
BREEZE_SERVICE_MAP = {
    "RON":   "RON",
    "ULTRA": "Ultra",
    "OTHER": "Other",
}


def _canon_breeze_service(raw):
    """A Breeze closeout 'Service' value -> a one-element set of the canonical
    label, or empty set if blank."""
    s = " ".join(str(raw or "").split())
    if not s:
        return set()
    return {BREEZE_SERVICE_MAP.get(s.upper(), s)}


# JSX closeout 'Service(s) Performed' is a \n-delimited multi-service string of
# full-text names ("RON Cleaning", "Interior Detail", "Exterior Detail", "Carpet
# Extraction", "Biohazard"). These map to the five JSX debrief 1/0 columns
# (RON/Interior Detail/Exterior Detail/Carpet Extraction/Biohazard, canonicalized
# via DEBRIEF_COL_MAP). Only "RON Cleaning" differs in wording from its column
# ("RON"); the rest match their column header verbatim. Unknown values are kept
# as-is (whitespace-collapsed) so they surface as a mismatch rather than vanish.
JSX_SERVICE_MAP = {
    "RON CLEANING":      "RON",
    "RON":               "RON",
    "INTERIOR DETAIL":   "Interior Detail",
    "EXTERIOR DETAIL":   "Exterior Detail",
    "CARPET EXTRACTION": "Carpet Extraction",
    "BIOHAZARD":         "Biohazard",
}


def _canon_jsx_service(raw):
    """A JSX closeout 'Service(s) Performed' value -> set of canonical codes.
    Splits the \\n-delimited multi-service string and maps each full-text name."""
    codes = set()
    if not raw:
        return codes
    for line in str(raw).replace("\r", "").split("\n"):
        s = " ".join(line.split())  # trim + collapse internal whitespace
        if not s:
            continue
        codes.add(JSX_SERVICE_MAP.get(s.upper(), s))
    return codes


# ----- CLOSEOUT EXTRACTION ----------------------------------------------------
# Verified field map: 6=Location, 4=Date, 3=Submitter,
# 281=GoJet (tail key 'Tail Number'), 27=PSA ('Dropdown'),
# 45=Envoy ('Tail Number'), 298=Mesa/IAH ('Tail Number', services under 'Services').
# Mesa's per-row object also carries Gate/Start/Complete/Notes from the JotForm
# configurable list; those are ignored by the reconciler.

FLEET_FIELDS = [
    ("GoJet", "281", "Tail Number", "Service Performed"),
    ("PSA",   "27",  "Dropdown",    "Service Performed"),
    ("Envoy", "45",  "Tail Number", "Service Performed"),
    ("Mesa",  "298", "Tail Number", "Services"),
]

# ----- Location-specific closeouts (named-key payloads) -----------------------
# Some locations have their OWN closeout form instead of the single Commercial
# Closeout 2.0. Their dispatch payload is a NAMED-KEY shape, not the numeric
# field-id shape of the main closeout:
#   {"tech": "<submitter>", "envoy": "<json array>", "ultra": "<json array>",
#    "date": "MM/dd/yyyy"}
# CMH was the first (event_type "cmh_closeout_submitted", Envoy + Ultra). XNA is
# the second (event_type "xna_closeout_submitted", Envoy only — no ultra key).
#
# The payload itself does NOT name the location (there is no location field on
# these forms), and CMH and XNA are indistinguishable by their keys (both carry
# "envoy"). The location is therefore derived from the dispatch event_type, which
# the workflow passes in via CLOSEOUT_EVENT_TYPE: "<loc>_closeout_submitted" ->
# "<LOC>" (cmh -> CMH, xna -> XNA). A manual workflow_dispatch run has no action,
# so an explicit "location" key in the body overrides, and the legacy default is
# CMH so existing CMH behavior is unchanged if the env is ever unset.
#
# The envoy array maps to the Envoy debrief workbook and the ultra array (when
# present) to the Ultra debrief workbook; a fleet whose array is absent/empty is
# simply not reconciled (so XNA runs Envoy-only automatically). Tail and service
# keys are matched flexibly because the form's configurable-list widget may emit
# "Tail Number"/"Tail"/"Dropdown" and "Service(s) Performed"/"Service Performed"/
# "Services". Each entry: (fleet, payload-key, tail-key candidates, service-key
# candidates, service canonicalizer). Envoy uses the standard multi-code service
# string; Ultra carries a single value-service under the "Ultra" key, normalized
# by _canon_ultra_service and compared against the debrief's "Service" column.

# Dispatch event_type (the repository_dispatch action), passed in by the workflow.
# Used to derive the location for named-key closeouts. Empty for the main numeric
# closeout and for manual workflow_dispatch runs.
CLOSEOUT_EVENT_TYPE = os.environ.get("CLOSEOUT_EVENT_TYPE", "")

NAMED_KEY_FLEET_FIELDS = [
    ("Envoy", "envoy", ("Tail Number", "Tail", "Dropdown"),
     ("Service(s) Performed", "Service Performed", "Services"),
     _canon_closeout_service),
    ("Ultra", "ultra", ("Tail Number", "Tail", "Dropdown"),
     ("Ultra", "Service(s)", "Service(s) Performed", "Service Performed", "Services"),
     _canon_ultra_service),
    # DFW widebody turns (field 51 -> "widebody" key, Sam 2026-09-28):
    # tail-level fleet, so any service text in the rows is parsed but the
    # compare only checks presence (TAIL_LEVEL_FLEETS).
    ("Widebody", "widebody", ("Tail Number", "Tail", "Dropdown"),
     ("Service(s) Performed", "Service Performed", "Services", "Service(s)"),
     _canon_closeout_service),
    # DFW AA Disinsection (Widebody form, Sam 2026-12-11): the Widebody team's
    # slice of the shared Ultra debrief. Tail-level (one service), so the compare
    # just confirms each AA Disinsection tail was closed out. Reconciled against
    # DFW_AADisinsection (Service == AA Disinsection) via FLEET_LOCATION_OVERRIDE.
    ("AA Disinsection", "aadisinsection", ("Tail Number", "Tail", "Dropdown"),
     ("Service(s)", "Service(s) Performed", "Service Performed", "Services"),
     _canon_ultra_service),
    # DFW Regional carriers (Skywest/PSA/…) — same multi-code service string as
    # Envoy (RRON etc.); reconciled against the Regional rows of the Envoy DFW
    # sheet (DEBRIEF_ROW_FILTER["DFW_Regional"]).
    ("Regional", "regional", ("Tail Number", "Tail", "Dropdown"),
     ("Service(s) Performed", "Service Performed", "Services", "Service(s)"),
     _canon_closeout_service),
    # Frontier — single value-service ("A320 Heavy Clean"/"A321 Heavy Clean")
    # under the "Service" key; compared against the Frontier debrief's "Aircraft
    # Type and Service" column, filtered to the closeout location.
    ("Frontier", "frontier", ("Tail Number", "Tail", "Dropdown"),
     ("Service", "Service(s) Performed", "Services"),
     _canon_frontier_service),
    # Breeze (BDL) — single "Service" value per aircraft (RON/Ultra/Other),
    # canonicalized by _canon_breeze_service and compared against the Breeze
    # debrief's "Breeze RON"/"Breeze Ultra" columns.
    ("Breeze", "breeze", ("Tail Number", "Tail", "Dropdown"),
     ("Service", "Service(s) Performed", "Service Performed", "Services"),
     _canon_breeze_service),
    # JSX — \n-delimited multi-service full-text string ("RON Cleaning",
    # "Interior Detail", …) canonicalized by _canon_jsx_service and compared
    # against the JSX debrief's five 1/0 service columns. Location comes from the
    # payload's own "location" key (JSX runs at many stations), which
    # _named_key_location prefers over the event-type-derived location.
    ("JSX", "jsx", ("Tail Number", "Tail", "Dropdown"),
     ("Service(s) Performed", "Service Performed", "Services", "Service"),
     _canon_jsx_service),
]

# Payload keys that mark a body as a named-key closeout. Derived from the fleet
# table so adding a fleet above (a new payload key) is picked up automatically.
_NAMED_KEY_PAYLOAD_KEYS = {key for _fleet, key, *_rest in NAMED_KEY_FLEET_FIELDS}


def _is_named_key_payload(body):
    """True if the body is a location-specific named-key closeout (CMH/XNA/BDL/...)
    rather than the main numeric-field-id closeout."""
    return any(k in body for k in _NAMED_KEY_PAYLOAD_KEYS)


def _location_from_event_type(event_type):
    """Derive the location code from a location-specific dispatch event_type,
    e.g. 'xna_closeout_submitted' -> 'XNA'. Returns None for the main
    'closeout_submitted' or anything not matching '<loc>_closeout_submitted'."""
    et = (event_type or "").strip().lower()
    suffix = "_closeout_submitted"
    if not et.endswith(suffix):
        return None
    prefix = et[:-len(suffix)]
    return prefix.upper() or None


def _named_key_location(body):
    """Location for a named-key closeout. Priority: an explicit 'location' key in
    the body (manual testing / future forms), then the location derived from the
    dispatch event_type, then the legacy default 'CMH' (so CMH still resolves
    correctly even if CLOSEOUT_EVENT_TYPE is unset)."""
    explicit = (body.get("location") or "").strip()
    if explicit:
        return explicit.upper()
    return _location_from_event_type(CLOSEOUT_EVENT_TYPE) or "CMH"


def _first_present(row, keys):
    """First non-empty value among `keys` in a closeout row dict, else None."""
    for k in keys:
        v = row.get(k)
        if v not in (None, ""):
            return v
    return None


def _parse_array(field):
    if not field or not str(field).strip():
        return []
    try:
        return json.loads(field)
    except (json.JSONDecodeError, TypeError):
        return []


def _canon_tail(fleet, tail):
    """Canonical tail string for matching, applied to BOTH the closeout and the
    debrief sides so they compare on the same form.

    GoJet is the exception: the closeout collects full N-numbers ('N524GJ')
    while the GoJet debrief 'Input' sheet stores the bare aircraft number
    ('524', sometimes as a numeric cell). Reduce GoJet tails to their numeric
    core so the two sides match instead of every tail looking missing on both
    sides. All other fleets use full tail numbers on both sides and are returned
    stripped/upper-cased exactly as before."""
    t = "" if tail is None else str(tail).strip().upper()
    if fleet == "GoJet" and t:
        m = re.search(r"\d+", t)
        if m:
            return m.group(0)
    return t


def _extract_named_key_closeout(body):
    """Extract a location-specific closeout (named-key payload, CMH/XNA/...).
    Location is derived from the dispatch event_type (see _named_key_location);
    date is MM/dd/yyyy or YYYY-MM-DD; the envoy/ultra arrays map to the Envoy/
    Ultra fleets (an absent array is simply skipped, so XNA runs Envoy-only).
    Returns the same shape as extract_closeout."""
    date_raw = (body.get("date") or "").strip()
    date = None
    for fmt in ("%m/%d/%Y", "%Y-%m-%d"):
        try:
            date = datetime.datetime.strptime(date_raw, fmt).date()
            break
        except ValueError:
            continue

    fleets = defaultdict(lambda: defaultdict(set))
    for fleet, key, tail_keys, svc_keys, svc_canon in NAMED_KEY_FLEET_FIELDS:
        for row in _parse_array(body.get(key)):
            tail = _canon_tail(fleet, _first_present(row, tail_keys))
            if not tail:
                continue
            fleets[fleet][tail] |= svc_canon(_first_present(row, svc_keys))
    return {"location": _named_key_location(body), "date": date,
            "submitter": (body.get("tech") or "").strip(),
            "fleets": {k: dict(v) for k, v in fleets.items()}}


def extract_closeout(body):
    """Return dict: location, date(datetime.date), submitter, and
    fleets -> {tail: set(canonical services)}."""
    if _is_named_key_payload(body):
        return _extract_named_key_closeout(body)
    loc = (body.get("6") or "").strip()
    date_raw = (body.get("4") or "").strip()
    try:
        date = datetime.datetime.strptime(date_raw, "%Y-%m-%d").date()
    except ValueError:
        date = None

    fleets = defaultdict(lambda: defaultdict(set))
    for fleet, fid, tail_key, svc_key in FLEET_FIELDS:
        for row in _parse_array(body.get(fid)):
            tail = _canon_tail(fleet, row.get(tail_key))
            if not tail:
                continue
            fleets[fleet][tail] |= _canon_closeout_service(row.get(svc_key))
    return {"location": loc, "date": date, "submitter": (body.get("3") or "").strip(),
            "fleets": {k: dict(v) for k, v in fleets.items()}}


# ----- DEBRIEF EXTRACTION -----------------------------------------------------

def _location_matches(debrief_loc, closeout_loc, fleet):
    """Match a debrief location against a closeout location on the airport code.

    Either side may carry a '-Program' suffix (e.g. the closeout sends 'SGF-Envoy'
    while the debrief stores bare 'SGF', or vice-versa with 'DCA-PSA'). Strip the
    suffix from BOTH sides and compare the bare airport code."""
    if debrief_loc is None:
        return False
    db_base = str(debrief_loc).strip().upper().split("-")[0]   # 'DCA-PSA' -> 'DCA'
    co_base = str(closeout_loc).strip().upper().split("-")[0]  # 'SGF-Envoy' -> 'SGF'
    return db_base == co_base


# ----- MICROSOFT GRAPH (SharePoint download) ---------------------------------

class _NonRetryableGraphError(RuntimeError):
    """Graph error that should fail immediately (e.g. 404 path not found)."""


_graph_token_cache = {"token": None, "expires_at": 0.0}


def _graph_token():
    """Obtain (and cache) an app-only Graph access token via client credentials.
    Uses the Foxtrot Report Automation Entra app — same one the trackers use."""
    import requests  # imported lazily so local-mode runs need no network deps

    now = time.time()
    if _graph_token_cache["token"] and now < _graph_token_cache["expires_at"]:
        return _graph_token_cache["token"]

    if not GRAPH_CLIENT_SECRET:
        raise RuntimeError("CLIENT_SECRET not set — cannot authenticate to Graph")

    url = f"https://login.microsoftonline.com/{GRAPH_TENANT_ID}/oauth2/v2.0/token"
    resp = requests.post(url, data={
        "client_id": GRAPH_CLIENT_ID,
        "client_secret": GRAPH_CLIENT_SECRET,
        "scope": "https://graph.microsoft.com/.default",
        "grant_type": "client_credentials",
    }, timeout=30)
    resp.raise_for_status()
    data = resp.json()
    _graph_token_cache["token"] = data["access_token"]
    # refresh a minute early to avoid edge expiry
    _graph_token_cache["expires_at"] = now + int(data.get("expires_in", 3600)) - 60
    return _graph_token_cache["token"]


def _graph_download_workbook_bytes(sp_path):
    """Download a workbook's bytes from the DataHub drive by its path.
    Retries to mitigate the real-time race with Power Automate's debrief writes."""
    import requests

    if not GRAPH_DRIVE_ID:
        raise RuntimeError("DRIVE_ID not set — cannot locate the SharePoint drive")

    # URL-encode the path segments but keep the slashes
    encoded = "/".join(requests.utils.quote(seg) for seg in sp_path.split("/"))
    url = (f"https://graph.microsoft.com/v1.0/drives/{GRAPH_DRIVE_ID}"
           f"/root:/{encoded}:/content")

    last_err = None
    for attempt in range(1, GRAPH_FETCH_RETRIES + 1):
        try:
            headers = {"Authorization": f"Bearer {_graph_token()}"}
            resp = requests.get(url, headers=headers, timeout=60)
            if resp.status_code == 200:
                return resp.content
            if resp.status_code == 404:
                # Genuine path error — don't retry; re-raise past the retry handler
                raise _NonRetryableGraphError(
                    f"404 Not Found downloading '{sp_path}'. Check the SharePoint "
                    f"path (and confirm the GoJet path if this is STL).")
            resp.raise_for_status()
        except _NonRetryableGraphError:
            raise  # fail fast, no retry
        except Exception as e:  # noqa: BLE001 — transient; surface after final attempt
            last_err = e
            if attempt < GRAPH_FETCH_RETRIES:
                time.sleep(GRAPH_FETCH_DELAY_SEC)
    raise RuntimeError(f"Failed to download '{sp_path}' after "
                       f"{GRAPH_FETCH_RETRIES} attempts: {last_err}")


def _graph_get_json(sp_path):
    """GET a small JSON file from the DataHub drive by path. Returns the parsed
    object, or None if the file doesn't exist yet (404) or can't be read. State
    reads are best-effort — a failure here must never block a dispatch."""
    import requests

    if not GRAPH_DRIVE_ID:
        return None
    encoded = "/".join(requests.utils.quote(seg) for seg in sp_path.split("/"))
    url = (f"https://graph.microsoft.com/v1.0/drives/{GRAPH_DRIVE_ID}"
           f"/root:/{encoded}:/content")
    try:
        resp = requests.get(url, headers={"Authorization": f"Bearer {_graph_token()}"},
                            timeout=30)
        if resp.status_code == 404:
            return None  # no state yet — first run
        resp.raise_for_status()
        return resp.json()
    except Exception as e:  # noqa: BLE001 — best-effort; surface but don't raise
        print(f"[state read failed ({sp_path}): {e}]", flush=True)
        return None


def _graph_put_json(sp_path, obj):
    """PUT a small JSON file to the DataHub drive by path, creating or
    overwriting it. Raises on failure so the caller can log it."""
    import requests

    if not GRAPH_DRIVE_ID:
        raise RuntimeError("DRIVE_ID not set — cannot write state file")
    encoded = "/".join(requests.utils.quote(seg) for seg in sp_path.split("/"))
    url = (f"https://graph.microsoft.com/v1.0/drives/{GRAPH_DRIVE_ID}"
           f"/root:/{encoded}:/content")
    resp = requests.put(url, headers={
        "Authorization": f"Bearer {_graph_token()}",
        "Content-Type": "application/json",
    }, data=json.dumps(obj).encode("utf-8"), timeout=30)
    resp.raise_for_status()


def _open_debrief_workbook(fleet):
    """Return an openpyxl workbook for the fleet, from Graph or local disk."""
    if DEBRIEF_SOURCE == "graph":
        sp_path = DEBRIEF_SP_PATHS[fleet]
        content = _graph_download_workbook_bytes(sp_path)
        return load_workbook(io.BytesIO(content), read_only=True, data_only=True)
    # local
    return load_workbook(DEBRIEF_PATHS[fleet], read_only=True, data_only=True)


def _service_cell_on(val, numeric_ok=False):
    """True if a debrief service cell indicates the service was performed.

    Always recognizes a "Yes..." string (the format PSA/Envoy/GoJet/Mesa use).
    For numeric_ok fleets (NUMERIC_SERVICE_FLEETS, e.g. Breeze) it also treats a
    nonzero number, a True boolean, or a '1'/'true' string as performed — those
    workbooks store 1/0 rather than Yes/No. numeric handling is gated on
    numeric_ok so a stray number in a Yes/No fleet's column can't flip a service
    on and change existing behavior."""
    if isinstance(val, str):
        s = val.strip().lower()
        if s.startswith("yes"):
            return True
        return bool(numeric_ok and s in ("1", "true"))
    if numeric_ok:
        if isinstance(val, bool):
            return val
        if isinstance(val, (int, float)):
            return val != 0
    return False


def load_debrief_day(fleet, closeout_loc, date):
    """Return {tail: set(canonical services)} for the given fleet/location/date.

    Column positions vary by workbook and are read from DEBRIEF_LAYOUT:
    PSA/Envoy/GoJet are Date/Name/Location/Tail at cols 0-3; Mesa is found by
    header (a blank Location is IAH); Ultra is Date/Tail/Name/Location with its
    service in a single "Service" value column.

    Services are read one of two ways: most fleets have one yes/no column per
    service code (DEBRIEF_COL_MAP); "value-service" fleets (DEBRIEF_VALUE_SERVICE,
    e.g. Ultra) have a single column whose value names the service."""
    layout = DEBRIEF_LAYOUT[fleet]

    sheet = DEBRIEF_SHEETS[fleet]
    wb = _open_debrief_workbook(fleet)
    ws = wb[sheet]
    header = list(next(ws.iter_rows(max_row=1, values_only=True)))

    def _col(spec, what, required):
        # An int is a fixed position; a str is a header name looked up now, so
        # an inserted column can't shift what we read. A required header that
        # is missing stops the run rather than reconciling the wrong column.
        if spec is None or isinstance(spec, int):
            return spec
        names = [str(h or "").strip().lower() for h in header]
        if spec.strip().lower() in names:
            return names.index(spec.strip().lower())
        if required:
            raise RuntimeError(f"{fleet} debrief has no {spec!r} column ({what})")
        return None

    date_idx = _col(layout["date"], "date", True)
    loc_idx  = _col(layout["location"], "location", False)  # None -> no filter
    tail_idx = _col(layout["tail"], "tail", True)
    blank_loc = layout.get("blank_location")

    # Service reading: either a single value-column (value-service fleets) or the
    # usual one-column-per-code mapping. numeric_service fleets (e.g. Breeze) store
    # 1/0 in those columns instead of "Yes"/"No" (see _service_cell_on).
    value_service = DEBRIEF_VALUE_SERVICE.get(fleet)
    numeric_service = fleet in NUMERIC_SERVICE_FLEETS
    if value_service:
        vs_header, vs_canon = value_service
        vs_idx = header.index(vs_header) if vs_header in header else None
        svc_cols = {}
    else:
        svc_cols = {i: DEBRIEF_COL_MAP[h] for i, h in enumerate(header)
                    if h in DEBRIEF_COL_MAP}

    # Row filter: fleets that share a sheet and are told apart by a column value
    # (DFW_Envoy vs DFW_Regional). Resolve the column index once; rows failing the
    # predicate are skipped. Absent column -> no rows kept (fail closed).
    row_filter = DEBRIEF_ROW_FILTER.get(fleet)
    if row_filter:
        rf_header, rf_pred = row_filter
        rf_idx = header.index(rf_header) if rf_header in header else None
    else:
        rf_idx = None

    result = defaultdict(set)
    row_counts = defaultdict(int)            # tail -> number of debrief rows today
    occurrences = defaultdict(list)          # tail -> [sorted services] per row
    for r in ws.iter_rows(min_row=2, values_only=True):
        d = r[date_idx]
        if isinstance(d, datetime.datetime):
            d = d.date()
        if d != date:
            continue
        if row_filter:
            if rf_idx is None or not rf_pred(r[rf_idx]):
                continue
        if loc_idx is not None:
            loc = r[loc_idx]
            if blank_loc and (loc is None or not str(loc).strip()):
                loc = blank_loc
            if fleet == "Envoy" and str(loc).strip().upper() in ENVOY_IGNORE_LOCATIONS:
                continue  # ignore DFW Envoy rows
            if not _location_matches(loc, closeout_loc, fleet):
                continue
        tail = _canon_tail(fleet, r[tail_idx])
        if not tail:
            continue
        if value_service:
            row_services = vs_canon(r[vs_idx]) if vs_idx is not None else set()
        else:
            row_services = set()
            for i, code in svc_cols.items():
                if _service_cell_on(r[i], numeric_ok=numeric_service):
                    row_services.add(code)
        result[tail] |= row_services
        row_counts[tail] += 1
        occurrences[tail].append(sorted(row_services))
    wb.close()

    # A tail appearing on more than one debrief row for this date/location is a
    # double submission. Services are still collapsed to a single set for
    # reconciliation, but each duplicate is surfaced separately so it can be
    # flagged in the email. occurrences carries the services from each submission
    # so the note can show whether the duplicates are identical.
    duplicates = [
        {"tail": tail, "count": row_counts[tail], "occurrences": occurrences[tail]}
        for tail in sorted(row_counts) if row_counts[tail] > 1
    ]
    return dict(result), duplicates


# ----- TYPO DETECTION ---------------------------------------------------------
# Closeout tails are free-typed (text box); debrief tails come from a dropdown
# and are treated as the source of truth. When a closeout tail has no debrief
# match and vice-versa, check whether the pair is "close enough" to be a typo:
# exactly one character dropped/changed, or two adjacent characters swapped.
# (Damerau-Levenshtein distance == 1, with substring length difference <= 1.)

def _is_one_edit_away(a, b):
    """True if b can be reached from a by exactly one of:
    single deletion, single substitution, or one adjacent transposition.
    (Insertion into a == deletion from b, so this is symmetric.)"""
    if a == b:
        return False  # identical is a match, not a typo
    la, lb = len(a), len(b)
    if abs(la - lb) > 1:
        return False

    if la == lb:
        # substitution (1 differing position) OR adjacent transposition
        diffs = [i for i in range(la) if a[i] != b[i]]
        if len(diffs) == 1:
            return True  # single substitution
        if len(diffs) == 2:
            i, j = diffs
            return j == i + 1 and a[i] == b[j] and a[j] == b[i]  # adjacent swap
        return False

    # length differs by exactly 1 -> single deletion (drop one char from longer)
    longer, shorter = (a, b) if la > lb else (b, a)
    i = j = 0
    skipped = False
    while i < len(longer) and j < len(shorter):
        if longer[i] == shorter[j]:
            i += 1
            j += 1
        elif skipped:
            return False
        else:
            skipped = True
            i += 1  # skip one char in the longer string
    return True  # at most one skip used


def _find_typo_pairs(co_only, db_only):
    """Match unmatched closeout tails against unmatched debrief tails.
    Returns (pairs, leftover_co, leftover_db) where pairs is a list of
    (closeout_tail, debrief_tail). Only pairs that are UNAMBIGUOUS in both
    directions (each is the other's sole near-match) are reported as typos;
    ambiguous or unmatched tails fall through as genuine missing tails."""
    co_list, db_list = list(co_only), list(db_only)
    # candidate near-matches each way
    co_cands = {c: [d for d in db_list if _is_one_edit_away(c, d)] for c in co_list}
    db_cands = {d: [c for c in co_list if _is_one_edit_away(c, d)] for d in db_list}

    pairs, used_co, used_db = [], set(), set()
    for c in co_list:
        cands = co_cands[c]
        if len(cands) == 1:
            d = cands[0]
            # require it to be mutual and unambiguous from the debrief side too
            if len(db_cands[d]) == 1 and db_cands[d][0] == c:
                pairs.append((c, d))
                used_co.add(c)
                used_db.add(d)
    leftover_co = [c for c in co_list if c not in used_co]
    leftover_db = [d for d in db_list if d not in used_db]
    return pairs, leftover_co, leftover_db


# ----- RECONCILIATION ---------------------------------------------------------

def reconcile_fleet(fleet, closeout_tails, debrief_tails, tail_level_only=None,
                    service_exempt_tails=None):
    """Compare one fleet's closeout tails vs debrief tails for the day.
    Returns a dict of discrepancy lists. When tail_level_only is True, service
    mismatches are ignored (falls back to the global TAIL_LEVEL_ONLY if None).

    service_exempt_tails is a set of closeout tails whose services must NOT be
    compared even when tail_level_only is False (their closeout service has no
    debrief equivalent — e.g. a Breeze "Other" row; see
    SERVICE_EXEMPT_CLOSEOUT_CODES). Those tails still participate in the
    missing/typo tail checks; only their service comparison is skipped."""
    if tail_level_only is None:
        tail_level_only = TAIL_LEVEL_ONLY
    if service_exempt_tails is None:
        service_exempt_tails = set()
    disc = {
        "missing_in_debrief": [],   # on closeout, not in debrief, no typo match
        "missing_in_closeout": [],  # in debrief, not on closeout, no typo match
        "probable_typos": [],       # closeout tail ~ debrief tail (1-edit apart)
        "service_mismatches": [],   # tail matched (exact or typo), services differ
    }
    co_set, db_set = set(closeout_tails), set(debrief_tails)
    co_only, db_only = co_set - db_set, db_set - co_set

    # Identify probable typos among the unmatched tails on each side.
    typo_pairs, co_left, db_left = _find_typo_pairs(co_only, db_only)

    # Genuine missing tails (no plausible typo partner)
    for tail in sorted(co_left):
        disc["missing_in_debrief"].append(
            {"tail": tail, "closeout_services": sorted(closeout_tails[tail])})
    for tail in sorted(db_left):
        disc["missing_in_closeout"].append(
            {"tail": tail, "debrief_services": sorted(debrief_tails[tail])})

    # Probable-typo pairs: still reported as an error, flagged as likely a
    # closeout typo. Because they are most likely the same aircraft, compare
    # their services too (unless tail-level-only mode).
    for co_tail, db_tail in sorted(typo_pairs):
        entry = {
            "closeout_tail": co_tail,
            "debrief_tail": db_tail,
            "closeout_services": sorted(closeout_tails[co_tail]),
            "debrief_services": sorted(debrief_tails[db_tail]),
        }
        if not tail_level_only and co_tail not in service_exempt_tails:
            co_svc, db_svc = closeout_tails[co_tail], debrief_tails[db_tail]
            entry["service_match"] = (co_svc == db_svc)
            entry["on_closeout_only"] = sorted(co_svc - db_svc)
            entry["on_debrief_only"] = sorted(db_svc - co_svc)
        disc["probable_typos"].append(entry)

    # Exact-match tails: compare services (skipping service-exempt closeout tails)
    if not tail_level_only:
        for tail in sorted(co_set & db_set):
            if tail in service_exempt_tails:
                continue
            co_svc, db_svc = closeout_tails[tail], debrief_tails[tail]
            if co_svc != db_svc:
                disc["service_mismatches"].append({
                    "tail": tail,
                    "on_closeout_only": sorted(co_svc - db_svc),
                    "on_debrief_only": sorted(db_svc - co_svc),
                    "closeout_services": sorted(co_svc),
                    "debrief_services": sorted(db_svc),
                })
    return disc


def reconcile(body):
    """Top-level entry point. Returns a structured report dict.
    report['skipped'] is set when the location is in SKIP_LOCATIONS."""
    co = extract_closeout(body)
    loc, date = co["location"], co["date"]

    # Skip check compares the airport code with any '-Program' suffix removed, so
    # 'DFW-Envoy'/'IAH-PSA' are caught. Multi-word skips like 'STL AD HOC' have no
    # dash, so their base is themselves and a plain 'STL' will NOT match them.
    # SKIP_LOCATIONS applies only to the MAIN closeout: a location-specific
    # named-key closeout (e.g. dfw_closeout_submitted) is an explicit per-location
    # opt-in and must process even for a location the main form skips. DFW is the
    # case in point — skipped on the main form, reconciled via its own DFW form.
    loc_base = loc.strip().upper().split("-")[0]
    skip_bases = {s.upper().split("-")[0] for s in SKIP_LOCATIONS}
    if loc_base in skip_bases and not _is_named_key_payload(body):
        return {"skipped": True, "reason": f"Location '{loc}' is in SKIP_LOCATIONS",
                "location": loc, "date": str(date)}
    if date is None:
        return {"skipped": True, "reason": "Closeout date could not be parsed",
                "location": loc, "date": co["date"]}

    fleets_present = {f: t for f, t in co["fleets"].items() if t}
    if not ROUTE_MULTI_PROGRAM and len(fleets_present) > 1:
        # keep only the largest fleet
        primary = max(fleets_present, key=lambda f: len(fleets_present[f]))
        fleets_present = {primary: fleets_present[primary]}

    per_fleet = {}
    has_any = False
    has_dupes = False
    for fleet, co_tails in fleets_present.items():
        # Some fleets read a different debrief sheet at certain locations (Envoy/
        # Regional at DFW live in the Envoy workbook's DFW sheet). Resolve the
        # debrief-fleet key for loading; the Program/report label stays `fleet`.
        debrief_fleet = FLEET_LOCATION_OVERRIDE.get((fleet, loc_base), fleet)
        db_tails, db_duplicates = load_debrief_day(debrief_fleet, loc, date)
        # Tails whose closeout service can't be verified against the debrief
        # (e.g. Breeze "Other") — reconciled for presence but not service.
        exempt = {t for t, s in co_tails.items()
                  if s & SERVICE_EXEMPT_CLOSEOUT_CODES}
        d = reconcile_fleet(fleet, co_tails, db_tails,
                            tail_level_only=(TAIL_LEVEL_ONLY or fleet in TAIL_LEVEL_FLEETS),
                            service_exempt_tails=exempt)
        per_fleet[fleet] = {
            "closeout_tail_count": len(co_tails),
            "debrief_tail_count": len(db_tails),
            "discrepancies": d,
            # debrief tails submitted on more than one debrief today (double debriefs)
            "duplicate_debriefs": db_duplicates,
            # tail -> sorted service codes, as serviced per the closeout
            "serviced": {t: sorted(s) for t, s in co_tails.items()},
        }
        if any(d.values()):
            has_any = True
        if db_duplicates:
            has_dupes = True

    # has_duplicates is tracked separately from has_discrepancies so a run whose
    # ONLY finding is a double debrief still routes to the clean-email path (with
    # a flag) rather than the Claude discrepancy narrative.
    return {"skipped": False, "location": loc, "date": str(date),
            "submitter": co["submitter"], "fleets": per_fleet,
            "has_discrepancies": has_any, "has_duplicates": has_dupes}


# ----- EMAIL DRAFTING (Claude API) -------------------------------------------

def draft_discrepancy_email(report):
    """Call the Claude API to draft a short internal email summarizing the
    discrepancies. Returns {'subject':..., 'body':...} or None on failure."""
    if report.get("skipped") or not report.get("has_discrepancies"):
        return None

    try:
        import anthropic
    except ImportError:
        raise RuntimeError("pip install anthropic to enable email drafting")

    client = anthropic.Anthropic(api_key=ANTHROPIC_API_KEY)

    prompt = f"""You are drafting a brief INTERNAL email flagging reconciliation discrepancies between a nightly Commercial Closeout and the program debrief tracker for Foxtrot Aviation Services.

Here is the structured discrepancy report (JSON):

{json.dumps(report, indent=2)}

Write a concise, professional email. Requirements:
- Subject line on the first line prefixed with "Subject: ".
- Do NOT include a salutation/greeting or a named addressee (no "Hi", no "Dear ___") — the recipient list is set separately. Begin directly with the summary sentence.
- Open with one sentence stating the location, date, and that discrepancies were found.
- For each fleet, use a short labeled section. List:
    * Tails on the closeout but missing from the debrief.
    * Tails in the debrief but missing from the closeout.
    * Tails where the service lists differ (name the differing service codes on each side).
    * Probable typos: a closeout tail that does not match any debrief tail but is one character off from a debrief tail that is otherwise unmatched. Report these as an error, BUT explicitly note it is most likely a typo on the closeout, showing both the closeout-entered tail and the likely-correct debrief tail. If the matched services also differ, mention that too.
    * Double debriefs: under each fleet's "duplicate_debriefs", any tail that was submitted on more than one debrief for this date. List each as a flagged discrepancy: name the tail, state how many debriefs it appeared on, and show the services recorded on each submission. Call out whether the duplicate submissions are identical or differ.
- Keep it scannable (short lines / simple bullets). No filler and no closing pleasantries; end the body after the last item with no sign-off.
- Do not invent any tails or services beyond what is in the JSON."""

    msg = client.messages.create(
        model=CLAUDE_MODEL,
        max_tokens=1200,
        messages=[{"role": "user", "content": prompt}],
    )
    text = "".join(b.text for b in msg.content if getattr(b, "type", "") == "text").strip()

    subject = f"Closeout/Debrief discrepancies — {report['location']} {report['date']}"
    body = text
    if text.lower().startswith("subject:"):
        first, _, rest = text.partition("\n")
        subject = first.split(":", 1)[1].strip()
        body = rest.strip()
    return {"subject": subject, "body": body, "to": EMAIL_TO, "from": EMAIL_FROM}


def send_email_via_graph(email):
    """Send a drafted email through Microsoft Graph as EMAIL_FROM.
    Reuses the same Entra app/token as the SharePoint download (sendMail scope).
    `email` is the dict returned by draft_discrepancy_email."""
    import requests

    if not email or not email.get("to"):
        raise RuntimeError("No recipients set (EMAIL_TO) — cannot send.")

    url = (f"https://graph.microsoft.com/v1.0/users/"
           f"{requests.utils.quote(email['from'])}/sendMail")
    payload = {
        "message": {
            "subject": email["subject"],
            "body": {"contentType": email.get("content_type", "Text"),
                     "content": email["body"]},
            "toRecipients": [{"emailAddress": {"address": a}} for a in email["to"]],
        },
        "saveToSentItems": True,
    }
    resp = requests.post(url, headers={
        "Authorization": f"Bearer {_graph_token()}",
        "Content-Type": "application/json",
    }, json=payload, timeout=30)
    if resp.status_code not in (200, 202):
        raise RuntimeError(f"sendMail failed ({resp.status_code}): {resp.text[:300]}")
    return True


def build_clean_email(report):
    """Build the no-discrepancy confirmation email deterministically (no API).
    Includes an HTML table of every tail serviced and its services."""
    import html

    loc = report["location"]
    subject = f"{loc} closeout — no discrepancies ({report['date']})"

    intro = (f"{loc} had no discrepancies between the services on the closeout "
             f"and the debriefs.")

    # Collect rows across all fleets: (tail, fleet, services-string)
    rows = []
    for fleet, info in report["fleets"].items():
        for tail, services in sorted(info.get("serviced", {}).items()):
            rows.append((tail, fleet, ", ".join(services) if services else "—"))

    th = ('style="text-align:left;padding:6px 12px;border:1px solid #ccc;'
          'background:#1F3864;color:#fff;"')
    td = 'style="padding:6px 12px;border:1px solid #ccc;"'
    header = (f"<tr><th {th}>Tail Number</th><th {th}>Fleet</th>"
              f"<th {th}>Services</th></tr>")
    body_rows = "".join(
        f"<tr><td {td}>{html.escape(t)}</td><td {td}>{html.escape(f)}</td>"
        f"<td {td}>{html.escape(s)}</td></tr>" for t, f, s in rows)
    table = (f'<table style="border-collapse:collapse;font-family:Arial,'
             f'sans-serif;font-size:13px;">{header}{body_rows}</table>')

    # Double-debrief flag. This is the no-discrepancy path, so when a duplicate is
    # present it is the only finding: mark the subject and append a bold note
    # below the table describing each double submission.
    dup_entries = [(fleet, dup)
                   for fleet, info in report["fleets"].items()
                   for dup in info.get("duplicate_debriefs", [])]
    dup_note = ""
    if dup_entries:
        subject += " (Double Debrief Flagged)"
        items = []
        for fleet, dup in dup_entries:
            occ = "; ".join("[" + ", ".join(o) + "]" if o else "[none]"
                            for o in dup["occurrences"])
            items.append(
                f"<li>{html.escape(dup['tail'])} ({html.escape(fleet)}) — submitted on "
                f"{dup['count']} debriefs for this date "
                f"(services per submission: {html.escape(occ)})</li>")
        dup_note = (
            '<p style="font-weight:bold;color:#b00020;margin-top:16px;">'
            'Double debrief flagged — the following tail(s) were submitted on more '
            'than one debrief for this date:</p>'
            f'<ul style="font-weight:bold;color:#b00020;">{"".join(items)}</ul>')

    body_html = (f'<div style="font-family:Arial,sans-serif;font-size:14px;">'
                 f'<p>{html.escape(intro)}</p>'
                 f'<p><b>Aircraft serviced ({len(rows)}):</b></p>'
                 f'{table}{dup_note}</div>')

    return {"subject": subject, "body": body_html, "content_type": "HTML",
            "to": EMAIL_TO, "from": EMAIL_FROM}


def build_discrepancy_email_deterministic(report):
    """Deterministic HTML discrepancy email (NO API). Fallback for when the Claude
    drafting call in draft_discrepancy_email fails (e.g. API billing/credits or an
    outage) so a discrepancy run still emails the findings — and still reaches the
    PA records step in main() — instead of crashing the whole run.

    Lists every finding per fleet from the same report the Claude prompt is given:
    missing tails (both directions), service mismatches, probable typos, and double
    debriefs. Mirrors the wording of the discrepancy records / format_report."""
    import html

    loc, date = report["location"], report["date"]
    subject = f"Closeout/Debrief discrepancies — {loc} {date}"

    h_style = "margin:16px 0 4px;font-size:14px;color:#1F3864;"
    ul = 'style="margin:0;padding-left:20px;font-size:13px;"'

    sections = []
    for fleet, info in report.get("fleets", {}).items():
        d = info.get("discrepancies", {})
        dups = info.get("duplicate_debriefs", [])
        if not any(d.values()) and not dups:
            continue
        items = []
        for x in d.get("missing_in_debrief", []):
            svc = ", ".join(x["closeout_services"]) or "none"
            items.append(f"<li><b>{html.escape(x['tail'])}</b> — on the closeout, "
                         f"missing from the debrief (closeout services: {html.escape(svc)})</li>")
        for x in d.get("missing_in_closeout", []):
            svc = ", ".join(x["debrief_services"]) or "none"
            items.append(f"<li><b>{html.escape(x['tail'])}</b> — in the debrief, "
                         f"missing from the closeout (debrief services: {html.escape(svc)})</li>")
        for x in d.get("service_mismatches", []):
            co = ", ".join(x["on_closeout_only"]) or "none"
            db = ", ".join(x["on_debrief_only"]) or "none"
            items.append(f"<li><b>{html.escape(x['tail'])}</b> — service mismatch "
                         f"(closeout-only: {html.escape(co)}; debrief-only: {html.escape(db)})</li>")
        for x in d.get("probable_typos", []):
            note = (f"<li><b>{html.escape(x['closeout_tail'])}</b> — no debrief match; "
                    f"<b>likely a closeout typo</b> of debrief tail "
                    f"<b>{html.escape(x['debrief_tail'])}</b>")
            if x.get("service_match") is False:
                co = ", ".join(x.get("on_closeout_only", [])) or "none"
                db = ", ".join(x.get("on_debrief_only", [])) or "none"
                note += (f"; services also differ (closeout-only: {html.escape(co)}; "
                         f"debrief-only: {html.escape(db)})")
            items.append(note + "</li>")
        for x in dups:
            occ = "; ".join("[" + ", ".join(o) + "]" if o else "[none]"
                            for o in x["occurrences"])
            items.append(f"<li><b>{html.escape(x['tail'])}</b> — double debrief: submitted "
                         f"on {x['count']} debriefs for this date "
                         f"(services per submission: {html.escape(occ)})</li>")
        sections.append(f'<div style="{h_style}"><b>{html.escape(fleet)}</b></div>'
                        f'<ul {ul}>{"".join(items)}</ul>')

    intro = (f"Discrepancies were found between the {html.escape(str(loc))} closeout and "
             f"the program debrief tracker for {html.escape(str(date))}.")
    body_html = (f'<div style="font-family:Arial,sans-serif;font-size:14px;">'
                 f'<p>{intro}</p>{"".join(sections)}</div>')

    return {"subject": subject, "body": body_html, "content_type": "HTML",
            "to": EMAIL_TO, "from": EMAIL_FROM}


# ----- IAH DISPATCH EMAIL ----------------------------------------------------
# Mirrors the nightly dispatch David Blatt sends. Built directly from the raw
# closeout body (fields 4, 298, 299) rather than from the reconcile report,
# because the report drops Gate/Start/Complete/Notes from field 298 and never
# sees field 299 at all. Sent in addition to the reconciliation email whenever
# the closeout location is IAH.

def _format_iah_time(raw):
    """Convert a JotForm time string like '05:49 PM' to 24-hour 'H:MM'.
    Returns the raw value verbatim if it can't be parsed."""
    s = str(raw or "").strip()
    if not s:
        return ""
    for fmt in ("%I:%M %p", "%I:%M%p", "%H:%M"):
        try:
            t = datetime.datetime.strptime(s, fmt)
            return f"{t.hour}:{t.minute:02d}"
        except ValueError:
            continue
    return s


def _build_iah_services_table(rows_298):
    """HTML table from field 298 rows. Services rendered as slash-delimited."""
    import html as _html
    th = ('style="background:#1F3864;color:#ffffff;font-weight:bold;'
          'text-decoration:underline;padding:8px 12px;border:1px solid #000;'
          'text-align:center;"')
    td = ('style="padding:6px 12px;border:1px solid #000;text-align:center;"')
    header = (f"<tr><th {th}>TAIL</th><th {th}>GATE</th><th {th}>SERVICES</th>"
              f"<th {th}>START</th><th {th}>COMPLETE</th><th {th}>NOTES</th></tr>")

    body_rows = []
    for row in rows_298:
        tail = str(row.get("Tail Number") or "").strip()
        gate = str(row.get("Gate") or "").strip()
        services_raw = str(row.get("Services") or "")
        services = [s.strip() for s in services_raw.replace("\r", "").split("\n") if s.strip()]
        services_str = "/".join(services)
        start = _format_iah_time(row.get("Start"))
        complete = _format_iah_time(row.get("Complete"))
        notes = str(row.get("Notes") or "").strip()
        body_rows.append(
            f"<tr><td {td}>{_html.escape(tail)}</td>"
            f"<td {td}>{_html.escape(gate)}</td>"
            f"<td {td}>{_html.escape(services_str)}</td>"
            f"<td {td}>{_html.escape(start)}</td>"
            f"<td {td}>{_html.escape(complete)}</td>"
            f"<td {td}>{_html.escape(notes)}</td></tr>"
        )

    return ('<table style="border-collapse:collapse;font-family:Arial,sans-serif;'
            f'font-size:13px;margin:12px 0;">{header}{"".join(body_rows)}</table>')


def _build_iah_observations_table(rows_299):
    """HTML table from field 299 rows. Returns None if the list is empty."""
    import html as _html
    if not rows_299:
        return None
    th = ('style="background:#9BD18A;color:#000000;font-weight:bold;'
          'text-decoration:underline;padding:8px 12px;border:1px solid #000;'
          'text-align:center;"')
    td = ('style="padding:6px 12px;border:1px solid #000;text-align:center;"')
    tail_td = ('style="padding:6px 12px;border:1px solid #000;text-align:center;'
               'width:120px;"')
    header = (f'<tr><th {th} width="120">TAIL</th>'
              f'<th {th}>OBSERVATIONS</th></tr>')

    body_rows = []
    for row in rows_299:
        tail = str(row.get("Tail") or "").strip()
        observation = str(row.get("Observation") or "").strip()
        body_rows.append(
            f"<tr><td {tail_td}>{_html.escape(tail)}</td>"
            f"<td {td}>{_html.escape(observation)}</td></tr>"
        )

    return ('<table style="border-collapse:collapse;font-family:Arial,sans-serif;'
            f'font-size:13px;margin:12px 0;">{header}{"".join(body_rows)}</table>')


def build_iah_dispatch_email(body, sender_name=None, sender_email=None):
    """Build the IAH per-closeout dispatch email from the raw JotForm body.
    Reads fields 4 (date), 298 (Mesa fleet rows), 299 (observations).

    sender_name / sender_email override the module defaults so the dispatch can
    be sent as the submitter (constructed from field 3) and fall back to the
    configured defaults if that send fails. Both fall through to the
    IAH_DISPATCH_* constants when omitted."""
    import html as _html

    name = sender_name or IAH_DISPATCH_SENDER_NAME
    email_from = sender_email or IAH_DISPATCH_SENDER_EMAIL

    date_raw = (body.get("4") or "").strip()
    try:
        date_obj = datetime.datetime.strptime(date_raw, "%Y-%m-%d").date()
        date_str = date_obj.strftime("%B %d, %Y")
        # Strip leading zero off day-of-month for a more natural rendering
        date_str = date_str.replace(f" 0{date_obj.day}, ", f" {date_obj.day}, ")
    except ValueError:
        date_str = date_raw

    rows_298 = _parse_array(body.get("298"))
    rows_299 = _parse_array(body.get("299"))
    aircraft_count = len(rows_298)

    services_table = _build_iah_services_table(rows_298)
    observations_table = _build_iah_observations_table(rows_299)
    observations_block = observations_table if observations_table else (
        '<p style="font-family:Arial,sans-serif;font-size:14px;">'
        'No observations on Mesa-Air aircraft today.</p>'
    )

    subject = (f"IAH Dispatch Foxtrot Aviation Services: "
               f"Mesa-Air Closeout {date_str}")

    body_html = (
        f'<div style="font-family:Arial,sans-serif;font-size:14px;">'
        f'<p>Hello everyone,</p>'
        f'<p>Please review the dispatch information for details regarding the '
        f'completed services and observations from {_html.escape(date_str)}. '
        f'The team successfully serviced {aircraft_count} Mesa-Air aircraft.</p>'
        f'{services_table}'
        f'{observations_block}'
        f'<p>Thanks,</p>'
        f'<p>{_html.escape(name)}<br>'
        f'Foxtrot Aviation Services</p>'
        f'</div>'
    )

    return {"subject": subject, "body": body_html, "content_type": "HTML",
            "to": IAH_DISPATCH_RECIPIENTS, "from": email_from}


# ----- DISCREPANCY RECORDS (Power Automate webhook) --------------------------
# For every discrepancy in the report, emit one flat record and POST it to a
# Power Automate flow that appends a row to a compliance Excel table. Each
# record carries Location, Tail Number, Date, Discrepancy, and Program. The
# Discrepancy string is human-readable and self-explaining so an analyst can act
# on it without opening the closeout:
#   * "Missing from Debrief"  — on the closeout, no matching debrief tail
#   * "Missing from Closeout" — in the debrief, no matching closeout tail
#   * "Service Mismatch (...)"— matched tail, service lists differ
#   * "Possible Typo (...)"   — closeout tail is one edit off an unmatched debrief tail
#   * "Double Debrief"        — tail submitted on more than one debrief that day
# ("Misdated" is a planned future value; it is not produced by the current
# reconciliation logic.)

# Field names match the JSON the Power Automate HTTP trigger expects (and, in
# turn, the Excel table columns the flow writes).
_DISC_LOCATION = "Location"
_DISC_TAIL     = "Tail Number"
_DISC_DATE     = "Date"
_DISC_VALUE    = "Discrepancy"
_DISC_PROGRAM  = "Program"


def _fmt_service_delta(on_closeout_only, on_debrief_only):
    """Render the two-sided service difference for a mismatch/typo, e.g.
    'closeout-only: CC, DSC; debrief-only: CE'. Each side shows 'none' if empty."""
    co = ", ".join(on_closeout_only) if on_closeout_only else "none"
    db = ", ".join(on_debrief_only) if on_debrief_only else "none"
    return f"closeout-only: {co}; debrief-only: {db}"


def _disc_record(location, tail, date, discrepancy, program):
    return {
        _DISC_LOCATION: location,
        _DISC_TAIL:     tail,
        _DISC_DATE:     date,
        _DISC_VALUE:    discrepancy,
        _DISC_PROGRAM:  program,
    }


def build_discrepancy_records(report):
    """Flatten a reconcile() report into a list of discrepancy records (one per
    discrepancy). Returns [] for skipped runs or runs with no findings. Double
    debriefs are included even on the clean-email path, since duplicate_debriefs
    is populated independently of has_discrepancies."""
    if report.get("skipped"):
        return []
    # Strip any '-Program' suffix so the table only ever sees the bare 3-letter
    # airport code (e.g. 'SGF-Envoy' -> 'SGF', 'CVG' stays 'CVG').
    location = report.get("location", "").strip().upper().split("-")[0]
    date = report.get("date", "")
    records = []
    for fleet, info in report.get("fleets", {}).items():
        d = info.get("discrepancies", {})
        for x in d.get("missing_in_debrief", []):
            records.append(_disc_record(location, x["tail"], date,
                                        "Missing from Debrief", fleet))
        for x in d.get("missing_in_closeout", []):
            records.append(_disc_record(location, x["tail"], date,
                                        "Missing from Closeout", fleet))
        for x in d.get("service_mismatches", []):
            disc = (f"Service Mismatch "
                    f"({_fmt_service_delta(x['on_closeout_only'], x['on_debrief_only'])})")
            records.append(_disc_record(location, x["tail"], date, disc, fleet))
        for x in d.get("probable_typos", []):
            # Report the closeout-entered (typo'd) tail; name the likely-correct one.
            disc = (f"Possible Typo (entered '{x['closeout_tail']}', "
                    f"likely '{x['debrief_tail']}')")
            if x.get("service_match") is False:
                disc += (f"; services also differ "
                         f"({_fmt_service_delta(x.get('on_closeout_only', []), x.get('on_debrief_only', []))})")
            records.append(_disc_record(location, x["closeout_tail"], date, disc, fleet))
        for x in info.get("duplicate_debriefs", []):
            records.append(_disc_record(location, x["tail"], date,
                                        "Double Debrief", fleet))
    return records


def post_discrepancy_records(records):
    """POST each discrepancy record to the Power Automate webhook as its own HTTP
    request (one row per discrepancy, mirroring PSA Tail Add). Best-effort: a
    failed POST is logged and the remaining records still go out. Returns the
    count actually accepted by the flow."""
    import requests

    if not records:
        return 0
    if not DISCREPANCY_WEBHOOK_URL:
        print("[DISCREPANCY_WEBHOOK_URL not set — discrepancy records not posted]",
              flush=True)
        return 0

    sent = 0
    for rec in records:
        try:
            resp = requests.post(
                DISCREPANCY_WEBHOOK_URL,
                headers={"Content-Type": "application/json"},
                json=rec, timeout=30)
            if resp.status_code not in (200, 201, 202):
                print(f"[discrepancy POST failed ({resp.status_code}) for "
                      f"{rec[_DISC_PROGRAM]} {rec[_DISC_TAIL]}: {resp.text[:200]}]",
                      flush=True)
                continue
            sent += 1
        except Exception as e:  # noqa: BLE001 — best-effort; keep posting the rest
            print(f"[discrepancy POST error for {rec[_DISC_PROGRAM]} "
                  f"{rec[_DISC_TAIL]}: {e}]", flush=True)
    return sent


# ----- TEXT REPORT (no-API fallback / logging) -------------------------------

def format_report(report):
    if report.get("skipped"):
        return f"SKIPPED: {report['reason']} (location={report.get('location')}, date={report.get('date')})"
    lines = [f"Reconciliation — {report['location']} {report['date']} "
             f"(submitted by {report['submitter']})"]
    if not report["has_discrepancies"] and not report.get("has_duplicates"):
        lines.append("  No discrepancies. Closeout and debriefs are in agreement.")
        return "\n".join(lines)
    for fleet, info in report["fleets"].items():
        d = info["discrepancies"]
        dups = info.get("duplicate_debriefs", [])
        if not any(d.values()) and not dups:
            continue
        lines.append(f"\n  [{fleet}]  closeout tails={info['closeout_tail_count']}, "
                     f"debrief tails={info['debrief_tail_count']}")
        for x in d["missing_in_debrief"]:
            lines.append(f"    - {x['tail']}: on CLOSEOUT, missing from DEBRIEF "
                         f"(services: {', '.join(x['closeout_services']) or 'none'})")
        for x in d["missing_in_closeout"]:
            lines.append(f"    - {x['tail']}: in DEBRIEF, missing from CLOSEOUT "
                         f"(services: {', '.join(x['debrief_services']) or 'none'})")
        for x in d.get("probable_typos", []):
            note = (f"    - {x['closeout_tail']}: on CLOSEOUT, no debrief match "
                    f"-- PROBABLE TYPO of debrief tail {x['debrief_tail']}")
            if x.get("service_match") is False:
                note += (f"; services also differ "
                         f"(closeout-only={x['on_closeout_only'] or '[]'}, "
                         f"debrief-only={x['on_debrief_only'] or '[]'})")
            lines.append(note)
        for x in d["service_mismatches"]:
            lines.append(f"    - {x['tail']}: service mismatch  "
                         f"closeout-only={x['on_closeout_only'] or '[]'}, "
                         f"debrief-only={x['on_debrief_only'] or '[]'}")
        for x in dups:
            occ = "; ".join("[" + ", ".join(o) + "]" if o else "[none]"
                            for o in x["occurrences"])
            lines.append(f"    - {x['tail']}: DOUBLE DEBRIEF — submitted on "
                         f"{x['count']} debriefs (services per submission: {occ})")
    return "\n".join(lines)


def _load_payload():
    """Get the closeout webhook payload for a GitHub Actions run.

    Resolution order:
      1. CLI arg: path to a JSON file (local testing).
      2. CLOSEOUT_PAYLOAD env var containing the JSON string (set by the workflow
         from the repository_dispatch client_payload).
      3. CLOSEOUT_PAYLOAD_FILE env var: path to a JSON file.

    Unwraps to the closeout body dict (the object whose keys are "6", "4", "27"...)
    regardless of how it is nested. GitHub's repository_dispatch caps client_payload
    at 10 top-level properties, so the flow wraps the body under a single
    "closeout" key; this also accepts a "body" wrapper or a bare body.
    """
    import sys
    raw = None
    if len(sys.argv) > 1:
        with open(sys.argv[1]) as fh:
            raw = fh.read()
    elif os.environ.get("CLOSEOUT_PAYLOAD"):
        raw = os.environ["CLOSEOUT_PAYLOAD"]
    elif os.environ.get("CLOSEOUT_PAYLOAD_FILE"):
        with open(os.environ["CLOSEOUT_PAYLOAD_FILE"]) as fh:
            raw = fh.read()
    else:
        raise SystemExit("No payload provided (CLI arg, CLOSEOUT_PAYLOAD, "
                         "or CLOSEOUT_PAYLOAD_FILE).")
    data = json.loads(raw)
    # Peel known wrapper keys until we reach the dict that holds the closeout
    # fields. Order matters: client_payload -> closeout -> body.
    for key in ("client_payload", "closeout", "body"):
        while isinstance(data, dict) and key in data and isinstance(data[key], dict):
            data = data[key]
    return data


def _construct_sender_from_submitter(submitter):
    """Build a ('First Last', 'first.last@foxtrotaviation.com') pair from the
    JotForm field 3 submitter name. Returns (None, None) if the name is empty
    or doesn't yield any usable local-part tokens.

    Splits on whitespace, lowercases, drops empties, and joins with '.'. So
    'Sam Kosco' -> ('Sam Kosco', 'sam.kosco@foxtrotaviation.com'). Multi-word
    names (middle names, suffixes) come through as 'first.middle.last@...';
    if that bounces the dispatch falls back to the configured default."""
    name = (submitter or "").strip()
    parts = [p for p in name.lower().split() if p]
    if not parts:
        return None, None
    return name, f"{'.'.join(parts)}@foxtrotaviation.com"


def _iah_dispatch_already_sent(date):
    """True if the IAH dispatch email has already been sent for this closeout
    date (field 4) on a prior run — i.e. this submission is a resubmission for a
    day we've already dispatched. Best-effort: if state can't be read we return
    False so the dispatch still goes out (better a duplicate than a silent miss)."""
    if not date:
        return False
    state = _graph_get_json(IAH_DISPATCH_STATE_PATH) or {}
    return date in (state.get("dispatched_dates") or [])


def _record_iah_dispatch(date):
    """Remember that the IAH dispatch email was sent for this closeout date so
    future resubmissions for the same day skip it. Keeps a bounded recent-date
    history. Best-effort: a write failure is logged but doesn't fail the run."""
    if not date:
        return
    state = _graph_get_json(IAH_DISPATCH_STATE_PATH) or {}
    dates = [d for d in (state.get("dispatched_dates") or []) if d != date]
    dates.append(date)  # most recent last
    state["dispatched_dates"] = dates[-IAH_DISPATCH_STATE_KEEP:]
    try:
        _graph_put_json(IAH_DISPATCH_STATE_PATH, state)
        print(f"\n[IAH dispatch date recorded: {date}]", flush=True)
    except Exception as e:  # noqa: BLE001 — don't fail the run over state bookkeeping
        print(f"\n[IAH dispatch state write failed for {date}: {e}]", flush=True)


def _record_closeout_submission(location, service_date, submitter):
    """Stamp this location's latest closeout submission into the monitor sidecar
    (CLOSEOUT_SUBMISSIONS_PATH) so the daily monitor can flag a location that has
    gone quiet. Keyed by the bare location code (upper). Best-effort: any failure
    is logged and never fails the reconciliation run. Only meaningful in Graph
    mode — skipped when there is no drive/credentials (e.g. local dry runs)."""
    loc = (location or "").strip().upper().split("-")[0]
    if not loc or DEBRIEF_SOURCE != "graph" or not GRAPH_CLIENT_SECRET:
        return
    state = _graph_get_json(CLOSEOUT_SUBMISSIONS_PATH) or {}
    locs = state.get("locations") or {}
    now = datetime.datetime.now(datetime.timezone.utc).isoformat()
    svc = str(service_date) if service_date else None
    # High-water mark (Sam, 2026-08-27): a correction re-submitted FOR an
    # older night (fix the 25th after the 26th was already filed) must not
    # regress the newest-night-covered signal the daily monitor checks.
    # ISO dates compare lexicographically, so max() is safe on strings.
    prev = locs.get(loc) or {}
    prev_max = prev.get("max_service_date") or prev.get("last_service_date")
    candidates = [x for x in (prev_max, svc) if x]
    # Per-night coverage (Sam, 2026-08-27): the monitor's Monday scan checks
    # Fri/Sat/Sun individually, which the high-water mark alone can't
    # answer. Rolling 14 nights is plenty for any lookback it does.
    covered = set(prev.get("covered_dates") or [])
    seen_before = covered | {prev.get("last_service_date")}
    covered.update(x for x in (prev.get("last_service_date"), svc) if x)
    newest = sorted(covered)[-14:]
    # When each night was FIRST filed (Sam, 2026-11-06): a late closeout is a
    # major admin error, and the monitor only runs on weekdays, so it can't see
    # a Friday or Saturday night filed late unless the filing time is kept here.
    # A resubmission keeps the first stamp, and a night already covered before
    # this existed gets none: unknown is not the same as late.
    first_filed = {n: t for n, t in (prev.get("first_filed") or {}).items()
                   if n in newest}
    if svc and svc not in seen_before and svc in newest:
        first_filed[svc] = now
    locs[loc] = {
        "last_submission_utc": now,
        "last_service_date": svc,
        "max_service_date": max(candidates) if candidates else None,
        "covered_dates": newest,
        "first_filed": first_filed,
        "submitter": submitter or None,
    }
    state["locations"] = locs
    state["updated_utc"] = now
    try:
        _graph_put_json(CLOSEOUT_SUBMISSIONS_PATH, state)
        print(f"\n[closeout submission recorded for monitor: {loc} "
              f"(service date {service_date})]", flush=True)
    except Exception as e:  # noqa: BLE001 — bookkeeping must never fail the run
        print(f"\n[closeout submission heartbeat write failed for {loc}: {e}]",
              flush=True)


def _send_iah_dispatch(body):
    """Build and send the IAH dispatch email. For IAH submissions, the sender
    address and sign-off name are constructed from field 3 (submitter name).
    If that send fails, the email is rebuilt and resent from the configured
    IAH_DISPATCH_SENDER_EMAIL / IAH_DISPATCH_SENDER_NAME defaults so the
    sign-off always matches the actual sender. Honors SEND_EMAIL=false.

    Returns True if the email was actually sent via Graph, False if it was only
    drafted (SEND_EMAIL=false). Raises if every sender attempt failed."""
    submitter = (body.get("3") or "").strip()
    primary_name, primary_email = _construct_sender_from_submitter(submitter)

    # Build the attempt list. Skip the primary if it would be identical to the
    # default (e.g. submitter IS David Blatt) — no point trying the same address
    # twice.
    attempts = []
    if primary_name and (primary_name, primary_email) != (
            IAH_DISPATCH_SENDER_NAME, IAH_DISPATCH_SENDER_EMAIL):
        attempts.append((primary_name, primary_email, "submitter"))
    attempts.append((IAH_DISPATCH_SENDER_NAME, IAH_DISPATCH_SENDER_EMAIL, "default"))

    send_on = os.environ.get("SEND_EMAIL", "true").lower() == "true"

    last_error = None
    for i, (name, email_from, label) in enumerate(attempts):
        dispatch = build_iah_dispatch_email(body, sender_name=name, sender_email=email_from)
        print(f"\n----- IAH DISPATCH EMAIL ({label}) -----", flush=True)
        print(f"To: {', '.join(dispatch['to'])}\nFrom: {dispatch['from']}\n"
              f"Subject: {dispatch['subject']}\n", flush=True)
        if i == 0:
            print(dispatch["body"], flush=True)  # log full body only on first attempt

        if not send_on:
            print(f"\n[SEND_EMAIL=false — {label} draft only, not sent]", flush=True)
            return False

        try:
            send_email_via_graph(dispatch)
            print(f"\n[IAH dispatch sent via Graph ({label}: {email_from})]", flush=True)
            return True
        except Exception as e:  # noqa: BLE001 — retry as default on any send failure
            last_error = e
            print(f"\n[IAH dispatch send failed for {label} ({email_from}): {e}]",
                  flush=True)
            if i < len(attempts) - 1:
                print(f"[Falling back to default sender ...]", flush=True)

    # Both attempts exhausted — re-raise so the outer try/except in main() logs it.
    raise RuntimeError(f"IAH dispatch failed for all senders; last error: {last_error}")


# ----- WORK ORDER COMPLIANCE CHECK -------------------------------------------
# Closeouts upload their nightly work order (a PDF from the compliance trackers)
# under per-fleet payload keys "<fleet>_wo". The GENERAL Commercial Closeout 2.0
# carries all four program keys — psa_wo / envoy_wo / mesa_wo / gojet_wo — of which
# only the location's program(s) are filled (an empty key = program not run there,
# not a miss). Location-specific closeouts carry their own fleet's key(s) (e.g. DFW
# envoy_wo). The key prefix names the fleet (WO_KEY_FLEET) and the PDF header
# confirms it. (A bare "wo" is also accepted, fleet taken from the PDF header.)
# The value is the file URL (a JotForm upload URL, fetchable unauthenticated).
# work_order.py parses it and cross-references the debrief; findings go in the
# email and on a SEPARATE worksheet of the Closeout Compare workbook.

WORKORDER_COMPARE_SP_PATH = os.environ.get(
    "WORKORDER_COMPARE_SP_PATH", "Power Flows/Debriefs/Closeout Compare.xlsx")
WORKORDER_SHEET = os.environ.get("WORKORDER_SHEET", "Work Order Findings")
WORKORDER_HEADERS = ["Location", "Tail", "Date", "Program", "Finding", "Service",
                     "Detail", "Work Order Link", "Status", "Notes", "Comp Anlyst"]
WO_FINDING_LABEL = {"missed": "Missed priority", "unnecessary": "Unnecessary",
                    "off_work_order": "Off work order", "invalid": "Invalid work order",
                    "no_audit_section": "No audit assignment",
                    "audit_count": "Audit count off"}
# Power Automate "When an HTTP request is received" flow that appends each
# work-order finding as a row to the "Work Order Findings" worksheet of Closeout
# Compare.xlsx (Excel connector's "Add a row into a table"). Used INSTEAD of the
# direct Graph workbook write, which is WAC-blocked app-only on this tenant (the
# write 403s — same reason discrepancy records go through DISCREPANCY_WEBHOOK_URL).
# One POST per finding, body keyed by the worksheet column names. If unset, the
# reconciler falls back to the (failing) direct write so behavior is unchanged
# until the flow is wired.
WORKORDER_WEBHOOK_URL = os.environ.get("WORKORDER_WEBHOOK_URL", "")
# JSON keys for a work-order finding record (match the worksheet columns; Status /
# Notes / Comp Anlyst stay blank for manual triage).
_WO_REC_LOCATION = "Location"
_WO_REC_TAIL     = "Tail Number"   # matches the PA flow trigger schema (like the discrepancy flow)
_WO_REC_DATE     = "Date"
_WO_REC_PROGRAM  = "Program"
_WO_REC_FINDING  = "Finding"
_WO_REC_SERVICE  = "Service"
_WO_REC_DETAIL   = "Detail"
_WO_REC_URL      = "Work Order"   # link to the uploaded work order this finding came from

# De-dup state: work-order URLs whose findings have already been written to the
# worksheet, so a closeout RESUBMISSION (same work order — e.g. the tech re-sent
# the closeout after fixing a debrief mismatch) doesn't relist the same
# work-order errors. Keyed by the uploaded work-order URL (stable across a
# resubmission; a different/corrected work order has a new URL and still posts).
WO_POSTED_STATE_PATH = os.environ.get(
    "WO_POSTED_STATE_PATH", "Monitoring/work_order_findings_posted.json")
WO_POSTED_RETENTION_DAYS = int(os.environ.get("WO_POSTED_RETENTION_DAYS", "60"))

# ---- Randomized Quality Audit Program (RANDOM_AUDITS_PLAN.md) --------------
# LAUNCH SWITCH: each launched fleet -> the first SERVICE DATE the mandate is
# enforced from (mirrors the tracker pages' RANDOM_AUDITS consts — flip them
# together, one program at a time). The start date gives one night of grace:
# work orders printed before the tracker's Pages deploy carry no QUALITY
# AUDIT section and must not flag. A fleet absent here = pre-launch: the
# parser still RECORDS any section it finds, but nothing is flagged.
RANDOMIZED_FLEETS = {
    "PSA": datetime.date(2026, 11, 3),     # launched 2026-11-02 (Sam)
    "GoJet": datetime.date(2026, 11, 3),   # launched 2026-11-02 (Sam)
    "Envoy": datetime.date(2026, 11, 3),   # launched 2026-11-02 (Sam) —
    # covers every closeout carrying an Envoy work order, the DFW
    # location-specific closeout (Envoy IHCs) included.
}
# Hub sidecar the platform's Administrative Stats read (assignment
# coverage — an un-audited drawn tail is an ADMIN failure, not a Quality
# page item): one entry per location+fleet+night with the randomly
# assigned audit tails.
AUDIT_ASSIGNMENTS_PATH = os.environ.get(
    "AUDIT_ASSIGNMENTS_PATH", "Monitoring/audit_assignments.json")
AUDIT_ASSIGNMENTS_RETENTION_DAYS = int(os.environ.get(
    "AUDIT_ASSIGNMENTS_RETENTION_DAYS", "60"))

# "<fleet>_wo" key prefix -> reconciler fleet.
WO_KEY_FLEET = {"envoy": "Envoy", "regional": "Regional", "ultra": "Ultra",
                "frontier": "Frontier", "psa": "PSA", "gojet": "GoJet",
                "mesa": "Mesa", "breeze": "Breeze", "jsx": "JSX"}

# Rollout gate. While False (default), the reconciler runs only the ARRIVAL CHECK:
# per closeout it emails WORKORDER_CHECK_RECIPIENTS whether that location's work
# order came through and is valid — no missed/unnecessary/off findings in the
# closeout email and no Closeout Compare worksheet writes. Flip to true to enable
# the full analysis once teams are reliably uploading the right file.
WORKORDER_FINDINGS_ENABLED = os.environ.get(
    "WORKORDER_FINDINGS_ENABLED", "false").lower() == "true"
# Who gets the interim arrival-check email (just Sam by default).
WORKORDER_CHECK_RECIPIENTS = [e.strip() for e in os.environ.get(
    "WORKORDER_CHECK_RECIPIENTS", "samuel.kosco@foxtrotaviation.com").split(",")
    if e.strip()]

# QR-photo path. A work order is often built on a laptop but the closeout is done
# on a phone, so instead of the PDF the closeout may upload a PHOTO of the work
# order's QR code. When a tracker generates a work order it POSTs a JSON SNAPSHOT
# of it (keyed by the QR's unique woId) to a Power Automate flow that writes it
# under WO_STORE_PREFIX on the Data Hub. The reconciler decodes the woId from the
# photo and fetches that snapshot — no PDF/OCR round trip. Snapshots are pruned
# after WO_STORE_RETENTION_DAYS (Sam: fine to delete after ~2 months).
WO_STORE_PREFIX = os.environ.get("WO_STORE_PREFIX", "Monitoring/WorkOrders")
WO_STORE_RETENTION_DAYS = int(os.environ.get("WO_STORE_RETENTION_DAYS", "60"))


def _wo_urls(value):
    """A '<fleet>_wo' payload value -> list of URLs. Accepts a bare URL string, a
    JSON-encoded array string, a list, or JotForm's file-field [{'url':…}, …]."""
    urls = []
    if value is None:
        return urls
    if isinstance(value, str):
        s = value.strip()
        if s.startswith("["):                 # JSON array string
            value = _parse_array(s)            # falls back to [] on bad JSON
        elif s:
            return [s]
        else:
            return urls
    if isinstance(value, dict):
        value = [value]
    if isinstance(value, list):
        for item in value:
            if isinstance(item, str) and item.strip():
                urls.append(item.strip())
            elif isinstance(item, dict) and item.get("url"):
                urls.append(item["url"])
    return urls


def _download_work_order_bytes(url):
    """Download an uploaded work-order file (unauthenticated JotForm URL). Returns
    (content_bytes, content_type) or (None, None)."""
    import requests
    try:
        r = requests.get(url, timeout=60, headers={"User-Agent": "Mozilla/5.0"})
        r.raise_for_status()
        return r.content, r.headers.get("Content-Type", "")
    except Exception as e:  # noqa: BLE001 — surface as an invalid/unreadable finding
        print(f"[work order download failed ({url[:70]}…): {e}]", flush=True)
        return None, None


def _pdf_text(content):
    """Extract text from PDF bytes with pypdf. None if pypdf is missing/unreadable."""
    try:
        from pypdf import PdfReader
    except ImportError:
        print("[pypdf not installed — cannot parse work orders]", flush=True)
        return None
    try:
        reader = PdfReader(io.BytesIO(content))
        return "\n".join((pg.extract_text() or "") for pg in reader.pages)
    except Exception as e:  # noqa: BLE001
        print(f"[work order PDF extract failed: {e}]", flush=True)
        return None


def _download_work_order_text(url):
    """PDF-only convenience wrapper: download + extract text (or None)."""
    content, _ct = _download_work_order_bytes(url)
    return _pdf_text(content) if content is not None else None


def _sanitize_woid(val):
    """Keep only the filename-safe characters of a decoded woId (the store key is
    '<woId>.json'). Underscore/hyphen/dot allowed; colons and noise dropped."""
    return re.sub(r"[^A-Za-z0-9_.\-]", "", str(val or ""))[:120]


def _decode_qr_woid(image_bytes):
    """Decode a PHOTO of a work-order QR code to its woId string, or None.

    Best-effort and defensive about phone photos (rotation, low contrast, size):
    honors EXIF orientation, tries autocontrast, and upscales small images before
    handing them to pyzbar. Requires pyzbar (+ the system libzbar0 the workflow
    apt-installs) and Pillow; pillow-heif is registered when present so iPhone
    HEIC uploads decode too. A decode that isn't a work-order QR is ignored."""
    try:
        from PIL import Image, ImageOps
    except ImportError:
        print("[Pillow not installed — cannot decode QR image]", flush=True)
        return None
    try:
        from pyzbar.pyzbar import decode as _zbar_decode
    except Exception as e:  # noqa: BLE001 — missing lib or libzbar0
        print(f"[pyzbar unavailable — cannot decode QR image: {e}]", flush=True)
        return None
    try:
        import pillow_heif
        pillow_heif.register_heif_opener()
    except Exception:  # noqa: BLE001 — HEIC just won't be supported
        pass
    try:
        img = Image.open(io.BytesIO(image_bytes))
        img.load()
    except Exception as e:  # noqa: BLE001
        print(f"[could not open uploaded image: {e}]", flush=True)
        return None

    gray = ImageOps.exif_transpose(img).convert("L")
    candidates = [gray, ImageOps.autocontrast(gray)]
    w, h = gray.size
    if max(w, h) < 1600:                      # zbar wants reasonably large modules
        f = 1600.0 / max(w, h)
        candidates.append(gray.resize((int(w * f), int(h * f))))
    for im in candidates:
        try:
            results = _zbar_decode(im)
        except Exception:  # noqa: BLE001
            continue
        for res in results:
            val = (res.data or b"").decode("utf-8", "ignore").strip()
            if val.upper().startswith(("WO_", "WO:")):
                return _sanitize_woid(val)
    return None


def _fetch_work_order_snapshot(woid):
    """Fetch a stored work-order snapshot JSON by its woId (None if not found)."""
    return _graph_get_json(f"{WO_STORE_PREFIX}/{woid}.json")


def _work_order_from_url(url, hint=None):
    """Resolve one uploaded work-order file to a parsed work order, whether it is
    the PDF itself or a PHOTO of the work order's QR code.

    Returns (parsed, err, kind): `parsed` is the same dict shape
    parse_work_order() / from_snapshot() produce (or None), `err` is a short human
    reason when it can't be resolved (fuels the 'invalid work order' finding), and
    `kind` is 'pdf' | 'photo' | 'unknown' (labels the work-order link in the
    discrepancy email)."""
    content, ctype = _download_work_order_bytes(url)
    if content is None:
        return None, "could not download the uploaded file", "unknown"
    # PDF (laptop upload) -> extract + parse the same as before.
    if content[:5] == b"%PDF-" or "pdf" in (ctype or "").lower():
        parsed = work_order.parse_work_order(_pdf_text(content) or "")
        if not work_order.is_work_order(parsed):
            return None, "uploaded file is not a valid work order", "pdf"
        return parsed, None, "pdf"
    # Otherwise treat it as an image of the QR code (phone upload).
    woid = _decode_qr_woid(content)
    if not woid:
        return None, "uploaded image has no readable work-order QR code", "photo"
    snap = _fetch_work_order_snapshot(woid)
    if not snap:
        return None, f"work order {woid} was not found in the store", "photo"
    return work_order.from_snapshot(snap, hint), None, "photo"


def _prune_work_order_store():
    """Delete work-order snapshots older than WO_STORE_RETENTION_DAYS. Best-effort
    and gated to at most once per UTC day via a marker file, so it doesn't scan on
    every closeout. Sam: snapshots may be deleted after ~2 months."""
    import requests
    if not GRAPH_DRIVE_ID:
        return
    marker = f"{WO_STORE_PREFIX}/_last_prune.json"
    today = datetime.date.today().isoformat()
    if (_graph_get_json(marker) or {}).get("date") == today:
        return
    try:
        enc = "/".join(requests.utils.quote(s) for s in WO_STORE_PREFIX.split("/"))
        url = (f"https://graph.microsoft.com/v1.0/drives/{GRAPH_DRIVE_ID}"
               f"/root:/{enc}:/children?$select=id,name,lastModifiedDateTime&$top=200")
        hdrs = {"Authorization": f"Bearer {_graph_token()}"}
        cutoff = (datetime.datetime.now(datetime.timezone.utc)
                  - datetime.timedelta(days=WO_STORE_RETENTION_DAYS))
        deleted = 0
        while url:
            r = requests.get(url, headers=hdrs, timeout=30)
            if r.status_code == 404:
                return  # store folder doesn't exist yet — nothing to prune
            r.raise_for_status()
            data = r.json()
            for it in data.get("value", []):
                nm = it.get("name", "")
                if not nm.endswith(".json") or nm.startswith("_"):
                    continue
                try:
                    when = datetime.datetime.fromisoformat(
                        it.get("lastModifiedDateTime", "").replace("Z", "+00:00"))
                except Exception:  # noqa: BLE001
                    continue
                if when < cutoff:
                    d = requests.delete(
                        f"https://graph.microsoft.com/v1.0/drives/{GRAPH_DRIVE_ID}"
                        f"/items/{it['id']}", headers=hdrs, timeout=30)
                    if d.status_code in (200, 204):
                        deleted += 1
            url = data.get("@odata.nextLink")
        _graph_put_json(marker, {"date": today, "deleted": deleted})
        if deleted:
            print(f"\n[work-order store: pruned {deleted} snapshot(s) older than "
                  f"{WO_STORE_RETENTION_DAYS}d]", flush=True)
    except Exception as e:  # noqa: BLE001 — best-effort; never fail the run
        print(f"[work-order store prune failed: {e}]", flush=True)


def _debrief_serviced_by_tail(fleet, loc, date):
    """The debrief's {canon_tail: set(services)} for a fleet at the closeout's
    location/date, resolving the location-specific debrief source (e.g. DFW Envoy
    -> DFW_Envoy) the same way reconcile() does. None if the fleet is unknown."""
    loc_base = (loc or "").strip().upper().split("-")[0]
    debrief_fleet = FLEET_LOCATION_OVERRIDE.get((fleet, loc_base), fleet)
    if debrief_fleet not in DEBRIEF_SHEETS:
        return None
    db_map, _dupes = load_debrief_day(debrief_fleet, loc, date)
    return db_map


def _canon_work_order(parsed, fleet):
    """Return the parsed work order with its tail keys / on_shift canonicalized
    via _canon_tail(fleet, …) so they compare against the debrief on the same form
    (GoJet reduces to the numeric core on both sides)."""
    tails = {_canon_tail(fleet, t): info for t, info in parsed["tails"].items()}
    on_shift = {_canon_tail(fleet, t) for t in parsed["on_shift"]}
    out = dict(parsed)
    out["tails"] = tails
    out["on_shift"] = on_shift
    out["fleet"] = fleet          # resolved fleet -> evaluate scopes tracked services to it
    return out


def _expected_audits(n):
    """The program's count rule (Sam, 2026-11-09): HALF the planes on the
    work order, rounded UP on an odd count (1->1, 2->1, 3->2, 4->2,
    5->3 ...), so the nightly draw matches the 50% debrief-coverage goal.
    A drawn tail MUST be audited. The tracker pages' raDraw() must stay in
    lockstep with this (RANDOM_AUDITS_PLAN.md)."""
    return (n + 1) // 2


def _superseded_audits(n):
    """The 2026-11-02 rule the half rule replaced: 1 audit at 3 or fewer
    planes, 2 above. Still ACCEPTED by `_handle_audit_assignment`, never
    expected: a work order carrying this count was printed before the
    2026-11-09 page deploy or from a browser tab still running the old
    page code (tracker pages refresh their data, never their code — see
    the platform's ADMIN_STATS_PLAN.md; Sam: not the team's fault, never
    counts against them). Drop this once the tracker's reload-on-stale
    version check ships."""
    return 1 if n <= 3 else 2


def _handle_audit_assignment(parsed, fleet, loc, date, findings, url):
    """Randomized Quality Audit Program: persist the work order's QUALITY
    AUDIT assignment to the hub sidecar the platform's Administrative
    Stats read, and flag a launched fleet whose work order lacks or miscounts
    the section. Recording is UNCONDITIONAL (a section only exists once a
    tracker page launched); the findings are gated on RANDOMIZED_FLEETS and
    its per-fleet start date — a closeout for a pre-launch service night
    (its work order predates the tracker flip) must not flag.
    Best-effort: a failed sidecar write prints and never fails the run."""
    start = RANDOMIZED_FLEETS.get(fleet)
    enforced = start is not None and date is not None and date >= start
    audit = parsed.get("audit")
    if audit is None:
        if enforced:
            findings.append({"fleet": fleet, "type": "no_audit_section",
                             "tail": None, "service": None,
                             "detail": "work order carries no QUALITY AUDIT "
                                       "section — regenerate it from the "
                                       "tracker's Work Order tab"})
        return
    n = int(audit.get("on_shift") or len(parsed.get("on_shift") or ()) or 0)
    listed = len(audit.get("tails") or ())
    required = int(audit.get("required") or 0)
    # The count is off when the section disagrees with itself, or matches
    # NEITHER the half rule nor the rule it superseded (a stale page's
    # draw is recorded as drawn, not flagged — see _superseded_audits).
    if enforced and n and (listed != required or required not in (
            _expected_audits(n), _superseded_audits(n))):
        findings.append({"fleet": fleet, "type": "audit_count",
                         "tail": None, "service": None,
                         "detail": f"QUALITY AUDIT section lists {listed} "
                                   f"tail(s) against {required} required, "
                                   f"but {n} planes on shift require "
                                   f"{_expected_audits(n)} — hand-edited or "
                                   f"stale work order?"})
    try:
        state = _graph_get_json(AUDIT_ASSIGNMENTS_PATH) or {}
        # Bare airport code, same reduction as the submissions heartbeat
        # ("DCA-PSA" -> "DCA"): the platform looks assignments up by its
        # quality-registry location keys, which are bare codes; the FLEET in
        # the key keeps CVG PSA and CVG Envoy apart.
        bare = (loc or "").strip().upper().split("-")[0].strip()
        key = f"{bare}|{fleet}|{date.isoformat()}"
        state[key] = {"required": required or listed,
                      "on_shift": n or None,
                      "tails": list(audit.get("tails") or []),
                      "wo_url": url,
                      "parsed_at": datetime.datetime.now(
                          datetime.timezone.utc).isoformat()}
        cutoff = (datetime.date.today() - datetime.timedelta(
            days=AUDIT_ASSIGNMENTS_RETENTION_DAYS)).isoformat()
        state = {k: v for k, v in state.items() if k.split("|")[-1] >= cutoff}
        _graph_put_json(AUDIT_ASSIGNMENTS_PATH, state)
        print(f"[audit assignment recorded: {key} — {listed} tail(s)]",
              flush=True)
    except Exception as e:  # noqa: BLE001
        print(f"[audit assignment record FAILED for {loc}/{fleet}: {e!r}]",
              flush=True)


def collect_work_order_findings(body, loc, date):
    """Parse every uploaded work order (payload '<fleet>_wo' keys) and evaluate it
    against the debrief. Returns (findings, sources):
        findings — flat list of {fleet, type, tail, service, detail};
                   type in {missed, unnecessary, off_work_order, invalid}.
        sources  — one {fleet, url, kind, ok} per uploaded work-order file, so the
                   discrepancy email can LINK the work order Clara/Maren are
                   reconciling against (kind = 'pdf' | 'photo').
    Also returns `volumes` — one objective nightly-volume dict per VALID work
    order {fleet, wo_url, planes, overdue_jobs, due_soon_jobs, overdue_completed,
    due_soon_completed} for the long-run stats store.
    Best-effort."""
    findings = []
    sources = []
    volumes = []
    for key, value in body.items():
        k = str(key).lower()
        # The general Commercial Closeout 2.0 sends a bare 'wo' (one work order,
        # fleet taken from the PDF header). Location-specific closeouts send a
        # per-fleet '<fleet>_wo' (e.g. envoy_wo), where the prefix names the fleet.
        if k == "wo":
            prefix = ""
        elif k.endswith("_wo"):
            prefix = k[:-3]
        else:
            continue
        hint = WO_KEY_FLEET.get(prefix) or (prefix.upper() or None)
        for url in _wo_urls(value):
            parsed, err, kind = _work_order_from_url(url, hint)   # PDF or QR-photo
            if parsed is None:
                fname = url.rstrip("/").rsplit("/", 1)[-1][:60]
                findings.append({"fleet": hint or "unknown", "type": "invalid",
                                 "tail": None, "service": None,
                                 "detail": f"{err} ({fname})"})
                sources.append({"fleet": hint or "unknown", "url": url,
                                "kind": kind, "ok": False})
                continue
            fleet = parsed.get("fleet") or hint or "unknown"
            sources.append({"fleet": fleet, "url": url, "kind": kind, "ok": True})
            _handle_audit_assignment(parsed, fleet, loc, date, findings, url)
            try:
                db = _debrief_serviced_by_tail(fleet, loc, date)
            except Exception as e:  # noqa: BLE001
                print(f"[work order: debrief load failed for {fleet}: {e}]", flush=True)
                db = None
            if db is None:
                findings.append({"fleet": fleet, "type": "invalid", "tail": None,
                                 "service": None,
                                 "detail": f"no debrief available to check the {fleet} work order"})
                continue
            cwo = _canon_work_order(parsed, fleet)
            # Drop services this location doesn't perform (e.g. CLT/TYS don't do
            # Lav) so they aren't flagged missed or counted in the volume.
            cwo = work_order.strip_location_excluded(cwo, loc)
            vol = work_order.summarize(cwo, db)
            vol.update({"fleet": fleet, "wo_url": url})
            volumes.append(vol)
            res = work_order.evaluate(cwo, db)
            for m in res["missed"]:
                findings.append({"fleet": fleet, "type": "missed", "tail": m["tail"],
                                 "service": m["service"], "detail": m["priority"]})
            for u in res["unnecessary"]:
                findings.append({"fleet": fleet, "type": "unnecessary", "tail": u["tail"],
                                 "service": u["service"], "detail": u["detail"]})
            for o in res["off_work_order"]:
                findings.append({"fleet": fleet, "type": "off_work_order", "tail": o["tail"],
                                 "service": ", ".join(o["services"]),
                                 "detail": o["detail"]})
    return findings, sources, volumes


def build_work_order_section_html(findings, sources=None):
    """HTML block for the closeout email: a link to each work order that was
    reviewed (so Clara/Maren can open what the closeout was compared against),
    then any findings grouped by type. Empty string only if there's nothing to
    show (no findings and no sources)."""
    import html as _h
    sources = sources or []
    if not findings and not sources:
        return ""
    order = [("invalid", "⚠ Invalid work order — the uploaded file is not a work order", "#b00020"),
             ("missed", "Overdue / due-soon jobs NOT debriefed", "#b00020"),
             ("off_work_order", "Debriefed but NOT on the work order", "#1F3864"),
             ("unnecessary", "Serviced but not due (possible unnecessary work)", "#1F3864")]
    groups = {}
    for f in findings:
        groups.setdefault(f["type"], []).append(f)
    parts = ['<div style="font-family:Arial,sans-serif;font-size:14px;margin-top:20px;'
             'border-top:2px solid #1F3864;padding-top:8px;">'
             '<p style="font-weight:bold;color:#1F3864;font-size:15px;margin:0 0 4px;">'
             'Work Order Check</p>']
    # Link the reviewed work order(s) first — this is what the closeout is
    # reconciled against, one link per uploaded file (PDF or a photo of the QR).
    if sources:
        links = []
        for s in sources:
            fleet = _h.escape(str(s.get("fleet") or "?"))
            kind = "photo" if s.get("kind") == "photo" else "PDF"
            note = "" if s.get("ok", True) else " — unreadable"
            url = _h.escape(str(s.get("url") or ""), quote=True)
            links.append(f'<a href="{url}" style="color:#1F3864;">{fleet} work order '
                         f'({kind}){note}</a>')
        parts.append('<p style="margin:2px 0 6px;font-size:13px;">Reviewed: '
                     + " &nbsp;·&nbsp; ".join(links) + "</p>")
    if not findings:
        parts.append('<p style="margin:2px 0;font-size:13px;color:#1a7f37;">'
                     '✓ No work-order discrepancies.</p></div>')
        return "".join(parts)
    for typ, label, color in order:
        items = groups.get(typ)
        if not items:
            continue
        parts.append(f'<p style="font-weight:bold;color:{color};margin:10px 0 2px;">'
                     f'{_h.escape(label)}</p><ul style="margin:0;padding-left:20px;font-size:13px;">')
        for f in items:
            fleet = _h.escape(str(f.get("fleet") or ""))
            tail = _h.escape(str(f.get("tail") or ""))
            svc = _h.escape(str(f.get("service") or ""))
            det = _h.escape(str(f.get("detail") or ""))
            if typ == "invalid":
                parts.append(f"<li>[{fleet}] {det}</li>")
            elif typ == "off_work_order":
                parts.append(f"<li><b>{tail}</b> [{fleet}] — debriefed ({svc}) but not on the work order</li>")
            else:
                parts.append(f"<li><b>{tail}</b> [{fleet}] {svc} — {det}</li>")
        parts.append("</ul>")
    parts.append("</div>")
    return "".join(parts)


def build_work_order_section_text(findings, sources=None):
    """Plain-text version of the work-order section (for the opt-in AI email)."""
    sources = sources or []
    if not findings and not sources:
        return ""
    lines = ["", "----- WORK ORDER CHECK -----"]
    for s in sources:
        kind = "photo" if s.get("kind") == "photo" else "PDF"
        note = "" if s.get("ok", True) else " (unreadable)"
        lines.append(f"  Reviewed {s.get('fleet') or '?'} work order ({kind}){note}: "
                     f"{s.get('url') or ''}")
    if not findings:
        lines.append("  No work-order discrepancies.")
        return "\n".join(lines)
    for typ, label in (("invalid", "Invalid work order"),
                       ("missed", "Overdue/due-soon NOT debriefed"),
                       ("off_work_order", "Debriefed but NOT on the work order"),
                       ("unnecessary", "Serviced but not due")):
        items = [f for f in findings if f["type"] == typ]
        if not items:
            continue
        lines.append(f"  {label}:")
        for f in items:
            bits = [f.get("tail") or "", f"[{f.get('fleet') or ''}]",
                    f.get("service") or "", f"— {f.get('detail') or ''}"]
            lines.append("    " + " ".join(b for b in bits if b).strip())
    return "\n".join(lines)


def write_work_order_findings(findings, loc, date):
    """Append work-order findings to a SEPARATE worksheet of the Closeout Compare
    workbook via the Graph workbook API (direct write, best-effort — never fails
    the run). Creates the worksheet + table on first use."""
    if not findings:
        return
    import requests
    encoded = "/".join(requests.utils.quote(seg)
                       for seg in WORKORDER_COMPARE_SP_PATH.split("/"))
    base = (f"https://graph.microsoft.com/v1.0/drives/{GRAPH_DRIVE_ID}"
            f"/root:/{encoded}:/workbook")
    sheet_q = requests.utils.quote(WORKORDER_SHEET)
    loc_base = (loc or "").strip().upper().split("-")[0]
    date_str = str(date)
    rows = [[loc_base, f.get("tail") or "", date_str, f.get("fleet") or "",
             WO_FINDING_LABEL.get(f["type"], f["type"]), f.get("service") or "",
             f.get("detail") or "", "", "", "", ""] for f in findings]
    try:
        hdrs = {"Authorization": f"Bearer {_graph_token()}",
                "Content-Type": "application/json"}
        # ensure worksheet
        if requests.get(f"{base}/worksheets/{sheet_q}", headers=hdrs,
                        timeout=30).status_code == 404:
            requests.post(f"{base}/worksheets/add", headers=hdrs,
                          json={"name": WORKORDER_SHEET}, timeout=30).raise_for_status()
        # ensure table (create over a written header row on first use)
        tr = requests.get(f"{base}/worksheets/{sheet_q}/tables", headers=hdrs, timeout=30)
        tr.raise_for_status()
        tables = tr.json().get("value", [])
        if tables:
            table_id = tables[0]["id"]
        else:
            last_col = chr(ord("A") + len(WORKORDER_HEADERS) - 1)
            requests.patch(
                f"{base}/worksheets/{sheet_q}/range(address='A1:{last_col}1')",
                headers=hdrs, json={"values": [WORKORDER_HEADERS]},
                timeout=30).raise_for_status()
            add = requests.post(f"{base}/worksheets/{sheet_q}/tables/add", headers=hdrs,
                                json={"address": f"A1:{last_col}1", "hasHeaders": True},
                                timeout=30)
            add.raise_for_status()
            table_id = add.json()["id"]
        requests.post(f"{base}/tables/{table_id}/rows", headers=hdrs,
                      json={"values": rows}, timeout=60).raise_for_status()
        print(f"\n[{len(rows)} work-order finding(s) written to '{WORKORDER_SHEET}']",
              flush=True)
    except Exception as e:  # noqa: BLE001 — best-effort; never fail the run
        print(f"\n[work-order workbook write failed: {e}]", flush=True)


def build_work_order_records(findings, loc, date, sources=None):
    """Flatten work-order findings into one record per finding, keyed by the
    'Work Order Findings' worksheet columns, for the Power Automate webhook (the
    Excel connector fills a row; Status/Notes/Comp Anlyst are left blank).

    Each row carries a link to the work order the finding came from — the URL of
    the file uploaded for that finding's fleet (sources = the {fleet,url,kind}
    list collect_work_order_findings returns), so the tracking sheet clicks
    through to the same artifact the email links."""
    loc_base = (loc or "").strip().upper().split("-")[0]
    date_str = str(date or "")
    url_by_fleet = {}
    for s in (sources or []):
        fl = s.get("fleet")
        if fl and s.get("url") and fl not in url_by_fleet:
            url_by_fleet[fl] = s["url"]
    return [{
        _WO_REC_LOCATION: loc_base,
        _WO_REC_TAIL:     f.get("tail") or "",
        _WO_REC_DATE:     date_str,
        _WO_REC_PROGRAM:  f.get("fleet") or "",
        _WO_REC_FINDING:  WO_FINDING_LABEL.get(f["type"], f["type"]),
        _WO_REC_SERVICE:  f.get("service") or "",
        _WO_REC_DETAIL:   f.get("detail") or "",
        _WO_REC_URL:      url_by_fleet.get(f.get("fleet"), ""),
    } for f in findings]


def post_work_order_findings(records):
    """POST each work-order finding to WORKORDER_WEBHOOK_URL (one row per finding,
    mirroring post_discrepancy_records). Best-effort; returns the count accepted."""
    import requests

    if not records:
        return 0
    if not WORKORDER_WEBHOOK_URL:
        print("[WORKORDER_WEBHOOK_URL not set — work-order findings not posted]",
              flush=True)
        return 0

    sent = 0
    for rec in records:
        try:
            resp = requests.post(
                WORKORDER_WEBHOOK_URL,
                headers={"Content-Type": "application/json"},
                json=rec, timeout=30)
            if resp.status_code not in (200, 201, 202):
                print(f"[work-order finding POST failed ({resp.status_code}) for "
                      f"{rec[_WO_REC_PROGRAM]} {rec[_WO_REC_TAIL]}: {resp.text[:200]}]",
                      flush=True)
                continue
            sent += 1
        except Exception as e:  # noqa: BLE001 — best-effort; keep posting the rest
            print(f"[work-order finding POST error for {rec[_WO_REC_PROGRAM]} "
                  f"{rec[_WO_REC_TAIL]}: {e}]", flush=True)
    return sent


def _load_wo_posted():
    """Load the work-order posted-state sidecar ({url: {...}}), best-effort."""
    return _graph_get_json(WO_POSTED_STATE_PATH) or {}


def _filter_unposted_wo(findings, sources, state):
    """Drop findings whose work order was already written to the worksheet (its
    URL is in `state`) — the resubmission guard. Returns (findings_to_post,
    urls_being_posted). Findings whose fleet has no source URL can't be de-duped
    and are always kept."""
    url_by_fleet = {}
    for s in (sources or []):
        fl = s.get("fleet")
        if fl and s.get("url") and fl not in url_by_fleet:
            url_by_fleet[fl] = s["url"]
    to_post, urls = [], set()
    for f in findings:
        url = url_by_fleet.get(f.get("fleet"))
        if url and url in state:
            continue                      # this work order's findings already posted
        to_post.append(f)
        if url:
            urls.add(url)
    return to_post, urls


def _record_wo_posted(state, urls, loc, date):
    """Record work-order URLs as posted (with a stamp), prune entries older than
    the retention window, and write the sidecar back. Best-effort."""
    if not urls:
        return
    now = datetime.datetime.now(datetime.timezone.utc)
    for u in urls:
        state[u] = {"date": str(date or ""), "location": (loc or ""),
                    "posted_at": now.isoformat(timespec="seconds")}
    cutoff = now - datetime.timedelta(days=WO_POSTED_RETENTION_DAYS)
    for u in list(state):
        try:
            if datetime.datetime.fromisoformat(state[u]["posted_at"]) < cutoff:
                del state[u]
        except Exception:  # noqa: BLE001 — keep malformed entries rather than lose the guard
            pass
    try:
        _graph_put_json(WO_POSTED_STATE_PATH, state)
    except Exception as e:  # noqa: BLE001 — best-effort
        print(f"[work-order posted-state write failed: {e}]", flush=True)


def work_order_arrival_report(body):
    """Interim rollout check (no debrief needed): for each FILLED work-order key in
    the payload ('wo' or '<fleet>_wo'), report whether a valid work order arrived.
    Returns [{fleet, status, detail}] with status in valid/invalid/missing.

    The general closeout carries all four program keys (psa_wo/envoy_wo/mesa_wo/
    gojet_wo) but only the location's program(s) are filled, so an EMPTY key is
    "not applicable here", not a miss — empty keys are skipped. A genuine miss is
    reported only when work-order keys were present but NONE carried a file."""
    entries = []
    saw_key = False
    for key, value in body.items():
        k = str(key).lower()
        if k == "wo":
            prefix = ""
        elif k.endswith("_wo"):
            prefix = k[:-3]
        else:
            continue
        saw_key = True
        hint = WO_KEY_FLEET.get(prefix) or (prefix.upper() or None)
        for url in _wo_urls(value):        # empty/blank keys contribute nothing
            parsed, err, _kind = _work_order_from_url(url, hint)   # PDF or QR-photo
            fname = url.rstrip("/").rsplit("/", 1)[-1][:70]
            if parsed is not None:
                entries.append({"fleet": parsed.get("fleet") or hint or "?",
                                "status": "valid", "detail": fname})
            else:
                entries.append({"fleet": hint or "?", "status": "invalid",
                                "detail": f"{err} ({fname})"})
    if saw_key and not entries:
        entries.append({"fleet": None, "status": "missing",
                        "detail": "no work order uploaded for this closeout"})
    return entries


def send_work_order_arrival_email(location, date, entries):
    """Email the interim arrival check to WORKORDER_CHECK_RECIPIENTS: this
    closeout's location and whether its work order(s) came through valid."""
    import html as _h
    loc = (str(location or "").strip().upper()) or "(unknown)"
    all_valid = entries and all(e["status"] == "valid" for e in entries)
    flag = "✓ valid work order" if all_valid else "⚠ check work order"
    subject = f"[Work Order Check] {loc} {date or ''} — {flag}"

    color = {"valid": "#1a7f37", "invalid": "#b00020", "missing": "#b00020"}
    th = ('style="text-align:left;padding:6px 12px;border:1px solid #ccc;'
          'background:#1F3864;color:#fff;"')
    td = 'style="padding:6px 12px;border:1px solid #ccc;"'
    rows = "".join(
        f'<tr><td {td}>{_h.escape(str(e.get("fleet") or "?"))}</td>'
        f'<td {td}><b style="color:{color.get(e["status"], "#333")}">'
        f'{e["status"].upper()}</b></td>'
        f'<td {td}>{_h.escape(str(e.get("detail") or ""))}</td></tr>'
        for e in entries)
    body_html = (
        f'<div style="font-family:Arial,sans-serif;font-size:14px;">'
        f'<p><b>{_h.escape(loc)}</b> closeout ({_h.escape(str(date or ""))}) — '
        f'work order arrival check.</p>'
        f'<table style="border-collapse:collapse;font-family:Arial,sans-serif;'
        f'font-size:13px;"><tr><th {th}>Program</th><th {th}>Work Order</th>'
        f'<th {th}>Detail</th></tr>{rows}</table>'
        f'<p style="color:#888;font-size:11px;margin-top:14px;">Interim rollout '
        f'check — confirms the right file is being uploaded. The full '
        f'work-order/debrief comparison is not running yet.</p></div>')
    send_email_via_graph({"subject": subject, "body": body_html,
                          "content_type": "HTML", "to": WORKORDER_CHECK_RECIPIENTS,
                          "from": EMAIL_FROM})
    print(f"\n[work order arrival email sent to {', '.join(WORKORDER_CHECK_RECIPIENTS)}]",
          flush=True)


# Long-run per-location nightly stats sidecar — OBJECTIVE volume only (planes,
# tracked overdue/due-soon counts, and how many were completed). Error metrics
# (minor/major admin errors, unnecessary work, missed jobs) are NOT frozen here:
# they live in the findings sheets with the Verdict column, so a future dashboard
# counts them from there (dropping "No Fault" rows) and joins labor variance from
# the pulse. This store just holds the denominators the sheets can't provide.
LOCATION_STATS_PATH = os.environ.get(
    "LOCATION_STATS_PATH", "Monitoring/location_nightly_stats.json")

# Programs with no compliance tracker, so their closeouts never carry a work
# order and the work-order path above never yields a volume. BDL's Breeze is the
# one (Sam, 2026-11-04: BDL should have nightly records). Its record comes from
# the closeout instead: planes are real, and the tracked-job columns are None,
# NOT 0. There are no tracked jobs to miss, and a 0 would flatter a missed rate.
CLOSEOUT_ONLY_STATS_FLEETS = {"Breeze"}


def closeout_only_volumes(report):
    """Nightly volume, in the shape _record_location_stats takes, for each
    no-tracker program on this closeout. Empty for everyone else."""
    return [{"fleet": fleet, "source": "closeout", "wo_url": "",
             "planes": info.get("closeout_tail_count", 0),
             "overdue_jobs": None, "due_soon_jobs": None,
             "overdue_completed": None, "due_soon_completed": None}
            for fleet, info in (report.get("fleets") or {}).items()
            if fleet in CLOSEOUT_ONLY_STATS_FLEETS]


def _record_location_stats(volumes, loc, date, submitter):
    """Upsert the objective nightly volume per (location, night, program) into the
    long-run stats sidecar. Keyed LOC|DATE|PROGRAM so a resubmission (or a
    corrected work order) overwrites that night's row in place rather than
    duplicating. Best-effort; only meaningful in Graph mode."""
    if not volumes or DEBRIEF_SOURCE != "graph" or not GRAPH_CLIENT_SECRET:
        return
    loc_base = (loc or "").strip().upper().split("-")[0]
    date_str = str(date or "")
    if not loc_base or not date_str:
        return
    state = _graph_get_json(LOCATION_STATS_PATH) or {}
    recs = state.get("records") or {}
    now = datetime.datetime.now(datetime.timezone.utc).isoformat()
    for v in volumes:
        prog = v.get("fleet") or "?"
        recs[f"{loc_base}|{date_str}|{prog}"] = {
            "location": loc_base, "date": date_str, "program": prog,
            "planes": v.get("planes", 0),
            "overdue_jobs": v.get("overdue_jobs", 0),
            "due_soon_jobs": v.get("due_soon_jobs", 0),
            "overdue_completed": v.get("overdue_completed", 0),
            "due_soon_completed": v.get("due_soon_completed", 0),
            "wo_url": v.get("wo_url") or "",
            "source": v.get("source") or "work_order",
            "submitter": submitter or None,
            "updated_utc": now,
        }
    state["records"] = recs
    state["updated_utc"] = now
    try:
        _graph_put_json(LOCATION_STATS_PATH, state)
        print(f"\n[location stats recorded: {loc_base} {date_str} "
              f"({len(volumes)} program(s))]", flush=True)
    except Exception as e:  # noqa: BLE001 — bookkeeping never fails the run
        print(f"\n[location stats write failed for {loc_base}: {e}]", flush=True)


def main():
    body = _load_payload()

    # IAH-only: send the per-closeout dispatch email independently of
    # reconciliation. Wrapped so a failure here never blocks reconciliation.
    # The dispatch is once-per-day: if we already sent it for this closeout's
    # date, this submission is a resubmission (edited values) — skip the dispatch
    # but still run the comparison below.
    loc_base = (body.get("6") or "").strip().upper().split("-")[0]
    if loc_base == "IAH":
        iah_date = (body.get("4") or "").strip()
        if _iah_dispatch_already_sent(iah_date):
            print(f"\n[IAH dispatch skipped — already sent for {iah_date} "
                  f"(resubmission); comparison still runs]", flush=True)
        else:
            try:
                if _send_iah_dispatch(body):
                    _record_iah_dispatch(iah_date)
            except Exception as e:  # noqa: BLE001
                print(f"\n[IAH dispatch email failed: {e}]", flush=True)

    report = reconcile(body)

    # Always log a human-readable report to the Actions console.
    print(format_report(report), flush=True)

    if report.get("skipped"):
        return  # location skipped (DFW/STL AD HOC) or unparseable — no email

    # Heartbeat for the daily monitor: record that this location submitted, so
    # the monitor can flag one that has gone quiet. EVERY reconciled closeout
    # is recorded now (Sam, 2026-10-01) — it used to be named-key (location-
    # specific) closeouts only, on the assumption that the main form's dropdown
    # stations weren't watched. They are now: the ten stations still on the
    # general Commercial Closeout 2.0 form (the PSA set + IAH/Mesa + STL/GoJet)
    # joined the monitor's watch list, and they can't be watched if they never
    # stamp the sidecar. `_record_closeout_submission` already reduces
    # 'DCA-PSA' to the bare airport code, so main-form locations key the same
    # way the named-key ones do. Skipped locations returned above and are still
    # never recorded. Best-effort: a write failure never fails the run.
    _record_closeout_submission(report.get("location"), report.get("date"),
                                report.get("submitter"))

    send_on = os.environ.get("SEND_EMAIL", "true").lower() == "true"

    # Work-order check. Default (rollout): ARRIVAL CHECK only — email Sam whether
    # this closeout's work order came through valid; no findings section, no
    # workbook writes. With WORKORDER_FINDINGS_ENABLED=true: the full analysis
    # (missed/unnecessary/off/invalid) feeds the email section + Closeout Compare
    # worksheet. Best-effort — never blocks the discrepancy email/records.
    wo_findings = []
    wo_sources = []
    wo_volumes = []
    try:
        _prune_work_order_store()             # daily-gated retention sweep (best-effort)
    except Exception as e:  # noqa: BLE001
        print(f"\n[work-order store prune skipped: {e}]", flush=True)
    try:
        _co = extract_closeout(body)          # parsed date object + location
        if WORKORDER_FINDINGS_ENABLED:
            wo_findings, wo_sources, wo_volumes = collect_work_order_findings(
                body, _co["location"], _co["date"])
            # Long-run stats: record objective nightly volume (best-effort, and
            # regardless of whether there were any findings — a clean night still
            # has planes / overdue / due-soon counts worth tracking).
            if wo_volumes:
                print(f"\n----- LOCATION VOLUME ({len(wo_volumes)} program(s)) -----", flush=True)
                for v in wo_volumes:
                    print(json.dumps(v), flush=True)
                if send_on:
                    try:
                        _record_location_stats(wo_volumes, _co["location"],
                                                _co["date"], report.get("submitter"))
                    except Exception as e:  # noqa: BLE001
                        print(f"\n[location stats record skipped: {e}]", flush=True)
            if wo_findings:
                print(f"\n----- WORK ORDER FINDINGS ({len(wo_findings)}) -----", flush=True)
                for f in wo_findings:
                    print(json.dumps(f), flush=True)
        else:
            arrivals = work_order_arrival_report(body)
            if arrivals:
                print(f"\n----- WORK ORDER ARRIVAL CHECK ({len(arrivals)}) -----", flush=True)
                for a in arrivals:
                    print(json.dumps(a), flush=True)
                if send_on:
                    send_work_order_arrival_email(_co["location"], _co.get("date"), arrivals)
                else:
                    print("[SEND_EMAIL=false — arrival email not sent]", flush=True)
    except Exception as e:  # noqa: BLE001
        print(f"\n[work order check failed: {e}]", flush=True)

    # Programs with no tracker get their nightly volume from the closeout.
    if send_on:
        try:
            _record_location_stats(closeout_only_volumes(report),
                                   report.get("location"), report.get("date"),
                                   report.get("submitter"))
        except Exception as e:  # noqa: BLE001
            print(f"\n[closeout-only stats record skipped: {e}]", flush=True)

    if report.get("has_discrepancies"):
        # Deterministic by default (no API). Only when USE_AI_DISCREPANCY_EMAIL is
        # on do we draft the narrative via the Claude API — and even then, if that
        # call fails (credits/billing, outage, transient 5xx) we fall back to the
        # deterministic summary so the email + PA records step below still go out.
        if USE_AI_DISCREPANCY_EMAIL:
            try:
                email = draft_discrepancy_email(report)   # Claude API (opt-in)
                if email is None:
                    raise RuntimeError("draft_discrepancy_email returned None")
            except Exception as e:  # noqa: BLE001 — any API failure -> deterministic
                print(f"\n[discrepancy email via Claude API failed: {e}]\n"
                      f"[falling back to deterministic discrepancy summary]", flush=True)
                email = build_discrepancy_email_deterministic(report)
        else:
            email = build_discrepancy_email_deterministic(report)  # default
    else:
        email = build_clean_email(report)         # deterministic, no API
    if email is None:
        return

    # Append the work-order section to the closeout email — a LINK to each work
    # order reviewed (so Clara/Maren can open what the closeout was compared
    # against) plus any findings. Shown whenever a work order was submitted, even
    # on an otherwise-clean closeout.
    if wo_findings or wo_sources:
        if email.get("content_type") == "HTML":
            email["body"] = email["body"] + build_work_order_section_html(wo_findings, wo_sources)
        else:
            email["body"] = email["body"] + build_work_order_section_text(wo_findings, wo_sources)

    # Log the draft so it's visible even if sending fails.
    print("\n----- EMAIL -----", flush=True)
    print(f"To: {', '.join(email['to'])}\nSubject: {email['subject']}\n", flush=True)
    print(email["body"], flush=True)

    if send_on:
        send_email_via_graph(email)
        print("\n[sent via Graph]", flush=True)
    else:
        print("\n[SEND_EMAIL=false — draft only, not sent]", flush=True)

    # Discrepancy records → Power Automate (one POST per discrepancy → one Excel
    # row). Built from the same report and runs on every non-skipped submission,
    # including clean-email runs whose only finding is a double debrief. Honors
    # SEND_EMAIL=false (draft-only: records are logged but not posted).
    records = build_discrepancy_records(report)
    if records:
        print(f"\n----- DISCREPANCY RECORDS ({len(records)}) -----", flush=True)
        for rec in records:
            print(json.dumps(rec), flush=True)
        if send_on:
            sent = post_discrepancy_records(records)
            print(f"\n[{sent}/{len(records)} discrepancy records posted to PA]",
                  flush=True)
        else:
            print("\n[SEND_EMAIL=false — discrepancy records drafted only, not posted]",
                  flush=True)

    # Work-order findings -> the "Work Order Findings" worksheet of Closeout
    # Compare.xlsx. Preferred path is the Power Automate webhook (one POST per
    # finding), since the direct Graph workbook write is WAC-blocked app-only on
    # this tenant (403). Falls back to the direct write only when no webhook URL is
    # configured, so nothing regresses before the flow is wired. Honors SEND_EMAIL.
    if wo_findings:
        if send_on:
            # Resubmission guard: don't relist a work order's findings on the
            # worksheet if that work order (by URL) was already written. The email
            # above still shows them every submission; only the persistent sheet
            # is de-duped. A different/corrected work order (new URL) still posts.
            _wo_state = _load_wo_posted()
            _to_post, _posting_urls = _filter_unposted_wo(wo_findings, wo_sources, _wo_state)
            _skipped = len(wo_findings) - len(_to_post)
            if _skipped:
                print(f"\n[work-order findings: {_skipped} row(s) skipped — work order "
                      f"already recorded (resubmission)]", flush=True)
            if not _to_post:
                print("[work-order findings: nothing new to write]", flush=True)
            else:
                wo_records = build_work_order_records(_to_post, _co["location"], _co["date"], wo_sources)
                if WORKORDER_WEBHOOK_URL:
                    print(f"\n----- WORK ORDER FINDING RECORDS ({len(wo_records)}) -----", flush=True)
                    for rec in wo_records:
                        print(json.dumps(rec), flush=True)
                    sent = post_work_order_findings(wo_records)
                    print(f"\n[{sent}/{len(wo_records)} work-order findings posted to PA]",
                          flush=True)
                    if sent:
                        _record_wo_posted(_wo_state, _posting_urls, _co["location"], _co["date"])
                else:
                    write_work_order_findings(_to_post, _co["location"], _co["date"])
        else:
            print("\n[SEND_EMAIL=false — work-order findings drafted only, not written]",
                  flush=True)


if __name__ == "__main__":
    main()
