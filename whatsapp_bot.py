from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.edge.options import Options as EdgeOptions
from selenium.common.exceptions import StaleElementReferenceException
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
import base64
import hashlib
import time
import re
import os
import glob
import shutil
import json
import sys
import subprocess
import urllib.request
import winreg
import ctypes
import schedule
from datetime import datetime, date, timedelta

# ============================================
# YOUR SETTINGS
# ============================================
CHAT_NAME      = "My Team Chat"          # exact WhatsApp chat/group name to monitor
EXCEL_FILE     = r"C:\path\to\your\alerts.xlsx"   # workbook the issues are logged to
CHECK_EVERY    = 1   # minutes between re-checks
BACKFILL_DAYS  = 7   # default days for the manual "--backfill N" re-scan override
SENDER_NAME_TAG = "Company Tag"   # common suffix in colleagues' display names (used to strip names)

# blob: links expire with the browser session. Images are stored locally on this
# laptop. At startup, IMAGE_CAPTURE_SINCE is set to the latest recorded Excel
# datetime, so calendar/backfill recovery saves images only from that point on.
IMAGE_DIR = os.path.join(os.path.expanduser("~"), "Downloads", "whatsapp_images")
IMAGE_CAPTURE_SINCE = None   # configured once by run(); import-time saves disabled
MAX_IMAGE_BYTES = 20 * 1024 * 1024

# Local safety backups — the network workbook has been lost to external deletion
# before, so keep our own daily backups on this machine and restore the newest
# one if the network file ever goes missing (instead of starting from empty).
BACKUP_DIR  = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")),
                           "whatsapp_bot", "backups")
BACKUP_KEEP = 14   # keep this many daily backups

# ── WhatsApp DESKTOP APP (Microsoft Store) ──
# The native app is WhatsApp Web hosted in a WebView2 (Edge/Chromium). We attach
# to its built-in DevTools endpoint instead of opening a separate Chrome window,
# so it uses the account you are already logged into on the desktop app.
WA_APP_ID      = r"5319275A.WhatsAppDesktop_cv1g1gvanyjgm!App"
WA_PROCESS     = "WhatsApp.Root.exe"
CDP_HOST       = "127.0.0.1"
CDP_PORT       = 9333   # dedicated to WhatsApp; never share this with other WebView2 apps
CDP_HOSTS      = ["127.0.0.1", "[::1]"]
WEBVIEW2_ENV   = "WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS"
WEBVIEW2_FLAGS = f"--remote-debugging-port={CDP_PORT} --remote-allow-origins=*"
LEGACY_WEBVIEW2_FLAGS = "--remote-debugging-port=9222 --remote-allow-origins=*"

# ============================================
# WORK WEEK (LW)  — matches the tracking sheet
# ============================================
def compute_lw(dt):
    """Fiscal work-week label, e.g. LW2601.

    EXAMPLE scheme: weeks run Saturday -> Friday and the fiscal year rolls over
    at the Saturday nearest 1 October. Adjust this to match your own
    organisation's work-week / fiscal calendar.
    """
    d = dt.date() if isinstance(dt, datetime) else dt

    def fy_week_start(year):
        oct1 = date(year, 10, 1)
        days_to_prev_sat = (oct1.weekday() - 5) % 7   # Mon=0..Sat=5,Sun=6
        prev_sat = oct1 - timedelta(days=days_to_prev_sat)
        next_sat = prev_sat + timedelta(days=7)
        return prev_sat if (oct1 - prev_sat) <= (next_sat - oct1) else next_sat

    start_this = fy_week_start(d.year)
    if d >= start_this:
        fy, start = d.year + 1, start_this
    else:
        fy, start = d.year, fy_week_start(d.year - 1)
    week = (d - start).days // 7 + 1
    return f"LW{fy % 100:02d}{week:02d}"


def parse_clock(t_str):
    """Parse a WhatsApp time token (e.g. '22:47' or '10:40 PM') -> (hour, minute)."""
    if not t_str:
        return None
    t = t_str.upper().replace('\u202f', ' ').replace('\u00a0', ' ').strip()
    for fmt in ("%I:%M %p", "%I:%M%p", "%H:%M"):
        try:
            parsed = datetime.strptime(t, fmt)
            return parsed.hour, parsed.minute
        except ValueError:
            continue
    return None

# ============================================
# CORRECT EQUIPMENT TYPOS  (fix mis-spellings before detection)
# ============================================
# Technicians sometimes mistype an equipment tag (e.g. "RBTT001" instead of
# "RBT001", "CVN12" instead of "CNV12", "SCANER" instead of "SCANNER").
# These helpers repair obvious typos so the REAL equipment is keyed into the
# data, while leaving ordinary words untouched.
#
# NOTE: the tags below are GENERIC EXAMPLES — replace them with your own
# equipment prefixes / keyword machines.

# Canonical alphabetic prefixes for coded / numbered machines.
_EQUIP_PREFIXES = ["MCA", "MCB", "RBT", "CNV", "AGV"]
_EQUIP_PREFIX_SET = set(_EQUIP_PREFIXES)

# Explicit corrections, checked before fuzzy matching.  They pin down look-alike
# codes that fuzzy matching cannot decide on its own.
_EQUIP_ALIASES = {
    # ---- coded / numbered machine prefixes ----
    "MCAA": "MCA", "MAC": "MCA",
    "MCBB": "MCB",
    "RBTT": "RBT", "RTB": "RBT",
    "CVN": "CNV", "CNVV": "CNV",
    "AGVV": "AGV", "AVG": "AGV",
    # ---- stand-alone keyword equipment ----
    "SCANER": "SCANNER", "SCANNR": "SCANNER", "SCNNER": "SCANNER",
    "CONVEYER": "CONVEYOR", "CONVYOR": "CONVEYOR", "CONVEYR": "CONVEYOR",
    "PACKR": "PACKER", "PAKER": "PACKER",
    "STATON": "STATION", "STAION": "STATION", "STATN": "STATION",
}

# Regex that matches any alias word as a stand-alone token (case-insensitive).
_EQUIP_ALIAS_RE = re.compile(
    r'\b(' + '|'.join(re.escape(k) for k in sorted(_EQUIP_ALIASES, key=len, reverse=True)) + r')\b',
    re.IGNORECASE,
)

# A token that looks like an equipment code: 2-5 letters + 1-4 digits, allowing
# one optional space between them (so "RBT 109" is read as "RBT109").
_EQUIP_CODE_RE = re.compile(r'\b([A-Za-z]{2,5})[ \t]?(\d{1,4})\b')


def _within_one_edit(a, b):
    """True if a == b or they differ by a single insert / delete / substitution."""
    if a == b:
        return True
    la, lb = len(a), len(b)
    if abs(la - lb) > 1:
        return False
    if la > lb:                       # make `a` the shorter string
        a, b, la, lb = b, a, lb, la
    i = j = 0
    seen_diff = False
    while i < la and j < lb:
        if a[i] == b[j]:
            i += 1
            j += 1
        else:
            if seen_diff:
                return False
            seen_diff = True
            if la == lb:              # substitution
                i += 1
                j += 1
            else:                     # deletion from the longer string
                j += 1
    return True


def _canonical_prefix(up):
    """Canonical equipment prefix for an upper-cased code prefix, or None when it
    is not a recognisable (possibly mis-typed) equipment code."""
    if up in _EQUIP_PREFIX_SET:
        return up
    if up in _EQUIP_ALIASES:
        return _EQUIP_ALIASES[up]
    # Fuzzy: accept only a single prefix that is one edit away.  This keeps random
    # words such as "STACK1" or "LANE3" from being mangled into equipment.
    cands = [p for p in _EQUIP_PREFIXES if _within_one_edit(up, p)]
    if len(cands) == 1:
        return cands[0]
    return None


def correct_equipment_typos(text):
    """Repair obvious equipment-name typos while leaving the rest of the text
    untouched, so the corrected tag is what gets keyed into the data."""
    if not text:
        return text

    # 0) Drop a hyphen (and any spaces around it) written between an equipment
    #    prefix and its number, e.g. "RBT-011"/"RBT - 011" -> "RBT011",
    #    "CNV-12" -> "CNV12", "AGV-002" -> "AGV002", so detection matches.
    text = re.sub(r'([A-Za-z])[ \t]*[-\u2013\u2014][ \t]*(\d)', r'\1\2', text)

    def fix_code(m):
        prefix, digits = m.group(1), m.group(2)
        canon = _canonical_prefix(prefix.upper())
        if not canon:
            return m.group(0)
        # Zero-pad to a fixed width so a remark shows "RBT020" / "CNV012",
        # matching the Equipment column.
        width = 3
        return f"{canon}{int(digits):0{width}d}"

    # 1) Coded equipment with a number, e.g. "rbtt002" -> "RBT002".
    text = _EQUIP_CODE_RE.sub(fix_code, text)

    # 2) Stand-alone mis-typed words, e.g. "SCANER" -> "SCANNER".
    text = _EQUIP_ALIAS_RE.sub(lambda m: _EQUIP_ALIASES[m.group(0).upper()], text)

    return text

# ============================================
# DETECT EQUIPMENT  (EXAMPLE equipment list — customise for your site)
# ============================================
def detect_equipment(message):
    """Best-effort equipment tag from a chat message.

    The tags below are GENERIC EXAMPLES.  Replace the numbered prefixes and
    keyword machines with the equipment used on your own line.
    """
    text = (message or "").upper()

    # Specific numbered equipment, e.g. "RBT001", "CNV12".  If any of your
    # prefixes is a substring of another, list the longer one first.
    numbered = [
        (r'\bMCA0*(\d{1,3})\b', lambda n: f"MCA{int(n):03d}"),
        (r'\bMCB0*(\d{1,3})\b', lambda n: f"MCB{int(n):03d}"),
        (r'\bRBT0*(\d{1,3})\b', lambda n: f"RBT{int(n):03d}"),
        (r'\bCNV0*(\d{1,3})\b', lambda n: f"CNV{int(n):03d}"),
        (r'\bAGV0*(\d{1,3})\b', lambda n: f"AGV{int(n):03d}"),
    ]
    for pattern, fmt in numbered:
        m = re.search(pattern, text)
        if m:
            return fmt(m.group(1))

    # Family / single-token equipment
    if 'ALL AGV' in text or 'ALL_AGV' in text:
        return "ALL_AGV"
    if re.search(r'\bAGV\b', text) or 'AGV0??' in text:
        return "AGV0??"
    for keyword, equip in (
        ("SCANNER", "Scanner"), ("CONVEYOR", "Conveyor"),
        ("PACKER", "Packer"), ("STATION", "Station"),
    ):
        if keyword in text:
            return equip

    return "UNKNOWN"


# ============================================
# EQUIPMENT NOT CURRENTLY TRACKED  (skip these)
# ============================================
# Any issue whose detected equipment is in this set is ignored (never written to
# the sheet).  Add/remove machine tags here as the tracked list changes.
# EXAMPLE: a machine that is not currently tracked.
IGNORED_EQUIPMENT = {"MCB099"}


def is_ignored_equipment(equipment):
    """True when the equipment is on the not-currently-tracked ignore list."""
    return (equipment or "").strip().upper() in IGNORED_EQUIPMENT

# ============================================
# APPROVED GENERIC ISSUES  (word-for-word master list)
# ============================================
# The "Generic Issues" column may ONLY contain one of these exact strings.
# Source: user-provided master list. Never invent new wording.
GENERIC_ISSUES = [
    "Equipment Fault.",
    "Robot System Error.",
    "Robot Program Error.",
    "Robot Gripper Issue.",
    "Conveyor Jam.",
    "Vacuum Error.",
    "Part Misplaced / Dropped.",
    "Vehicle Deadlock.",
    "Vehicle Hang / Not Moving.",
    "Vehicle Hit / Almost Hit Something.",
    "Vehicle Localization Issue.",
    "Barcode Read Error.",
    "Box Detection Error.",
    "Double Occupancy.",
    "Data Mismatch.",
    "Data Problem.",
    "Timeout Error.",
    "No Alarm.",
    "Others.",
]

_GENERIC_LOOKUP = {g.upper(): g for g in GENERIC_ISSUES}


def _validate_generic(generic):
    """Force the Generic Issue to an approved master-list entry (word for word)."""
    if generic in GENERIC_ISSUES:
        return generic
    return _GENERIC_LOOKUP.get((generic or "").upper(), "Others.")


# The "Alarm Text" column may ONLY contain one of these exact strings.
# Source: user-provided master list. Never invent new wording.
ALARM_TEXTS = [
    "Equipment Alarm (Refer to Performance Data)",
    "Data Mismatch.",
    "Data Problem.",
    "Timeout Error.",
    "Others.",
]
_ALARM_SET = set(ALARM_TEXTS)


def _validate_alarm(alarm, issue_type=None):
    """Force the Alarm Text into one of the approved ALARM_TEXTS values.

    classify_issue may compute a finer-grained alarm string, but the sheet's
    Alarm Text column may ONLY ever contain one of the approved values.
    """
    if alarm in _ALARM_SET:
        return alarm
    a = (alarm or "").upper()
    t = (issue_type or "").upper()
    # A real equipment alarm code ([Exxx]) or a conveyor fault is an equipment alarm.
    if re.search(r'\[E\d+\]', alarm or "") or "CONVEYOR" in a or "EQUIPMENT" in a:
        return "Equipment Alarm (Refer to Performance Data)"
    if t == "MISMATCH" or "MISMATCH" in a:
        return "Data Mismatch."
    if "TIME" in a and "OUT" in a:
        return "Timeout Error."
    if "DATA" in a:
        return "Data Problem."
    return "Others."

# ============================================
# CLASSIFY ISSUE  -> (Generic Issue, Type, Alarm Text)
# ============================================
# Ordered keyword rules. First match wins. The Generic Issue -> Type -> default
# Alarm groupings (and the rule order) were derived from how the team has
# actually been classifying chat-typed entries in the Production Tracking sheet.
ISSUE_RULES = [
    # NOTE: EXAMPLE rules — first match wins.  The generic-issue strings must
    # exist (word for word) in GENERIC_ISSUES above; alarm strings are normalised
    # by _validate_alarm().  Replace these with your own keyword -> issue mapping.

    # ── Robot ──
    (r'ROBOT SYSTEM ERROR|SYSTEM ERROR',
     "Robot System Error.", "SOFTWARE", "[E001] Robot System Error"),
    (r'ROBOT PROGRAM ERROR|PROGRAM ERROR|PROCESS TIME TOO LONG',
     "Robot Program Error.", "SOFTWARE", "[E002] Robot Program Error"),
    (r'GRIPPER|SUCTION LOST|CLAMP',
     "Robot Gripper Issue.", "HARDWARE", "Others."),

    # ── Vacuum / pick-place ──
    (r'VACUUM|VAC\.? ON|PICK ?PLACE|\bPP\b',
     "Vacuum Error.", "HARDWARE", "[E003] Vacuum Timeout"),

    # ── Conveyor ──
    (r'CONVEYOR|\bJAM\b|JAMMED|BELT STOP|OVER ?RUN',
     "Conveyor Jam.", "HARDWARE", "Equipment Alarm (Refer to Performance Data)"),

    # ── Parts dropped / misplaced ──
    (r'DROP|MISPLACE[D]?|OUT OF POCKET|FELL|DISPLACED',
     "Part Misplaced / Dropped.", "HARDWARE", "Others."),

    # ── Vehicle (AGV) ──
    (r'DEADLOCK|STUCK AT LANE',
     "Vehicle Deadlock.", "SOFTWARE", "Others."),
    (r'LOCALI[SZ]ATION',
     "Vehicle Localization Issue.", "SOFTWARE", "Others."),
    (r'HIT EACH OTHER|ALMOST HIT|\bHIT\b',
     "Vehicle Hit / Almost Hit Something.", "HARDWARE", "Others."),
    (r'NOT MOVING|STUCK IN LANE|\bHANG\b|NOT RESPONDING',
     "Vehicle Hang / Not Moving.", "HARDWARE", "Others."),

    # ── Detection / barcode ──
    (r'BOX DETECTION|NO BOX DETECTED',
     "Box Detection Error.", "HARDWARE", "Box Detection Error"),
    (r'BADREAD|BAD READ|UNKNOWN BOX|BARCODE|BCR READ (FAIL|NG)|READ FAIL',
     "Barcode Read Error.", "HARDWARE", "Others."),

    # ── Occupancy / mismatch ──
    (r'DOUBLE OCCUPANCY|PORT NOT EMPTY|TRANSFER BLOCK|NON EMPTY',
     "Double Occupancy.", "HARDWARE", "Others."),
    (r'ACCOUNTS DO NOT MATCH|LOT MISMATCH|DATA MISMATCH|\bMISMATCH\b',
     "Data Mismatch.", "MISMATCH", "Data Mismatch."),

    # ── Generic data problem / timeouts / catch-alls ──
    (r'DATA PROBLEM|NO JOB|NO TASK|FAIL(ED)? TASK|WAITING TO UNLOAD',
     "Data Problem.", "SOFTWARE", "Data Problem."),
    (r'BOX TIME ?OUT|TRANSFER TIME ?OUT|\bTIME ?OUT\b|TIMED OUT',
     "Timeout Error.", "SOFTWARE", "Timeout Error."),
    (r'NO ALARM',
     "No Alarm.", "OTHERS", "Others."),
]


# Mobile robots are software/control systems by default. Only explicitly
# physical events (collision, dropped/damaged material, etc.) remain HARDWARE.
MOBILE_ROBOT_PHYSICAL_GENERIC_ISSUES = {
    "Vehicle Hit / Almost Hit Something.",
    "Part Misplaced / Dropped.",
}
_MOBILE_ROBOT_PHYSICAL_RE = re.compile(
    r'\b(?:HIT(?:\s+EACH\s+OTHER)?|ALMOST\s+HIT|COLLISION|CRASH(?:ED)?|'
    r'DROP(?:PED|PING)?|MISPLACE(?:D)?|OUT\s+OF\s+POCKET|'
    r'DAMAG(?:E|ED)|BROKEN|BENT|BUMPER|WHEEL)\b',
    re.IGNORECASE,
)


def is_mobile_robot_equipment(equipment):
    """True for numbered/unknown AGVs and the ALL_AGV family row."""
    value = (equipment or "").strip().upper()
    return value.startswith("AGV") or value == "ALL_AGV"


def normalize_mobile_robot_issue_type(message, equipment, generic_issue,
                                      issue_type):
    """Apply the mobile-robot software-default policy with physical exceptions."""
    if not is_mobile_robot_equipment(equipment):
        return issue_type
    if (issue_type or "").upper() == "MISMATCH":
        return "MISMATCH"
    if (generic_issue in MOBILE_ROBOT_PHYSICAL_GENERIC_ISSUES
            or _MOBILE_ROBOT_PHYSICAL_RE.search(message or "")):
        return "HARDWARE"
    return "SOFTWARE"


def classify_issue(message, equipment="UNKNOWN"):
    """Return (generic_issue, type, alarm_text) for a chat message.

    The Generic Issue is always one of the approved GENERIC_ISSUES entries
    (word for word) — never a freely-invented string.
    """
    text = (message or "").upper()

    # An explicit [Exxx] alarm code in the message always wins for Alarm Text.
    explicit = re.search(r'\[E\d+\][^|\n]*', message or "", re.IGNORECASE)
    explicit_alarm = re.sub(r'\s+', ' ', explicit.group(0)).strip() if explicit else None

    generic, issue_type, alarm = None, None, None

    for pattern, g, t, a in ISSUE_RULES:
        if re.search(pattern, text):
            generic, issue_type, alarm = g, t, a
            break

    if generic is None:
        # Equipment-driven fallbacks when no keyword matched (EXAMPLES).
        if equipment.startswith("RBT"):
            generic, issue_type, alarm = ("Robot System Error.", "SOFTWARE",
                                          "[E001] Robot System Error")
        elif is_mobile_robot_equipment(equipment):
            generic, issue_type, alarm = "Others.", "SOFTWARE", "Others."
        elif equipment.startswith("CNV"):
            generic, issue_type, alarm = ("Conveyor Jam.", "HARDWARE",
                                          "Equipment Alarm (Refer to Performance Data)")
        else:
            # Generic catch-all.
            generic, issue_type, alarm = "Others.", "HARDWARE", "Others."

    # Never emit a Generic Issue outside the approved master list (word for word).
    generic = _validate_generic(generic)

    issue_type = normalize_mobile_robot_issue_type(
        message, equipment, generic, issue_type
    )

    # The Alarm Text column must always be one of the approved values.
    alarm = _validate_alarm(explicit_alarm or alarm, issue_type)

    return generic, issue_type, alarm


# ============================================
# IGNORE "ISSUE RESOLVED" CHATTER
# ============================================
# A message that only reports a machine has recovered / is running again / the
# issue is fixed is a status update, not an open issue, so it is skipped.
# Messages that say the issue is NOT fixed ("not recovered", "recovery pending",
# "running low") are always kept.

_RESOLVED_RE = re.compile(
    r'\b('
    r'recover(?:ed|y)|'
    r'resolved|restored|rectified|'
    r'fixed|solved|settled|cleared|resumed|'
    r'back\s+(?:to\s+)?(?:normal|online|up|running|production)|'
    r'up\s+and\s+running|'
    r'(?:now|already|back|again)\s+running|'
    r'running\s+(?:now|fine|well|ok(?:ay)?|normal(?:ly)?|good|again|smoothly|stable)|'
    r'(?:all\s+)?good\s+now|ok(?:ay)?\s+now|normal\s+now|working\s+now|'
    r'issue\s+(?:resolved|fixed|cleared|gone|closed)|'
    r'problem\s+(?:resolved|fixed|gone|cleared)|'
    r'done|completed?'
    r')\b',
    re.IGNORECASE,
)

_NOT_RESOLVED_RE = re.compile(
    r'('
    r'\b(?:not|never|cannot|can\'?t|cant|couldn\'?t|could\s+not|'
    r'won\'?t|will\s+not|unable(?:\s+to)?|fail(?:ed|s|ing)?(?:\s+to)?|'
    r'isn\'?t|aren\'?t|wasn\'?t|weren\'?t|yet\s+to|not\s+yet)\b'
    r'[\w\s]{0,15}?'
    r'\b(?:recover\w*|resolv\w*|fix\w*|restor\w*|run\w*|running|clear\w*|resum\w*|normal|online|up|done|complet\w*)\b'
    r'|\bno\s+(?:recover\w*|sign\s+of\s+recover\w*|improvement)\b'
    r'|\bnot\s+running\b|\bnot\s+recovered\b'
    r'|\bstill\s+(?:not|down|hang\w*|stuck|pending|the\s+same|no)\b'
    r'|\b(?:recover\w*|recovery)\s+(?:pending|needed|required|in\s+progress|ongoing|on\s+going)\b'
    r'|\b(?:pending|need(?:ed|s)?|require[ds]?)\s+(?:\w+\s+){0,2}?recover\w*'
    r'|\brunning\s+(?:low|out|short|behind|slow)\b'
    r')',
    re.IGNORECASE,
)


def is_resolved_message(text):
    """True when a message only reports the issue is already fixed (recovered /
    recovery done / running again), so it can be skipped.  Messages that say it
    is NOT fixed ("not recovered", "cannot run", "recovery pending", "running
    low") return False so they are kept."""
    t = (text or "").lower()
    if not t:
        return False
    if _NOT_RESOLVED_RE.search(t):
        return False
    return bool(_RESOLVED_RE.search(t))


# A short acknowledgement / "issue solved" reply that gets appended to the end
# of an issue message (often a quoted reply), e.g. "... gripper error Recover",
# "... waiting for material Reached and unloaded", "... 1 more round Noted",
# "Removed and pass to TL Sam thanks for support".  Only the trailing clause is
# removed, so the equipment issue in front is kept.
_TRAIL_RESOLVED_RE = re.compile(
    r'\s*(?:'
    r'\b(?:\w+\s+)?thank(?:s\b|\s*you\b)'              # "thanks", "Sam thanks", "thank you"
    r'|\breached\s+and\s+unloaded\b'                    # material delivered reply
    r'|\b(?:noted|acknowledged|recover(?:ed|y)?|resolved|'
    r'restored|rectified|fixed|solved|settled|cleared|resumed)\b'
    r')(?:\s+\w+){0,4}\s*$',
    re.IGNORECASE,
)

# A handoff / disposition that follows the actual problem, e.g. "pass to TL",
# "pass to HL", "pass TS to TL", "Bundle pass to TL", "Removed and pass to TL",
# "will unloading and pass to TL".  Only TL / HL destinations are removed (as a
# bounded phrase, not to end-of-line), so a real "... to <place>" inside an
# issue is left alone and an issue that comes after the handoff is kept.  A
# "from TS" is protected so only a "TS"/"Ts" object actually being passed drops.
_HANDOFF_RE = re.compile(
    r'\s*'
    r'(?:\b(?:and|removed?|unload(?:ed|ing)?|will|bundle)\s+)*'
    r'(?:(?<!from\s)\bts\s+)?'
    r'pass(?:es|ed|ing)?(?:\s+\w+)?\s+to\s+(?-i:TL|HL)\b',
    re.IGNORECASE,
)

# Disposition actions taken on the unit that follow the problem, e.g. "manual
# load to station", "will manual load to", "Direct box to lane 4".  Removed as a
# bounded phrase (verb + one destination word) so an issue elsewhere is kept.
_ACTION_RE = re.compile(
    r'\s*\b(?:'
    r'(?:will\s+)?manual\s+load\s+to'
    r'|direct\s+\w+\s+to'
    r')(?:\s+\w+)?',
    re.IGNORECASE,
)

# "Replaced <something> ..." describes the fix that was applied; everything from
# "Replaced" to the end is dropped so only the problem in front stays.  A bare
# "... to be replaced" (no object after) is left alone — it is the problem.
_REPLACED_RE = re.compile(r'\s*\breplaced\s+\w+.*$', re.IGNORECASE)


def _collapse_doubled(text):
    """Collapse an immediately repeated block ("... B B" -> "... B"), e.g. a
    capture whose whole message (or its body after a short prefix) was
    duplicated.  Only an exact adjacent repeat at the end is removed."""
    if not text:
        return text
    words = text.split()
    changed = True
    while changed:
        changed = False
        n = len(words)
        for k in range(n // 2, 1, -1):
            if words[n - 2 * k:n - k] == words[n - k:]:
                del words[n - k:]
                changed = True
                break
    return " ".join(words)


# Connector words that are meaningless dangling at the end of a remark (usually
# exposed after a trailing clause was stripped, e.g. "... by system at").
_ORPHAN_TAIL = {
    "at", "to", "from", "and", "or", "for", "by", "the", "a", "an", "of",
    "due", "with", "in", "on", "into", "onto", "then", "via", "per", "as",
}


def _trim_orphans(text):
    """Drop trailing orphan connector words left behind after stripping."""
    if not text:
        return text
    words = text.split()
    while words and words[-1].lower() in _ORPHAN_TAIL:
        words.pop()
    return " ".join(words)


def strip_resolution_tail(text):
    """Reduce a remark to just the equipment problem: collapse a doubled capture,
    drop a "pass ... to TL" handoff, a disposition action ("manual load to ...",
    "Direct box to ...", "Replaced ...") and any trailing acknowledgement /
    "issue solved" reply (e.g. "... gripper error Recover" -> "... gripper
    error"), then trim dangling connector words.  A message that reports the
    issue is NOT solved ("not recovered") keeps its resolution words."""
    if not text:
        return text
    s = _collapse_doubled(re.sub(r'\s+', ' ', text).strip())
    s = _HANDOFF_RE.sub(' ', s)
    s = _ACTION_RE.sub(' ', s)
    s = _REPLACED_RE.sub(' ', s)
    s = re.sub(r'\s{2,}', ' ', s).strip()
    for _ in range(3):
        if _NOT_RESOLVED_RE.search(s):
            break
        new = _TRAIL_RESOLVED_RE.sub('', s).strip()
        if new == s:
            break
        s = new
    return _trim_orphans(s)


# An equipment problem is recognised by at least one of these symptom keywords.
# A remark with none (a pure action, status update or image caption) is not an
# open issue for this sheet, so it is dropped.  Add new symptom words here.
SYMPTOM_WORDS = {
    "error", "errors", "alarm", "alarms", "fault", "faulty", "fail", "failed",
    "failure", "stuck", "stucked", "jam", "jammed", "hang", "hung", "hanging",
    "deadlock", "stoppage", "stoppages", "down", "halt", "halted", "stop",
    "stopped", "freeze", "frozen", "timeout", "overrun", "exceed", "exceeds",
    "exceeded", "damage", "damaged", "broken", "break", "crack", "cracked",
    "chipped", "warppage", "warpage", "mismatch", "mismatched", "unknown",
    "unreached", "association", "encounter", "encountered",
    "badread", "badmark", "misalign", "misaligned", "collision", "occupancy",
    "leak", "vacuum", "abnormal", "defect", "missing", "lost", "offline",
    "disconnect", "disconnected", "waiting", "wait", "cannot", "unable",
    "reject", "rejected", "scrap", "trip", "tripped", "warning",
    "delay", "delayed", "late", "slow", "short",
}


def has_symptom(text):
    """True when a remark names an actual equipment problem (it contains a
    symptom keyword).  Pure actions / status updates / image captions have none
    and so are not treated as issues."""
    if not text:
        return False
    return any(t in SYMPTOM_WORDS for t in re.findall(r"[a-z0-9]+", text.lower()))


# When an issue lists alternatives separated by " / " or " or ", only the front
# part is kept.  A slash without an adjacent space (e.g. "A/B", "18/06/2026")
# is NOT treated as a separator, so coded tags and dates stay intact.
_FRONT_SPLIT_RE = re.compile(r'\s+/\s*|\s*/\s+|\s+or\s+', re.IGNORECASE)


def take_front_part(text):
    """Keep only the part before the first " / " or " or " separator.

    "RBT002 DATA MISMATCH / MANUAL UNLOAD" -> "RBT002 DATA MISMATCH"
    "RBT002 data mismatch or manual unload" -> "RBT002 data mismatch"
    Slashes without surrounding spaces (A/B, dates) are left untouched.
    """
    if not text:
        return text
    m = _FRONT_SPLIT_RE.search(text)
    if m:
        return text[:m.start()].rstrip()
    return text


# A timestamp WhatsApp appends to a captured message, e.g. "3:24 am", "9 56 am",
# "13:24", "3.24 pm".
_TRAIL_TIME_RE = re.compile(
    r'\s*\b\d{1,2}[:.\s]\d{2}\s*[ap]\.?\s?m\.?\s*$'
    r'|\s*\b\d{1,2}:\d{2}\s*$',
    re.IGNORECASE,
)

# WhatsApp tags an edited message with "Edited" beside the timestamp; when that
# footer leaks into the captured text it looks like "Edited12 28 pm".
_TRAIL_EDITED_RE = re.compile(
    r'\s*\bEdited\s*\d{1,2}[:.\s]\d{2}\s*[ap]\.?\s?m\.?\s*$',
    re.IGNORECASE,
)

# Technician WhatsApp display names end with a company tag (SENDER_NAME_TAG),
# e.g. "Sam Company Tag" or "Alex(Company Tag)". Name words are Capitalised
# (capital + lowercase) so plain words like "to" and all-caps abbreviations like
# "TL"/"TS" are left alone.
_tag_pat = r"\s+".join(re.escape(w) for w in SENDER_NAME_TAG.split())
_NAME_SUFFIX_RE = re.compile(
    r"\s*[A-Z][a-z]+[\s(]+(?i:" + _tag_pat + r")\)?\s*$"
) if _tag_pat else re.compile(r"(?!)")

# Names to strip from a captured message even when it has no sender metadata
# (e.g. an image message), for colleagues whose display name has no company tag.
# Tagged names are removed automatically by _NAME_SUFFIX_RE, and the live monitor
# also learns every sender from the chat metadata at run time.  Add any extra
# plain names to strip here (EXAMPLES below).
IGNORE_NAMES = ["Alex Tan", "Jordan Lee", "Sam Wong", "Pat"]

_KNOWN_SENDERS = set()


def _sender_name_variants(name):
    """Useful removable variants of a WhatsApp display/participant name."""
    raw = re.sub(r'\s+', ' ', (name or '')).strip(' ,:')
    raw = re.sub(r'^Maybe\s+', '', raw, flags=re.IGNORECASE).strip()
    raw = re.sub(r'\s+\+?\d[\d\s-]{6,}$', '', raw).strip()
    if not raw or raw.casefold() in {"you", "unknown"}:
        return set()
    if re.fullmatch(r'\+?[\d\s-]+', raw):
        return set()

    variants = {raw}
    base = re.sub(r'\s*\([^)]*\)?\s*$', '', raw).strip()
    if base:
        variants.add(base)
    if SENDER_NAME_TAG:
        tag = r'\s+'.join(re.escape(w) for w in SENDER_NAME_TAG.split())
        untagged = re.sub(r'\s*\(?\s*' + tag + r'\s*\)?\s*$', '', raw,
                          flags=re.IGNORECASE).strip()
        if untagged:
            variants.add(untagged)

    blocked = {"you", "unknown", "support", "tech", "tl", "ts"}
    return {
        v for v in variants
        if v.casefold() not in blocked and len(re.sub(r'[^A-Za-z]', '', v)) >= 2
    }


def _register_sender(name):
    _KNOWN_SENDERS.update(_sender_name_variants(name))


for _initial_name in IGNORE_NAMES:
    _register_sender(_initial_name)


def _register_group_participants(driver):
    """Learn participant display names from the open group's header."""
    try:
        subtitles = driver.find_elements(
            By.CSS_SELECTOR, '#main header [data-testid="chat-subtitle"]'
        )
        for subtitle in subtitles:
            value = (subtitle.get_attribute("title")
                     or subtitle.get_attribute("textContent")
                     or subtitle.get_attribute("innerText") or "")
            for participant in value.split(','):
                _register_sender(participant)
    except Exception:
        pass


def _remove_known_people(text, extra_names=()):
    """Remove dynamically learned person names anywhere in text."""
    s = text or ""
    names = set(_KNOWN_SENDERS)
    for name in extra_names:
        names.update(_sender_name_variants(name))
    for name in sorted(names, key=len, reverse=True):
        flexible = re.escape(name).replace(r'\ ', r'\s+')
        annotation = r'(?:\s*\([^)]*\))?'
        if SENDER_NAME_TAG:
            tag_words = SENDER_NAME_TAG.split()
            full_tag = r'\s+'.join(re.escape(w) for w in tag_words)
            short_tag = re.escape(tag_words[0])
            annotation += r'(?:\s+(?:' + full_tag + r'|' + short_tag + r'))?'
        s = re.sub(r'(?<!\w)' + flexible + annotation + r'(?!\w)', ' ', s,
                   flags=re.IGNORECASE)
    return re.sub(r'\s+', ' ', s).strip()


def strip_message_meta(text, sender):
    """Remove a trailing timestamp and any person's name that WhatsApp appends to
    the captured message text
    (e.g. "... pass TS to TL Sam Company Tag 3:24 am" -> "... pass TS to TL")."""
    if not text:
        return text
    s = re.sub(r'\s+', ' ', text).strip()

    for _ in range(5):
        before = s
        s = _TRAIL_EDITED_RE.sub('', s).strip()
        s = _TRAIL_TIME_RE.sub('', s).strip()
        s = _NAME_SUFFIX_RE.sub('', s).strip()
        s = _remove_known_people(s, [sender])
        if s == before:
            break
    return s


def clean_remarks(message):
    """Collapse whitespace; keep the full message (incl. equipment) as remarks."""
    return re.sub(r'\s+', ' ', (message or "")).strip()


# Actions / Remarks may contain only letters, digits and single spaces.  Emojis
# and punctuation (",", "?", "!", "_", ...) are stripped.  Two exceptions are
# kept: the vehicle family token "AGV0??", and a decimal number like "0.25" (a
# time such as "0.25HRS") whose "." is preserved.
_REMARKS_TOKEN_RE = re.compile(r'(AGV0\?+|\d+\.\d+)|([^A-Za-z0-9 ]+)', re.IGNORECASE)


def sanitize_remarks(text):
    """Keep only letters, digits and spaces in the Actions / Remarks text,
    removing emojis and every other special character.  The "AGV0??" equipment
    token is the only exception — its question marks are kept."""
    if not text:
        return text
    cleaned = _REMARKS_TOKEN_RE.sub(lambda m: m.group(1) if m.group(1) else " ", text)
    return re.sub(r"\s+", " ", cleaned).strip()


# Greetings, politeness and sign-offs that carry no tracking value.  They are
# stripped from Actions / Remarks so only the real issue text remains, e.g.
# "Hi TL. pls help. part fail at RBT-002. Tq" -> "part fail at RBT002".
_GREETING_RE = re.compile(
    r'\b(?:h(?:i+|ello|ey)|dear|good\s+(?:morning|afternoon|evening|day)|'
    r'g(?:d|ood)?\s*(?:morning|mrng)|mornin[g\u2019\']?|gm)\b'
    r'(?:[\s,]+(?:tech\s+support|tech|tl|ts|all|team|boss|sir|mam|ma\'?am|guys|bro|sifu|en|pn|tuan))*'
    r'(?:[\s,]+(?:pls\s+|plz\s+|please\s+|kindly\s+)?(?:help|assist|advise|check|look|see)'
    r'(?:[\s,]+(?:check|this|here|me))?)?',
    re.IGNORECASE,
)
_POLITE_RE = re.compile(
    r'\b(?:pls+|plz|please|kindly)\s+'
    r'(?:help|assist|advise|advice|check|support|look|see|do\s+the\s+needful)\b'
    r'|\b(?:pls+|plz|please|kindly)\b',
    re.IGNORECASE,
)
_THANKS_RE = re.compile(
    r'\b(?:tq+(?:vm|sm)?|tqvm|tqsm|thank\s*(?:you|u|s)?|thanks|thx|tks|ty|'
    r'cheers|noted|much\s+appreciated|appreciate[ds]?|be\s+happy)\b',
    re.IGNORECASE,
)


def strip_pleasantries(text):
    """Remove greetings ("hi TL", "good morning"), politeness ("pls help",
    "kindly check") and sign-offs ("tq", "thanks") so only the real issue is
    kept in Actions / Remarks."""
    if not text:
        return text
    s = _GREETING_RE.sub(" ", text)
    s = _POLITE_RE.sub(" ", s)
    s = _THANKS_RE.sub(" ", s)
    # Tidy the punctuation / spaces left behind by the removals, but keep a
    # decimal point inside a number (e.g. "0.25").
    s = re.sub(r'\s*(?:(?<!\d)\.(?!\d)|[,;:!])+\s*', ' ', s)
    s = re.sub(r'\s{2,}', ' ', s).strip(" .,;:!-\u2013\u2014")
    return s


# Common non-equipment word typos seen in the chat, fixed inside the remarks.
_WORD_TYPOS = {
    "LAODING": "LOADING", "LODING": "LOADING", "LOADIN": "LOADING", "LOADNG": "LOADING",
    "UNLAODING": "UNLOADING", "UNLODING": "UNLOADING", "UNLOADIN": "UNLOADING",
}
_WORD_TYPO_RE = re.compile(r'\b(' + '|'.join(_WORD_TYPOS) + r')\b', re.IGNORECASE)

# In-progress status chatter dropped from the END of a remark ("doing now",
# "in progress"), with a stray leading count ("A1 2 doing now" -> "A1").
_STATUS_TAIL_RE = re.compile(
    r'[ \t]*\b\d{0,3}[ \t]*(?:doing(?:[ \t]+now)?|in[ \t]+progress|on[ \t]?going|ongoing|wip)\b.*$',
    re.IGNORECASE,
)

def normalize_remark_words(text):
    """Normalise a duration ("1hour" / "2 hrs" -> "1HRS") and fix common word
    typos ("Laoding" -> "LOADING")."""
    if not text:
        return text
    text = re.sub(r'\b(\d+)[ \t]*(?:hours?|hrs?)\b', r'\1HRS', text, flags=re.IGNORECASE)
    text = _WORD_TYPO_RE.sub(lambda m: _WORD_TYPOS[m.group(0).upper()], text)
    return text


def format_remarks(message, equipment):
    """Actions / Remarks always lead with the equipment name, then what happened.

    e.g. "RBT002 gripper error, arm stuck". When the equipment token is
    already inside the message it is removed first so the name is not repeated.
    Greetings / politeness / sign-offs ("hi TL", "pls help", "tq") are dropped
    and the text is upper-cased.
    (Tip: add per-equipment formatting branches here if a machine needs them.)
    """
    body = normalize_remark_words(strip_pleasantries(clean_remarks(message)))

    if equipment and equipment != "UNKNOWN":
        # Remove an existing mention of the equipment from the body, tolerating
        # missing zero-padding or a space (e.g. "RBT 11" / "RBT11" for "RBT011"),
        # plus a preposition that introduced it ("at"/"on"/"in"/"for"), then
        # lead with the canonical equipment name.
        mnum = re.match(r'^([A-Za-z]+)(\d+)$', equipment)
        if mnum:
            equip_re = r'\b' + re.escape(mnum.group(1)) + r'[ \t]?0*' + str(int(mnum.group(2))) + r'\b'
        else:
            equip_re = re.escape(equipment)
        without = re.sub(r'(?:\b(?:at|on|in|for|@)\s+)?' + equip_re, '', body, flags=re.IGNORECASE)
        without = _STATUS_TAIL_RE.sub('', without)
        without = re.sub(r'\s{2,}', ' ', without).strip(" :;-,.\u2013\u2014")
        return strip_resolution_tail(sanitize_remarks(f"{equipment} {without}")).upper()

    body = _STATUS_TAIL_RE.sub('', body)
    return strip_resolution_tail(sanitize_remarks(body)).upper()


def extract_image_link(bubble):
    """Return a best-effort image URL from a WhatsApp message bubble.

    Prefers a real http(s) media URL, then a blob: URL, then any other source
    or a CSS background-image. Emoji and avatar thumbnails are ignored.
    """
    https_url = blob_url = other_url = None
    try:
        for img in bubble.find_elements(By.CSS_SELECTOR, 'img[src]'):
            src = (img.get_attribute("src") or "").strip()
            if not src:
                continue
            cls = (img.get_attribute("class") or "").lower()
            low = src.lower()
            if 'emoji' in cls or 'emoji' in low or 'avatar' in low:
                continue
            if low.startswith('http') and https_url is None:
                https_url = src
            elif low.startswith('blob:') and blob_url is None:
                blob_url = src
            elif other_url is None:
                other_url = src
    except Exception:
        pass

    if https_url or blob_url or other_url:
        return https_url or blob_url or other_url

    # CSS background-image fallback (some thumbnails render this way).
    try:
        for el in bubble.find_elements(By.CSS_SELECTOR, '[style*="background-image"]'):
            style = el.get_attribute("style") or ""
            m = re.search(r'url\((["\']?)(.*?)\1\)', style)
            if m and m.group(2):
                return m.group(2).strip()
    except Exception:
        pass

    return ""


def bubble_has_image(bubble):
    """True when a bubble contains a photo/image, even if its source has not
    loaded yet, so caption-less images are still recorded in the tracker."""
    try:
        for img in bubble.find_elements(By.CSS_SELECTOR, 'img[src]'):
            cls = (img.get_attribute("class") or "").lower()
            src = (img.get_attribute("src") or "").strip().lower()
            if not src or 'emoji' in cls or 'emoji' in src or 'avatar' in src:
                continue
            if (src.startswith('blob:') or src.startswith('http')
                    or src.startswith('data:image')):
                return True
    except Exception:
        pass
    for sel in ('div[aria-label*="image" i]', 'div[aria-label*="photo" i]'):
        try:
            if bubble.find_elements(By.CSS_SELECTOR, sel):
                return True
        except Exception:
            continue
    return False


# ============================================
# SAVE WHATSAPP IMAGES PERSISTENTLY
# ============================================
_SAVED_IMAGE_CACHE = {}


def _bubble_message_id(driver, bubble):
    """Stable-ish WhatsApp DOM id used to group files from one message."""
    try:
        value = driver.execute_script(
            "let e=arguments[0];"
            "while(e && e!==document.body){"
            " const id=e.getAttribute('data-id'); if(id)return id;"
            " const tid=e.getAttribute('data-testid')||'';"
            " if(tid.startsWith('conv-msg-'))return tid.slice(9);"
            " e=e.parentElement;"
            "} return '';", bubble
        ) or ""
    except Exception:
        value = ""
    safe = re.sub(r'[^A-Za-z0-9_-]+', '_', str(value)).strip('_')
    return safe[-48:] if safe else "message"


def _image_extension(content_type, data):
    """Choose an extension from MIME type or common image magic bytes."""
    mime = (content_type or "").split(";", 1)[0].strip().lower()
    by_mime = {
        "image/jpeg": ".jpg", "image/jpg": ".jpg", "image/png": ".png",
        "image/webp": ".webp", "image/gif": ".gif", "image/bmp": ".bmp",
        "image/tiff": ".tif", "image/heic": ".heic", "image/heif": ".heif",
    }
    if mime in by_mime:
        return by_mime[mime]
    if data.startswith(b"\xff\xd8\xff"):
        return ".jpg"
    if data.startswith(b"\x89PNG\r\n\x1a\n"):
        return ".png"
    if data.startswith((b"GIF87a", b"GIF89a")):
        return ".gif"
    if data.startswith(b"RIFF") and data[8:12] == b"WEBP":
        return ".webp"
    return ".img"


def _fetch_image_payloads(driver, bubble):
    """Fetch rendered image sources inside the authenticated WhatsApp page."""
    script = r"""
      const root=arguments[0], done=arguments[arguments.length-1];
      const urls=[];
      for(const img of root.querySelectorAll('img[src]')){
        const src=(img.currentSrc||img.src||'').trim();
        const meta=((img.className||'')+' '+(img.getAttribute('data-testid')||'')+' '+src).toLowerCase();
        if(!src || /emoji|avatar|profile|sticker/.test(meta))continue;
        if(!urls.includes(src))urls.push(src);
      }
      const bg=/url\((["']?)(.*?)\1\)/;
      for(const el of root.querySelectorAll('[style*="background-image"]')){
        const m=bg.exec(el.getAttribute('style')||'');
        const src=m && m[2] ? m[2].trim() : '';
        if(src && !/emoji|avatar|profile/i.test(src) && !urls.includes(src))urls.push(src);
      }
      Promise.all(urls.map(async src => {
        try{
          const response=await fetch(src,{credentials:'include'});
          if(!response.ok && !src.startsWith('blob:'))return null;
          const blob=await response.blob();
          if(!blob || !blob.size)return null;
          const data=await new Promise((resolve,reject)=>{
            const reader=new FileReader(); reader.onload=()=>resolve(reader.result);
            reader.onerror=()=>reject(reader.error); reader.readAsDataURL(blob);
          });
          return {src:src,type:blob.type||'',size:blob.size,data:data};
        }catch(e){return null;}
      })).then(items=>done(items.filter(Boolean))).catch(()=>done([]));
    """
    try:
        driver.set_script_timeout(45)
        return driver.execute_async_script(script, bubble) or []
    except Exception as e:
        print(f"   image fetch failed ({type(e).__name__}: {e})")
        return []


def save_whatsapp_images(driver, bubble, msg_dt):
    """Persist images from one message and return absolute file paths."""
    message_id = _bubble_message_id(driver, bubble)
    cache_key = (message_id, msg_dt.strftime("%Y%m%d_%H%M"))
    cached = _SAVED_IMAGE_CACHE.get(cache_key)
    if cached and all(os.path.exists(path) for path in cached):
        return list(cached)

    payloads = _fetch_image_payloads(driver, bubble)
    if not payloads:
        return []

    message_folder = os.path.join(
        IMAGE_DIR, msg_dt.strftime("%Y-%m-%d"),
        f"{msg_dt:%H%M}_{message_id}"
    )
    paths = []
    for item in payloads:
        try:
            encoded = str(item.get("data") or "")
            if "," not in encoded:
                continue
            data = base64.b64decode(encoded.split(",", 1)[1], validate=True)
            if not data or len(data) > MAX_IMAGE_BYTES:
                continue
            digest = hashlib.sha256(data).hexdigest()[:16]
            extension = _image_extension(item.get("type"), data)
            os.makedirs(message_folder, exist_ok=True)
            path = os.path.join(message_folder, f"image_{len(paths)+1}_{digest}{extension}")
            if not os.path.exists(path):
                temporary = path + f".{os.getpid()}.tmp"
                with open(temporary, "wb") as handle:
                    handle.write(data)
                    handle.flush()
                    os.fsync(handle.fileno())
                os.replace(temporary, path)
            paths.append(path)
        except Exception as e:
            print(f"   could not save one WhatsApp image ({e})")

    if paths:
        _SAVED_IMAGE_CACHE[cache_key] = tuple(paths)
        print(f"   saved {len(paths)} WhatsApp image(s) to '{message_folder}'.")
    return paths


def image_hyperlink_target(paths):
    """A direct file target for one image, or its message folder for an album."""
    if not paths:
        return ""
    return paths[0] if len(paths) == 1 else os.path.dirname(paths[0])


def configure_image_capture_since(excel_latest):
    """Set this run's inclusive image cutoff from Excel's latest datetime."""
    global IMAGE_CAPTURE_SINCE
    if not isinstance(excel_latest, datetime):
        IMAGE_CAPTURE_SINCE = None
        return None
    IMAGE_CAPTURE_SINCE = excel_latest.replace(second=0, microsecond=0)
    return IMAGE_CAPTURE_SINCE


def should_persist_message_images(msg_dt, has_comment=False):
    """True only for image-only messages at/after the Excel resume timestamp.

    Captioned images are represented by their useful text only; their media is
    deliberately not downloaded or linked.
    """
    return (isinstance(IMAGE_CAPTURE_SINCE, datetime)
            and isinstance(msg_dt, datetime)
            and not has_comment
            and msg_dt >= IMAGE_CAPTURE_SINCE)


# ============================================
# STRIP EMOJIS FROM GRABBED TEXT
# ============================================
_EMOJI_RE = re.compile(
    "["
    "\U0001F000-\U0001FAFF"   # emoji, pictographs, transport, flags, symbols
    "\U00002600-\U000026FF"   # miscellaneous symbols
    "\U00002700-\U000027BF"   # dingbats
    "\U00002300-\U000023FF"   # technical (watch, keyboard, hourglass, etc.)
    "\U00002B00-\U00002BFF"   # arrows / stars block used by emoji
    "\U0000FE00-\U0000FE0F"   # variation selectors
    "\U00002139"              # information source
    "\U000020E3"             # combining enclosing keycap
    "\U0000200D"             # zero-width joiner
    "]+",
    flags=re.UNICODE,
)


def strip_emojis(text):
    """Remove emojis / pictographs and tidy whitespace from grabbed chat text."""
    if not text:
        return ""
    cleaned = _EMOJI_RE.sub("", text)
    return re.sub(r"\s+", " ", cleaned).strip()


def extract_message_text(bubble):
    """Return a best-effort plain text from a WhatsApp message bubble."""
    primary_selectors = [
        'span.selectable-text',
        '[data-testid*="selectable-text"]',
        '[data-testid*="album-caption"]',
        'span[data-testid="msg-text"]',
    ]
    fallback_selectors = [
        'div.copyable-text span[dir="auto"]',
        'div.copyable-text span[dir="ltr"]',
        'div.copyable-text div[dir="auto"]',
        'div[role="button"] span[dir="auto"]',
    ]

    def collect(selectors):
        parts = []
        seen = set()
        for selector in selectors:
            try:
                for node in bubble.find_elements(By.CSS_SELECTOR, selector):
                    if node.find_elements(
                        By.XPATH,
                        "ancestor-or-self::*[@data-testid='author' or "
                        "@data-testid='msg-meta']"
                    ):
                        continue
                    value = (node.get_attribute("textContent")
                             or node.get_attribute("innerText")
                             or node.text or "").strip()
                    if value and value not in seen:
                        seen.add(value)
                        parts.append(value)
            except Exception:
                continue
        return parts

    parts = collect(primary_selectors)
    if not parts:
        parts = collect(fallback_selectors)
    if parts:
        return strip_emojis(" ".join(parts))

    # Fallback: read text from the copyable container if selector-specific reads fail.
    try:
        copyable = bubble.find_element(By.CSS_SELECTOR, 'div.copyable-text')
        fallback = (
            copyable.get_attribute("textContent")
            or copyable.get_attribute("innerText")
            or copyable.text
            or ""
        ).strip()
        if fallback:
            return strip_emojis(fallback)
    except Exception:
        pass

    return ""

# ============================================
# SETUP EXCEL
# ============================================
EXPECTED_HEADERS = ["Date", "LW", "Type", "Equipment",
                    "Generic Issues", "Actions / Remarks", "Alarm Text"]


def _write_headers(ws):
    # Header styling (EXAMPLE): Aptos Narrow 9pt headers on an orange fill,
    # centered, with the "LW" and "Alarm Text" headers in red.  Adjust to taste.
    col_widths = [19.18, 7.73, 13.18, 14.45, 15.27, 17.63, 38.45]

    header_fill   = PatternFill(
        start_color="FFF4B183", end_color="FFF4B183", fill_type="solid"
    )
    base_font     = Font(name="Aptos Narrow", size=9)
    red_font      = Font(name="Aptos Narrow", size=9, color="FFFF0000")
    center_align  = Alignment(horizontal="center", vertical="center")

    for col, (header, width) in enumerate(zip(EXPECTED_HEADERS, col_widths), 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.fill      = header_fill
        # "LW" (col 2) and "Alarm Text" (col 7) are red in the master sheet.
        cell.font      = red_font if col in (2, 7) else base_font
        cell.alignment = center_align
        ws.column_dimensions[cell.column_letter].width = width


def _sheet_row_count(path):
    """Number of rows in the workbook's active sheet (0 if it can't be read)."""
    try:
        wb = openpyxl.load_workbook(path, read_only=True)
        n = wb.active.max_row or 0
        wb.close()
        return n
    except Exception:
        return 0


def backup_excel(filename):
    """Copy the workbook to a local daily backup, keeping the fullest version
    seen each day so a wiped / smaller file never replaces a good backup."""
    try:
        if not os.path.exists(filename):
            return
        os.makedirs(BACKUP_DIR, exist_ok=True)
        dest = os.path.join(BACKUP_DIR,
                            f"whatsapp_alerts_{datetime.now():%Y%m%d}.xlsx")
        if os.path.exists(dest) and _sheet_row_count(filename) < _sheet_row_count(dest):
            return   # don't let a smaller file overwrite today's good backup
        shutil.copy2(filename, dest)
        backups = sorted(glob.glob(os.path.join(BACKUP_DIR, "whatsapp_alerts_*.xlsx")))
        for old in backups[:-BACKUP_KEEP]:
            try:
                os.remove(old)
            except OSError:
                pass
    except Exception as e:
        print(f"(backup skipped: {e})")


def _newest_backup():
    """Path of the most useful local backup (newest day, most rows), or None."""
    try:
        backups = [b for b in glob.glob(os.path.join(BACKUP_DIR, "whatsapp_alerts_*.xlsx"))
                   if _sheet_row_count(b) > 1]
        if not backups:
            return None
        return max(backups, key=lambda b: (os.path.basename(b), _sheet_row_count(b)))
    except Exception:
        return None


def setup_excel(filename):
    try:
        wb = openpyxl.load_workbook(filename)
    except FileNotFoundError:
        # A transient share/file glitch can raise "not found" even when the file
        # is really there.  Only create a fresh (empty) workbook when we are
        # CONFIDENT the file is genuinely absent: its folder must be reachable AND
        # the file must not exist.  Otherwise abort (skip this save) so the
        # existing data is preserved — this is what previously wiped the sheet.
        parent = os.path.dirname(filename)
        if (parent and not os.path.isdir(parent)) or os.path.exists(filename):
            raise RuntimeError(
                f"Excel could not be opened but its folder/file is present; "
                f"skipping to avoid overwriting data ({filename}). Will retry.")
        # File is genuinely gone.  Rather than start from an empty sheet (which
        # loses history if the network file was deleted), restore the newest
        # local backup first; only start fresh when there is no backup at all.
        bak = _newest_backup()
        if bak:
            try:
                shutil.copy2(bak, filename)
                wb = openpyxl.load_workbook(filename)
                print(f"Network file was missing — restored history from local "
                      f"backup: {os.path.basename(bak)}")
            except Exception as e:
                raise RuntimeError(
                    f"Excel missing and restore from backup failed ({e}); "
                    f"skipping to avoid data loss. Will retry next cycle.")
        else:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "WhatsApp Alerts"
            _write_headers(ws)
            wb.save(filename)
            print(f"Created new Excel file: {filename}")
            return wb, ws
    except Exception as e:
        # The file exists but could not be opened (locked / corrupt / transient).
        # NEVER replace it with a blank workbook — skip and retry next cycle.
        raise RuntimeError(
            f"Could not open existing Excel ({type(e).__name__}: {e}); "
            f"skipping to avoid data loss ({filename}). Will retry next cycle.")

    ws = wb.active
    current = [ws.cell(row=1, column=i).value
               for i in range(1, len(EXPECTED_HEADERS) + 1)]
    if current != EXPECTED_HEADERS:
        # File uses an older / different layout. Keep the old data on an
        # archived tab and start a fresh sheet with the new 7 columns.
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        ws.title = f"Archived {stamp}"[:31]
        ws = wb.create_sheet("WhatsApp Alerts", 0)
        _write_headers(ws)
        wb.active = 0
        wb.save(filename)
        print("Existing file had a different layout — archived it and "
              "created a fresh 'WhatsApp Alerts' sheet with the new columns.")
    else:
        print(f"Loaded existing file: {filename}")

    return wb, ws

# ============================================
# BUILD SEEN-MESSAGES SET  (avoids O(n²) scan)
# ============================================
def _is_image_remark(remark):
    """True when an Actions / Remarks value is a WhatsApp image reference."""
    r = (str(remark) if remark is not None else "").strip().lower()
    return (r.startswith("blob:") or r.startswith("http")
            or r.startswith("data:image") or r.startswith("whatsapp image")
            or r.startswith("open whatsapp image"))


def _dedup_remark(equip, remark, image_ref=None):
    """Image-only rows (blank Equipment) are keyed by a STABLE image id — the URL
    path without its volatile query string (https) or the blob UUID — so the same
    photo re-scraped does not create a new row every cycle.  The full link is too
    volatile (https query params change; blob: URLs change each session)."""
    if image_ref:
        normalized = os.path.normcase(os.path.normpath(str(image_ref))).lower()
        return f"<IMAGE_FILE>:{normalized}"
    e = "" if equip is None else str(equip).strip()
    if not e and _is_image_remark(remark):
        r = str(remark or "")
        rid = r.split("?", 1)[0].rstrip("/").rsplit("/", 1)[-1].lower()
        return f"<IMAGE>:{rid}" if rid else "<IMAGE>"
    return "" if remark is None else str(remark)


def _day_key(date_v):
    """Calendar-day portion of a row's date, so the same issue logged twice in
    one day de-dups to a single row."""
    if hasattr(date_v, "strftime"):
        return date_v.strftime("%Y-%m-%d")
    s = str(date_v or "")
    return s.split()[0] if s else s


def _row_key(date_v, equip, remark, image_ref=None):
    """Stable de-dup key shared by build_seen_set() and save_to_excel()."""
    e = "" if equip is None else str(equip)
    dr = _dedup_remark(equip, remark, image_ref)
    is_img = dr.startswith(("<IMAGE>", "<IMAGE_FILE>"))
    # Day granularity for both issues and images, so the same photo re-scraped
    # on the same day (its timestamp can default to now()) de-dups to one row.
    dkey = _day_key(date_v)
    # Case-insensitive for issue remarks; the image id is already lower-cased.
    key_remark = dr if is_img else dr.lower()
    return (dkey, e.lower(), key_remark)


def _row_keys(date_v, equip, remark, image_ref=None):
    keys = {_row_key(date_v, equip, remark)}
    if image_ref:
        keys.add(_row_key(date_v, equip, remark, image_ref))
    return keys


def build_seen_index(ws):
    """Map every de-dup key to its existing Excel row number."""
    seen = {}
    for row in ws.iter_rows(min_row=2):
        if not row or row[0].value is None:
            continue
        date_v = row[0].value
        equip = row[3].value if len(row) > 3 else None
        remark_cell = row[5] if len(row) > 5 else None
        remark = remark_cell.value if remark_cell is not None else None
        image_ref = (remark_cell.hyperlink.target
                     if remark_cell is not None and remark_cell.hyperlink else None)
        if remark:
            for key in _row_keys(date_v, equip, remark, image_ref):
                seen.setdefault(key, row[0].row)
    return seen


def build_seen_set(ws):
    return set(build_seen_index(ws))


def remove_non_image_hyperlinks(ws, data_font=None):
    """Remove links/underlining from ordinary text and caption rows."""
    normal_font = data_font or Font(name="Aptos Narrow", size=9)
    removed = 0
    remarks_col = EXPECTED_HEADERS.index("Actions / Remarks") + 1
    for row_index in range(2, ws.max_row + 1):
        cell = ws.cell(row=row_index, column=remarks_col)
        if cell.hyperlink and not _is_image_remark(cell.value):
            cell.hyperlink = None
            cell.font = normal_font
            removed += 1
    return removed


def normalize_existing_mobile_robot_types(ws):
    """Apply the current mobile-robot policy to existing Excel rows."""
    type_col = EXPECTED_HEADERS.index("Type") + 1
    equipment_col = EXPECTED_HEADERS.index("Equipment") + 1
    generic_col = EXPECTED_HEADERS.index("Generic Issues") + 1
    remarks_col = EXPECTED_HEADERS.index("Actions / Remarks") + 1
    updated = 0
    for row_index in range(2, ws.max_row + 1):
        equipment = str(ws.cell(row_index, equipment_col).value or "")
        if not is_mobile_robot_equipment(equipment):
            continue
        type_cell = ws.cell(row_index, type_col)
        old_type = str(type_cell.value or "")
        generic = str(ws.cell(row_index, generic_col).value or "")
        remarks = str(ws.cell(row_index, remarks_col).value or "")
        new_type = normalize_mobile_robot_issue_type(
            remarks, equipment, generic, old_type
        )
        if new_type != old_type:
            type_cell.value = new_type
            updated += 1
    return updated

# ============================================
# SAVE TO EXCEL
# ============================================
def save_to_excel(messages_list, filename):
    wb, ws = setup_excel(filename)
    seen_index = build_seen_index(ws)
    seen = set(seen_index)
    saved  = 0
    hyperlinks_updated = 0

    # Data-row styling (EXAMPLE): Aptos Narrow 9pt, dates shown like
    # "08 Jun 2026 2:57 PM"; LW/Type/Equipment centered, the rest left-aligned.
    data_font    = Font(name="Aptos Narrow", size=9)
    hyperlink_font = Font(name="Aptos Narrow", size=9,
                          color="FF0563C1", underline="single")
    left_align   = Alignment(horizontal="left",   vertical="center")
    center_align = Alignment(horizontal="center", vertical="center")
    date_fmt     = r"dd\ mmm\ yyyy\ h:mm\ AM/PM"
    comment_hyperlinks_removed = remove_non_image_hyperlinks(ws, data_font)
    mobile_robot_types_updated = normalize_existing_mobile_robot_types(ws)

    for msg in messages_list:
        image_target = msg.get("image_target") or ""
        keys = _row_keys(msg["datetime"], msg["equipment"],
                         msg["actions_remarks"], image_target)
        matched_rows = [seen_index[key] for key in keys if key in seen_index]
        if matched_rows:
            if image_target:
                remark_cell = ws.cell(row=matched_rows[0], column=6)
                old_target = (remark_cell.hyperlink.target
                              if remark_cell.hyperlink else "")
                if old_target != image_target:
                    remark_cell.hyperlink = image_target
                    remark_cell.font = hyperlink_font
                    if str(remark_cell.value or "").strip().lower() in {
                            "whatsapp image", "whatsapp image (could not save)"}:
                        remark_cell.value = msg["actions_remarks"]
                    hyperlinks_updated += 1
                    image_key = _row_key(msg["datetime"], msg["equipment"],
                                         msg["actions_remarks"], image_target)
                    seen.add(image_key)
                    seen_index[image_key] = matched_rows[0]
            continue

        row_idx = ws.max_row + 1
        values = [
            msg["datetime"],          # A  Date (real datetime)
            msg["lw"],                # B  LW
            msg["type"],              # C  Type
            msg["equipment"],         # D  Equipment
            msg["generic_issue"],     # E  Generic Issues
            msg["actions_remarks"],   # F  Actions / Remarks
            msg["alarm_text"],        # G  Alarm Text
        ]
        for col, value in enumerate(values, 1):
            cell = ws.cell(row=row_idx, column=col, value=value)
            if col == 6 and image_target:
                cell.hyperlink = image_target
                cell.font = hyperlink_font
            else:
                cell.font = data_font
            # LW (B), Type (C) and Equipment (D) are centered; everything else left.
            cell.alignment = center_align if col in (2, 3, 4) else left_align
        # Display column A as a real date/time (matches the master sheet).
        ws.cell(row=row_idx, column=1).number_format = date_fmt

        seen.update(keys)
        for key in keys:
            seen_index[key] = row_idx
        saved += 1

    if (saved > 0 or hyperlinks_updated > 0
            or comment_hyperlinks_removed > 0
            or mobile_robot_types_updated > 0):
        wb.save(filename)
        backup_excel(filename)
        print(f"Saved {saved} new record(s) and updated "
              f"{hyperlinks_updated} image hyperlink(s); removed "
              f"{comment_hyperlinks_removed} caption/text hyperlink(s); "
              f"reclassified {mobile_robot_types_updated} mobile-robot "
              f"Type cell(s) in Excel")
    else:
        print("No new messages to save")

# ============================================
# CONNECT TO THE WHATSAPP DESKTOP APP (via its WebView2 DevTools endpoint)
# ============================================
def _cdp_targets(host):
    """Page targets exposed by one local WebView2 DevTools endpoint."""
    try:
        with urllib.request.urlopen(
            f"http://{host}:{CDP_PORT}/json/list", timeout=2
        ) as r:
            return json.loads(r.read().decode("utf-8", "replace"))
    except Exception:
        return []


def _is_native_whatsapp_target(target):
    """True only for the real packaged WhatsApp app page."""
    url = target.get("url") or ""
    return (target.get("type") == "page"
            and "web.whatsapp.com" in url
            and ("osBuild=" in url or "windowsBuild=" in url))


def _whatsapp_cdp_host():
    """CDP host exposing the genuine native WhatsApp page, or None."""
    for host in CDP_HOSTS:
        if any(_is_native_whatsapp_target(t) for t in _cdp_targets(host)):
            return host
    return None


def cdp_available():
    """True only when the real WhatsApp app owns the dedicated endpoint."""
    return _whatsapp_cdp_host() is not None


def _read_user_webview2_env():
    try:
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, "Environment", 0,
                             winreg.KEY_READ)
    except FileNotFoundError:
        return None
    try:
        try:
            value, _ = winreg.QueryValueEx(key, WEBVIEW2_ENV)
            return value
        except FileNotFoundError:
            return None
    finally:
        winreg.CloseKey(key)


def _broadcast_environment_change():
    try:
        result = ctypes.c_size_t()
        ctypes.windll.user32.SendMessageTimeoutW(
            ctypes.c_void_p(0xFFFF), 0x001A, 0, "Environment",
            0x0002, 5000, ctypes.byref(result)
        )
    except Exception:
        pass


def _write_user_webview2_env(value):
    try:
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, "Environment", 0,
                             winreg.KEY_READ | winreg.KEY_WRITE)
    except FileNotFoundError:
        key = winreg.CreateKey(winreg.HKEY_CURRENT_USER, "Environment")
    try:
        if value is None:
            try:
                winreg.DeleteValue(key, WEBVIEW2_ENV)
            except FileNotFoundError:
                pass
        else:
            winreg.SetValueEx(key, WEBVIEW2_ENV, 0, winreg.REG_SZ, value)
    finally:
        winreg.CloseKey(key)
    _broadcast_environment_change()


def ensure_webview2_env():
    """Temporarily stage WhatsApp's dedicated launch flag."""
    current = _read_user_webview2_env()
    restore_value = current
    if (current or "").strip() in {WEBVIEW2_FLAGS, LEGACY_WEBVIEW2_FLAGS}:
        restore_value = None
    _write_user_webview2_env(WEBVIEW2_FLAGS)
    os.environ[WEBVIEW2_ENV] = WEBVIEW2_FLAGS
    return restore_value


def _restore_webview2_env(value):
    _write_user_webview2_env(value)
    if value is None:
        os.environ.pop(WEBVIEW2_ENV, None)
    else:
        os.environ[WEBVIEW2_ENV] = value


def disable_webview2_env():
    """Remove any globally persisted WebView2 flag and broadcast the change."""
    _write_user_webview2_env(None)
    os.environ.pop(WEBVIEW2_ENV, None)
    print("Removed the global WebView2 debugging flag. Existing apps may need "
          "one restart to drop an already-open endpoint.")


def kill_whatsapp():
    subprocess.run(["taskkill", "/T", "/F", "/IM", WA_PROCESS],
                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


def launch_whatsapp():
    try:
        os.startfile(f"shell:AppsFolder\\{WA_APP_ID}")
    except Exception as e:
        print(f"Could not launch WhatsApp automatically: {e}")


def wait_for_cdp(timeout=120):
    deadline = time.time() + timeout
    while time.time() < deadline:
        if cdp_available():
            return True
        time.sleep(1)
    return False


def restart_whatsapp_with_cdp():
    print("🔌 Restarting the real WhatsApp app on its dedicated local debug "
          f"port {CDP_PORT}...")
    restore_value = ensure_webview2_env()
    try:
        kill_whatsapp()
        time.sleep(2)
        launch_whatsapp()
        if wait_for_cdp(120):
            print("WhatsApp desktop app is ready.")
            return True
        print("Timed out waiting for the native WhatsApp debugging endpoint.")
        return False
    finally:
        _restore_webview2_env(restore_value)


def setup_driver():
    """Attach Selenium to the running WhatsApp desktop app's WebView2."""
    host = _whatsapp_cdp_host()
    if host is None:
        if not restart_whatsapp_with_cdp():
            raise RuntimeError(
                "Could not connect to the WhatsApp desktop app. "
                "Please make sure WhatsApp is installed and you are logged in, "
                "then run the script again."
            )
        host = _whatsapp_cdp_host()
    if host is None:
        raise RuntimeError("Native WhatsApp page was not found on its dedicated "
                           f"port {CDP_PORT}.")

    options = EdgeOptions()
    options.add_experimental_option("debuggerAddress", f"{host}:{CDP_PORT}")
    driver = webdriver.Edge(options=options)
    print("Connected to the WhatsApp desktop app.")
    return driver

# ============================================
# WAIT FOR THE WHATSAPP UI
# ============================================
def _switch_to_whatsapp_window(driver):
    """Point Selenium only at the genuine packaged WhatsApp app page."""
    native_handles = []
    try:
        for handle in driver.window_handles:
            driver.switch_to.window(handle)
            url = driver.current_url or ""
            if ("web.whatsapp.com" in url
                    and ("osBuild=" in url or "windowsBuild=" in url)):
                native_handles.append(handle)
    except Exception:
        pass

    if not native_handles:
        return False
    driver.switch_to.window(native_handles[0])
    return True


def _whatsapp_state(driver):
    """Return 'ready' (chat list up), 'login' (QR / Scan-to-log-in) or 'loading'."""
    try:
        return driver.execute_script(
            "const ready = ["
            "  '#pane-side',"
            "  '#side',"
            "  'div[aria-label=\"Chat list\"]',"
            "  'div[contenteditable=\"true\"][data-tab=\"3\"]',"
            "  'div[aria-label=\"Search input textbox\"]',"
            "  'button[aria-label=\"Search or start new chat\"]'"
            "].some((s) => document.querySelector(s));"
            "if (ready) return 'ready';"
            "const t = document.body ? document.body.innerText : '';"
            "const login = !!document.querySelector("
            "  'canvas[aria-label*=\"scan\" i], [data-testid=\"qrcode\"], div[data-ref]'"
            ") || /scan to log in|log into whatsapp|link with phone number|steps to log in/i.test(t);"
            "return login ? 'login' : 'loading';"
        )
    except Exception:
        return "loading"


def open_whatsapp(driver):
    """Make sure we are attached to a logged-in WhatsApp chat list.

    Returns True once the chat list is (probably) ready, or False if WhatsApp
    Web is sitting on the QR / 'Scan to log in' screen and nobody logs in.
    """
    # Never navigate an arbitrary attached WebView. If the native target is not
    # present, fail safely instead of replacing another app with WhatsApp.
    if not _switch_to_whatsapp_window(driver):
        print("Native WhatsApp app page was not found; refusing to navigate "
              "another application's WebView.")
        return False

    print("Waiting for the WhatsApp chat list to be ready...")
    login_notified = False
    login_since = None
    loading_since = time.time()

    while True:
        state = _whatsapp_state(driver)

        if state == "ready":
            print("WhatsApp UI is ready")
            return True

        if state == "login":
            if not login_notified:
                print("\n" + "!" * 50)
                print("Your WhatsApp Windows app is LOGGED OUT (showing its QR 'Scan to log in' screen).")
                print("This app IS the source the bot reads from — it just needs to be logged in.")
                print("Log in to continue:")
                print("  1. Bring the WhatsApp app window to the front.")
                print("  2. On your phone: WhatsApp -> Linked devices -> Link a device.")
                print("  3. Scan the QR code on screen.")
                print("Waiting up to 5 minutes for you to scan...")
                print("!" * 50 + "\n")
                login_notified = True
                login_since = time.time()
            if time.time() - login_since > 300:
                return False
            loading_since = time.time()   # don't let the loading timer expire while waiting
            time.sleep(2)
            continue

        # state == "loading"
        if time.time() - loading_since > 60:
            print("WhatsApp UI not detected yet — continuing anyway")
            return True
        time.sleep(1)


def click_element(driver, element):
    """Click using normal, action-chain, then JS fallback."""
    # Do NOT force scrollIntoView here. WhatsApp's fixed drawers/calendar live
    # inside an animated app shell; scrolling them into view can move the entire
    # document to negative coordinates and leave chat/message panels unrendered.
    try:
        element.click()
        return True
    except Exception:
        pass

    try:
        ActionChains(driver).move_to_element(element).click().perform()
        return True
    except Exception:
        pass

    try:
        driver.execute_script("arguments[0].click();", element)
        return True
    except Exception:
        return False


def find_sidebar_search_box(driver, timeout=12):
    """Return the WhatsApp left-panel search box, not the message composer."""
    def locate(_driver):
        try:
            return _driver.execute_script(
                "const selectors = ["
                "  'div[aria-label=\"Search input textbox\"]',"
                "  'input[aria-label*=\"Search\"]',"
                "  'div[contenteditable=\"true\"][data-tab=\"3\"]',"
                "  'div[role=\"textbox\"][data-tab=\"3\"]',"
                "  'div[contenteditable=\"true\"][role=\"textbox\"]',"
                "  'div[contenteditable=\"true\"]',"
                "  'input[type=\"text\"]'"
                "];"
                "const candidates = [...new Set(selectors.flatMap((selector) => Array.from(document.querySelectorAll(selector))))];"
                "const visible = candidates.filter((el) => {"
                "  const r = el.getBoundingClientRect();"
                "  const style = window.getComputedStyle(el);"
                "  return r.width > 120 && r.height > 18 && r.left < window.innerWidth * 0.45 && r.top < 320 && style.display !== 'none' && style.visibility !== 'hidden';"
                "});"
                "visible.sort((a, b) => {"
                "  const ra = a.getBoundingClientRect();"
                "  const rb = b.getBoundingClientRect();"
                "  return ra.top - rb.top || ra.left - rb.left;"
                "});"
                "return visible[0] || null;"
            )
        except Exception:
            return False

    return WebDriverWait(driver, timeout).until(locate)


def find_chat_result(driver, chat_name, timeout=8):
    """Return the clickable chat row for the requested chat name."""
    first_word = chat_name.split()[0]
    xpaths = [
        f'//span[@title={repr(chat_name)}]/ancestor::div[@role="listitem"][1]',
        f'//span[@title={repr(chat_name)}]/ancestor::*[@data-testid="cell-frame-container"][1]',
        f'//span[contains(@title, {repr(first_word)})]/ancestor::div[@role="listitem"][1]',
        f'//span[contains(@title, {repr(first_word)})]/ancestor::*[@data-testid="cell-frame-container"][1]',
    ]

    for xpath in xpaths:
        try:
            return WebDriverWait(driver, timeout).until(
                EC.presence_of_element_located((By.XPATH, xpath))
            )
        except Exception:
            pass

    return None


def current_chat_name(driver):
    """Best-effort title of the conversation currently open in #main."""
    try:
        return (driver.execute_script(
            "const h = document.querySelector('#main header');"
            "if (!h) return '';"
            "const lines = (h.innerText || h.textContent || '')"
            "  .split('\\n').map(x => x.trim()).filter(Boolean);"
            "return lines[0] || '';"
        ) or "").strip()
    except Exception:
        return ""


def _same_chat_name(actual, expected):
    """Case/whitespace-insensitive chat-name comparison."""
    clean = lambda s: re.sub(r'\s+', ' ', (s or '')).strip().casefold()
    return bool(clean(expected)) and clean(actual) == clean(expected)


def wait_for_open_chat(driver, chat_name, timeout=12):
    """Wait for the target header AND real hydrated message content."""
    try:
        WebDriverWait(driver, timeout).until(
            lambda d: (
                _same_chat_name(current_chat_name(d), chat_name)
                and d.execute_script(
                    "return !!document.querySelector("
                    "'#main [data-testid=\"msg-container\"]');"
                )
            )
        )
        return True
    except Exception:
        return False


def open_visible_chat_without_search(driver, chat_name):
    """Fallback: open a visible chat row directly from the recent chat list."""
    first_word = chat_name.split()[0].lower()

    try:
        rows = driver.find_elements(
            By.CSS_SELECTOR,
            'div[role="listitem"], div[data-testid="cell-frame-container"]'
        )
    except Exception:
        rows = []

    for row in rows:
        try:
            title = row.text.strip().lower()
            if chat_name.lower() in title or first_word in title:
                if click_element(driver, row):
                    if wait_for_open_chat(driver, chat_name):
                        print(f"Opened visible chat without search: {chat_name}")
                        return True
        except Exception:
            continue

    return False

# ============================================
# OPEN CHAT
# ============================================
def open_chat(driver, chat_name):
    print(f"\nOpening chat: {chat_name}")

    # Locate the LEFT sidebar search box directly. Do not click a generic
    # [aria-label="Search"] first: it can open the conversation-search drawer.
    try:
        search_box = find_sidebar_search_box(driver)
        if not search_box:
            print("Sidebar search box not found")
            return open_visible_chat_without_search(driver, chat_name)

        click_element(driver, search_box)
        time.sleep(0.4)

        driver.execute_script(
            "arguments[0].focus();"
            "if (arguments[0].isContentEditable) {"
            "  arguments[0].textContent = '';"
            "} else {"
            "  arguments[0].value = '';"
            "}"
            "arguments[0].dispatchEvent(new InputEvent('input', {bubbles: true, data: ''}));",
            search_box
        )
        search_box.send_keys(Keys.CONTROL, "a")
        search_box.send_keys(Keys.DELETE)
        time.sleep(0.3)
        search_box.send_keys(chat_name)
        print(f"Typed in sidebar search: {chat_name}")
        time.sleep(2.5)
    except Exception as e:
        print(f"Cannot use WhatsApp search box: {e}")
        return open_visible_chat_without_search(driver, chat_name)

    # Click the matching result row.
    result = find_chat_result(driver, chat_name)
    if result and click_element(driver, result):
        if wait_for_open_chat(driver, chat_name):
            print(f"Opened chat: {chat_name}")
            return True

    # Last resort — press Enter to open the top result.
    try:
        search_box.send_keys(Keys.ENTER)
        if wait_for_open_chat(driver, chat_name):
            print(f"Opened chat via Enter key: {chat_name}")
            return True
    except Exception:
        pass

    if open_visible_chat_without_search(driver, chat_name):
        return True

    print(f"Could not open chat: {chat_name}")
    return False


def ensure_target_chat_open(driver, chat_name):
    """Keep every monitoring cycle pinned to the configured conversation."""
    actual = current_chat_name(driver)
    if _same_chat_name(actual, chat_name):
        try:
            hydrated = driver.execute_script(
                "return !!document.querySelector("
                "'#main [data-testid=\"msg-container\"]');"
            )
        except Exception:
            hydrated = False
        if hydrated:
            return True
        print(f"'{chat_name}' is open but messages are not rendered; reloading it.")
        try:
            driver.refresh()
            if open_whatsapp(driver) and open_chat(driver, chat_name):
                return True
        except Exception as e:
            print(f"WhatsApp page recovery failed ({e}).")
            return False
    if actual:
        print(f"Current chat is '{actual}', switching back to '{chat_name}'.")
    else:
        print(f"No conversation is open; opening '{chat_name}'.")
    if not open_chat(driver, chat_name):
        return False
    actual = current_chat_name(driver)
    if not _same_chat_name(actual, chat_name):
        print(f"Chat verification failed: expected '{chat_name}', got '{actual or 'none'}'.")
        return False
    return True


# ============================================
# JUMP TO THE EXCEL RESUME DATE (WhatsApp Search messages calendar)
# ============================================
_CALENDAR_CELL_RE = re.compile(
    r'^[A-Za-z]+\s+(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})'
)


def _calendar_cell_date(text):
    """Parse a WhatsApp calendar grid-cell label into a date."""
    m = _CALENDAR_CELL_RE.match((text or '').strip())
    if not m:
        return None
    try:
        return datetime.strptime(
            f"{m.group(1)} {m.group(2)} {m.group(3)}", "%d %B %Y"
        ).date()
    except ValueError:
        return None


def _calendar_displayed_month(driver):
    """Return (year, month) for the month occupying most calendar cells."""
    counts = {}
    try:
        cells = driver.find_elements(
            By.CSS_SELECTOR,
            '[role="grid"][aria-label="Choose date"] [role="gridcell"]'
        )
        for cell in cells:
            d = _calendar_cell_date(
                cell.get_attribute("innerText")
                or cell.get_attribute("textContent")
                or ""
            )
            if d:
                key = (d.year, d.month)
                counts[key] = counts.get(key, 0) + 1
    except Exception:
        return None
    return max(counts, key=counts.get) if counts else None


def _open_jump_to_date_calendar(driver):
    """Open Search messages -> Jump to date and wait for its date grid."""
    grid_selector = '[role="grid"][aria-label="Choose date"]'
    if driver.find_elements(By.CSS_SELECTOR, grid_selector):
        return True

    jump_buttons = driver.find_elements(
        By.CSS_SELECTOR, 'button[aria-label="Jump to date"]'
    )
    if not jump_buttons:
        try:
            search_button = driver.find_element(
                By.CSS_SELECTOR, '#main header button[aria-label="Search"]'
            )
            if not click_element(driver, search_button):
                return False
            WebDriverWait(driver, 10).until(
                EC.presence_of_element_located(
                    (By.CSS_SELECTOR, 'button[aria-label="Jump to date"]')
                )
            )
            jump_buttons = driver.find_elements(
                By.CSS_SELECTOR, 'button[aria-label="Jump to date"]'
            )
        except Exception:
            return False

    if not jump_buttons or not click_element(driver, jump_buttons[-1]):
        return False
    try:
        WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, grid_selector))
        )
        return True
    except Exception:
        return False


def jump_to_chat_date(driver, target_dt):
    """Use WhatsApp's calendar to jump to target_dt's calendar day."""
    target = target_dt.date() if isinstance(target_dt, datetime) else target_dt
    if not isinstance(target, date) or target > date.today():
        return False
    if not _open_jump_to_date_calendar(driver):
        print("   Jump to date calendar could not be opened; using scroll fallback.")
        return False

    target_month_index = target.year * 12 + target.month
    for _ in range(240):
        shown = _calendar_displayed_month(driver)
        if not shown:
            return False
        month_delta = target_month_index - (shown[0] * 12 + shown[1])
        if month_delta == 0:
            break
        label = "Next Month" if month_delta > 0 else "Previous Month"
        try:
            button = driver.find_element(
                By.CSS_SELECTOR, f'button[aria-label="{label}"]'
            )
            before = shown
            driver.execute_script("arguments[0].click();", button)
            WebDriverWait(driver, 5).until(
                lambda d: _calendar_displayed_month(d) not in (None, before)
            )
        except Exception:
            return False
    else:
        return False

    try:
        wanted = None
        for cell in driver.find_elements(
            By.CSS_SELECTOR,
            '[role="grid"][aria-label="Choose date"] [role="gridcell"]'
        ):
            label = (cell.get_attribute("innerText")
                     or cell.get_attribute("textContent") or "")
            if (_calendar_cell_date(label) == target
                    and cell.get_attribute("aria-disabled") != "true"):
                wanted = cell
                break
        if wanted is None:
            return False
        driver.execute_script("arguments[0].click();", wanted)
        WebDriverWait(driver, 15).until(
            lambda d: not d.find_elements(
                By.CSS_SELECTOR, '[role="grid"][aria-label="Choose date"]'
            )
        )
        close_message_search_drawer(driver)
        WebDriverWait(driver, 20).until(
            EC.presence_of_element_located(
                (By.CSS_SELECTOR, '#main [data-testid="msg-container"]')
            )
        )
        time.sleep(2.0)
        print(f"   Jumped WhatsApp to {target:%d %b %Y} using the date picker.")
        return True
    except Exception:
        return False


def close_message_search_drawer(driver):
    """Close the Search messages drawer after a calendar-based collection."""
    try:
        closed = driver.execute_script(
            "const d=document.querySelector('[data-testid=\"drawer-right\"]');"
            "const b=d && d.querySelector('button[aria-label=\"Close\"]');"
            "if (!b) return false; b.click(); return true;"
        )
        if closed:
            time.sleep(0.5)
    except Exception:
        pass


def jump_to_latest_messages(driver):
    """Leave a date-search slice and load the newest conversation messages."""
    close_message_search_drawer(driver)
    try:
        fingerprint_script = (
            "return [...document.querySelectorAll("
            "'#main [data-pre-plain-text]')].map(x=>"
            "x.getAttribute('data-pre-plain-text')||'').join('||');"
        )
        before = driver.execute_script(fingerprint_script)
        buttons = driver.find_elements(
            By.CSS_SELECTOR, 'button[aria-label="Scroll to bottom"]'
        )
        changed = False
        if buttons:
            driver.execute_script("arguments[0].click();", buttons[-1])
            try:
                WebDriverWait(driver, 10).until(
                    lambda d: d.execute_script(fingerprint_script) != before
                )
                changed = True
            except Exception:
                pass
        if not changed:
            driver.refresh()
            if not open_whatsapp(driver) or not open_chat(driver, CHAT_NAME):
                return False
            WebDriverWait(driver, 20).until(
                lambda d: (
                    d.execute_script(fingerprint_script) != before
                    and bool(d.find_elements(
                        By.CSS_SELECTOR, '#main [data-testid="msg-container"]'
                    ))
                )
            )
        time.sleep(2.0)
        return True
    except Exception:
        return False

# ============================================
# FIND THE SCROLLABLE MESSAGE PANEL
# ============================================
def find_message_panel(driver):
    """Return the scrollable conversation panel (the element WhatsApp scrolls).

    WhatsApp Web changes its class names often, so we start from an actual
    message bubble and walk UP the DOM to the nearest genuinely-scrollable
    ancestor (it uses overflow-y: auto / scroll / overlay). We fall back to a
    few known selectors only if no bubble is on screen yet.
    """
    try:
        return driver.execute_script(
            "const known = document.querySelector("
            "  '#main [data-testid=\"conversation-panel-messages\"]');"
            "if (known) return known;"
            "function scrollable(el){"
            "  while (el && el !== document.body){"
            "    const s = getComputedStyle(el).overflowY;"
            "    if ((s === 'auto' || s === 'scroll' || s === 'overlay') &&"
            "        el.scrollHeight - el.clientHeight > 50) return el;"
            "    el = el.parentElement;"
            "  }"
            "  return null;"
            "}"
            "const main = document.querySelector('#main') || document;"
            "const bubble = main.querySelector('div.message-in, div.message-out,"
            " div[data-id]');"
            "let panel = bubble ? scrollable(bubble.parentElement) : null;"
            "if (panel) return panel;"
            # Fallback: pick the most-scrollable known container.
            "const sels = ["
            "  'div[data-testid=\"conversation-panel-messages\"]',"
            "  '#main div[role=\"application\"]',"
            "  '#main div.copyable-area',"
            "  '#main'"
            "];"
            "let best = null, bestScore = 50;"
            "for (const s of sels){"
            "  for (const el of document.querySelectorAll(s)){"
            "    const score = el.scrollHeight - el.clientHeight;"
            "    if (score > bestScore){ best = el; bestScore = score; }"
            "  }"
            "}"
            "return best;"
        )
    except Exception:
        return None


def older_history_on_phone(driver):
    """True when WhatsApp shows its "older messages are on your phone" notice.

    The desktop app only keeps recent history locally; once that notice appears
    at the top of the chat we cannot scroll back any further here, so the caller
    should stop and keep whatever (oldest) messages it already loaded.
    """
    try:
        return bool(driver.execute_script(
            "const root = document.querySelector('#main') || document.body;"
            "const txt = (root.innerText || '').toLowerCase();"
            "return /use whatsapp on your phone to (see|view|read)|"
            "to (see|view|read) older messages, use whatsapp on your phone|"
            "older messages are (only )?on your phone|"
            "use your phone to see older|"
            "click here to (get|load) older messages/.test(txt);"
        ))
    except Exception:
        return False


def load_older_messages_from_phone(driver, timeout=35):
    """Click WhatsApp's older-history notice and wait for messages to hydrate."""
    try:
        before = driver.execute_script(
            "return document.querySelectorAll("
            "'#main [data-pre-plain-text]').length;"
        )
        clicked = driver.execute_script(r"""
          const candidates=[...document.querySelectorAll('#main button')];
          const button=candidates.find(el =>
            /click here to get older messages from your phone/i.test(
              (el.innerText||el.textContent||'').trim()));
          if(!button)return false;
          button.click(); return true;
        """)
        if not clicked:
            return False
        print("   requested older messages from WhatsApp/phone...")
        WebDriverWait(driver, timeout).until(
            lambda d: d.execute_script(
                "return document.querySelectorAll("
                "'#main [data-pre-plain-text]').length;"
            ) > before
        )
        time.sleep(1.5)
        return True
    except Exception:
        return False


# ============================================
# COLLECT HISTORY BACK TO A TARGET DATE  (handles WhatsApp's list virtualization)
# ============================================
def collect_history(driver, since_dt, max_steps=200):
    """Scroll up, accumulating messages, until we reach `since_dt` or the top.

    WhatsApp Web recycles off-screen message DOM nodes, so we parse at every
    scroll step and accumulate into a dict instead of parsing only once.
    """
    time.sleep(1.5)
    panel = find_message_panel(driver)
    accumulated = {}

    # Always start from the newest messages (the bottom) so re-checks never
    # miss recent messages just because we were scrolled up last time.
    if panel is not None:
        try:
            driver.execute_script(
                "arguments[0].scrollTop = arguments[0].scrollHeight;", panel
            )
        except Exception:
            pass
        time.sleep(1.0)

    def absorb():
        msgs = parse_loaded_messages(driver)
        for m in msgs:
            key = (m["datetime"].isoformat(),
                   m["sender"],
                   (m["actions_remarks"] or "")[:80])
            accumulated[key] = m
        oldest = min((m["datetime"] for m in accumulated.values()), default=None)
        return oldest, len(msgs)

    oldest, n = absorb()
    print(f"   loaded {n} msgs (oldest in view: "
          f"{oldest.strftime('%d %b %H:%M') if oldest else 'n/a'})")

    if panel is None:
        return list(accumulated.values())

    stalls = 0
    history_notice_seen = False
    for _ in range(max_steps):
        if oldest is not None and oldest <= since_dt:
            print("   reached the target date window.")
            break

        # WhatsApp keeps only recent history on the desktop; older messages live
        # on the phone. Once we've captured the available messages and hit that
        # notice we cannot scroll back any further — grab the newest messages too,
        # then stop. Never bail before anything has loaded (the notice can show
        # at the top while the recent messages are still rendering).
        if (accumulated and not history_notice_seen
                and older_history_on_phone(driver)):
            if load_older_messages_from_phone(driver):
                oldest, _ = absorb()
                print("   older WhatsApp messages loaded; continuing to the "
                      "resume timestamp.")
            else:
                print("   WhatsApp history notice is visible; still attempting "
                      "to scroll back to the resume timestamp.")
            history_notice_seen = True

        # Re-find the panel each iteration: WhatsApp can swap the scroll
        # container when it lazy-loads an older block of messages.
        panel = find_message_panel(driver) or panel
        before_count = len(accumulated)
        try:
            prev_height  = driver.execute_script("return arguments[0].scrollHeight;", panel)

            # Scroll up gradually (about one screen). A gentle step lets WhatsApp's
            # virtualized list keep up and fetch the next older block of messages.
            driver.execute_script(
                "const el = arguments[0];"
                "el.scrollTop = Math.max(0, el.scrollTop - "
                "Math.round(el.clientHeight * 0.9));",
                panel
            )
            time.sleep(1.4)

            oldest, n  = absorb()
            new_height = driver.execute_script("return arguments[0].scrollHeight;", panel)
        except StaleElementReferenceException:
            # WhatsApp swapped the scroll container mid-step; re-find it and retry.
            panel = find_message_panel(driver)
            if panel is None:
                break
            time.sleep(0.8)
            continue

        progressed = (
            len(accumulated) > before_count   # captured new messages
            or new_height != prev_height      # older messages were loaded in
        )

        if progressed:
            stalls = 0
        else:
            # We may be at the very top, or WhatsApp may still be fetching.
            # Force a jump to the top and wait a little longer before giving up.
            stalls += 1
            try:
                driver.execute_script("arguments[0].scrollTop = 0;", panel)
            except StaleElementReferenceException:
                panel = find_message_panel(driver) or panel
            time.sleep(1.6)
            oldest, _ = absorb()
            if len(accumulated) > before_count:
                stalls = 0
            elif stalls >= 4:
                print("   reached the top of the chat (no older messages).")
                break

    print(f"   collected {len(accumulated)} unique message(s) while scrolling")
    return list(accumulated.values())


def collect_history_forward(driver, since_dt, max_steps=9):
    """Hydrate/merge a calendar-selected date slice toward newer messages."""
    time.sleep(1.0)
    panel = find_message_panel(driver)
    accumulated = {}

    def absorb():
        msgs = parse_loaded_messages(driver)
        for m in msgs:
            key = (m["datetime"].isoformat(), m["sender"],
                   (m["actions_remarks"] or "")[:80])
            accumulated[key] = m
        newest = max((m["datetime"] for m in accumulated.values()), default=None)
        return newest, len(msgs)

    newest, n = absorb()
    print(f"   date jump loaded {n} parsed message(s) "
          f"(newest: {newest.strftime('%d %b %H:%M') if newest else 'n/a'})")
    if panel is None:
        return list(accumulated.values())

    for _ in range(max_steps):
        panel = find_message_panel(driver) or panel
        before_count = len(accumulated)
        try:
            before_height = driver.execute_script(
                "return arguments[0].scrollHeight;", panel
            )
            driver.execute_script(
                "arguments[0].scrollTop=arguments[0].scrollHeight;", panel
            )
            time.sleep(3.0)
            newest, _ = absorb()
            after_height = driver.execute_script(
                "return arguments[0].scrollHeight;", panel
            )
        except StaleElementReferenceException:
            panel = find_message_panel(driver)
            if panel is None:
                break
            time.sleep(0.5)
            continue
        if after_height != before_height or len(accumulated) > before_count:
            print(f"   hydrated newer block: {len(accumulated)} unique parsed "
                  f"message(s), newest "
                  f"{newest.strftime('%d %b %H:%M') if newest else 'n/a'}")

    return list(accumulated.values())


def collect_history_by_calendar_days(driver, since_dt):
    """Collect overlapping date-picker slices from since_dt through today."""
    accumulated = {}
    selected_days = 0
    day = since_dt.date()
    final_day = date.today()

    def absorb():
        msgs = parse_loaded_messages(driver)
        for m in msgs:
            key = (m["datetime"].isoformat(), m["sender"],
                   (m["actions_remarks"] or "")[:80])
            accumulated[key] = m
        return len(msgs)

    live_count = absorb()
    print(f"   live current slice before calendar: {live_count} parsed message(s)")

    while day <= final_day:
        target = datetime.combine(day, datetime.min.time())
        jumped = jump_to_chat_date(driver, target)
        if not jumped and ensure_target_chat_open(driver, CHAT_NAME):
            jumped = jump_to_chat_date(driver, target)
        if jumped:
            selected_days += 1
            slice_messages = collect_history_forward(driver, target)
            for m in slice_messages:
                key = (m["datetime"].isoformat(), m["sender"],
                       (m["actions_remarks"] or "")[:80])
                accumulated[key] = m
            print(f"   calendar slice {day:%d %b %Y}: "
                  f"{len(slice_messages)} unique parsed message(s)")
        else:
            print(f"   calendar slice {day:%d %b %Y} could not be loaded.")
        day += timedelta(days=1)

    if selected_days == 0:
        return None

    if jump_to_latest_messages(driver):
        load_older_messages_from_phone(driver)
        count = absorb()
        print(f"   hydrated live current slice: {count} parsed message(s)")
    else:
        print("   Warning: could not reset WhatsApp to the live chat view.")

    print(f"   collected {len(accumulated)} unique message(s) across "
          f"{selected_days} calendar day(s)")
    return list(accumulated.values())

# ============================================
# PARSE THE MESSAGES CURRENTLY LOADED IN THE DOM
# ============================================
def parse_loaded_messages(driver, verbose=False):
    messages_data = []

    try:
        # Scope to the currently open conversation only (avoids the sidebar)
        try:
            search_root = driver.find_element(By.CSS_SELECTOR, '#main')
        except Exception:
            search_root = driver

        # Current WhatsApp Web message bubble selectors (most reliable first).
        bubble_selectors = [
            'div[data-testid="msg-container"]',
            'div[data-id][role="row"]',
            'div[data-id]',
            'div.message-in, div.message-out',
            'div[class*="message-in"], div[class*="message-out"]',
            'div[role="row"]',
        ]

        bubbles = []
        for sel in bubble_selectors:
            try:
                found = search_root.find_elements(By.CSS_SELECTOR, sel)
                if found:
                    bubbles = found
                    if verbose:
                        print(f"Found {len(bubbles)} message bubbles using: {sel}")
                    break
            except Exception:
                pass

        if not bubbles:
            if verbose:
                print("No message bubbles found — is the chat open?")
            return messages_data

        # data-pre-plain-text can contain only a phone number, while the author
        # element carries the saved contact name. Learn both before cleaning.
        _register_group_participants(driver)
        for bubble in bubbles:
            try:
                for author in bubble.find_elements(
                        By.CSS_SELECTOR, '[data-testid="author"]'):
                    _register_sender(author.get_attribute("textContent")
                                     or author.get_attribute("innerText")
                                     or author.text)
                    _register_sender(author.get_attribute("aria-label"))
            except Exception:
                pass
            try:
                copyable = bubble.find_element(By.CSS_SELECTOR, 'div.copyable-text')
                pre = copyable.get_attribute("data-pre-plain-text") or ""
                mm = re.match(r'^\[[^\]]*\]\s*(.*?):\s*$', pre.strip())
                if mm:
                    _register_sender(mm.group(1))
            except Exception:
                pass

        # Carry the last good timestamp forward so a grouped bubble that lost its
        # own time inherits it (instead of being stamped "now").
        last_dt = None
        for bubble in bubbles:
            try:
                raw_text = extract_message_text(bubble)

                # Direction: "You" (outgoing) vs someone else.
                sender = "Unknown"
                is_outgoing = False
                try:
                    classes = (bubble.get_attribute("class") or "").lower()
                    data_id = (bubble.get_attribute("data-id") or "").lower()
                    is_outgoing = "message-out" in classes or "true_" in data_id

                    if not is_outgoing and "message-in" not in classes:
                        try:
                            inner = bubble.find_element(
                                By.CSS_SELECTOR,
                                'div.message-in, div.message-out'
                            )
                            inner_classes = (inner.get_attribute("class") or "").lower()
                            is_outgoing = "message-out" in inner_classes
                        except Exception:
                            pass

                    if is_outgoing:
                        sender = "You"
                except Exception:
                    pass

                # Timestamp + sender from data-pre-plain-text:
                # "[HH:MM AM/PM, D/M/YYYY] Sender Name: "
                msg_dt = None
                got_dt = False
                pre_sender = ""

                try:
                    copyable = bubble.find_element(
                        By.CSS_SELECTOR, 'div.copyable-text'
                    )
                    pre = copyable.get_attribute("data-pre-plain-text") or ""
                    m = re.match(
                        r'\[(\d{1,2}:\d{2}(?:\s?[AP]M)?),\s*(\d{1,2}/\d{1,2}/\d{4})\]\s*(.*?):\s*$',
                        pre.strip(), re.IGNORECASE
                    )
                    if m:
                        t_str  = m.group(1).strip()
                        d_str  = m.group(2).strip()
                        pre_sender = m.group(3).strip()

                        if not is_outgoing:
                            sender = pre_sender

                        for fmt in ("%d/%m/%Y", "%m/%d/%Y"):
                            try:
                                d_obj = datetime.strptime(d_str, fmt)
                                hm = parse_clock(t_str)
                                if hm:
                                    d_obj = d_obj.replace(hour=hm[0], minute=hm[1])
                                msg_dt = d_obj
                                got_dt = True
                                break
                            except ValueError:
                                pass
                except Exception:
                    pass

                if not got_dt:
                    # Fallback: a time-only token. Pair it with the DATE of the
                    # previous dated message. Never pair it with "today" after a
                    # calendar jump, because that corrupts the resume point.
                    try:
                        time_el = bubble.find_element(
                            By.CSS_SELECTOR,
                            'span[data-testid="msg-time"], div[data-testid="msg-meta"] span[dir="auto"]'
                        )
                        hm = parse_clock((time_el.text or "").strip())
                        if hm and last_dt is not None:
                            msg_dt = last_dt.replace(
                                hour=hm[0], minute=hm[1], second=0, microsecond=0
                            )
                            got_dt = True
                    except Exception:
                        pass

                if not got_dt:
                    # No own timestamp (a grouped message or a transient
                    # re-render): inherit the previous message's time. With none
                    # yet, skip the bubble rather than stamping it "now" — a "now"
                    # stamp corrupts the dates and the resume point and re-saves
                    # the same message every cycle.
                    if last_dt is None:
                        continue
                    msg_dt = last_dt

                # Normalize to minute precision so de-dup keys stay stable.
                msg_dt = msg_dt.replace(second=0, microsecond=0)
                last_dt = msg_dt

                # Drop a sender name / timestamp that WhatsApp appended to the
                # captured text, then fix typos and trim alternatives.
                text = strip_message_meta(raw_text, pre_sender or sender)
                text = correct_equipment_typos(text)
                text = take_front_part(text)

                # Ignore "issue resolved" chatter; messages saying it is NOT
                # fixed are still kept.
                if text and is_resolved_message(text):
                    continue

                image_link = extract_image_link(bubble)
                has_image  = bool(image_link) or bubble_has_image(bubble)
                persist_image = (has_image
                                 and should_persist_message_images(
                                     msg_dt, has_comment=bool(text)))
                image_paths = (save_whatsapp_images(driver, bubble, msg_dt)
                               if persist_image else [])
                image_target = image_hyperlink_target(image_paths)

                # Skip completely empty messages (no text and no image).
                if not text and not has_image:
                    continue

                if text and not has_image:
                    # Pure text message: classify it, but skip it when no
                    # equipment is named.
                    equipment = detect_equipment(text)
                    if equipment == "UNKNOWN":
                        continue
                    generic_issue, issue_type, alarm_text = classify_issue(text, equipment)
                    lw = compute_lw(msg_dt)
                    actions_remarks = format_remarks(text, equipment)
                    # Keep only real equipment issues — skip pure actions /
                    # status updates with no symptom keyword.
                    if not actions_remarks or not has_symptom(actions_remarks):
                        continue
                elif text and has_image:
                    # Image WITH a caption/comment: save the comment only. Do not
                    # download the image and do not add an Excel hyperlink.
                    equipment = detect_equipment(text)
                    if equipment == "UNKNOWN":
                        equipment       = ""
                        lw              = ""
                        issue_type      = ""
                        generic_issue   = ""
                        alarm_text      = ""
                        actions_remarks = format_remarks(text, "") or "WhatsApp image"
                    else:
                        generic_issue, issue_type, alarm_text = classify_issue(text, equipment)
                        lw = compute_lw(msg_dt)
                        actions_remarks = format_remarks(text, equipment) or "WhatsApp image"
                else:
                    if not persist_image:
                        # A manual text backfill can revisit older history, but
                        # image-only rows/files begin at Excel's startup cutoff.
                        continue
                    # Image-only message: persistent hyperlink text, never blob:.
                    lw              = ""
                    issue_type      = ""
                    equipment       = ""
                    generic_issue   = ""
                    alarm_text      = ""
                    if image_target:
                        actions_remarks = ("Open WhatsApp image" if len(image_paths) == 1
                                           else f"Open WhatsApp images ({len(image_paths)})")
                    else:
                        actions_remarks = "WhatsApp image (could not save)"

                # Skip equipment that is currently not tracked (see IGNORED_EQUIPMENT).
                if is_ignored_equipment(equipment):
                    continue

                messages_data.append({
                    "datetime":        msg_dt,
                    "lw":              lw,
                    "type":            issue_type,
                    "equipment":       equipment,
                    "generic_issue":   generic_issue,
                    "actions_remarks": actions_remarks,
                    "alarm_text":      alarm_text,
                    "sender":          sender,
                    "image_target":    image_target,
                    "image_paths":     image_paths,
                })

            except Exception:
                continue

        if verbose:
            print(f"Parsed {len(messages_data)} message(s) currently loaded")

    except Exception as e:
        print(f"Error while parsing messages: {e}")

    return messages_data

# ============================================
# DECIDE THE START DATE (continue from the sheet's latest entry)
# ============================================
def _read_sheet_dates(filename):
    """Return the list of datetimes found in column A of the workbook's active
    sheet.  Raises on a read failure so the caller can tell a genuinely EMPTY
    sheet apart from one that simply could not be opened."""
    dates = []
    wb = openpyxl.load_workbook(filename, read_only=True, data_only=True)
    try:
        ws = wb.active
        for row in ws.iter_rows(min_row=2, max_col=1, values_only=True):
            v = row[0]
            if isinstance(v, datetime):
                dates.append(v)
            elif isinstance(v, str) and v.strip():
                for fmt in ("%d/%m/%Y %H:%M", "%Y-%m-%d %H:%M:%S",
                            "%Y-%m-%d %H:%M", "%d %b %Y %H:%M"):
                    try:
                        dates.append(datetime.strptime(v.strip(), fmt))
                        break
                    except ValueError:
                        continue
    finally:
        wb.close()
    return dates


def determine_since(filename):
    """Work out the earliest message datetime we still need to capture.

    Continue from the sheet's most recent entry (capture only what arrived after
    it), no matter how old that entry is.

    If the sheet cannot be READ (missing / locked / a transient network-share
    error), do NOT jump to 'now' — that would silently skip every message since
    the last entry.  Recover the resume point from the newest local backup
    instead, so a temporary glitch never advances the bot past unseen messages.

    Returns (since_dt, mode, earliest, latest).
    """
    now = datetime.now()

    try:
        dates = _read_sheet_dates(filename)
    except Exception as e:
        print(f"Could not read '{os.path.basename(filename)}' ({e}); "
              f"recovering the resume point from the newest local backup.")
        bak = _newest_backup()
        if bak:
            try:
                bdates = _read_sheet_dates(bak)
            except Exception:
                bdates = []
            if bdates:
                earliest, latest = min(bdates), max(bdates)
                print(f"   resuming from backup '{os.path.basename(bak)}' "
                      f"last entry {latest.strftime('%d %b %Y %H:%M')}.")
                return latest, "continue", earliest, latest
        # Nothing readable to recover from — fall back to a bounded look-back
        # rather than 'now', so we still never skip the recent window.
        return now - timedelta(days=BACKFILL_DAYS), "backfill", None, None

    if dates:
        earliest, latest = min(dates), max(dates)
        # Always continue from the most recent entry, however old it is, so no
        # messages between the last logged entry and now are ever skipped.
        return latest, "continue", earliest, latest

    # Sheet opened fine but is genuinely empty -> start fresh from now.
    return now, "empty", None, None

# ============================================
# MONITOR
# ============================================
def monitor_chat(driver, since_dt):
    if not ensure_target_chat_open(driver, CHAT_NAME):
        raise RuntimeError(f"Could not open/verify target chat '{CHAT_NAME}'.")

    print(f"\n{'='*50}")
    print(f"Checking messages at "
          f"{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print(f"   capturing messages from {since_dt.strftime('%d %b %Y %H:%M')} onward")
    print(f"{'='*50}")

    if since_dt.date() < datetime.now().date():
        collected = collect_history_by_calendar_days(driver, since_dt)
        if collected is None:
            collected = collect_history(driver, since_dt)
    else:
        collected = collect_history(driver, since_dt)

    messages = sorted(
        (m for m in collected if m["datetime"] >= since_dt),
        key=lambda m: m["datetime"]
    )
    print(f"{len(messages)} message(s) in the target window")

    if messages:
        save_to_excel(messages, EXCEL_FILE)
    else:
        print("No messages in the target window")


def scheduled_check(driver):
    # Never let one bad cycle (e.g. a stale element while WhatsApp re-renders)
    # crash the scheduler — log it and try again on the next cycle.
    _prevent_sleep()   # re-assert the keep-awake request each cycle
    try:
        since_dt, _mode, _earliest, _latest = determine_since(EXCEL_FILE)
        monitor_chat(driver, since_dt)
    except Exception as e:
        print(f"   This check failed ({type(e).__name__}: {e}); "
              f"will retry on the next cycle.")

# ============================================
# RUN BOT
# ============================================
def _prevent_sleep():
    """Ask Windows to stay awake while the bot runs (the screen may still turn
    off).  ES_CONTINUOUS keeps the request active until the process exits and
    ES_SYSTEM_REQUIRED blocks idle sleep.  This does NOT override the
    'closing the lid = sleep' action — set the lid action to 'Do nothing' in
    Power Options (or run the powercfg commands) for closed-lid operation."""
    try:
        if sys.platform == "win32":
            ES_CONTINUOUS      = 0x80000000
            ES_SYSTEM_REQUIRED = 0x00000001
            ctypes.windll.kernel32.SetThreadExecutionState(
                ctypes.c_uint(ES_CONTINUOUS | ES_SYSTEM_REQUIRED))
    except Exception:
        pass


def run(force_backfill_days=None):
    _prevent_sleep()   # keep the laptop awake (the screen may still turn off)
    print("\n" + "="*50)
    print("WhatsApp (Desktop App) → Excel Bot")
    print(f"   Chat   : {CHAT_NAME}")
    print(f"   Excel  : {EXCEL_FILE}")
    print(f"   Every  : {CHECK_EVERY} min(s)")
    print(f"   Resume : from the sheet's latest date/time")
    print(f"   Images : local storage -> {IMAGE_DIR}")
    print("="*50)

    # Back up the current workbook before doing anything, so an external deletion
    # of the network file can always be recovered from a local copy.
    backup_excel(EXCEL_FILE)

    # Image recovery always begins at the latest existing Excel timestamp—even
    # if --backfill asks for older text. This avoids downloading the full archive.
    excel_since, excel_mode, excel_earliest, excel_latest = determine_since(EXCEL_FILE)
    image_since = configure_image_capture_since(
        excel_latest if isinstance(excel_latest, datetime) else datetime.now()
    )
    print(f"   Image catch-up: {image_since.strftime('%d %b %Y %H:%M')} onward")

    if force_backfill_days:
        since_dt = datetime.now() - timedelta(days=force_backfill_days)
        print(f"Re-scan requested — capturing everything from "
              f"{since_dt.strftime('%d %b %Y %H:%M')} "
              f"(last {force_backfill_days} day(s)).")
    else:
        since_dt, mode, earliest, latest = (
            excel_since, excel_mode, excel_earliest, excel_latest
        )
        if mode == "continue":
            print(f"Latest entry is {latest.strftime('%d %b %Y %H:%M')} — "
                  f"continuing from there.")
        else:
            print("Sheet has no data — capturing new messages from now on.")

    driver = setup_driver()
    if not open_whatsapp(driver):
        print("\nCannot continue — the WhatsApp app is not logged in.")
        print("Scan the QR code in the WhatsApp app window, then run this script again.")
        return    # leave the app open; do NOT quit()

    if ensure_target_chat_open(driver, CHAT_NAME):
        try:
            monitor_chat(driver, since_dt)
        except Exception as e:
            print(f"   Initial check failed ({type(e).__name__}: {e}); "
                  f"will retry on the next cycle.")

        print(f"\nAuto-checking every {CHECK_EVERY} minute(s).")
        print("Press CTRL+C to stop.\n")

        schedule.every(CHECK_EVERY).minutes.do(scheduled_check, driver=driver)

        while True:
            schedule.run_pending()
            time.sleep(1)
    else:
        print(f"\nCould not open chat: {CHAT_NAME}")
        print("Make sure:")
        print("  • The WhatsApp desktop app is open and logged in")
        print(f"  • The chat '{CHAT_NAME}' exists and is spelled correctly")
        # Do NOT quit() — that would close the WhatsApp desktop app.


def clean_existing_excel(filename):
    """One-time cleanup of an existing workbook's Actions / Remarks column:
    collapse doubled captures, strip names / timestamps / actions, trim dangling
    words, then DELETE rows that are not an equipment issue (pure action, status
    or image caption / empty) and same-day duplicate issues.  Image-link rows
    are left untouched."""
    try:
        wb = openpyxl.load_workbook(filename)
    except FileNotFoundError:
        print(f"File not found: {filename}")
        return
    except Exception as e:
        print(f"Could not open {filename}: {e}")
        return

    ws = wb.active
    col       = EXPECTED_HEADERS.index("Actions / Remarks") + 1   # column F
    date_col  = EXPECTED_HEADERS.index("Date") + 1
    equip_col = EXPECTED_HEADERS.index("Equipment") + 1

    changed = 0
    drop_rows = []
    seen = set()

    for row in range(2, ws.max_row + 1):
        cell = ws.cell(row=row, column=col)
        val = cell.value
        if not isinstance(val, str) or not val.strip():
            continue
        if _is_image_remark(val):
            continue   # keep image-link rows as-is

        cleaned = strip_resolution_tail(sanitize_remarks(strip_message_meta(val, "")))

        # Not an equipment issue (or empty after stripping) -> drop the row.
        if not cleaned or not has_symptom(cleaned):
            drop_rows.append(row)
            continue

        # Same-day duplicate issue -> drop the later row.
        key = (_day_key(ws.cell(row=row, column=date_col).value),
               str(ws.cell(row=row, column=equip_col).value or "").strip().lower(),
               re.sub(r"\s+", " ", cleaned).strip().lower())
        if key in seen:
            drop_rows.append(row)
            continue
        seen.add(key)

        if cleaned != val:
            cell.value = cleaned
            changed += 1

    for row in sorted(drop_rows, reverse=True):
        ws.delete_rows(row, 1)

    if changed or drop_rows:
        wb.save(filename)
        print(f"Cleaned {changed} cell(s) and removed {len(drop_rows)} "
              f"non-issue / duplicate row(s) in {filename}")
    else:
        print("Nothing to clean — Actions / Remarks already tidy.")

# ============================================
# START
# ============================================
if __name__ == "__main__":
    if "--disable-debug" in sys.argv:
        disable_webview2_env()
        sys.exit(0)
    if "--clean" in sys.argv:
        clean_existing_excel(EXCEL_FILE)
        sys.exit(0)
    if "--backfill" in sys.argv:
        i = sys.argv.index("--backfill")
        days = BACKFILL_DAYS
        if i + 1 < len(sys.argv) and sys.argv[i + 1].isdigit():
            days = int(sys.argv[i + 1])
        run(force_backfill_days=days)
    else:
        run()