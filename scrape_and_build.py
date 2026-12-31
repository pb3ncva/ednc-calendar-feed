#!/usr/bin/env python3
"""
Scrapes the EDNC federal court's public 'Monthly View / All Judges - criminal'
calendar (https://www.nced.uscourts.gov/calendar/default.aspx) and rebuilds
ednc_criminal_calendar.ics with the following business rules:

  - Events are consolidated by (judge, start time): all defendants/parties/
    descriptions/attorneys for the same judge at the same start time become
    ONE calendar event.
  - Each event defaults to a 2-hour duration.
  - LOCATION is the actual federal courthouse building/address for the town
    (not the raw "Raleigh - 7th Floor" style text).
  - SUMMARY (subject) is "Judge <LastName>: <hearing type(s)>".
  - Free/busy: events in Raleigh show as Tentative; everything else as Free.
    (STATUS_RULES below is an ordered list, extend it for more rules.)
  - Calendar name (X-WR-CALNAME) is "EDNC Criminal Calendar" (no "(All Judges)").
  - Per-entry body: "Date and Time" and "Judge" lines are dropped (redundant
    with the event's own start time and "Judge X:" summary); "Case" is first;
    "Loc"/"Desc" are relabeled "Location"/"Description"; the leading town name
    is stripped from the Location value (already conveyed by LOCATION); field
    labels are bolded via an X-ALT-DESC HTML alternate (DESCRIPTION itself
    stays plain text per RFC 5545 -- Apple Calendar ignores X-ALT-DESC and
    will keep showing plain labels; Outlook renders the bold version).
  - The feed is inherently read-only to subscribers: METHOD:PUBLISH plus the
    one-way webcal/ICS pull model means there is no write-back channel.
  - Runs every other day (exact US/Eastern calendar-day parity check in
    main(), not a cron day-of-month step, which drifts at month boundaries).

No browser automation is used -- this replicates the exact ASP.NET WebForms
postback sequence a browser performs when selecting "Monthly View" + "All
Judges - criminal", so it can run unattended in GitHub Actions.
"""
import re
import sys
import uuid
from datetime import date, datetime, timedelta
from zoneinfo import ZoneInfo

import requests
from bs4 import BeautifulSoup

BASE_URL = "https://www.nced.uscourts.gov/calendar/default.aspx"
OUTPUT_FILE = "ednc_criminal_calendar.ics"

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0 Safari/537.36",
}

TOWN_ADDRESSES = {
    "raleigh": "Terry Sanford Federal Building, 310 New Bern Ave, Raleigh, NC 27601",
    "new bern": "United States Courthouse, 413 Middle Street, New Bern, NC 28560",
    "greenville": "United States Courthouse, 201 South Evans St., Greenville, NC 27858",
    "fayetteville": "United States Courthouse, 301 Green Street, Fayetteville, NC 28302",
    "wilmington": "Alton Lennon Federal Building and Courthouse, 2 Princess Street, Wilmington, NC 28401",
    "elizabeth city": "United States Courthouse, 306 East Main Street, Elizabeth City, NC 27909",
}

# Ordered list of (keyword-to-match-in-Loc, status). First match wins.
# "More rules to follow" per the user -- just add tuples here.
STATUS_RULES = [
    ("raleigh", "TENTATIVE"),
]

STATUS_PROPS = {
    "FREE": ["TRANSP:TRANSPARENT", "X-MICROSOFT-CDO-BUSYSTATUS:FREE", "X-MICROSOFT-CDO-INTENDEDSTATUS:FREE"],
    "TENTATIVE": ["TRANSP:OPAQUE", "X-MICROSOFT-CDO-BUSYSTATUS:TENTATIVE", "X-MICROSOFT-CDO-INTENDEDSTATUS:TENTATIVE"],
}

DEFAULT_DURATION_HOURS = 2


def town_of(loc: str) -> str:
    return loc.split(" - ")[0].strip().lower()


def building_address(loc: str) -> str:
    return TOWN_ADDRESSES.get(town_of(loc), loc)


def strip_town_prefix(loc: str) -> str:
    """Drop the leading "<Town> - " segment from a raw Loc value, since the
    town is already conveyed by the event's own LOCATION field. Only strips
    the first segment, and only when it's a recognized town (so a town name
    occurring later in the string, e.g. in a courtroom name, is untouched)."""
    head, sep, rest = loc.partition(" - ")
    if sep and head.strip().lower() in TOWN_ADDRESSES:
        return rest.strip()
    return loc


def classify_status(loc: str) -> str:
    low = loc.lower()
    for keyword, status in STATUS_RULES:
        if keyword in low:
            return status
    return "FREE"


def judge_short(judge: str) -> str:
    return re.sub(r"^(District |Magistrate |Chief )?Judge ", "Judge ", judge).strip()


def esc(s: str) -> str:
    return (
        s.replace("\\", "\\\\")
        .replace(";", "\\;")
        .replace(",", "\\,")
        .replace("\n", "\\n")
    )


def ics_text_escape(s: str) -> str:
    """Escape the RFC 5545 TEXT special characters (backslash, semicolon,
    comma) in an already-assembled property value. Unlike esc(), this does
    NOT touch newlines -- used for the X-ALT-DESC HTML value, which has no
    raw newline characters (line breaks are <br> tags, not "\\n")."""
    return s.replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,")


def html_escape_value(s: str) -> str:
    """Escape &, <, > in a piece of user data before embedding it in the
    X-ALT-DESC HTML alternate description, so the data can't break the
    surrounding HTML tags."""
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def is_scheduled_day() -> bool:
    """Run every other day, by exact US/Eastern calendar-day parity against a
    fixed anchor date -- not a cron day-of-month "*/2" step, which drifts by
    a day at month boundaries (e.g. Jan 31 -> Feb 1 would otherwise be two
    scheduled days in a row)."""
    anchor = date(2000, 1, 1)
    today = datetime.now(ZoneInfo("America/New_York")).date()
    return (today - anchor).days % 2 == 0


def fold_line(line: str) -> str:
    """RFC 5545 line folding: a content line must not exceed 75 octets
    (excluding the CRLF); longer lines are split across multiple physical
    lines, each continuation prefixed with a single leading space. Without
    this, a long DESCRIPTION (common on big-docket entries) becomes one
    huge unfolded line, which some calendar clients -- Outlook included --
    will fail to parse at all, rejecting the entire file rather than just
    that event.
    """
    encoded = line.encode("utf-8")
    if len(encoded) <= 75:
        return line
    parts = []
    i = 0
    n = len(encoded)
    first = True
    while i < n:
        limit = 75 if first else 74  # continuation reserves 1 octet for the leading space
        end = min(i + limit, n)
        # don't split a multi-byte UTF-8 character across the fold
        while end < n and (encoded[end] & 0xC0) == 0x80:
            end -= 1
        chunk = encoded[i:end].decode("utf-8")
        parts.append(chunk if first else " " + chunk)
        i = end
        first = False
    return "\r\n".join(parts)


# --------------------------------------------------------------------------
# Scraping: replicate the browser's two postbacks (select Monthly, then
# select "All Judges - criminal") against the ASP.NET WebForms page.
# --------------------------------------------------------------------------

def _extract_hidden_fields(soup: BeautifulSoup) -> dict:
    fields = {}
    for name in ("__VIEWSTATE", "__VIEWSTATEGENERATOR", "__EVENTVALIDATION",
                 "__EVENTTARGET", "__EVENTARGUMENT", "__LASTFOCUS"):
        tag = soup.find("input", {"name": name})
        fields[name] = tag["value"] if tag and tag.has_attr("value") else ""
    return fields


def fetch_monthly_all_judges_criminal_html(session: requests.Session) -> str:
    r = session.get(BASE_URL, headers=HEADERS, timeout=30)
    r.raise_for_status()
    soup = BeautifulSoup(r.text, "html.parser")
    fields = _extract_hidden_fields(soup)

    # Postback 1: select "Monthly View" (RadioButtonList1 = M). The real
    # onclick handler targets the per-item control id (index 2 = "M"), not
    # the bare group name -- posting the group name silently falls through
    # to some default selection instead of actually switching views.
    data = {
        "__EVENTTARGET": "ctl00$ContentPlaceHolder2$RadioButtonList1$2",
        "__EVENTARGUMENT": "",
        "__LASTFOCUS": "",
        "__VIEWSTATE": fields["__VIEWSTATE"],
        "__VIEWSTATEGENERATOR": fields["__VIEWSTATEGENERATOR"],
        "__EVENTVALIDATION": fields["__EVENTVALIDATION"],
        "ctl00$ContentPlaceHolder2$RadioButtonList1": "M",
        "ctl00$ContentPlaceHolder2$ddlSelectAJudgeDaily": "selectone",
    }
    r2 = session.post(BASE_URL, headers=HEADERS, data=data, timeout=30)
    r2.raise_for_status()
    soup2 = BeautifulSoup(r2.text, "html.parser")
    fields2 = _extract_hidden_fields(soup2)

    # Postback 2: select "All Judges - criminal" (ddlSelectAJudgeDaily = 00b)
    data2 = {
        "__EVENTTARGET": "ctl00$ContentPlaceHolder2$ddlSelectAJudgeDaily",
        "__EVENTARGUMENT": "",
        "__LASTFOCUS": "",
        "__VIEWSTATE": fields2["__VIEWSTATE"],
        "__VIEWSTATEGENERATOR": fields2["__VIEWSTATEGENERATOR"],
        "__EVENTVALIDATION": fields2["__EVENTVALIDATION"],
        "ctl00$ContentPlaceHolder2$RadioButtonList1": "M",
        "ctl00$ContentPlaceHolder2$ddlSelectAJudgeDaily": "00b",
    }
    r3 = session.post(BASE_URL, headers=HEADERS, data=data2, timeout=30)
    r3.raise_for_status()
    return r3.text


def extract_raw_schedule_text(page_html: str) -> str:
    soup = BeautifulSoup(page_html, "html.parser")
    label = soup.find(id="ctl00_ContentPlaceHolder2_lblDaily")
    if label is None:
        raise RuntimeError(
            "Could not find the schedule label (ctl00_ContentPlaceHolder2_lblDaily) "
            "in the court site's response -- the site's page structure may have changed."
        )
    # Field labels (Date and Time, Judge, Desc, Party, AUSA, ATTY) are each
    # wrapped in their own <strong> tag, separate from the ": value" text
    # that immediately follows -- only <br> actually marks a line break in
    # the real rendering. get_text("\n") would insert a spurious newline
    # between every such tag boundary (splitting "Date and Time" from
    # ": 1/5/2027 9:30 AM"), so instead convert <br> to real newlines and
    # concatenate everything else with no separator, which matches what a
    # browser actually renders.
    for br in label.find_all("br"):
        br.replace_with("\n")
    return label.get_text()


# --------------------------------------------------------------------------
# Parsing + ICS building (same logic verified against the user's mock
# Outlook .msg example).
# --------------------------------------------------------------------------

CASE_LINE_RE = re.compile(r"^\d[\w:./\-]*-(?:cr|mj)-[\w./\-]*$", re.IGNORECASE)


def parse_entries(raw_text: str):
    """Line-based parser for one schedule entry per block. The live site
    emits one block per defendant/count (no pre-aggregation), each of the
    form:

        Date and Time: 1/5/2027 9:30 AM
        Judge: District Judge Flanagan
        Loc: New Bern - Courtroom
        Desc: Sentencing
        Party: Ross, Courtney
        [*Interpreter Needed]
        [AUSA: Yelverton]
        ATTY: Jacquet-Freese
        \t\t5:26-cr-00098-FL

    AUSA and the interpreter flag are optional; everything else is not.
    """
    entries = []
    # Split right before each "Date and Time:" occurrence -- there can be
    # stray whitespace (source-HTML indentation) between the previous
    # entry's trailing newline and the next one's label, so anchoring the
    # split to an exact "\n" prefix misses most entries.
    blocks = re.split(r"(?=Date and Time:)", raw_text)
    for block in blocks:
        lines = [l.strip() for l in block.splitlines() if l.strip()]
        if not lines or not lines[0].startswith("Date and Time:"):
            continue
        rec = {"ausa": "", "atty": "", "interpreter": False, "case": None}
        for line in lines:
            if line.startswith("Date and Time:"):
                rec["dt_str"] = line.split(":", 1)[1].strip()
            elif line.startswith("Judge:"):
                rec["judge"] = line.split(":", 1)[1].strip()
            elif line.startswith("Loc:"):
                rec["loc"] = line.split(":", 1)[1].strip()
            elif line.startswith("Desc:"):
                rec["desc"] = line.split(":", 1)[1].strip()
            elif line.startswith("Party:"):
                rec["party"] = line.split(":", 1)[1].strip()
            elif line.startswith("*Interpreter Needed"):
                rec["interpreter"] = True
            elif line.startswith("AUSA:"):
                rec["ausa"] = line.split(":", 1)[1].strip()
            elif line.startswith("ATTY:"):
                rec["atty"] = line.split(":", 1)[1].strip()
            elif CASE_LINE_RE.match(line):
                rec["case"] = line

        if not all(k in rec for k in ("dt_str", "judge", "loc", "desc", "party")) or not rec["case"]:
            continue
        try:
            dt = datetime.strptime(rec["dt_str"], "%m/%d/%Y %I:%M %p")
        except ValueError:
            continue

        party = rec["party"]
        if rec["interpreter"]:
            party += " (*Interpreter Needed)"

        entries.append({
            "dt": dt,
            "judge": rec["judge"],
            "loc": rec["loc"],
            "desc": rec["desc"],
            "party": party,
            "ausa": rec["ausa"],
            "atty": rec["atty"],
            "case": rec["case"],
        })
    return entries


def build_ics(entries) -> str:
    groups = {}
    order = []
    for e in entries:
        key = (e["judge"], e["dt"])
        if key not in groups:
            groups[key] = []
            order.append(key)
        groups[key].append(e)

    now_stamp = datetime.utcnow().strftime("%Y%m%dT%H%M%SZ")

    lines = [
        "BEGIN:VCALENDAR",
        "VERSION:2.0",
        "PRODID:-//EDNC Criminal Calendar Feed//EN",
        "CALSCALE:GREGORIAN",
        "METHOD:PUBLISH",
        "X-WR-CALNAME:EDNC Criminal Calendar",
        "X-WR-TIMEZONE:America/New_York",
        "BEGIN:VTIMEZONE",
        "TZID:America/New_York",
        "BEGIN:DAYLIGHT",
        "TZOFFSETFROM:-0500",
        "TZOFFSETTO:-0400",
        "TZNAME:EDT",
        "DTSTART:19700308T020000",
        "RRULE:FREQ=YEARLY;BYMONTH=3;BYDAY=2SU",
        "END:DAYLIGHT",
        "BEGIN:STANDARD",
        "TZOFFSETFROM:-0400",
        "TZOFFSETTO:-0500",
        "TZNAME:EST",
        "DTSTART:19701101T020000",
        "RRULE:FREQ=YEARLY;BYMONTH=11;BYDAY=1SU",
        "END:STANDARD",
        "END:VTIMEZONE",
    ]

    for key in order:
        judge, dt = key
        members = groups[key]
        descs = []
        for m in members:
            if m["desc"] not in descs:
                descs.append(m["desc"])
        summary = f"{judge_short(judge)}: {' / '.join(descs)}"

        body_blocks = []
        html_blocks = []
        for m in members:
            display_loc = strip_town_prefix(m["loc"])

            block = (
                f"Case: {esc(m['case'])}\\n"
                f"Location: {esc(display_loc)}\\n"
                f"Description: {esc(m['desc'])}\\n"
                f"Party: {esc(m['party'])}"
            )
            if m["ausa"]:
                block += f"\\nAUSA: {esc(m['ausa'])}"
            if m["atty"]:
                block += f"\\nATTY: {esc(m['atty'])}"
            body_blocks.append(block)

            html_lines = [
                f"<b>Case:</b> {html_escape_value(m['case'])}",
                f"<b>Location:</b> {html_escape_value(display_loc)}",
                f"<b>Description:</b> {html_escape_value(m['desc'])}",
                f"<b>Party:</b> {html_escape_value(m['party'])}",
            ]
            if m["ausa"]:
                html_lines.append(f"<b>AUSA:</b> {html_escape_value(m['ausa'])}")
            if m["atty"]:
                html_lines.append(f"<b>ATTY:</b> {html_escape_value(m['atty'])}")
            html_blocks.append("<br>".join(html_lines))

        source_line = (
            "Source: EDNC Court Schedule (unofficial - subject to change\\; "
            "verify with judge's case manager)."
        )
        body_blocks.append(source_line)
        description = "\\n\\n".join(body_blocks)

        html_blocks.append(
            "Source: EDNC Court Schedule (unofficial - subject to change; "
            "verify with judge's case manager)."
        )
        html_description = ics_text_escape("<br><br>".join(html_blocks))

        start = dt
        end = dt + timedelta(hours=DEFAULT_DURATION_HOURS)
        loc = members[0]["loc"]
        location = building_address(loc)
        status = classify_status(loc)
        uid = uuid.uuid5(uuid.NAMESPACE_URL, f"{judge}|{start.isoformat()}")

        lines += [
            "BEGIN:VEVENT",
            f"UID:{uid}@ednc-feed",
            f"DTSTAMP:{now_stamp}",
            f"DTSTART;TZID=America/New_York:{start.strftime('%Y%m%dT%H%M%S')}",
            f"DTEND;TZID=America/New_York:{end.strftime('%Y%m%dT%H%M%S')}",
            f"SUMMARY:{esc(summary)}",
            f"LOCATION:{esc(location)}",
            f"DESCRIPTION:{description}",
            f"X-ALT-DESC;FMTTYPE=text/html:{html_description}",
        ] + STATUS_PROPS[status] + ["END:VEVENT"]

    lines.append("END:VCALENDAR")
    # RFC 5545 requires CRLF line breaks, and each content line folded per
    # fold_line() above.
    return "\r\n".join(fold_line(l) for l in lines) + "\r\n"


def main():
    if not is_scheduled_day():
        print("Not a scheduled day (every-other-day cadence) -- skipping without "
              "touching the existing .ics.")
        return

    session = requests.Session()
    try:
        page_html = fetch_monthly_all_judges_criminal_html(session)
        print(f"DEBUG: fetched page, {len(page_html)} chars", file=sys.stderr)
        raw_text = extract_raw_schedule_text(page_html)
        print(f"DEBUG: extracted label text, {len(raw_text)} chars. First 500:\n"
              f"{raw_text[:500]!r}", file=sys.stderr)
        entries = parse_entries(raw_text)
        if not entries:
            print("ERROR: scraped 0 schedule entries -- aborting without touching the "
                  "existing .ics (court site structure may have changed).", file=sys.stderr)
            sys.exit(1)
        ics = build_ics(entries)
        with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
            f.write(ics)
        print(f"Wrote {OUTPUT_FILE}: {len(entries)} raw entries -> "
              f"{ics.count('BEGIN:VEVENT')} consolidated events.")
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
