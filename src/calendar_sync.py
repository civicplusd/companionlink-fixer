"""Compares what Google Calendar shows with what Outlook shows, without changing either: the first
step toward syncing without CompanionLink.

Reads state/outlook-calendar.txt (written by export-outlook.applescript: each single event in the
window and every recurring series, as Outlook's iCalendar text), expands it into occurrences, and
matches them with the Google occurrences of the events CompanionLink created (its link table).
Writes state/compare-report.txt and prints a one-line summary.

  calendar_sync.py compare
"""
from __future__ import annotations

import datetime as dt
import re
import socket
import sys
from zoneinfo import ZoneInfo

import icalendar
import recurring_ical_events
from tzlocal.windows_tz import win_tz

import occurrence_fixer as fx

CAL_EXPORT = fx.STATE / "outlook-calendar.txt"
REPORT = fx.STATE / "compare-report.txt"
DAYS_AHEAD = 180
FIELDS = ("time", "title", "location", "free/busy")

VTIMEZONE = re.compile(r"BEGIN:VTIMEZONE.*?END:VTIMEZONE\r\n", re.S)
TZID = re.compile(r'TZID=("?)([^";:\r\n]+)\1')


def zone_name(tzid: str) -> str:
    """IANA name for an Outlook TZID, which is usually a Windows name ("Central Standard Time")."""
    name = win_tz.get(tzid, tzid)
    try:
        ZoneInfo(name)
        return name
    except Exception:
        return fx.TZ_NAME  # unknown zone: read as local time


def parse_ics(flat: str) -> icalendar.Calendar:
    ics = VTIMEZONE.sub("", flat.replace("\x1e", "\r\n"))
    return icalendar.Calendar.from_ical(TZID.sub(lambda m: "TZID=" + zone_name(m.group(2)), ics))


def point(v):
    """A date (all day) or an aware UTC datetime, so Outlook and Google times compare directly."""
    if isinstance(v, dt.datetime):
        return (v if v.tzinfo else v.replace(tzinfo=fx.ZONE)).astimezone(dt.timezone.utc)
    return v


def google_point(t: dict):
    return dt.date.fromisoformat(t["date"]) if "date" in t else point(fx.rfc3339(t["dateTime"]))


def shown(v) -> str:
    if isinstance(v, dt.datetime):
        return v.astimezone(fx.ZONE).strftime("%a %b %d %H:%M")
    return v.strftime("%a %b %d (all day)") if v else "?"


def outlook_occurrences(lo, hi):
    """(Outlook id, original start or None) -> occurrence, plus counts and unreadable item ids."""
    occs, unreadable, cancelled, items = {}, [], 0, {"single": 0, "series": 0}
    for line in CAL_EXPORT.read_text(encoding="utf-8").split("\n"):
        f = line.split("\x1f")
        if f[0] != "EVT" or len(f) < 4:
            continue
        oid, kind = f[1], f[2]
        try:
            found = recurring_ical_events.of(parse_ics(f[3])).between(lo, hi)
        except Exception as e:
            unreadable.append(f"{oid} ({type(e).__name__})")
            continue
        if found:
            items[kind] = items.get(kind, 0) + 1
        for ev in found:
            title = str(ev.get("SUMMARY", "")).strip()
            if title.lower().startswith(fx.CANCELED_PREFIXES):
                cancelled += 1
                continue
            start = ev["DTSTART"].dt
            end = ev["DTEND"].dt if ev.get("DTEND") else start + (ev["DURATION"].dt if ev.get("DURATION") else dt.timedelta(0))
            if str(ev.get("X-MICROSOFT-CDO-ALLDAYEVENT", "")).upper() == "TRUE" and isinstance(start, dt.datetime):
                start, end = start.date(), end.date()
            rid = ev.get("RECURRENCE-ID")
            busy = str(ev.get("X-MICROSOFT-CDO-BUSYSTATUS", "")).upper()
            free = busy == "FREE" or (not busy and str(ev.get("TRANSP", "")).upper() == "TRANSPARENT")
            occs[(oid, point(rid.dt) if kind == "series" and rid else None)] = dict(
                start=point(start), end=point(end), title=title, location=str(ev.get("LOCATION", "")).strip(),
                transparency="transparent" if free else "opaque", kind=kind)
    return occs, items, cancelled, unreadable


def google_occurrences(svc, lo, hi, oid_of):
    """(Outlook id, original start or None) -> occurrence for the Google events CompanionLink made,
    plus the other events in the window."""
    occs, others = {}, []
    events = svc.events()
    req = events.list(calendarId=fx.calendar_id(), timeMin=lo.isoformat(), timeMax=hi.isoformat(), singleEvents=True,
                      maxResults=2500, fields="nextPageToken,items(id,status,summary,location,start,end,"
                                              "transparency,recurringEventId,originalStartTime)")
    while req is not None:
        resp = req.execute(num_retries=3)
        for it in resp.get("items", []):
            if it.get("status") == "cancelled":
                continue
            occ = dict(start=google_point(it["start"]), end=google_point(it["end"]),
                       title=(it.get("summary") or "").strip(), location=(it.get("location") or "").strip(),
                       transparency=it.get("transparency", "opaque"))
            series = it.get("recurringEventId")
            if series in oid_of:
                occs[(oid_of[series], google_point(it["originalStartTime"]))] = occ
            elif it["id"] in oid_of:
                occs[(oid_of[it["id"]], None)] = occ
            else:
                others.append(occ)
        req = events.list_next(req, resp)
    return occs, others


def differences(o: dict, g: dict) -> list[str]:
    out = []
    if o["start"] != g["start"] or o["end"] != g["end"]:
        out.append("time")
    if o["title"] != g["title"]:
        out.append("title")
    if o["location"] != g["location"]:
        out.append("location")
    if o["transparency"] != g["transparency"]:
        out.append("free/busy")
    return out


def sort_key(item):
    s = item[1]["start"]
    return s if isinstance(s, dt.datetime) else dt.datetime.combine(s, dt.time(), dt.timezone.utc)


def compare() -> None:
    now = dt.datetime.now(fx.ZONE)
    lo = now.replace(hour=0, minute=0, second=0, microsecond=0)
    hi = lo + dt.timedelta(days=DAYS_AHEAD)
    oid_of = {g: o for o, g in fx.links().items()}
    outlook, items, cancelled, unreadable = outlook_occurrences(lo, hi)
    google, others = google_occurrences(fx.service(), lo, hi, oid_of)

    linked = set(oid_of.values())
    missing = {k: v for k, v in outlook.items() if k not in google}
    unsynced = {k: v for k, v in missing.items() if k[0] not in linked}
    extra = {k: v for k, v in google.items() if k not in outlook}
    changed = {k: (outlook[k], google[k], d) for k in outlook.keys() & google.keys() if (d := differences(outlook[k], google[k]))}
    by_field = {f: sum(f in d for _, _, d in changed.values()) for f in FIELDS}
    copies = {(o["title"], o["start"]) for o in others}
    copied = sum((v["title"], v["start"]) in copies for v in missing.values())

    lines = [
        f"Compared {now:%a %b %d %H:%M}, {lo:%b %d} to {hi:%b %d %Y}. Nothing was changed.",
        f"Outlook: {len(outlook)} occurrences from {items.get('series', 0)} series and {items.get('single', 0)} single events "
        f"({cancelled} cancelled ones skipped; {len(unreadable)} items unreadable)",
        f"Google: {len(google)} occurrences of CompanionLink's events, plus {len(others)} other events",
        f"Same: {len(outlook) - len(missing) - len(changed)}. Different: {len(changed)} "
        f"({', '.join(f'{f} {n}' for f, n in by_field.items() if n) or 'none'}). "
        f"Missing in Google: {len(missing)} ({len(unsynced)} never synced by CompanionLink, "
        f"{copied} of them match another Google event by title and time). Extra in Google: {len(extra)}.",
    ]
    if unreadable:
        lines += ["", "UNREADABLE OUTLOOK ITEMS", *(f"  {u}" for u in unreadable)]
    lines += ["", "MISSING IN GOOGLE"]
    lines += [f"  {shown(v['start'])}  {v['title']}  ({v['kind']}{'' if k[0] in linked else ', never synced'})"
              for k, v in sorted(missing.items(), key=sort_key)]
    lines += ["", "EXTRA IN GOOGLE (not in Outlook)"]
    lines += [f"  {shown(v['start'])}  {v['title']}" for k, v in sorted(extra.items(), key=sort_key)]
    lines += ["", "DIFFERENT (Outlook vs Google)"]
    for k, (o, g, d) in sorted(changed.items(), key=lambda kv: sort_key((kv[0], kv[1][0]))):
        detail = []
        if "time" in d:
            detail.append(f"time {shown(o['start'])} vs {shown(g['start'])}")
        if "title" in d:
            detail.append(f"title vs {g['title']!r}")
        if "location" in d:
            detail.append(f"location {o['location']!r} vs {g['location']!r}")
        if "free/busy" in d:
            detail.append(f"free/busy {o['transparency']} vs {g['transparency']}")
        lines.append(f"  {shown(o['start'])}  {o['title']}: {'; '.join(detail)}")
    fx.write_private(REPORT, "\n".join(lines) + "\n")
    fx.log("COMPARE " + " ".join(lines[1:4]))


def main() -> None:
    try:
        import truststore

        truststore.inject_into_ssl()
    except ImportError:
        pass
    socket.setdefaulttimeout(60)
    if sys.argv[1:] != ["compare"]:
        sys.exit(__doc__)
    compare()


if __name__ == "__main__":
    main()
