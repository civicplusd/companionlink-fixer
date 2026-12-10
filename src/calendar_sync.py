"""Compares and repairs Google Calendar against the whole Outlook calendar, the first step toward
syncing without CompanionLink.

Reads state/outlook-calendar.txt, written by export-outlook.applescript: each single event in the
window and every recurring series, as Outlook's iCalendar text.

  calendar_sync.py repair [--dry-run] [--force]
      While CompanionLink syncs: set the locations it broke back to Outlook's, and remove the
      one-time meetings cancelled in Outlook that it left in Google.
  calendar_sync.py compare
      Read-only: how Google (CompanionLink's events) differs from Outlook. Report in
      state/compare-report.txt.
"""
from __future__ import annotations

import argparse
import datetime as dt
import re
import socket
import sys
import time
from zoneinfo import ZoneInfo

import icalendar
import recurring_ical_events
from tzlocal.windows_tz import win_tz

import occurrence_fixer as fx

CAL_EXPORT = fx.STATE / "outlook-calendar.txt"
REPORT = fx.STATE / "compare-report.txt"
DAYS_AHEAD = 180
EXPORT_MAX_AGE = 15 * 60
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


def text(v) -> str:
    return "" if v is None else str(v).replace("\r\n", "\n").strip()


def shown(v) -> str:
    if isinstance(v, dt.datetime):
        return v.astimezone(fx.ZONE).strftime("%a %b %d %H:%M")
    return v.strftime("%a %b %d (all day)") if v else "?"


def window():
    lo = dt.datetime.now(fx.ZONE).replace(hour=0, minute=0, second=0, microsecond=0)
    return lo, lo + dt.timedelta(days=DAYS_AHEAD)


def records():
    """(Outlook id, "single" or "series", iCalendar text) of each item in the Outlook export."""
    for line in CAL_EXPORT.read_text(encoding="utf-8").split("\n"):
        f = line.split("\x1f")
        if f[0] == "EVT" and len(f) >= 4:
            yield f[1], f[2], f[3]


def check_export(dry_run: bool, force: bool) -> None:
    age = time.time() - CAL_EXPORT.stat().st_mtime
    if age > EXPORT_MAX_AGE and not (dry_run or force):
        sys.exit(f"the Outlook export is {age / 60:.0f} min old; run a sync first, or pass --force")


def expand(lo, hi):
    """Every Outlook occurrence overlapping [lo, hi), and the ids of items that couldn't be read."""
    out, unreadable = [], []
    for oid, kind, ics in records():
        try:
            found = recurring_ical_events.of(parse_ics(ics)).between(lo, hi)
        except Exception as e:
            unreadable.append(f"{oid} ({type(e).__name__})")
            continue
        for ev in found:
            title = text(ev.get("SUMMARY"))
            start = ev["DTSTART"].dt
            end = ev["DTEND"].dt if ev.get("DTEND") else start + (ev["DURATION"].dt if ev.get("DURATION") else dt.timedelta(0))
            if str(ev.get("X-MICROSOFT-CDO-ALLDAYEVENT", "")).upper() == "TRUE" and isinstance(start, dt.datetime):
                start, end = start.date(), end.date()
            rid = ev.get("RECURRENCE-ID")
            busy = str(ev.get("X-MICROSOFT-CDO-BUSYSTATUS", "")).upper()
            free = busy == "FREE" or (not busy and str(ev.get("TRANSP", "")).upper() == "TRANSPARENT")
            out.append(dict(
                oid=oid, kind=kind, uid=text(ev.get("UID")) or f"outlook-{oid}",
                orig=point(rid.dt) if kind == "series" and rid else None,
                start=point(start), end=point(end), title=title, location=text(ev.get("LOCATION")),
                description=text(ev.get("DESCRIPTION")), transparency="transparent" if free else "opaque",
                visibility="private" if str(ev.get("CLASS", "")).upper() in ("PRIVATE", "CONFIDENTIAL") else "default",
                cancelled=title.lower().startswith(fx.CANCELED_PREFIXES)))
    return out, unreadable


def listed(svc, cal: str, **query):
    """All items of an events.list query, across pages."""
    events = svc.events()
    req = events.list(calendarId=cal, singleEvents=True, maxResults=2500, **query)
    while req is not None:
        resp = req.execute(num_retries=5)
        yield from resp.get("items", [])
        req = events.list_next(req, resp)


def series_locations() -> dict[str, str]:
    """Outlook series id -> the series' own location (its changed occurrences can have others)."""
    out = {}
    for oid, kind, ics in records():
        if kind == "series":
            try:
                main = next(e for e in parse_ics(ics).walk("VEVENT") if not e.get("RECURRENCE-ID"))
            except Exception:
                continue
            out[oid] = text(main.get("LOCATION"))
    return out


def repair(dry_run: bool, force: bool) -> None:
    """Fixes two things CompanionLink gets wrong in its Google events from today on: it keeps the
    space where Outlook wrapped a long line, which breaks long locations such as Zoom links, and it
    leaves one-time meetings, and its copies of single occurrences, that were cancelled in Outlook."""
    check_export(dry_run, force)
    lo, hi = window()
    occs, _ = expand(lo, hi)
    cancelled = {o["oid"] for o in occs if o["kind"] == "single" and o["cancelled"]}
    cancelled |= {o["id"] for o in fx.read_export()[0] if o["subject"].lower().startswith(fx.CANCELED_PREFIXES)}
    location = {o["oid"]: o["location"] for o in occs if o["kind"] == "single"} | series_locations()
    oid_of = {g: o for o, g in fx.links().items()}
    svc, cal = fx.service(), fx.calendar_id()
    events = svc.events()
    targets = {}  # Google id -> CompanionLink's series or single event
    for it in listed(svc, cal, timeMin=lo.isoformat(), timeMax=hi.isoformat(),
                     fields="nextPageToken,items(id,summary,location,start,recurringEventId)"):
        gid = it.get("recurringEventId") or it["id"]
        if gid in oid_of and gid not in targets:
            targets[gid] = it if gid == it["id"] else events.get(calendarId=cal, eventId=gid).execute(num_retries=5)
    fixed = removed = 0
    for gid, ev in sorted(targets.items(), key=lambda kv: kv[1].get("summary", "")):
        oid = oid_of[gid]
        what = f"{ev.get('summary', '')!r} ({'series' if 'recurrence' in ev else shown(google_point(ev['start']))})"
        if oid in cancelled:
            fx.log(f"{'would remove' if dry_run else 'removed'} {what}: cancelled in Outlook")
            if not dry_run:
                events.delete(calendarId=cal, eventId=gid, sendUpdates="none").execute(num_retries=5)
            removed += 1
        elif oid in location and text(ev.get("location")) != location[oid]:
            fx.log(f"{'would fix' if dry_run else 'fixed'} the location of {what}")
            if not dry_run:
                events.patch(calendarId=cal, eventId=gid, body={"location": location[oid]},
                             sendUpdates="none").execute(num_retries=5)
            fixed += 1
    fx.log(f"{'DRY RUN ' if dry_run else ''}repair of {len(targets)} CompanionLink events from {lo:%b %d}: "
           f"{fixed} locations {'to fix' if dry_run else 'fixed'}, {removed} cancelled {'to remove' if dry_run else 'removed'}")


def google_occurrences(svc, lo, hi, oid_of):
    """(Outlook id, original start or None) -> occurrence for the Google events CompanionLink made,
    plus the other events in the window."""
    occs, others = {}, []
    for it in listed(svc, fx.calendar_id(), timeMin=lo.isoformat(), timeMax=hi.isoformat(),
                     fields="nextPageToken,items(id,status,summary,location,start,end,transparency,"
                            "recurringEventId,originalStartTime)"):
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
    lo, hi = window()
    oid_of = {g: o for o, g in fx.links().items()}
    occs, unreadable = expand(lo, hi)
    outlook, items, cancelled = {}, {"single": set(), "series": set()}, 0
    for o in occs:
        items[o["kind"]].add(o["oid"])
        if o["cancelled"]:
            cancelled += 1
        else:
            outlook[(o["oid"], o["orig"])] = o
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
        f"Outlook: {len(outlook)} occurrences from {len(items['series'])} series and {len(items['single'])} single events "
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
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("repair")
    p.add_argument("--dry-run", action="store_true")
    p.add_argument("--force", action="store_true", help="allow an old export")
    sub.add_parser("compare")
    a = ap.parse_args()
    if a.cmd == "repair":
        repair(a.dry_run, a.force)
    else:
        compare()


if __name__ == "__main__":
    main()
