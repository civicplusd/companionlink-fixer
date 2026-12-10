"""Fixes one-off occurrences of recurring meetings that CompanionLink fails to sync to Google.

CompanionLink addresses a moved, renamed or cancelled occurrence by its series' first start time,
which is off by an hour across daylight saving time (and by days for moves), so Google rejects it.
This reads those occurrences from Outlook (state/outlook-occurrences.txt, written by
export-outlook.applescript), finds each Google occurrence by its original start, and patches it, or
removes it if the meeting was cancelled. Only occurrences of series that CompanionLink created (its
link table) are touched.

  occurrence_fixer.py login [--client-secret PATH]
  occurrence_fixer.py run [--dry-run]
"""
from __future__ import annotations

import argparse
import datetime as dt
import functools
import os
import plistlib
import socket
import sys
import time
from pathlib import Path
from zoneinfo import ZoneInfo

from tzlocal import get_localzone_name
from tzlocal.windows_tz import win_tz

BASE = Path.home() / "Library" / "Application Support" / "CompanionLinkSyncTrigger"
STATE = BASE / "state"
CONFIG = BASE / "config"
TOKEN = STATE / "google_token.json"
CLIENT_SECRET = STATE / "google_client_secret.json"
EXPORT = STATE / "outlook-occurrences.txt"
LINKS = Path.home() / "Library" / "Application Support" / "CompanionLink" / "calendar-outlook-google.plist"
SCOPES = ["https://www.googleapis.com/auth/calendar.events.owned"]
# Outlook keeps an occurrence the organizer cancelled, titled with this prefix; it's removed in Google.
CANCELED_PREFIXES = ("canceled:", "cancelled:")
TZ_NAME = get_localzone_name()
ZONE = ZoneInfo(TZ_NAME)


def log(msg: str) -> None:
    print(f"{time.strftime('%Y-%m-%d %H:%M:%S')} {msg}", flush=True)


def write_private(path: Path, text: str) -> None:
    STATE.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(path.suffix + ".tmp")
    fd = os.open(tmp, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
    with os.fdopen(fd, "w") as f:
        f.write(text)
    os.replace(tmp, path)


def setting(key: str, default: str) -> str:
    """The value of a KEY="value" line in config (the last one wins)."""
    value = default
    if CONFIG.exists():
        for line in CONFIG.read_text().splitlines():
            k, sep, v = line.strip().partition("=")
            if sep and k == key:
                value = v.strip().strip("\"'")
    return value


def link_keys() -> dict[str, str]:
    """CompanionLink's link table: "<Google event id>@<Google calendar id>" -> Outlook record id."""
    data = plistlib.loads(LINKS.read_bytes())
    return {k: str(v) for k, v in data.items() if "@" in k}


def links() -> dict[str, str]:
    """Outlook record id -> Google event id."""
    return {v: k.split("@", 1)[0] for k, v in link_keys().items()}


@functools.cache
def calendar_id() -> str:
    """GOOGLE_CALENDAR from config; "auto" means the calendar CompanionLink writes to."""
    cal = setting("GOOGLE_CALENDAR", "auto")
    if cal != "auto":
        return cal
    found = {k.split("@", 1)[1] for k in link_keys()}
    return found.pop() if len(found) == 1 else "primary"


def service():
    from google.auth.exceptions import RefreshError
    from google.auth.transport.requests import Request
    from google.oauth2.credentials import Credentials
    from googleapiclient.discovery import build

    if not TOKEN.exists():
        sys.exit("no Google sign-in yet: run `occurrence_fixer.py login`")
    creds = Credentials.from_authorized_user_file(str(TOKEN), SCOPES)
    if not creds.valid:
        try:
            creds.refresh(Request())
        except RefreshError:
            sys.exit("the Google sign-in expired or was revoked: run `occurrence_fixer.py login`")
        write_private(TOKEN, creds.to_json())
    return build("calendar", "v3", credentials=creds, cache_discovery=False)


def check_account(svc) -> None:
    """The calendar must hold CompanionLink's events, or this is the wrong account or calendar."""
    from googleapiclient.errors import HttpError

    gids = list(links().values())[:5]
    if not gids:
        log("CompanionLink has not synced any events yet, so the account can't be checked")
        return
    for gid in gids:
        try:
            svc.events().get(calendarId=calendar_id(), eventId=gid).execute()
            return
        except HttpError as e:
            if e.resp.status != 404:
                raise
    sys.exit("signed in, but the Google calendar has none of CompanionLink's events: "
             "wrong Google account, or set GOOGLE_CALENDAR in config")


def browser_sign_in(flow, timeout: float = 1800):
    """Like InstalledAppFlow.run_local_server, which gives up on the first connection to its port even
    when that sends no request (a browser preconnect). This serves every connection until Google's
    redirect arrives."""
    import socketserver
    import threading
    import webbrowser
    import wsgiref.simple_server
    import wsgiref.util
    from urllib.parse import parse_qs, urlsplit

    redirect = {}
    arrived = threading.Event()

    def app(environ, start_response):
        uri = wsgiref.util.request_uri(environ)
        query = parse_qs(urlsplit(uri).query)
        if "code" not in query and "error" not in query:
            start_response("404 Not Found", [("Content-Type", "text/plain")])
            return [b""]
        redirect.update(uri=uri, error=query.get("error", [""])[0])
        arrived.set()
        start_response("200 OK", [("Content-Type", "text/plain; charset=utf-8")])
        return [b"CompanionLink Fixer: sign-in finished. You can close this window."]

    class Handler(wsgiref.simple_server.WSGIRequestHandler):
        timeout = 30  # drop connections that never send a request

        def log_message(self, *args):
            pass

    class Server(socketserver.ThreadingMixIn, wsgiref.simple_server.WSGIServer):
        daemon_threads = True
        block_on_close = False

        def handle_error(self, request, client_address):
            pass

    server = wsgiref.simple_server.make_server("localhost", 0, app, server_class=Server, handler_class=Handler)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    try:
        flow.redirect_uri = f"http://localhost:{server.server_port}/"
        url, _ = flow.authorization_url(prompt="consent")
        log(f"opening the Google sign-in in your browser; if it doesn't open, visit:\n{url}")
        webbrowser.open(url, new=1)
        if not arrived.wait(timeout):
            sys.exit("timed out waiting for the Google sign-in")
    finally:
        server.shutdown()
        server.server_close()
    if redirect["error"]:
        sys.exit(f"Google sign-in not completed: {redirect['error']}")
    flow.fetch_token(authorization_response=redirect["uri"].replace("http://", "https://", 1))
    return flow.credentials


def login(client_secret: Path) -> None:
    from google_auth_oauthlib.flow import InstalledAppFlow

    if client_secret != CLIENT_SECRET:
        write_private(CLIENT_SECRET, client_secret.read_text())
    flow = InstalledAppFlow.from_client_secrets_file(str(CLIENT_SECRET), SCOPES)
    write_private(TOKEN, browser_sign_in(flow).to_json())
    check_account(service())
    log("Google sign-in saved and verified")


def main() -> None:
    try:
        import truststore

        truststore.inject_into_ssl()  # use the macOS trust store, so TLS-inspecting proxies work
    except ImportError:
        pass
    socket.setdefaulttimeout(60)
    ap = argparse.ArgumentParser()
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("login")
    p.add_argument("--client-secret", type=Path, default=CLIENT_SECRET)
    p = sub.add_parser("run")
    p.add_argument("--dry-run", action="store_true")
    a = ap.parse_args()
    if a.cmd == "login":
        login(a.client_secret.expanduser())
    else:
        run(a.dry_run)


def local(s: str) -> dt.datetime:
    return dt.datetime.fromisoformat(s).replace(tzinfo=ZONE)


def zone_for(tzid: str) -> ZoneInfo:
    """Outlook writes Windows zone names ("Central Standard Time") in TZID; others are read as IANA."""
    try:
        return ZoneInfo(win_tz.get(tzid, tzid)) if tzid else ZONE
    except Exception:
        return ZONE


def read_export() -> tuple[list[dict], dict[str, list[str]]]:
    occs, ics = [], {}
    for line in EXPORT.read_text(encoding="utf-8").split("\n"):
        f = line.split("\x1f")
        if f[0] == "OCC" and len(f) >= 10:
            occs.append(dict(id=f[1], series=f[2], orig=f[3], start=f[4], end=f[5], all_day=f[6] == "true",
                             free_busy=f[7], subject=f[8], location=f[9]))
        elif f[0] == "ICS" and len(f) >= 3:
            ics[f[1]] = f[2].split("\x1e")
    return occs, ics


def exdates(lines: list[str]) -> list[tuple[str, bool]]:
    """(local "YYYY-MM-DDTHH:MM:SS" or "YYYY-MM-DD", all day) of each occurrence deleted from a series."""
    unfolded: list[str] = []
    for ln in lines:
        if ln[:1] in (" ", "\t") and unfolded:
            unfolded[-1] += ln[1:]
        else:
            unfolded.append(ln)
    out = []
    for ln in unfolded:
        if not ln.startswith("EXDATE"):
            continue
        params, _, values = ln.partition(":")
        for v in values.split(","):
            v = v.strip()
            if "VALUE=DATE" in params and len(v) == 8:
                out.append((f"{v[:4]}-{v[4:6]}-{v[6:]}", True))
            elif v.endswith("Z"):
                t = dt.datetime.strptime(v, "%Y%m%dT%H%M%SZ").replace(tzinfo=dt.timezone.utc)
                out.append((t.astimezone(ZONE).strftime("%Y-%m-%dT%H:%M:%S"), False))
            elif len(v) == 15:
                zone = zone_for(params.partition("TZID=")[2].split(";")[0].strip('"'))
                t = dt.datetime.strptime(v, "%Y%m%dT%H%M%S").replace(tzinfo=zone)
                out.append((t.astimezone(ZONE).strftime("%Y-%m-%dT%H:%M:%S"), False))
    return out


def google_time(s: str, all_day: bool, tz: str) -> dict:
    return {"date": s[:10]} if all_day else {"dateTime": local(s).isoformat(), "timeZone": tz}


def rfc3339(s: str) -> dt.datetime:
    return dt.datetime.fromisoformat(s.replace("Z", "+00:00"))


def same_time(a: dict, b: dict) -> bool:
    if "date" in a or "date" in b:
        return a.get("date") == b.get("date")
    return rfc3339(a["dateTime"]) == rfc3339(b["dateTime"])


def instance_at(svc, gid: str, orig: str, all_day: bool):
    """The Google occurrence of series gid that originally started at orig (local time), or None."""
    from googleapiclient.errors import HttpError

    want = {"date": orig[:10]} if all_day else {"dateTime": local(orig).isoformat()}
    events = svc.events()
    req = events.instances(calendarId=calendar_id(), eventId=gid, originalStart=next(iter(want.values())),
                           showDeleted=True)
    try:
        while req is not None:  # the match can come after empty pages
            resp = req.execute(num_retries=3)
            for item in resp.get("items", []):
                if item.get("originalStartTime") and same_time(item["originalStartTime"], want):
                    return item
            req = events.instances_next(req, resp)
    except HttpError as e:
        if e.resp.status in (404, 410):
            return None
        raise
    return None


def run(dry_run: bool) -> None:
    from googleapiclient.errors import HttpError

    occs, ics = read_export()
    gids = links()
    svc = service()
    verb = "would fix" if dry_run else "fixed"
    stats = {"right": 0, "fixed": 0, "removed": 0, "missing": 0, "unlinked": 0, "cancelled": 0, "errors": 0}
    one_offs = set()
    for o in occs:
        gid = gids.get(o["series"])
        if not gid or not o["orig"]:
            stats["unlinked"] += 1
            continue
        one_offs.add((o["series"], o["orig"][:10]))
        try:
            inst = instance_at(svc, gid, o["orig"], o["all_day"])
            if inst is None:
                stats["missing"] += 1
                log(f"no Google occurrence for {o['subject']!r} originally at {o['orig']}")
                continue
            if o["subject"].lower().startswith(CANCELED_PREFIXES):
                if inst.get("status") == "cancelled":
                    stats["right"] += 1
                    continue
                log(f"{'would remove' if dry_run else 'removed'} {o['subject']!r} (originally {o['orig']}): cancelled in Outlook")
                if not dry_run:
                    svc.events().delete(calendarId=calendar_id(), eventId=inst["id"],
                                        sendUpdates="none").execute(num_retries=3)
                stats["removed"] += 1
                continue
            tz = inst.get("start", {}).get("timeZone") or TZ_NAME
            start, end = google_time(o["start"], o["all_day"], tz), google_time(o["end"], o["all_day"], tz)
            body: dict = {}
            if (inst.get("summary") or "") != o["subject"]:
                body["summary"] = o["subject"]
            if (inst.get("location") or "") != o["location"]:
                body["location"] = o["location"]
            if not same_time(inst["start"], start) or not same_time(inst["end"], end):
                body["start"], body["end"] = start, end
            transparency = "transparent" if o["free_busy"] == "free" else "opaque"
            if inst.get("transparency", "opaque") != transparency:
                body["transparency"] = transparency
            if inst.get("status") != "confirmed":
                body["status"] = "confirmed"
            if not body:
                stats["right"] += 1
                continue
            log(f"{verb} {o['subject']!r} (originally {o['orig']}): {', '.join(sorted(body))} -> {o['start']}")
            if not dry_run:
                svc.events().patch(calendarId=calendar_id(), eventId=inst["id"], body=body,
                                   sendUpdates="none").execute(num_retries=3)
            stats["fixed"] += 1
        except HttpError as e:
            stats["errors"] += 1
            log(f"error on {o['subject']!r} originally at {o['orig']}: HTTP {e.resp.status}")

    # Occurrences deleted in Outlook (EXDATE on the series) that Google still shows.
    now = dt.datetime.now(ZONE)
    lo, hi = (now - dt.timedelta(days=2)).strftime("%Y-%m-%d"), (now + dt.timedelta(days=183)).strftime("%Y-%m-%d")
    for series, lines in ics.items():
        gid = gids.get(series)
        if not gid:
            continue
        for orig, all_day in exdates(lines):
            if not (lo <= orig[:10] <= hi) or (series, orig[:10]) in one_offs:
                continue
            try:
                inst = instance_at(svc, gid, orig, all_day)
                if inst is None or inst.get("status") == "cancelled":
                    continue
                log(f"{'would cancel' if dry_run else 'cancelled'} {inst.get('summary')!r} at {orig} (deleted in Outlook)")
                if not dry_run:
                    svc.events().delete(calendarId=calendar_id(), eventId=inst["id"],
                                        sendUpdates="none").execute(num_retries=3)
                stats["cancelled"] += 1
            except HttpError as e:
                stats["errors"] += 1
                log(f"error cancelling occurrence at {orig}: HTTP {e.resp.status}")
    log(f"{'DRY RUN ' if dry_run else ''}one-offs {len(occs)}: {stats['right']} already right, {stats['fixed']} {verb}, "
        f"{stats['removed']} {'would remove' if dry_run else 'removed'} as cancelled, "
        f"{stats['missing']} not in Google, {stats['unlinked']} not CompanionLink's; "
        f"deleted occurrences cancelled {stats['cancelled']}; errors {stats['errors']}")
    if stats["errors"]:
        sys.exit(2)


if __name__ == "__main__":
    main()
