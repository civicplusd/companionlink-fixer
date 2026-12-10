#!/bin/zsh
# Started every INTERVAL_MINUTES (config) by the LaunchAgent that install.sh creates.
# Runs one sync through the helper app (trigger.applescript) and posts a macOS notification when
# CompanionLink needs you or no sync has succeeded for STALE_AFTER. After a good sync it runs
# occurrence_fixer.py, which patches the one-off meeting changes CompanionLink can't sync, then
# calendar_sync.py repair (locations CompanionLink broke, cancelled one-time meetings), and with
# COMPARE=on, calendar_sync.py's read-only comparison of Google with Outlook.
# With SYNC=own CompanionLink isn't used: the helper only exports Outlook, and calendar_sync.py run
# makes Google match it.
B="$HOME/Library/Application Support/CompanionLinkSyncTrigger"
SYNC=companionlink FIXER=dry-run COMPARE=off
[[ -f "$B/config" ]] && source "$B/config"
L="$B/trigger.log"
F="$B/fixer.log"
Y="$B/sync.log"
S="$B/state"
STALE_AFTER=$((2 * 3600))
NOTIFY_EVERY=$((3 * 3600))
/bin/mkdir -p "$S"
log() { echo "$(/bin/date) $*" >> "$L"; }
notify() {   # notify KEY MESSAGE: at most once per NOTIFY_EVERY for each KEY
  local f="$S/notice-$1" now=$(/bin/date +%s)
  (( now - $(/bin/cat "$f" 2>/dev/null || echo 0) < NOTIFY_EVERY )) && return
  /usr/bin/osascript -e 'on run argv' -e 'display notification (item 1 of argv) with title "Calendar sync needs attention"' -e 'end run' "${2[1,200]}" \
    && echo $now > "$f" && log "NOTIFIED: $2"
}
fix_occurrences() {   # needs the fixer's Google sign-in and an Outlook export from this run
  [[ $FIXER != off && -f "$S/google_token.json" && -f "$S/outlook-occurrences.txt" ]] || return
  if (( $(/bin/date +%s) - $(/usr/bin/stat -f %m "$S/outlook-occurrences.txt") > 900 )); then
    log "FIXER SKIPPED: no fresh Outlook export"
    return
  fi
  local mode=(--dry-run) rc=0
  [[ $FIXER == apply ]] && mode=()
  "$B/.venv/bin/python" "$B/occurrence_fixer.py" run $mode >> "$F" 2>&1 || rc=$?
  "$B/.venv/bin/python" "$B/calendar_sync.py" repair $mode >> "$F" 2>&1 || rc=$?
  if (( rc == 0 )); then
    /bin/rm -f "$S/notice-fixer"
  else
    log "FIXER FAILED (exit $rc), see fixer.log"
    notify fixer "Fixing meetings in Google failed, see fixer.log. If the Google sign-in expired, run occurrence_fixer.py login."
  fi
}
sync_google() {   # SYNC=own: make Google match this run's Outlook export
  if "$B/.venv/bin/python" "$B/calendar_sync.py" run >> "$Y" 2>&1; then
    /bin/rm -f "$S/notice-own"
  else
    log "SYNC TO GOOGLE FAILED, see sync.log"
    notify own "Syncing Outlook to Google failed, see sync.log. If the Google sign-in expired, run occurrence_fixer.py login."
  fi
}
compare_calendars() {   # read-only report of how Google differs from Outlook (calendar_sync.py)
  [[ $COMPARE == on && -f "$S/google_token.json" && -f "$S/outlook-calendar.txt" ]] || return
  "$B/.venv/bin/python" "$B/calendar_sync.py" compare >> "$B/compare.log" 2>&1 || log "COMPARE FAILED, see compare.log"
}

# First run: count CompanionLink's own last write as the last good sync.
[[ -f "$S/last-success" ]] || /usr/bin/stat -f %m "$HOME/Library/Application Support/CompanionLink/calendar-outlook-google.plist" > "$S/last-success" 2>/dev/null

if ! /usr/bin/pgrep -xq "Microsoft Outlook"; then
  log "SKIP: Outlook is not running"
else
  [[ $SYNC == own ]] || "$B/fixmarker.sh"
  /bin/rm -f "$B/last-result"
  /usr/bin/open -W -g "$B/CompanionLink Sync Trigger.app" &
  opener=$!
  for i in {1..150}; do   # a run takes at most ~22 min (two 10-min waits); stop the helper at 25
    kill -0 $opener 2>/dev/null || break
    /bin/sleep 10
  done
  if kill -0 $opener 2>/dev/null; then
    /usr/bin/pkill -f "CompanionLink Sync Trigger.app/Contents/MacOS/applet"
    kill $opener 2>/dev/null
    echo "FAILED helper app ran over 25 min and was stopped" > "$B/last-result"
    log "FAILED: helper app ran over 25 min and was stopped"
  fi
  outcome=$(/bin/cat "$B/last-result" 2>/dev/null || echo "FAILED helper app wrote no result")
  now=$(/bin/date +%s)
  if [[ $outcome == DONE* ]]; then
    echo $now > "$S/last-success"
    /bin/rm -f "$S/notice-sync"
    if [[ $SYNC == own ]]; then
      sync_google
    else
      fix_occurrences
      compare_calendars
    fi
  elif [[ $outcome == NEEDS_USER* ]]; then
    notify sync "${outcome#NEEDS_USER }"
  else
    last_ok=$(/bin/cat "$S/last-success" 2>/dev/null || echo 0)
    (( now - last_ok > STALE_AFTER )) && notify sync "No successful sync since $(/bin/date -r $last_ok '+%a %b %-d, %-I:%M %p'). Last try: $outcome"
  fi
  # written by trigger.applescript when CompanionLink's registration lapsed and Verify failed
  [[ -f "$S/verify-alert" ]] && notify verify "$(/bin/cat "$S/verify-alert")"
fi
# keep the logs short
for f in "$L" "$F" "$Y" "$B/compare.log"; do
  if [[ -f "$f" && $(/usr/bin/wc -l < "$f") -gt 500 ]]; then /usr/bin/tail -n 300 "$f" > "$f.tmp" && /bin/mv "$f.tmp" "$f"; fi
done
