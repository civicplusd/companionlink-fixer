#!/bin/zsh
# Runs before each triggered sync. Works around CompanionLink 10.0 (1159) saving its Outlook-side
# marker (ListCommandDate) hours in the future, which makes it skip Outlook edits made after a sync.
# - Marker in the future  -> set it to 10 min before the last real sync (LastModified, which is correct).
# - Marker stuck >24h behind the last real sync -> move it to 1h before that sync.
F="$HOME/Library/Application Support/CompanionLink/calendar-outlook-google.plist"
L="$HOME/Library/Application Support/CompanionLinkSyncTrigger/trigger.log"
[[ -f "$F" ]] || exit 0
lcd=$(/usr/bin/plutil -extract ListCommandDate raw -o - "$F" 2>/dev/null) || exit 0
lm=$(/usr/bin/plutil -extract LastModified raw -o - "$F" 2>/dev/null) || exit 0
toe() { /bin/date -j -u -f "%Y-%m-%dT%H:%M:%SZ" "$1" +%s; }
iso() { /bin/date -j -u -r "$1" +%Y-%m-%dT%H:%M:%SZ; }
now=$(/bin/date -u +%s); l=$(toe "$lcd") || exit 0; m=$(toe "$lm") || exit 0
(( m > now )) && m=$now
new=""; why=""
if (( l > now + 120 )); then
  new=$(( m - 600 )); why="marker was in the future"
elif (( m - l > 86400 )); then
  new=$(( m - 3600 )); why="marker stalled >24h behind last sync"
fi
[[ -z "$new" ]] && exit 0
cp -p "$F" "$F.trigger-bak"
if /usr/bin/plutil -replace ListCommandDate -date "$(iso $new)" "$F" && /usr/bin/plutil -lint -s "$F"; then
  echo "$(/bin/date) FIXMARKER: $why: ListCommandDate $lcd -> $(iso $new) (LastModified $lm)" >> "$L"
else
  cp -p "$F.trigger-bak" "$F"
  echo "$(/bin/date) FIXMARKER: edit failed, restored previous file" >> "$L"
fi
