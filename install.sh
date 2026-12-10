#!/bin/zsh
# Installs or updates CompanionLink Fixer for the current user. Safe to re-run after pulling
# updates: it keeps config, logs, the Google sign-in and the helper app (rebuilding the helper app
# would lose the macOS permissions granted to it).
set -eu
SRC=${0:A:h}
B="$HOME/Library/Application Support/CompanionLinkSyncTrigger"
APP="$B/CompanionLink Sync Trigger.app"
/bin/mkdir -p "$B/state"
/bin/chmod 700 "$B/state"   # holds the Google sign-in and calendar exports

if [[ ! -f "$B/config" ]]; then
  name=$(/usr/bin/id -un | /usr/bin/cut -d. -f1 | /usr/bin/tr -cd 'A-Za-z0-9-')
  /usr/bin/sed "s/^NAME=.*/NAME=\"$name\"/" "$SRC/config.example" > "$B/config"
  echo "Created $B/config"
fi
source "$B/config"
: ${NAME:=me} ${INTERVAL_MINUTES:=30}
LABEL="local.$NAME.companionlink-sync-trigger"

/bin/cp "$SRC"/src/{trigger.applescript,export-outlook.applescript,occurrence_fixer.py,calendar_sync.py,run.sh,fixmarker.sh} "$B/"
/bin/chmod +x "$B/run.sh" "$B/fixmarker.sh"

if [[ ! -d "$APP" ]]; then
  /usr/bin/osacompile -o "$APP" "$SRC/src/helper.applescript"
  /usr/bin/plutil -replace CFBundleIdentifier -string "$LABEL" "$APP/Contents/Info.plist"
  /usr/bin/plutil -replace LSUIElement -bool YES "$APP/Contents/Info.plist"
  /usr/bin/codesign --force --sign - "$APP"
  echo "Built the helper app; grant it permissions as the README describes."
fi

[[ -x "$B/.venv/bin/python" ]] || ${PYTHON:-python3} -m venv "$B/.venv"
"$B/.venv/bin/python" -m pip install --quiet --disable-pip-version-check -r "$SRC/requirements.txt"

# Only one sync agent: drop any left under an earlier NAME.
for old in "$HOME"/Library/LaunchAgents/local.*.companionlink-sync-trigger.plist(N); do
  [[ ${old:t:r} == "$LABEL" ]] && continue
  /bin/launchctl bootout "gui/$(/usr/bin/id -u)/${old:t:r}" 2>/dev/null || true
  /bin/rm -f "$old" && echo "Removed old LaunchAgent ${old:t:r}"
done

PLIST="$HOME/Library/LaunchAgents/$LABEL.plist"
tmp=$(/usr/bin/mktemp)
/bin/cat > "$tmp" <<EOF
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
	<key>Label</key>
	<string>$LABEL</string>
	<key>ProcessType</key>
	<string>Background</string>
	<key>ProgramArguments</key>
	<array>
		<string>/bin/zsh</string>
		<string>$B/run.sh</string>
	</array>
	<key>RunAtLoad</key>
	<false/>
	<key>StandardErrorPath</key>
	<string>$B/launchd-stderr.log</string>
	<key>StartInterval</key>
	<integer>$(( INTERVAL_MINUTES * 60 ))</integer>
</dict>
</plist>
EOF
if /usr/bin/cmp -s "$tmp" "$PLIST" && /bin/launchctl print "gui/$(/usr/bin/id -u)/$LABEL" >/dev/null 2>&1; then
  /bin/rm -f "$tmp"
else
  /bin/launchctl bootout "gui/$(/usr/bin/id -u)/$LABEL" 2>/dev/null || true
  /bin/mkdir -p "$HOME/Library/LaunchAgents"
  /bin/mv "$tmp" "$PLIST"
  /bin/launchctl bootstrap "gui/$(/usr/bin/id -u)" "$PLIST"
  echo "Loaded LaunchAgent $LABEL (syncs every $INTERVAL_MINUTES min)"
fi
echo "Installed in $B"
