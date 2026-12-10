#!/bin/zsh
# Stops the scheduled syncs. Config, logs, the Google sign-in and the helper app stay in
# ~/Library/Application Support/CompanionLinkSyncTrigger; delete that folder to remove them too.
for p in "$HOME"/Library/LaunchAgents/local.*.companionlink-sync-trigger.plist(N); do
  /bin/launchctl bootout "gui/$(/usr/bin/id -u)/${p:t:r}" 2>/dev/null
  /bin/rm -f "$p" && echo "Removed LaunchAgent ${p:t:r}"
done
echo "To revoke the fixer's Google access: https://myaccount.google.com/permissions"
