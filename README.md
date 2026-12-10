# CompanionLink Fixer

Keeps [CompanionLink Sync for Outlook](https://www.companionlink.com/)'s Outlook → Google Calendar sync running unattended on a Mac, and fixes the recurring-meeting changes it fails to sync.

- **Scheduled sync.** A LaunchAgent opens a small helper app every 30 minutes (configurable). The helper:
  - presses CompanionLink's Synchronize button and waits for the result;
  - clicks OK on dialogs from finished syncs, and retries once after a failure;
  - shows a macOS notification when CompanionLink needs you, or when no sync has succeeded for 2 hours.
- **No Cancel, ever.** It never presses Cancel: a second Cancel force-cancels, which CompanionLink warns can duplicate events.
- **Registration lapses.** If CompanionLink drops its registration (a bug that hits about every 15 days), the helper presses Register → Verify.
- **Change marker fix.** `fixmarker.sh` repairs CompanionLink 10.0's Outlook change marker when it gets saved hours in the future. A future marker makes CompanionLink skip Outlook edits.
- **Occurrence fixer.** CompanionLink 10.0 sends a change to one occurrence of a recurring meeting using the date of that occurrence plus the time of the series' *first* occurrence, in UTC. That address is wrong after a daylight saving time change, and wrong when the occurrence moved to another day. Google rejects those updates, so moved, renamed and cancelled occurrences never reach Google.
  - After each sync, the helper exports those occurrences from Outlook.
  - `occurrence_fixer.py` then finds each one in Google by its original start time and patches it to match Outlook.
  - It changes time, title, location and free/busy, and removes occurrences that were cancelled or deleted in Outlook.
  - It only touches events CompanionLink created. It never changes attendees, descriptions or reminders, and it doesn't notify guests.
- **Location and cancellation repair.** Outlook wraps long lines, and CompanionLink keeps a space where each line wrapped, so long locations such as Zoom links get a space in the middle and break. CompanionLink also leaves one-time meetings cancelled in Outlook in Google. After the occurrence fixer, `calendar_sync.py repair` sets the location of each of CompanionLink's events back to Outlook's and removes those cancelled meetings, from today on.
- **Own sync (experimental).** With `SYNC="own"` it replaces CompanionLink's sync: each Outlook occurrence becomes its own Google event. See [Syncing without CompanionLink](#syncing-without-companionlink-experimental).

Everything runs on your Mac. Privacy policy: <https://civicplusd.github.io/companionlink-fixer/privacy.html>

## Requirements

- macOS with Microsoft Outlook for Mac in **Legacy Outlook** mode (New Outlook has no AppleScript support).
- CompanionLink Sync for Outlook, set up to sync the Outlook calendar to Google. Tested with 10.0 (1159) and Outlook in English (the fixer spots cancelled meetings by their "Canceled:" title).
- Python 3.10 or later as `python3` (for example from python.org or Homebrew), for the occurrence fixer.
- A free Google Cloud project, for the occurrence fixer's Google sign-in.

## Install

```sh
git clone https://github.com/civicplusd/companionlink-fixer
cd companionlink-fixer
./install.sh
```

`install.sh` does the following:
- copies the scripts to `~/Library/Application Support/CompanionLinkSyncTrigger/`;
- creates `config` there on the first run;
- builds the helper app `CompanionLink Sync Trigger.app`;
- sets up a Python virtual environment;
- loads the LaunchAgent.

Re-run it after `git pull`. It keeps your config, logs, Google sign-in and helper app. Rebuilding the helper app would lose the permissions below.

Then give the helper app its macOS permissions:

1. Go to System Settings → Privacy & Security → Accessibility.
2. Add `~/Library/Application Support/CompanionLinkSyncTrigger/CompanionLink Sync Trigger.app` (press ⌘⇧G in the file dialog to type the path) and turn it on.
3. Run it once with `open ~/Library/Application\ Support/CompanionLinkSyncTrigger/CompanionLink\ Sync\ Trigger.app`.
4. Allow it to control **System Events** and **Microsoft Outlook** when macOS asks. Check `trigger.log` for the result.

## Configuration

Settings live in `~/Library/Application Support/CompanionLinkSyncTrigger/config`. Re-run `install.sh` after changing `NAME` or `INTERVAL_MINUTES`.

| Setting | Default | Meaning |
| --- | --- | --- |
| `NAME` | your login name | Used in the LaunchAgent label `local.<NAME>.companionlink-sync-trigger` |
| `INTERVAL_MINUTES` | `30` | Minutes between syncs |
| `OUTLOOK_CALENDAR` | `auto` | Outlook calendar to read. `auto` uses the calendars holding the events CompanionLink has synced. You can also give a calendar name or numeric id. |
| `GOOGLE_CALENDAR` | `auto` | Google calendar to fix, or with `SYNC="own"` to sync to. `auto` uses the calendar CompanionLink writes to, from its link table. You can also give a calendar id, or `primary`. |
| `SYNC` | `companionlink` | Who syncs Outlook to Google: `companionlink`, or `own` (see below). |
| `FIXER` | `dry-run` | With `SYNC="companionlink"`: what the occurrence fixer and the location and cancellation repair do after each sync. `dry-run` only logs what it would change to `fixer.log`. `apply` makes the changes in Google. `off` skips it. |
| `COMPARE` | `off` | Experimental, with `SYNC="companionlink"`. `on` compares Google with Outlook after each sync. See below. |

## Comparing Google with Outlook (experimental)

This is the first step toward syncing without CompanionLink. With `COMPARE="on"`, each successful sync also runs `calendar_sync.py compare`, which changes nothing in Outlook or Google:
1. The helper exports each Outlook event in the next year, and every recurring series, as Outlook's iCalendar text.
2. `calendar_sync.py` expands that into individual occurrences: repeat rules, deleted dates and changed occurrences, in each event's own time zone.
3. It matches those occurrences with what Google shows for the events CompanionLink created.
4. It writes every difference to `state/compare-report.txt`:
   - missing in Google;
   - extra in Google;
   - different time, title, location or free/busy.

   It also appends a one-line summary to `compare.log`.

## Syncing without CompanionLink (experimental)

With `SYNC="own"`, CompanionLink isn't used. The helper only exports Outlook, and `calendar_sync.py run` makes Google match it:
- Each Outlook occurrence in the next year becomes its own Google event, with Outlook's title, time, location, description, free/busy status and private flag, and your calendar's default notifications.
- A private property on each event holds the meeting's iCalendar UID and original start, so a moved or changed occurrence updates the same event.
- Cancelled and deleted meetings are removed. Events before today are left alone.
- It deletes nothing while any Outlook item can't be read, and it stops if a run would delete more than a quarter of its events.

It needs the Google sign-in below. To switch, run these in `~/Library/Application Support/CompanionLinkSyncTrigger` right after a sync, while the Outlook export is fresh:
1. `.venv/bin/python calendar_sync.py run --dry-run` lists the events it would create.
2. `.venv/bin/python calendar_sync.py run` creates them. Until step 3, Google shows each meeting twice.
3. `.venv/bin/python calendar_sync.py retire --dry-run`, then the same without `--dry-run`, ends CompanionLink's events from today on. It deletes its future events and ends its recurring series yesterday, so past meetings stay.
4. Set `SYNC="own"` in `config`.
5. Quit CompanionLink and remove it from your Login Items. If it synced again, it would bring its events back.

`auto` for `OUTLOOK_CALENDAR` and `GOOGLE_CALENDAR` still reads CompanionLink's link table, so set both explicitly before deleting CompanionLink's files.

## Google sign-in for the occurrence fixer

The scheduled sync works without this. Only the occurrence fixer needs it.

1. In the [Google Cloud console](https://console.cloud.google.com/), create a project and enable the **Google Calendar API**.
2. Under **Google Auth Platform**:
   - **Branding:** enter an app name and support email.
   - **Audience:** choose **External** and add your Google account as a test user.
   - **Data access:** add the scope `https://www.googleapis.com/auth/calendar.events.owned`.
3. Under **Clients**, create a client of type **Desktop app** and download its JSON file.
4. Sign in with the Google account CompanionLink syncs to:

   ```sh
   cd ~/Library/Application\ Support/CompanionLinkSyncTrigger
   .venv/bin/python occurrence_fixer.py login --client-secret ~/Downloads/client_secret_XXXX.json
   ```

   `login` opens the sign-in in your default browser and also prints its link. If Google answers "400. That's an error", for example because your browser profile is signed in to a work account, open the printed link in a private or incognito window on the same Mac.

5. Preview what it would change: `.venv/bin/python occurrence_fixer.py run --dry-run`

After that, every successful sync runs the fixer in dry-run mode and logs what it would change to `fixer.log`. When that looks right, set `FIXER="apply"` in `config`.

While the app's publishing status is **Testing**, Google expires the sign-in after 7 days. The fixer then fails with a notification, and you run `login` again. To stop that, publish the app under Audience → **Publish app**:
- Google asks for a homepage and a privacy policy on a domain you control. A fork of this repository with GitHub Pages serving `docs/` works.
- Because the app isn't verified by Google, the sign-in shows "Google hasn't verified this app" once. Choose Advanced → continue. That's expected for an app only you use.
- Run `login` again after publishing.

## Files and logs

All in `~/Library/Application Support/CompanionLinkSyncTrigger/`:

| File | Contents |
| --- | --- |
| `trigger.log` | Every sync attempt and its outcome |
| `fixer.log` | What the occurrence fixer and the repair changed |
| `sync.log` | What the own sync changed (`SYNC="own"`) |
| `compare.log` | One line per comparison of Google with Outlook (`COMPARE="on"`) |
| `last-result` | Outcome of the latest sync |
| `state/` | Google sign-in, latest Outlook export, notification timestamps |
| `config` | Your settings |

## Uninstall

Run `./uninstall.sh` to stop the scheduled syncs. Then delete `~/Library/Application Support/CompanionLinkSyncTrigger` and revoke Google access at <https://myaccount.google.com/permissions>.

## License

MIT. Not affiliated with or endorsed by CompanionLink Software, Microsoft or Google.
