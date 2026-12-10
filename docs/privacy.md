---
title: Privacy policy
---

*Last updated: December 9, 2026*

This policy covers CompanionLink Fixer, the open-source software published at [github.com/civicplusd/companionlink-fixer](https://github.com/civicplusd/companionlink-fixer). It runs only on your own Mac. The authors don't operate any server for it and receive no data from it.

## What it accesses

- **Your Outlook calendar, on your Mac.** After each CompanionLink sync it reads, through Outlook's AppleScript interface, the start and end times, title, location and free/busy status of changed occurrences of recurring meetings, and the list of deleted occurrences of the series CompanionLink syncs.
- **CompanionLink's link table, on your Mac.** It reads which Google events CompanionLink created for which Outlook events.
- **Your Google Calendar, with your permission.** With the `calendar.events.owned` permission you grant when signing in, it reads the occurrences of the recurring events CompanionLink created on the calendar CompanionLink syncs to, and updates or cancels them to match Outlook.

## How it uses that data

Only to make those occurrences in Google Calendar match Outlook. It doesn't read or change other events, attendees, descriptions or reminders, and it doesn't send updates to guests. It doesn't use the data for advertising, analytics, profiling or training AI models.

## Where data is stored

Everything stays on your Mac, in `~/Library/Application Support/CompanionLinkSyncTrigger`:

- the Google sign-in (an OAuth token), in a file only your user account can read;
- the latest export of changed Outlook occurrences, replaced after every sync;
- logs of what was changed.

Calendar data travels only between your Mac and Google's servers, over HTTPS. Nothing is sent to the authors or any third party.

## Sharing

None. CompanionLink Fixer doesn't sell, share or transfer your data to anyone.

## Removing your data and access

- Delete `~/Library/Application Support/CompanionLinkSyncTrigger` to remove everything it stored, after running `uninstall.sh`.
- Revoke its Google access at any time at [myaccount.google.com/permissions](https://myaccount.google.com/permissions).

## Google API Services User Data Policy

CompanionLink Fixer's use and transfer of information received from Google APIs adheres to the [Google API Services User Data Policy](https://developers.google.com/terms/api-services-user-data-policy), including the Limited Use requirements.

## Changes and contact

Changes to this policy are published on this page and in the project's history on GitHub. Questions: [open an issue](https://github.com/civicplusd/companionlink-fixer/issues).
