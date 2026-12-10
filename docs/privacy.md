---
title: Privacy policy
---

*Last updated: December 9, 2026*

This policy covers CompanionLink Fixer, the open-source software published at [github.com/civicplusd/companionlink-fixer](https://github.com/civicplusd/companionlink-fixer). It runs only on your own Mac. The authors don't operate any server for it and receive no data from it.

## What it accesses

- **Your Outlook calendar, on your Mac.** After each CompanionLink sync it reads, through Outlook's AppleScript interface, the events of the calendars CompanionLink syncs: one-time events from today to about a year ahead, and every recurring series. It reads them as Outlook's iCalendar data: times, repeat rules, title, location, description and free/busy status, plus details it doesn't use, such as the organizer and attendees.
- **CompanionLink's link table, on your Mac.** It reads which Google events CompanionLink created for which Outlook events.
- **Your Google Calendar, with your permission.** With the `calendar.events.owned` permission you grant when signing in, it reads the events on the calendar CompanionLink syncs to, from today on. While CompanionLink syncs, it changes only the events CompanionLink created there: it updates their time, title, location and free/busy status to match Outlook, and removes meetings that were cancelled or deleted in Outlook. If you turn on its own sync, it instead creates, updates and deletes its own events there: one for each Outlook occurrence in the next year, with Outlook's title, time, location, description, free/busy status and private flag, plus the meeting's iCalendar UID and original start as private event properties so it can find the event again. When you switch, it also ends CompanionLink's events from today on.

## How it uses that data

Only to make Google Calendar match Outlook, and, if you turn on the comparison, to write a report of how they differ to a file on your Mac. It changes no events except CompanionLink's and its own. It doesn't change attendees, or the descriptions and reminders of CompanionLink's events; its own events use your calendar's default notifications. It doesn't send updates to guests. It doesn't use the data for advertising, analytics, profiling or training AI models.

## Where data is stored

Everything stays on your Mac, in `~/Library/Application Support/CompanionLinkSyncTrigger`:

- the Google sign-in (an OAuth token), in a file only your user account can read;
- the latest Outlook export, replaced after every sync, in a folder only your user account can open;
- if you turn on the comparison, its latest report, in the same folder;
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
