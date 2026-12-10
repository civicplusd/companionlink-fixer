---
title: CompanionLink Fixer
---

CompanionLink Fixer is a small, free, open-source helper for Macs that sync a Microsoft Outlook calendar to Google Calendar with [CompanionLink Sync for Outlook](https://www.companionlink.com/). It runs entirely on your own Mac.

## What it does

- **Runs the sync on a schedule.** Every 30 minutes (configurable) it presses CompanionLink's Synchronize button, waits for the result, clears finished dialogs, retries once after a failure, and shows a macOS notification when CompanionLink needs you.
- **Fixes changed meetings that CompanionLink misses.** CompanionLink fails to update single occurrences of recurring meetings in Google Calendar after daylight saving time changes, or when an occurrence moves to another day. CompanionLink Fixer reads those occurrences from Outlook and updates the matching occurrences in Google Calendar: their time, title, location and free/busy status, and it removes occurrences that were cancelled or deleted in Outlook.

## How it uses your Google data

To fix occurrences, CompanionLink Fixer asks for one Google permission: to see and edit events on calendars you own (`calendar.events.owned`). It uses it only to:

- read the occurrences of recurring events that CompanionLink created on the calendar CompanionLink syncs to, and
- update or cancel those occurrences so they match Outlook.

It doesn't read or change any other events, doesn't touch attendees, descriptions or reminders, and doesn't send invitations or updates to guests. Your Google sign-in is stored only on your Mac, and no data is sent to the authors or anyone else. See the [privacy policy](privacy.html) and [terms of use](terms.html).

## Get it

Source code, setup instructions and issue tracker: [github.com/civicplusd/companionlink-fixer](https://github.com/civicplusd/companionlink-fixer)

CompanionLink Fixer is not affiliated with or endorsed by CompanionLink Software, Microsoft or Google.
