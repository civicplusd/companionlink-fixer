-- Read-only export for occurrence_fixer.py, run by trigger.applescript after a successful sync.
-- Writes state/outlook-occurrences.txt: one record per line, fields split by character id 31.
--   OCC  id, series id, original start, start, end, all day, free/busy, subject, location
--   ICS  series id, the series' EXDATE lines (deleted occurrences) split by character id 30
-- Times are local "YYYY-MM-DDTHH:MM:SS". Only series in CompanionLink's link table are read for ICS.
-- Also writes state/outlook-calendar.txt for calendar_sync.py, one record per line:
--   EVT  id, "single" or "series", Outlook's iCalendar text with line breaks as character id 30
-- covering each single event that starts in the window and every recurring series.
-- OUTLOOK_CALENDAR in config picks the calendars to read: "auto" (the ones holding the events
-- CompanionLink has synced), a calendar id, or a calendar name.

on pad2(n)
	set s to "0" & (n as string)
	return text -2 thru -1 of s
end pad2

on isoLocal(d)
	if d is missing value then return ""
	set t to time of d
	return ((year of d) as string) & "-" & pad2((month of d) as integer) & "-" & pad2(day of d) & "T" & pad2(t div 3600) & ":" & pad2((t mod 3600) div 60) & ":" & pad2(t mod 60)
end isoLocal

on replaceAll(s, findList, replacement)
	repeat with c in findList
		set AppleScript's text item delimiters to (contents of c)
		set parts to text items of s
		set AppleScript's text item delimiters to replacement
		set s to parts as string
	end repeat
	set AppleScript's text item delimiters to ""
	return s
end replaceAll

on clean(v)
	if v is missing value then return ""
	return replaceAll(v as string, {character id 31, character id 30, return, linefeed}, " ")
end clean

-- iCalendar text on one line: line breaks become character id 30.
on flat(ics)
	if ics is missing value then return ""
	set ics to replaceAll(ics as string, {character id 31, character id 30}, " ")
	return replaceAll(ics, {return & linefeed, return, linefeed}, character id 30)
end flat

-- The EXDATE lines of an iCalendar text, unfolded, joined by character id 30 ("" if none).
on exdateLines(ics)
	set ics to replaceAll(ics, {return & linefeed, return}, linefeed)
	set AppleScript's text item delimiters to (linefeed & "EXDATE")
	set chunks to text items of ics
	set AppleScript's text item delimiters to ""
	set found to {}
	repeat with i from 2 to (count of chunks)
		set c to item i of chunks
		set ln to "EXDATE"
		repeat
			set p to offset of linefeed in c
			if p is 0 then
				set ln to ln & c
				exit repeat
			end if
			if p > 1 then set ln to ln & (text 1 thru (p - 1) of c)
			if (length of c) > (p + 1) and (character (p + 1) of c) is " " then
				set c to text (p + 2) thru -1 of c
			else
				exit repeat
			end if
		end repeat
		set end of found to ln
	end repeat
	set AppleScript's text item delimiters to (character id 30)
	set s to found as string
	set AppleScript's text item delimiters to ""
	return s
end exdateLines

on run
	set base to (POSIX path of (path to application support folder from user domain)) & "CompanionLinkSyncTrigger/"
	set spec to do shell script ". " & quoted form of (base & "config") & " >/dev/null 2>&1; printf %s \"${OUTLOOK_CALENDAR:-auto}\""
	set FS to character id 31
	set winStart to (current date) - 2 * days
	set winEnd to (current date) + 183 * days
	set linkTable to (POSIX path of (path to application support folder from user domain)) & "CompanionLink/calendar-outlook-google.plist"
	set linkedIds to paragraphs of (do shell script "/usr/bin/plutil -convert xml1 -o - " & quoted form of linkTable & " | /usr/bin/sed -n 's|.*<string>\\([0-9][0-9]*\\)</string>.*|\\1|p'")
	set tmpPath to base & "state/outlook-occurrences.txt.tmp"
	set calTmp to base & "state/outlook-calendar.txt.tmp"
	set f to open for access (POSIX file tmpPath) with write permission
	set g to open for access (POSIX file calTmp) with write permission
	try
		set eof of f to 0
		set eof of g to 0
		tell application "Microsoft Outlook"
			with timeout of 600 seconds
				set calIds to {}
				repeat with lid in linkedIds
					try
						set mev to calendar event id ((contents of lid) as integer)
						if spec is "auto" then
							set cid to id of (calendar of mev)
							if calIds does not contain cid then set end of calIds to cid
						end if
						if (is recurring of mev) and not (is occurrence of mev) then
							set ex to my exdateLines(icalendar data of mev)
							if ex is not "" then write ("ICS" & FS & (contents of lid) & FS & ex & linefeed) to f as «class utf8»
						end if
					end try
				end repeat
				if spec is not "auto" then
					try
						set calIds to {id of calendar id (spec as integer)}
					on error
						set calIds to id of every calendar whose name is spec
					end try
				end if
				if calIds is {} then error "no Outlook calendar matches OUTLOOK_CALENDAR " & quoted form of spec
				repeat with cid in calIds
					set evs to (calendar events of calendar id (contents of cid) whose start time ≥ winStart and start time ≤ winEnd)
					repeat with ev in evs
						set m to missing value
						try
							set m to master of ev
						end try
						if m is not missing value then
							set rid to missing value
							try
								set rid to recurrence id of ev
							end try
							set rec to "OCC" & FS & (id of ev) & FS & (id of m) & FS & my isoLocal(rid) & FS & my isoLocal(start time of ev) & FS & my isoLocal(end time of ev) & FS & (all day flag of ev) & FS & ((free busy status of ev) as string) & FS & my clean(subject of ev) & FS & my clean(location of ev) & linefeed
							write rec to f as «class utf8»
						else if not (is recurring of ev) then
							write ("EVT" & FS & (id of ev) & FS & "single" & FS & my flat(icalendar data of ev) & linefeed) to g as «class utf8»
						end if
					end repeat
					repeat with sev in (calendar events of calendar id (contents of cid) whose is recurring is true)
						try
							if not (is occurrence of sev) then write ("EVT" & FS & (id of sev) & FS & "series" & FS & my flat(icalendar data of sev) & linefeed) to g as «class utf8»
						end try
					end repeat
				end repeat
			end timeout
		end tell
		close access f
		close access g
	on error errMsg number errNum
		close access f
		close access g
		error errMsg number errNum
	end try
	do shell script "mv -f " & quoted form of tmpPath & " " & quoted form of (base & "state/outlook-occurrences.txt") & " && mv -f " & quoted form of calTmp & " " & quoted form of (base & "state/outlook-calendar.txt")
end run
