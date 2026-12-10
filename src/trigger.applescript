-- Runs one CompanionLink sync: presses "Synchronize", handles the result sheet, and writes the
-- outcome (DONE, FAILED, BUSY, SKIP or NEEDS_USER + detail) to last-result for run.sh.
-- It only ever presses OK on finished sheets ("Sync Complete", "Sync did not finish", "Sync Errored",
-- "Synchronization Cancelled"); after a failure it retries once. It never presses Cancel: a second
-- Cancel force-cancels, which CompanionLink warns can duplicate events. Any other sheet is left for you.
-- If the registration has lapsed (Register button showing), it first re-verifies it (verifyRegistration).
-- With SYNC="own" in config it leaves CompanionLink alone and only exports Outlook (ownSync).
property base : ""

on run
	set base to (POSIX path of (path to application support folder from user domain)) & "CompanionLinkSyncTrigger/"
	try
		set syncMode to do shell script ". " & quoted form of (base & "config") & " >/dev/null 2>&1; printf %s \"${SYNC:-companionlink}\""
		if syncMode is "own" then
			ownSync()
		else
			main()
		end if
	on error errMsg number errNum
		if errNum is -1712 then
			finish("FAILED", "CompanionLink did not respond within 30 s")
		else
			finish("FAILED", "script error " & errNum & ": " & errMsg)
		end if
	end try
end run

on main()
	tell application "System Events" to set isRunning to (exists process "CompanionLink")
	if not isRunning then
		do shell script "open -g -a CompanionLink"
		delay 10
	end if
	set w to findWindow()
	if w is missing value then
		tell application "System Events" to set wn to name of every window of process "CompanionLink"
		finish("FAILED", "no Synchronize button found (windows: " & (wn as string) & ")")
		return
	end if
	
	-- Deal with a sheet left over from an earlier sync.
	set txt to sheetText(w)
	set c to classify(txt)
	if c is "COMPLETE" or c is "FAILED" then
		if c is "FAILED" then logLine("CLEARED leftover sheet: " & txt)
		pressOK(w)
		setBusySince(0)
		set txt to sheetText(w)
		set c to classify(txt)
	end if
	if c is "BUSY" then
		set startedAt to busySince()
		if startedAt is 0 then
			set startedAt to nowEpoch()
			setBusySince(startedAt)
		end if
		set mins to (nowEpoch() - startedAt) div 60
		if mins >= 30 then
			finish("NEEDS_USER", "CompanionLink has shown Synchronizing for " & mins & " min and may be stuck: " & txt)
		else
			finish("BUSY", "a sync has been running for " & mins & " min: " & txt)
		end if
		return
	end if
	if c is "REGISTRATION" then
		finish("SKIP", "the registration dialog is open")
		return
	end if
	if c is not "NONE" then
		finish("NEEDS_USER", "CompanionLink is showing a sheet that needs you: " & txt)
		return
	end if
	
	if registerShown(w) then verifyRegistration(w)
	
	repeat with attempt from 1 to 2
		tell application "System Events"
			with timeout of 30 seconds
				set btn to button "Synchronize" of w
				set isEnabled to enabled of btn
			end timeout
		end tell
		set beforeSync to lastSyncText(w)
		if not isEnabled then
			finish("SKIP", "Synchronize is disabled (" & beforeSync & ")")
			return
		end if
		tell application "System Events"
			with timeout of 30 seconds
				click btn
			end timeout
		end tell
		setBusySince(nowEpoch())
		logLine("CLICKED Synchronize, attempt " & attempt & " (" & beforeSync & ")")
		set endState to waitForEnd(w, 600)
		set c to item 1 of endState
		set txt to item 2 of endState
		if c is "COMPLETE" then
			pressOK(w)
			setBusySince(0)
			finish("DONE", lastSyncText(w))
			exportOccurrences()
			return
		else if c is "NONE" then
			setBusySince(0)
			set afterSync to lastSyncText(w)
			if afterSync is not beforeSync then
				finish("DONE", "no completion sheet, " & afterSync)
				exportOccurrences()
			else
				finish("FAILED", "no completion sheet and " & afterSync & " did not change")
			end if
			return
		else if c is "BUSY" then
			finish("BUSY", "sync still running after 10 min: " & txt)
			return
		else if c is "FAILED" then
			pressOK(w)
			setBusySince(0)
			if attempt is 2 then
				finish("FAILED", txt)
				return
			end if
			logLine("RETRY in 60 s after: " & txt)
			delay 60
		else
			finish("NEEDS_USER", "CompanionLink is showing a sheet that needs you: " & txt)
			return
		end if
	end repeat
end main

-- SYNC="own" in config: CompanionLink isn't used. Only exports Outlook, for calendar_sync.py run.
on ownSync()
	try
		run script (POSIX file (base & "export-outlook.applescript"))
	on error errMsg number errNum
		finish("FAILED", "Outlook export failed " & errNum & ": " & errMsg)
		return
	end try
	finish("DONE", "Outlook exported")
end ownSync

-- Exports Outlook's one-off occurrences for occurrence_fixer.py, which run.sh runs next.
on exportOccurrences()
	try
		run script (POSIX file (base & "export-outlook.applescript"))
	on error errMsg number errNum
		logLine("EXPORT FAILED " & errNum & ": " & errMsg)
	end try
end exportOccurrences

-- NONE, COMPLETE, FAILED (finished without success, safe to OK and retry), BUSY or OTHER.
-- "contains" ignores case.
on classify(txt)
	if txt is "" then return "NONE"
	if txt is "(blank sheet)" then return "BUSY"
	if txt contains "purchase information" then return "REGISTRATION"
	if txt contains "force cancel" then return "OTHER"
	if txt contains "Sync Complete" then return "COMPLETE"
	if txt contains "Sync did not finish" or txt contains "Sync Errored" or txt contains "Synchronization Cancel" then return "FAILED"
	if txt contains "Synchronizing" then return "BUSY"
	return "OTHER"
end classify

-- CompanionLink drops the user's purchased registration every ~15 days (a bug) and shows its
-- Register/Evaluation buttons again. Pressing Verify in the Register dialog restores it; this
-- does that as soon as the Register button shows up. It only presses Register, Verify and OK.
on registerShown(w)
	tell application "System Events"
		with timeout of 30 seconds
			return exists (button "Register" of w)
		end timeout
	end tell
end registerShown

on verifyRegistration(w)
	set evalLabel to "Register button showing"
	tell application "System Events"
		with timeout of 30 seconds
			try
				repeat with b in (buttons of w)
					if (name of b as string) starts with "Evaluation" then set evalLabel to name of b as string
				end repeat
			end try
			click button "Register" of w
		end timeout
	end tell
	set dlg to missing value
	repeat 10 times
		delay 1
		set dlg to registrationDialog(w)
		if dlg is not missing value then exit repeat
	end repeat
	if dlg is missing value then
		reportVerify(false, "Register did not open the verification dialog (" & evalLabel & ")")
		return
	end if
	tell application "System Events"
		with timeout of 30 seconds
			click (my findButton(dlg, "Verify"))
		end timeout
	end tell
	set verified to false
	set dlgTxt to ""
	repeat 30 times
		delay 2
		set dlgTxt to dialogText(dlg)
		if dlgTxt contains "successful" then
			set verified to true
			exit repeat
		end if
	end repeat
	tell application "System Events"
		with timeout of 30 seconds
			try
				click (my findButton(dlg, "OK"))
			end try
		end timeout
	end tell
	delay 1
	if verified then
		reportVerify(true, "Registration successful (was: " & evalLabel & ")")
	else
		reportVerify(false, "Verify did not report success within 60 s (was: " & evalLabel & "): " & dlgTxt)
	end if
end verifyRegistration

-- The sheet or window that holds the Verify button, or missing value.
on registrationDialog(w)
	tell application "System Events"
		with timeout of 30 seconds
			set candidates to {}
			try
				set candidates to candidates & (sheets of w)
			end try
			try
				repeat with x in (windows of process "CompanionLink")
					set candidates to candidates & {contents of x}
					try
						set candidates to candidates & (sheets of x)
					end try
				end repeat
			end try
		end timeout
	end tell
	repeat with cand in candidates
		if my findButton(contents of cand, "Verify") is not missing value then return contents of cand
	end repeat
	return missing value
end registrationDialog

on findButton(holder, btnName)
	tell application "System Events"
		with timeout of 30 seconds
			try
				if exists (button btnName of holder) then return button btnName of holder
			end try
			try
				-- fetch the list first: "repeat with el in (entire contents of ...)" gives unusable references
				set els to entire contents of holder
				repeat with i from 1 to (count of els)
					set el to item i of els
					try
						if (role of el) is "AXButton" and (name of el as string) is btnName then return el
					end try
				end repeat
			end try
		end timeout
	end tell
	return missing value
end findButton

on dialogText(dlg)
	set txt to ""
	tell application "System Events"
		with timeout of 30 seconds
			try
				set els to entire contents of dlg
				repeat with i from 1 to (count of els)
					set el to item i of els
					try
						if (role of el) is "AXStaticText" then
							set v to value of el as string
							if v is not "" and v is not "missing value" then set txt to txt & v & " | "
						end if
					end try
				end repeat
			end try
		end timeout
	end tell
	return txt
end dialogText

on reportVerify(success, msg)
	if success then
		logLine("VERIFIED: " & msg)
		do shell script "rm -f " & quoted form of (base & "state/verify-alert")
	else
		logLine("VERIFY FAILED: " & msg)
		do shell script "mkdir -p " & quoted form of (base & "state") & " && printf %s " & quoted form of ("CompanionLink registration lapsed and Verify failed: " & msg) & " > " & quoted form of (base & "state/verify-alert")
	end if
end reportVerify

-- Polls until the sheet leaves the BUSY state; returns {class, sheet text}.
on waitForEnd(w, maxSecs)
	set waited to 0
	repeat while waited < maxSecs
		delay 5
		set waited to waited + 5
		set txt to sheetText(w)
		set c to classify(txt)
		-- right after the click the sheet may not be up yet, so give "no sheet" 20 s
		if c is not "BUSY" and (c is not "NONE" or waited >= 20) then return {c, txt}
	end repeat
	return {"BUSY", sheetText(w)}
end waitForEnd

on findWindow()
	repeat with attempt from 1 to 2
		tell application "System Events"
			with timeout of 30 seconds
				tell process "CompanionLink"
					repeat with x in windows
						if exists (button "Synchronize" of x) then return contents of x
					end repeat
				end tell
			end timeout
		end tell
		-- the window was closed: ask the app to reopen it in the background (no focus steal)
		if attempt is 1 then
			do shell script "open -g -a CompanionLink"
			delay 3
		end if
	end repeat
	return missing value
end findWindow

-- "" when there is no sheet, otherwise its non-empty texts joined with " | ".
-- The sheet's texts change during a sync, so a failed read is retried and then counted as busy.
on sheetText(w)
	repeat 3 times
		try
			set txt to ""
			tell application "System Events"
				with timeout of 30 seconds
					if (count of sheets of w) = 0 then return ""
					repeat with sh in (sheets of w)
						set vals to value of static texts of sh
						repeat with v in vals
							set v to v as string
							if v is not "" then set txt to txt & v & " | "
						end repeat
					end repeat
				end timeout
			end tell
			if txt is "" then return "(blank sheet)"
			return txt
		on error errMsg number errNum
			if errNum is -1712 then error errMsg number errNum
		end try
		delay 1
	end repeat
	return "(blank sheet)"
end sheetText

on pressOK(w)
	tell application "System Events"
		with timeout of 30 seconds
			try
				click button "OK" of sheet 1 of w
			end try
		end timeout
	end tell
	delay 1
end pressOK

on lastSyncText(w)
	tell application "System Events"
		with timeout of 30 seconds
			try
				repeat with g in (groups of w)
					repeat with stx in (static texts of g)
						set v to value of stx as string
						if v starts with "Last Sync" then return v
					end repeat
				end repeat
			end try
		end timeout
	end tell
	return "Last Sync: ?"
end lastSyncText

-- When the current sync started (epoch seconds), or 0. Used to spot a sync that never ends.
on busySince()
	return (do shell script "cat " & quoted form of (base & "state/busy-since") & " 2>/dev/null || echo 0") as integer
end busySince

on setBusySince(v)
	if v is 0 then
		do shell script "rm -f " & quoted form of (base & "state/busy-since")
	else
		do shell script "mkdir -p " & quoted form of (base & "state") & " && echo " & v & " > " & quoted form of (base & "state/busy-since")
	end if
end setBusySince

on nowEpoch()
	return (do shell script "date +%s") as integer
end nowEpoch

on logLine(msg)
	do shell script "echo " & quoted form of (((current date) as string) & " " & msg) & " >> " & quoted form of (base & "trigger.log")
end logLine

on finish(outcome, msg)
	logLine(outcome & ": " & msg)
	do shell script "printf %s " & quoted form of (outcome & " " & msg) & " > " & quoted form of (base & "last-result")
end finish

