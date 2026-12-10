-- Stable launcher: macOS permissions are granted to this app once.
-- The actual steps live in trigger.applescript next to it, so they can change without re-granting.
on run
	set base to (POSIX path of (path to application support folder from user domain)) & "CompanionLinkSyncTrigger/"
	try
		run script (POSIX file (base & "trigger.applescript"))
	on error errMsg number errNum
		do shell script "echo " & quoted form of ((current date) as string) & quoted form of (" ERROR " & errNum & ": " & errMsg) & " >> " & quoted form of (base & "trigger.log")
	end try
end run

