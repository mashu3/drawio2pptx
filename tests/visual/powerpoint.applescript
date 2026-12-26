-- Saves presentations as PDF with PowerPoint for Mac: osascript powerpoint.applescript <folder> <name>…
-- It only closes the presentations that it has opened itself.
on run arguments
	set folderPath to item 1 of arguments
	repeat with index from 2 to count of arguments
		set fileName to item index of arguments
		with timeout of 60 seconds
			tell application "Microsoft PowerPoint"
				open (POSIX file (folderPath & "/" & fileName & ".pptx"))
				my waitFor(fileName & ".pptx")
				save presentation (fileName & ".pptx") in (POSIX file (folderPath & "/" & fileName & ".pdf")) as save as PDF
				close presentation (fileName & ".pptx") saving no
			end tell
		end timeout
	end repeat
end run

on waitFor(fileName)
	repeat 100 times
		try
			tell application "Microsoft PowerPoint" to set found to name of presentation fileName
			if found is fileName then return
		end try
		delay 0.1
	end repeat
	error fileName & " does not open"
end waitFor
