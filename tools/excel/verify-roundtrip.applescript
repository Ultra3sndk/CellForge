-- Reopens the workbook this application wrote and reports what Excel sees.
--
-- The twin of `verify-roundtrip.ps1`, for a Mac with Excel installed. The report
-- is deliberately flat "key=value" text: it is evidence, meant to be read by a
-- person or grepped by a script, not a test framework's assertion syntax. Every
-- line is something phase 1 claims to keep.
--
-- Two differences from the Windows script, both forced by the platform and both
-- visible in the output:
--
--   * Excel for Mac reports a colour as an `{r, g, b}` list where COM reports a
--     BGR integer, so the colours below are triples, not `X6` hexadecimals;
--   * underline and alignment come back as named constants, not as numbers.
--
-- Opened read-only, with the default load mode: a file whose package or XML is
-- malformed fails here instead of being repaired, and a file Excel does repair
-- silently shows up below as content that did not survive.
--
-- NOT RUNNABLE ON THIS MACHINE, and kept anyway. Excel is sandboxed: it opens no
-- document outside its own container. Three routes were tried on 11/10 and all
-- three fail — `open workbook` wants an HFS path and otherwise opens the file
-- dialog; `open (POSIX file ...)` leaves a dialog window with no controls that
-- then blocks every later command; `open -a` opens nothing at all, with no
-- error. The reading half below is the twin of the PowerShell script's and is
-- what a machine that can open the file would use; the open step is the part
-- that has to be solved first.
--
-- Usage: osascript tools/excel/verify-roundtrip.applescript <file.xlsx>

on run argv
	if (count of argv) is 0 then error "usage: osascript verify-roundtrip.applescript <file.xlsx>"
	set target to item 1 of argv
	set eAcute to character id 233
	set eGrave to character id 232

	-- Opened through `open(1)`, the same gesture as a double-click in the Finder,
	-- and not through Excel's own commands. Two of them were tried and both fail
	-- on this platform: `open workbook` wants an HFS path and otherwise opens the
	-- file dialog; `open (POSIX file ...)` does the same, and the dialog it leaves
	-- behind is a window with no controls that then blocks every later command
	-- until Excel quits. The shell route grants the sandboxed application access
	-- to the file, which is what a document open needs.
	tell application "Microsoft Excel" to set alreadyOpen to count of workbooks
	do shell script "open -a " & quoted form of "Microsoft Excel" & " " & quoted form of target

	set report to {}
	tell application "Microsoft Excel"
		set display alerts to false

		-- The document arrives asynchronously: wait for it rather than guess.
		set deadline to (current date) + 90
		repeat until (count of workbooks) > alreadyOpen or (current date) > deadline
			delay 0.5
		end repeat
		if (count of workbooks) <= alreadyOpen then error "Excel never opened " & target

		-- By name, not by "whatever is in front": a restored blank workbook can be
		-- the active one, and reading that instead of the file under test would
		-- report on a document nobody asked about.
		set wanted to do shell script "basename " & quoted form of target
		set book to active workbook
		if (name of book) is not wanted then set book to workbook wanted
		set ws to worksheet 1 of book

		set end of report to "opened=true"
		set end of report to "sheet.name=" & (name of ws)
		set end of report to "cell.A1=" & (value of range "A1" of ws)
		set end of report to "cell.A1.bold=" & (bold of font object of range "A1" of ws)
		set end of report to "cell.A1.horizontal=" & (horizontal alignment of range "A1" of ws)
		set end of report to "cell.A1.interior=" & (color of interior of range "A1" of ws)
		set end of report to "cell.C1=" & (value of range "C1" of ws)
		set end of report to "cell.C1.italic=" & (italic of font object of range "C1" of ws)
		set c1 to value of range "C1" of ws
		set end of report to "cell.C1.hasTab=" & (c1 contains tab)
		set end of report to "cell.C1.hasAccents=" & ((c1 contains eAcute) and (c1 contains eGrave))
		set end of report to "cell.A2=" & (value of range "A2" of ws)
		set end of report to "cell.A2.italic=" & (italic of font object of range "A2" of ws)
		set end of report to "cell.B2=" & (value of range "B2" of ws)
		set end of report to "cell.B2.numberFormat=" & (number format of range "B2" of ws)
		set end of report to "cell.B3=" & (value of range "B3" of ws)
		set end of report to "cell.B4.formula=" & (formula of range "B4" of ws)
		set end of report to "cell.B4.value=" & (value of range "B4" of ws)
		set end of report to "cell.A6=" & (value of range "A6" of ws)
		set end of report to "cell.A7.error=" & (text of range "A7" of ws)
		set end of report to "cell.C6.underline=" & (underline of font object of range "C6" of ws)
		set end of report to "cell.D6.strike=" & (strikethrough of font object of range "D6" of ws)
		set end of report to "cell.A8=" & (value of range "A8" of ws)
		set end of report to "cell.B8=" & (value of range "B8" of ws)
		set end of report to "blank.D2.value=[" & (value of range "D2" of ws) & "]"
		set end of report to "blank.D2.interior=" & (color of interior of range "D2" of ws)
		-- No `blank.D2.border` line, unlike the Windows script: Excel for Mac's
		-- AppleScript dictionary declares a `border` property for shapes, charts,
		-- and checkboxes, but none for a range. The limit is the platform's, and
		-- the fixture cannot set a range border here either.
		set end of report to "merge.A5=" & (merge cells of range "A5" of ws)
		set end of report to "merge.A5.text=" & (value of range "A5" of ws)
		set end of report to "merge.A5.italic=" & (italic of font object of range "A5" of ws)
		set end of report to "merge.A10=" & (merge cells of range "A10" of ws)
		set end of report to "pane.frozenRows=" & (split row of active window)
		set end of report to "pane.freezePanes=" & (freeze panes of active window)
		set end of report to "column.A.width=" & (column width of column 1 of ws)
		set end of report to "row.1.height=" & (row height of row 1 of ws)

		close book saving no
		set display alerts to true
	end tell

	set AppleScript's text item delimiters to linefeed
	return report as text
end run
