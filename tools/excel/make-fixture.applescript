-- Builds a real .xlsx with Excel itself, so the round-trip check starts from a
-- file this application did not write. The twin of `make-fixture.ps1`, for a Mac
-- with Excel installed: same sheet, same values, same attributes, so that the
-- same check reads it.
--
-- Everything phase 1 claims to keep is present: bold, italic, underline,
-- strikethrough, fill, alignment, number format, merge, frozen panes, column
-- width, a formula, a boolean, an error, and a formatted empty cell.
--
-- Accented text is built from character codes rather than typed, so the file is
-- ASCII and the encoding of this script cannot be the thing under test.
--
-- Usage: osascript tools/excel/make-fixture.applescript <file.xlsx>

on run argv
	if (count of argv) is 0 then error "usage: osascript make-fixture.applescript <file.xlsx>"
	set target to item 1 of argv

	set eAcute to character id 233
	set eGrave to character id 232
	set italicNote to "Note en italique, " & eAcute & tab & eGrave
	set underlined to "Soulign" & eAcute
	set struck to "Barr" & eAcute

	tell application "Microsoft Excel"
		set display alerts to false
		activate

		-- A cold launch refuses `make new workbook` with a parameter error while
		-- its start window is still coming up, so the application is asked
		-- something harmless until it answers.
		repeat 30 times
			try
				set ignored to count of workbooks
				exit repeat
			on error
				delay 1
			end try
		end repeat
		try
			set book to make new workbook
		on error
			delay 2
			set book to make new workbook
		end try
		set budgetSheet to worksheet 1 of book
		set name of budgetSheet to "Budget"

		set value of range "A1" of budgetSheet to "Poste"
		set value of range "B1" of budgetSheet to "Montant"
		set value of range "A2" of budgetSheet to "Loyer"
		set value of range "B2" of budgetSheet to 1250.5
		set value of range "A3" of budgetSheet to "Charges"
		set value of range "B3" of budgetSheet to 340
		set value of range "A4" of budgetSheet to "Total"
		set value of range "C1" of budgetSheet to italicNote
		set value of range "A6" of budgetSheet to true

		-- The header: bold, centred, filled, and coloured — what the toolbar drives.
		set bold of font object of range "A1:B1" of budgetSheet to true
		set horizontal alignment of range "A1:B1" of budgetSheet to horizontal align center
		set color of interior object of range "A1:B1" of budgetSheet to {220, 230, 241}
		set color of font object of range "A1:B1" of budgetSheet to {31, 78, 121}

		-- Italic, the attribute the library cannot carry on its own.
		set italic of font object of range "C1" of budgetSheet to true
		set value of range "A5" of budgetSheet to "Fusion italique"
		set italic of font object of range "A5" of budgetSheet to true
		set merge cells of range "A5:B5" of budgetSheet to true

		-- Underline and strikethrough, on the same row.
		set value of range "C6" of budgetSheet to underlined
		set underline of font object of range "C6" of budgetSheet to underline single line
		set value of range "D6" of budgetSheet to struck
		set strikethrough of font object of range "D6" of budgetSheet to true

		-- A formatted empty cell: no value and a fill. The Windows script also
		-- gives it a border; Excel for Mac's AppleScript dictionary exposes no
		-- border on a range — only on shapes, charts, and checkboxes — so that
		-- one attribute is Windows-only. Measured, not skipped by accident: the
		-- version with a `try` around it silently did nothing.
		set color of interior object of range "D2" of budgetSheet to {255, 255, 0}

		-- The invariant form, unlike the Windows script: Excel for Mac's AppleScript
		-- property takes the code the *file* stores (`#,##0.00`), where COM's
		-- `NumberFormatLocal` takes the one the interface shows. Measured, not
		-- guessed: passing the French form here stores `#\ ##,000` — three
		-- decimals and a comma — which is not the format anybody asked for.
		set number format of range "B2" of budgetSheet to "#,##0.00"
		set column width of column 1 of budgetSheet to 22
		set row height of row 1 of budgetSheet to 28

		-- Frozen panes: the row above the selection is frozen.
		select range "A2" of budgetSheet
		set freeze panes of active window to true
		select range "A1" of budgetSheet

		-- The formula goes in last: a French Excel wants its own function name,
		-- and the file stores the invariant one either way, which is what the
		-- check reads back.
		set formula of range "B4" of budgetSheet to "=SUM(B2:B3)"
		if (value of range "B4" of budgetSheet) is not 1590.5 then
			set formula of range "B4" of budgetSheet to "=SOMME(B2:B3)"
		end if

		-- An error value, which Excel computes and stores as an error.
		set formula of range "A7" of budgetSheet to "=1/0"

		save as budgetSheet filename target file format Excel XML file format
		-- The workbook named in the script is the one that was created; after a
		-- save-as the reference is stale, so the workbook that was just saved is
		-- the one the application reports as active.
		close active workbook saving no
		set display alerts to true
	end tell

	-- Checked rather than announced, and outside the `tell` block: `do shell
	-- script` would otherwise be sent to Excel, which does not implement it. A
	-- `save as` that reports no error and leaves nothing on disk is exactly the
	-- kind of claim this project refuses, and it happened here — the script said
	-- "written" while Excel held the workbook and the folder was empty.
	if (do shell script "test -s " & quoted form of target & " && echo yes || echo no") is "no" then
		error "Excel reported no error but wrote no file: " & target
	end if

	return "written: " & target
end run
