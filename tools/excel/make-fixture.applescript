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

		set book to make new workbook
		set sheet to worksheet 1 of book
		set name of sheet to "Budget"

		set value of range "A1" of sheet to "Poste"
		set value of range "B1" of sheet to "Montant"
		set value of range "A2" of sheet to "Loyer"
		set value of range "B2" of sheet to 1250.5
		set value of range "A3" of sheet to "Charges"
		set value of range "B3" of sheet to 340
		set value of range "A4" of sheet to "Total"
		set value of range "C1" of sheet to italicNote
		set value of range "A6" of sheet to true

		-- The header: bold, centred, filled, and coloured — what the toolbar drives.
		set bold of font object of range "A1:B1" of sheet to true
		set horizontal alignment of range "A1:B1" of sheet to horizontal align center
		set color of interior object of range "A1:B1" of sheet to {220, 230, 241}
		set color of font object of range "A1:B1" of sheet to {31, 78, 121}

		-- Italic, the attribute the library cannot carry on its own.
		set italic of font object of range "C1" of sheet to true
		set value of range "A5" of sheet to "Fusion italique"
		set italic of font object of range "A5" of sheet to true
		set merge cells of range "A5:B5" of sheet to true

		-- Underline and strikethrough, on the same row.
		set value of range "C6" of sheet to underlined
		set underline of font object of range "C6" of sheet to underline single line
		set value of range "D6" of sheet to struck
		set strikethrough of font object of range "D6" of sheet to true

		-- A formatted empty cell: no value, a fill and a border.
		set color of interior object of range "D2" of sheet to {255, 255, 0}
		try
			set line style of border object of range "D2" of sheet to continuous
		end try

		-- The number format is stated in the language of the interface, which is
		-- the only form a localized Excel accepts; it writes the invariant one.
		set number format of range "B2" of sheet to "# ##0,00"
		set column width of column 1 of sheet to 22
		set row height of row 1 of sheet to 28

		-- Frozen panes: the row above the selection is frozen.
		select range "A2" of sheet
		set freeze panes of active window to true
		select range "A1" of sheet

		-- The formula goes in last: a French Excel wants its own function name,
		-- and the file stores the invariant one either way, which is what the
		-- check reads back.
		set formula of range "B4" of sheet to "=SUM(B2:B3)"
		if (value of range "B4" of sheet) is not 1590.5 then
			set formula of range "B4" of sheet to "=SOMME(B2:B3)"
		end if

		-- An error value, which Excel computes and stores as an error.
		set formula of range "A7" of sheet to "=1/0"

		save as book filename target file format Excel XML file format
		close book saving no
		set display alerts to true
	end tell

	return "written: " & target
end run
