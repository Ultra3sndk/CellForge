# Builds a real .xlsx with Excel itself, so the round-trip check starts from a
# file this application did not write. Every feature phase 1 claims to keep is
# present: bold, italic, underline, strikethrough, fill, alignment, number
# format, merge, frozen panes, column width, a formula, a boolean, an error, and
# a formatted empty cell.
#
# The file is deliberately ASCII-only: Windows PowerShell 5.1 reads a script
# without a byte-order mark as Windows-1252, so accented text is built from code
# points instead of being typed literally. That is also what makes the accented
# strings a real test of the UTF-8 path.
#
# Usage: powershell -File tools/excel/make-fixture.ps1 -Path <file.xlsx>

param([Parameter(Mandatory = $true)][string]$Path)

$ErrorActionPreference = 'Stop'
$target = [System.IO.Path]::GetFullPath($Path)
$directory = [System.IO.Path]::GetDirectoryName($target)
if (-not (Test-Path $directory)) { New-Item -ItemType Directory -Path $directory -Force | Out-Null }
if (Test-Path $target) { Remove-Item $target -Force }

$eAcute = [char]0x00E9
$eGrave = [char]0x00E8
$italicNote = "Note en italique, $eAcute`t$eGrave"
$underlined = "Soulign$eAcute"
$struck = "Barr$eAcute"

# Excel stores colours as BGR integers, so the literals stay readable as RGB.
function Get-Bgr([string]$rgb) {
	return [Convert]::ToInt32($rgb.Substring(4, 2) + $rgb.Substring(2, 2) + $rgb.Substring(0, 2), 16)
}

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
	$book = $excel.Workbooks.Add()
	$sheet = $book.Worksheets.Item(1)
	$sheet.Name = 'Budget'

	$sheet.Cells.Item(1, 1).Value2 = 'Poste'
	$sheet.Cells.Item(1, 2).Value2 = 'Montant'
	$sheet.Cells.Item(2, 1).Value2 = 'Loyer'
	$sheet.Cells.Item(2, 2).Value2 = 1250.5
	$sheet.Cells.Item(3, 1).Value2 = 'Charges'
	$sheet.Cells.Item(3, 2).Value2 = 340
	$sheet.Cells.Item(4, 1).Value2 = 'Total'
	$sheet.Cells.Item(4, 2).Formula = '=SUM(B2:B3)'
	$sheet.Cells.Item(1, 3).Value2 = $italicNote
	$sheet.Cells.Item(6, 1).Value2 = $true
	$sheet.Cells.Item(7, 1).Formula = '=1/0'

	# Header: bold, centred, filled - the attributes the toolbar drives.
	$header = $sheet.Range('A1:B1')
	$header.Font.Bold = $true
	$header.HorizontalAlignment = -4108
	$header.Interior.Color = Get-Bgr 'DCE6F1'
	$header.Font.Color = Get-Bgr '1F4E79'

	# Italic, the attribute the library cannot carry on its own.
	$sheet.Cells.Item(1, 3).Font.Italic = $true
	$sheet.Cells.Item(5, 1).Value2 = 'Fusion italique'
	$sheet.Cells.Item(5, 1).Font.Italic = $true
	$sheet.Range('A5:B5').Merge()

	# Underline and strikethrough, on the same row.
	$sheet.Cells.Item(6, 3).Value2 = $underlined
	$sheet.Cells.Item(6, 3).Font.Underline = 2
	$sheet.Cells.Item(6, 4).Value2 = $struck
	$sheet.Cells.Item(6, 4).Font.Strikethrough = $true

	# A formatted empty cell: no value, a fill and a border.
	$blank = $sheet.Cells.Item(2, 4)
	$blank.Interior.Color = Get-Bgr 'FFFF00'
	$blank.Borders.LineStyle = 1

	# A French Excel refuses the invariant code, so the localized form is used;
	# Excel normalizes it back to "#,##0.00" when it writes the file.
	$sheet.Cells.Item(2, 2).NumberFormatLocal = '# ##0,00'
	$sheet.Columns.Item(1).ColumnWidth = 22
	$sheet.Rows.Item(1).RowHeight = 28
	$sheet.Range('A2').Select()
	$excel.ActiveWindow.FreezePanes = $true
	$sheet.Range('A1').Select()

	$book.SaveAs($target, 51)
	$book.Close($false)
	Write-Output "written: $target"
}
finally {
	$excel.Quit()
	[System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
}
