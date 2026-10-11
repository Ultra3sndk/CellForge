# Reopens the workbook this application wrote and reports what Excel sees.
#
# The report is deliberately flat "key=value" text: it is evidence, meant to be
# read by a person or grepped by a script, not a test framework's assertion
# syntax. Every line is something phase 1 claims to keep.
#
# The file is ASCII-only on purpose: Windows PowerShell 5.1 reads a script with
# no byte-order mark as Windows-1252, so accented text is built from code points.
#
# Usage: powershell -File tools/excel/verify-roundtrip.ps1 -Path <file.xlsx>

param([Parameter(Mandatory = $true)][string]$Path)

$ErrorActionPreference = 'Stop'
$target = [System.IO.Path]::GetFullPath($Path)
if (-not (Test-Path $target)) { throw "missing file: $target" }

$eAcute = [char]0x00E9
$eGrave = [char]0x00E8

# Reports one observation.
function Report([string]$key, $value) {
	Write-Output "$key=$value"
}

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$excel.AskToUpdateLinks = $false
try {
	# Opened read-only, with the default load mode: a file whose package or XML is
	# malformed fails here instead of being repaired, and a file Excel does repair
	# silently shows up below as content that did not survive.
	$book = $excel.Workbooks.Open($target, 0, $true)
	$sheet = $book.Worksheets.Item(1)

	Report 'opened' 'true'
	Report 'sheet.name' $sheet.Name
	Report 'cell.A1' $sheet.Cells.Item(1, 1).Value2
	Report 'cell.A1.bold' ([bool]$sheet.Cells.Item(1, 1).Font.Bold)
	Report 'cell.A1.horizontal' $sheet.Cells.Item(1, 1).HorizontalAlignment
	Report 'cell.A1.interior' ('{0:X6}' -f [int]$sheet.Cells.Item(1, 1).Interior.Color)
	Report 'cell.C1' $sheet.Cells.Item(1, 3).Value2
	Report 'cell.C1.italic' ([bool]$sheet.Cells.Item(1, 3).Font.Italic)
	Report 'cell.C1.hasTab' ($sheet.Cells.Item(1, 3).Value2.Contains([char]9))
	Report 'cell.C1.hasAccents' ($sheet.Cells.Item(1, 3).Value2.Contains($eAcute) -and $sheet.Cells.Item(1, 3).Value2.Contains($eGrave))
	Report 'cell.A2' $sheet.Cells.Item(2, 1).Value2
	Report 'cell.A2.italic' ([bool]$sheet.Cells.Item(2, 1).Font.Italic)
	Report 'cell.B2' $sheet.Cells.Item(2, 2).Value2
	Report 'cell.B2.numberFormat' $sheet.Cells.Item(2, 2).NumberFormat
	Report 'cell.B3' $sheet.Cells.Item(3, 2).Value2
	Report 'cell.B4.formula' $sheet.Cells.Item(4, 2).Formula
	Report 'cell.B4.value' $sheet.Cells.Item(4, 2).Value2
	Report 'cell.A6' $sheet.Cells.Item(6, 1).Value2
	Report 'cell.A7.error' $sheet.Cells.Item(7, 1).Text
	Report 'cell.C6.underline' $sheet.Cells.Item(6, 3).Font.Underline
	Report 'cell.D6.strike' ([bool]$sheet.Cells.Item(6, 4).Font.Strikethrough)
	Report 'cell.A8' $sheet.Cells.Item(8, 1).Value2
	Report 'cell.B8' $sheet.Cells.Item(8, 2).Value2
	Report 'blank.D2.value' ("[" + $sheet.Cells.Item(2, 4).Value2 + "]")
	Report 'blank.D2.interior' ('{0:X6}' -f [int]$sheet.Cells.Item(2, 4).Interior.Color)
	Report 'blank.D2.border' $sheet.Cells.Item(2, 4).Borders.LineStyle
	Report 'merge.A5' $sheet.Range('A5').MergeCells
	Report 'merge.A5.text' $sheet.Range('A5').Value2
	Report 'merge.A5.italic' ([bool]$sheet.Range('A5').Font.Italic)
	Report 'merge.A10' $sheet.Range('A10').MergeCells
	Report 'pane.frozenRows' $sheet.Application.ActiveWindow.SplitRow
	Report 'pane.freezePanes' $sheet.Application.ActiveWindow.FreezePanes
	Report 'column.A.width' $sheet.Columns.Item(1).ColumnWidth
	Report 'row.1.height' $sheet.Rows.Item(1).RowHeight

	$book.Close($false)
}
finally {
	$excel.Quit()
	[System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
}
