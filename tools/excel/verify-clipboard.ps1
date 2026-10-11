# Pastes the current clipboard into Excel and reports what Excel made of it.
#
# This is the check that matters for the copy path: a number that arrives as text
# would look right and behave wrong, and only Excel can say which it is.
#
# Usage: powershell -File tools/excel/verify-clipboard.ps1

$ErrorActionPreference = 'Stop'

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
	$book = $excel.Workbooks.Add()
	$sheet = $book.Worksheets.Item(1)
	$sheet.Range('A1').Select()
	$sheet.Paste()

	# xlCellTypeConstants = 2, xlCellTypeFormulas = -4123
	$used = $sheet.UsedRange
	Write-Output "pasted.rows=$($used.Rows.Count)"
	Write-Output "pasted.columns=$($used.Columns.Count)"
	for ($row = 1; $row -le [Math]::Min(4, $used.Rows.Count); $row++) {
		for ($column = 1; $column -le [Math]::Min(4, $used.Columns.Count); $column++) {
			$cell = $sheet.Cells.Item($row, $column)
			$text = [string]$cell.Text
			if ($text -eq '') { continue }
			$value = $cell.Value2
			$kind = if ($null -eq $value) { 'empty' } else { $value.GetType().Name }
			Write-Output ("cell.{0},{1}.text=[{2}] valueType={3} formula=[{4}] numberFormat=[{5}]" -f $row, $column, $text, $kind, [string]$cell.Formula, [string]$cell.NumberFormat)
		}
	}

	$book.Close($false)
}
finally {
	$excel.Quit()
	[System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
}
