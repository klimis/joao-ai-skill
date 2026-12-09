. "$PSScriptRoot\..\..\excel-utils.ps1"
$s=Open-Workbook (Join-Path $PSScriptRoot 'BTI_2006-2026_Scores- source.xlsx')
$b=Open-Workbook (Join-Path $PSScriptRoot 'data-hub_BTI_Transformation_index_2024.xlsx')
try {
 $names=@($b.Sheets['countries'].Rows | ForEach-Object {$_.Cells['L']})
 $s.Sheets['BTI 2026'].Rows | Select-Object -Skip 1 | Where-Object {$_.Cells['A'] -notin $names} | ForEach-Object {$_.Cells['A']}
 $b.Sheets['countries'].Rows | Where-Object {($_.Cells.Values -join ' ') -match 'Gambia|Kosovo|Congo|Ivoire|Eswatini|Turk|Timor'} | ForEach-Object { $_ | ConvertTo-Json -Depth 3 -Compress }
}finally{$s.Zip.Dispose();$b.Zip.Dispose()}
