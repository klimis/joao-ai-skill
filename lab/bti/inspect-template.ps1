$ErrorActionPreference='Stop'
. "$PSScriptRoot\..\..\excel-utils.ps1"
$b=Open-Workbook (Join-Path $PSScriptRoot 'data-hub_BTI_Transformation_index_2024.xlsx')
try {
 $b.Sheets['levels'].Rows | ConvertTo-Json -Depth 5 -Compress
 $b.Sheets['countries'].Rows | Select-Object -First 3 | ConvertTo-Json -Depth 5 -Compress
 foreach($n in @('framework','data')) {
  $x=$b.Sheets[$n].Xml
  Write-Output "$n element names: $($x.worksheet.ChildNodes.LocalName -join ', ')"
  Write-Output "$n first rows:"
  $x.worksheet.sheetData.row | Select-Object -First 3 | ForEach-Object OuterXml
 }
} finally {$b.Zip.Dispose()}
