$ErrorActionPreference='Stop'
. "$PSScriptRoot\..\..\excel-utils.ps1"
$s=Open-Workbook (Join-Path $PSScriptRoot 'eGovernment_Benchmark_2026__Machine_ source.xlsx')
$b=Open-Workbook (Join-Path $PSScriptRoot 'data-hub_index_scoreboard_template_eGovernment Benchmark 2024.xlsx')
try {
 $s.Sheets['Metadata'].Rows | ForEach-Object { "$($_.Number): $($_.Cells.Values -join ' | ')" }
 foreach($col in @('A','B','C','D','E')){
  Write-Output "SOURCE COLUMN $col"
  $s.Sheets['Machine readable format'].Rows | Select-Object -Skip 1 | Group-Object {$_.Cells[$col]} | Select-Object Name,Count | Format-Table -AutoSize
 }
 Write-Output 'BASE README DATA/BREAKDOWNS'
 $b.Sheets['ReadMe'].Rows | Where-Object {$_.Cells['B'] -match 'data|breakdown'} | ConvertTo-Json -Depth 4
 $b.Sheets['framework'].Rows | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath (Join-Path $PSScriptRoot 'base-framework.json') -Encoding UTF8
}finally{$s.Zip.Dispose();$b.Zip.Dispose()}
