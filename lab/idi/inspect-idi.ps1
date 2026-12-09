$ErrorActionPreference='Stop'
. "$PSScriptRoot\..\..\excel-utils.ps1"
$s=Open-Workbook (Join-Path $PSScriptRoot 'ICTDevelopmentIndex2026dataset.xlsx')
$b=Open-Workbook (Join-Path $PSScriptRoot 'data-hub_index_scoreboard_template_ICT Development Index 2025.xlsx')
try {
 $valid=@($b.Sheets['countries'].Rows | ForEach-Object {$_.Cells['D']})
 $baseRows=@{};foreach($r in $b.Sheets['data'].Rows | Select-Object -Skip 2){$baseRows["$($r.Cells['A'])|$($r.Cells['B'])"]=$r.Cells}
 foreach($name in $s.Sheets.Keys){
  $sheet=$s.Sheets[$name];Write-Output $name
  $sheet.Rows | Select-Object -Last 2 | ConvertTo-Json -Depth 4 -Compress
  Write-Output "Unknown codes: $((@($sheet.Rows | Select-Object -Skip 1 | Where-Object {$_.Cells['A'] -notin $valid}) | ForEach-Object {$_.Cells['A']}) -join ', ')"
  Write-Output "Merged: $($sheet.Xml.worksheet.mergeCells.OuterXml)"
  $year=[int]($name -replace '\D','')+2;$compared=0;$differences=0;$unexpected=@()
  $cols=if($year -eq 2024){@('N','L','M')}else{@('M','K','L')}
  foreach($r in $sheet.Rows | Select-Object -Skip 1){
   $key="$($r.Cells['A'])|$year"
   if($baseRows.ContainsKey($key)){for($i=0;$i -lt 3;$i++){$compared++;if($r.Cells[$cols[$i]] -ne $baseRows[$key][@('C','D','E')[$i]]){$differences++}}}
   if($year -eq 2024 -and $r.Cells['K']){$unexpected+=$r.Number}
  }
  Write-Output "Release $year : compared aggregate values=$compared differences=$differences; unexpected 2022 K values=$($unexpected -join ',')"
 }
}finally{$s.Zip.Dispose();$b.Zip.Dispose()}
