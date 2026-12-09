$ErrorActionPreference='Stop'
. "$PSScriptRoot\..\..\excel-utils.ps1"
$src=Get-Item -LiteralPath "$PSScriptRoot\MobileConnectivityI_data_2026 source.xlsx"
$bas=Get-Item -LiteralPath "$PSScriptRoot\data-hub_index_scoreboard_template_Mobile Connectivity Index 2024.xlsx"
$s=Open-Workbook $src.FullName
$b=Open-Workbook $bas.FullName
try {
 $headers=($s.Sheets['Index Scores'].Rows | Where-Object Number -eq 3).Cells
 $aliases=@{
 'AFF_MDA_1'='Affordability of entry basket (1GB)';'AFF_MDA_2'='Affordability of higher basket (5GB)'
 'AFF_MDA_3'='Affordability of entry basket (1GB) for poorest 40%';'AFF_MDA_4'='Affordability of higher basket (5GB) for poorest 40%'
 'COR_MOW_1'='Mobile ownership';'COR_BSK_1'='Literacy';'MBI'='Index'
 }
 $components=@();$cols=[ordered]@{}
 foreach($r in $b.Sheets['framework'].Rows | Select-Object -Skip 1){
  $code=$r.Cells['A'];$level=$r.Cells['D'];$label=if($aliases.ContainsKey($code)){$aliases[$code]}else{$r.Cells['B'].Trim()}
  $matches=@($headers.Keys | Where-Object {
    $col=$_;$lev=if($col -eq 'F'){'Index'}elseif($col -in @('G','H','I','J')){'Enabler'}elseif($col -in @('K','L','M','N','O','P','Q','R','S','T','U')){'Dimension'}else{'Indicator'}
    $headers[$col].Trim() -ceq $label -and $lev -eq $level
  })
  if($matches.Count -ne 1){throw "Ambiguous component $code / $label"}
  $col=$matches[0];$cols[$col]=$code
  $evidence="Index Scores!${col}3, level block in row 2, and Data hierarchy."
  if($code -like 'AFF_MDA_*'){$evidence+=' Base description explicitly identifies the same 1GB/5GB basket.'}
  if($code -eq 'COR_MOW_1'){$evidence+=' Reviewed mapping assumption: mobile ownership is the sole indicator of Mobile Ownership, same GSMA source and hierarchy as base penetration of mobile users. Base description retained.'}
  if($code -eq 'COR_BSK_1'){$evidence+=' Literacy is the UNESCO literacy indicator under Basic Skills; base adult-literacy description retained.'}
  $components+=@{Source="$level / $label";Code=$code;Name=if($code -eq 'MBI'){$r.Cells['B']}else{$label};Level=$level;Parent=$r.Cells['E'];Order=[int]$r.Cells['F'];Evidence=$evidence;SourceColumn=$col}
 }
 if($cols.Count -ne 48 -or $headers.Count -ne 53){throw 'Unexpected source coverage'}
 $records=@(foreach($r in $s.Sheets['Index Scores'].Rows | Where-Object Number -gt 3){
   $values=[ordered]@{};foreach($col in $cols.Keys){$v=$r.Cells[$col];$values[$cols[$col]]=if($null -eq $v -or $v -eq ''){'n/a'}else{$v}}
   @{Country=$r.Cells['A'];Year=$r.Cells['D'];Values=$values;Evidence="Index Scores row $($r.Number); ISO A$($r.Number); year D$($r.Number); component source columns in mapping.json"}
 })
 $notes=@(
 'No local processing guide exists in lab/mbi. Applied REUSABLE_TASK.md, base ReadMe, selected levels and data row 1.'
 'All three source sheets reviewed: Read me documentation; Data hierarchy/weights; Index Scores observations. Source contains no formulas.'
 'Actual table has 174 countries and 2014-2025, despite Read me stating 173 countries, 2014-2024 and July 2025. Filename says 2026. No release year inferred from filename; all actual Year values preserved under data row 1 and existing time-series convention.'
 'Data exports Index, Enabler, Dimension only: 16 components. All 32 underlying indicators retained in framework but not exported as scores, as required by selected levels and ReadMe.'
 'ISO codes matched directly to countries column D; names in G. No country aliases or fuzzy matching needed. Country name, region and cluster are administrative metadata.'
 'Mobile Ownership dimension and mobile ownership indicator disambiguated by row-2 aggregation level, not by case-insensitive name alone.'
 'Basket names expanded using exact base descriptions. Mobile ownership and Literacy retain base codes on reviewed same-parent/source evidence; existing descriptions retained. Methodological equivalence beyond supplied documentation not asserted.'
 'Input metadata is inconsistent. indice latest release and data URL remain preserved base metadata (2024), not inferred from file naming. Actual source coverage is recorded in this report.'
 'Existing unrelated errors in data scaled C3:D3 (#REF!) and countries M2 (#N/A) preserved. No scaling requested; data scaled is marked as managed by IT.'
 )
 $map=@{SourceFile=$src.Name;BaseFile=$bas.Name;Sheets=@();NormalizedFile='normalized.json';Components=$components;CountrySheet='countries';CountryNameColumn='G';CountryCodeColumn='D';CountryAliases=@{};IgnoredSheets=@('Read me','Data');Notes=$notes}
 $records | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath "$PSScriptRoot\normalized.json" -Encoding UTF8
 $map | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath "$PSScriptRoot\mapping.json" -Encoding UTF8
 Write-Output "Prepared $($records.Count) records and $($components.Count) component mappings."
}finally{$s.Zip.Dispose();$b.Zip.Dispose()}
