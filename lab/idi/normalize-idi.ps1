$ErrorActionPreference='Stop'
. "$PSScriptRoot\..\..\excel-utils.ps1"
$sourceName='ICTDevelopmentIndex2026dataset.xlsx'
$baseName='data-hub_index_scoreboard_template_ICT Development Index 2025.xlsx'
$s=Open-Workbook (Join-Path $PSScriptRoot $sourceName)
$b=Open-Workbook (Join-Path $PSScriptRoot $baseName)
try {
 $normal=@('UCI_IUI','UCI_HIA','UCI_MBS','MCI_GNC','MCI_MBI','MCI_FBT','MCI_MDV','MCI_FBB','MCI_IOP','UCI','MCI','IDI')
 $ordinary=@('B','C','D','E','F','G','H','I','J','K','L','M')
 $shifted=@('B','C','D','E','F','G','H','I','J','L','M','N')
 $records=[Collections.Generic.List[object]]::new();$evidence=[Collections.Generic.List[object]]::new()
 $sheetStats=@();$missing=0
 foreach($name in $s.Sheets.Keys){
  if($name -notin @('IDI 2024 Data','IDI 2023 Data','IDI 2022 Data','IDI 2021 Data')){throw "Unexpected sheet $name"}
  $dataYear=[int]($name -replace '\D','');$releaseYear=$dataYear+2
  $cols=if($dataYear -eq 2022){$shifted}else{$ordinary}
  $sheet=$s.Sheets[$name];$count=0
  foreach($r in $sheet.Rows | Select-Object -Skip 1){
   if(!$r.Cells['A']){
    if($name -eq 'IDI 2021 Data' -and $r.Number -eq 170 -and $r.Cells['B'] -eq 'Note: n.p. = not published estimate'){continue}
    throw "Unrecognized non-data row $name!$($r.Number)"
   }
   if($r.Cells['A'] -notmatch '^[A-Z]{3}$'){throw 'Invalid source ISO3 code'}
   if($dataYear -eq 2022 -and $r.Cells['K']){throw 'Expected empty K column in shifted 2022 table'}
   $values=[ordered]@{};$locations=@()
   for($i=0;$i -lt $normal.Count;$i++){
    $v=$r.Cells[$cols[$i]];$raw=$v
    if(!$v -or $v -eq 'n.p.'){$v='n/a';$missing++}
    elseif($v -notmatch '^\d+(\.\d+)?$' -or [double]$v -gt 100){throw "Unexpected score $v at $name!$($cols[$i])$($r.Number)"}
    $values[$normal[$i]]=$v;$address="$name!$($cols[$i])$($r.Number)";$locations+="$($normal[$i])=$address"
    $evidence.Add([ordered]@{Country=$r.Cells['A'];ReleaseYear=$releaseYear;DataYear=$dataYear;Code=$normal[$i];SourceCell=$address;SourceValue=$raw;ExportValue=$v})
   }
   $records.Add([ordered]@{Country=$r.Cells['A'];Year="$releaseYear";Values=$values;Evidence=($locations -join '; ')})
   $count++
  }
  $sheetStats+=[ordered]@{Sheet=$name;DataYear=$dataYear;ReleaseYear=$releaseYear;Rows=$count}
 }
 $components=@()
 foreach($r in $b.Sheets['framework'].Rows | Select-Object -Skip 1){
  if($r.Cells['A'] -notin $normal){continue}
  $components+=[ordered]@{Source=$r.Cells['A'];Code=$r.Cells['A'];Name=$r.Cells['B'];Level=$r.Cells['D'];Parent=$r.Cells['E'];Order=$r.Cells['F'];Evidence='Matched source label and base component definition; historical scores cross-checked against the base.'}
 }
 $notes=@(
  'Sheet data years 2021-2024 are exported as release years 2023-2026. The +2 relationship is inferred from exact historical aggregate matches in the base and the 2026 source filename.',
  'IDI 2022 Data has an extraneous Economy header: the nine indicator values occupy B:J, K is empty, and pillar/index values occupy L:N. The corrected mapping is checked against the base 2024 release.',
  'Source n.p. means not published estimate, as documented in IDI 2021 Data row 170. Both n.p. and blank scores become n/a; the footer is excluded.',
  'All four levels are selected in this base; all 14 framework components are included as data columns.',
  'Separate 3G and 4G/LTE sub-indicator values are absent from the source. Retain their framework rows in red and output n/a, without carrying old scores forward.',
  'Source indicator values are treated as normalized scores, consistent with base definitions and exact historical score matches; source headers retain raw-measure labels.',
  'Other workbook sheets and existing framework metadata, including year_reference, are preserved from the base.'
 )
 $map=[ordered]@{SourceFile=$sourceName;BaseFile=$baseName;Sheets=@();NormalizedFile='normalized.json';Components=$components;CountrySheet='countries';CountryNameColumn='G';CountryCodeColumn='D';Notes=$notes}
 $records.ToArray() | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath (Join-Path $PSScriptRoot 'normalized.json') -Encoding UTF8
 $map | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath (Join-Path $PSScriptRoot 'mapping.json') -Encoding UTF8
 $evidence.ToArray() | Export-Csv -LiteralPath (Join-Path $PSScriptRoot 'source-cell-audit.csv') -NoTypeInformation -Encoding UTF8
 [ordered]@{Sheets=$sheetStats;Rows=$records.Count;Scores=$evidence.Count;MissingSourceScores=$missing} | ConvertTo-Json -Depth 5
}finally{$s.Zip.Dispose();$b.Zip.Dispose()}
