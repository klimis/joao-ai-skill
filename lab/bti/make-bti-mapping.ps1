param([string]$Directory=$PSScriptRoot,[string]$Output='bti-mapping.json')
$ErrorActionPreference='Stop'
. "$PSScriptRoot\..\..\excel-utils.ps1"
$files=@(Get-ChildItem -LiteralPath $Directory -File -Filter *.xlsx | Where-Object { $_.Name -notlike '~$*' -and $_.BaseName -notlike '*_newversion*' })
$sources=@($files | Where-Object Name -Match 'source')
$bases=@($files | Where-Object Name -NotMatch 'source')
if($sources.Count -ne 1 -or $bases.Count -ne 1){throw 'Expected exactly one source and one base workbook in the top-level directory.'}
$s=Open-Workbook $sources[0].FullName
$b=Open-Workbook $bases[0].FullName
try {
 $framework=@($b.Sheets['framework'].Rows | Select-Object -Skip 1)
 $components=[ordered]@{}
 $plans=@()
 foreach($name in $s.Sheets.Keys) {
  if($name -notmatch '^BTI (\d{4})$'){throw "Unrecognized BTI source sheet: $name. Inspect it and supply a custom mapping."}
  $sheet=$s.Sheets[$name]
  $header=$sheet.Rows[0]
  if($header.Cells['A'] -ne 'country' -or $header.Cells['B'] -ne 'year'){throw 'Unrecognized BTI layout. Supply a custom mapping.'}
  $plans+= [ordered]@{Name=$name;Layout='wide';HeaderRow=$header.Number;CountryColumn='A';YearColumn='B'}
  foreach($col in $header.Cells.Keys) {
   $h=$header.Cells[$col].Trim()
   if($col -in @('A','B') -or $h -match '^Ranking '){continue}
   if($h -notmatch '^(\S+)\s*\|\s*(.+)$'){throw "Unrecognized component header: $h"}
   $sourceCode=$Matches[1]; $label=$Matches[2].Trim()
   $code=(@{S='SI1';G='SI2';SI='P1';SII='P2';GII='P3'})[$sourceCode]
   if($sourceCode -match '^Q(\d+)$'){$code='C'+$Matches[1]}
   elseif($sourceCode -match '^Q(\d+)\.(\d+)$') {
    $parent='C'+$Matches[1];$order=$Matches[2]
    $match=@($framework | Where-Object {$_.Cells['D'] -eq 'Indicator' -and $_.Cells['E'] -eq $parent -and $_.Cells['F'] -eq $order})
    if($match.Count -eq 1){$code=$match[0].Cells['A']}else{throw "Unknown indicator $sourceCode; review parent/order and add it to a custom mapping."}
   }
   $existing=@($framework | Where-Object {$_.Cells['A'] -eq $code})
   if(!$code -or $existing.Count -ne 1){throw "Unknown component $sourceCode; review and add it to a custom mapping."}
   if($components.Contains($h)) {continue}
   $components[$h]=[ordered]@{Source=$h;Code=$code;Name=$label;Level=$existing[0].Cells['D'];Parent=$existing[0].Cells['E'];Order=$existing[0].Cells['F'];Evidence="BTI published code $sourceCode; existing hierarchy and sibling order"}
  }
 }
 $mapping=[ordered]@{
  SourceFile=$sources[0].Name;BaseFile=$bases[0].Name
  Sheets=$plans
  Components=@($components.Values)
  ExcludedHeaders=@('Ranking Status Index','Ranking Governance Index')
  CountrySheet='countries';CountryNameColumn='L';CountryCodeColumn='M'
  CountryAliases=@{'Gambia'='GMB';("T"+[char]0x00fc+"rkiye")='TUR'}
  Notes=@('Ranks are excluded because the template requests component scores.','The full source contains only the 2024 and 2026 releases despite its filename.','The BTI umbrella row has no source column and is retained in red.','Indicator name changes are matched through the published question code and the existing parent/order; descriptions are retained from the base.','Only the aggregation levels selected in the base levels tab are exported as data columns.')
 }
 $mapping | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath (Join-Path $Directory $Output) -Encoding UTF8
 Write-Output "Created $Output with $($components.Count) component mappings and $($plans.Count) sheets."
}finally{$s.Zip.Dispose();$b.Zip.Dispose()}
