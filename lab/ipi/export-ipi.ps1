param(
 [string]$Directory,
 [Parameter(Mandatory=$true)][string]$Mapping,
 [string]$Output
)
$ErrorActionPreference='Stop'
. "$PSScriptRoot\..\..\excel-utils.ps1"
$ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
function Normalize($Value){ ("$Value".Normalize([Text.NormalizationForm]::FormC).Trim() -replace '\s+',' ').ToLowerInvariant() }
function Column-Name([int]$Number){
 $result=''
 while($Number -gt 0){$Number--; $result=[char](65+($Number%26))+$result;$Number=[math]::Floor($Number/26)}
 $result
}
function Set-Cell($Doc,$Row,[string]$Column,$Value,[string]$Style='') {
 $ref=$Column+$Row.GetAttribute('r')
 $c=$Row.SelectSingleNode("*[local-name()='c' and @r='$ref']")
 if(!$c){$c=$Doc.CreateElement('c',$ns);$c.SetAttribute('r',$ref);[void]$Row.AppendChild($c)}
 foreach($child in @($c.ChildNodes)){[void]$c.RemoveChild($child)}
 if($Style -ne ''){$c.SetAttribute('s',$Style)}
 $text="$Value"
 if($text -match '^-?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?$') {
  $c.SetAttribute('t','n');$v=$Doc.CreateElement('v',$ns);$v.InnerText=$text;[void]$c.AppendChild($v)
 }else{
  $c.SetAttribute('t','inlineStr');$is=$Doc.CreateElement('is',$ns);$t=$Doc.CreateElement('t',$ns)
  $space=$Doc.CreateAttribute('xml','space','http://www.w3.org/XML/1998/namespace');$space.Value='preserve';[void]$t.Attributes.Append($space);$t.InnerText=$text
  [void]$is.AppendChild($t);[void]$c.AppendChild($is)
 }
}
function Write-Part($Zip,$Path,$Text){
 $e=$Zip.GetEntry($Path);if($e){$e.Delete()}
 $e=$Zip.CreateEntry($Path)
 $writer=[IO.StreamWriter]::new($e.Open(),[Text.UTF8Encoding]::new($false))
 try{$writer.Write($Text)}finally{$writer.Dispose()}
}
function Part-Hash($Zip,$Path){
 $hash=[Security.Cryptography.SHA256]::Create();$stream=$Zip.GetEntry($Path).Open()
 try{[BitConverter]::ToString($hash.ComputeHash($stream)).Replace('-','')}finally{$stream.Dispose();$hash.Dispose()}
}
function Numeric-Or-Missing($Value,$Context){
 $v="$Value".Trim()
 if($v -match '^(?:|n/?a|n\.a\.?|nan|null|:|\.\.|-|--|\u2014)$'){return 'n/a'}
 $num=0.0
 if(![double]::TryParse($v,[Globalization.NumberStyles]::Float,[Globalization.CultureInfo]::InvariantCulture,[ref]$num) -or [double]::IsNaN($num) -or [double]::IsInfinity($num)){throw "Non-numeric value '$v' at $Context"}
 return $v
}
$config=Get-Content -LiteralPath $Mapping -Raw | ConvertFrom-Json
if(!$Directory){$Directory=Split-Path -Parent (Resolve-Path -LiteralPath $Mapping).Path}
$sourcePath=if([IO.Path]::IsPathRooted($config.SourceFile)){$config.SourceFile}else{Join-Path $Directory $config.SourceFile}
$basePath=if([IO.Path]::IsPathRooted($config.BaseFile)){$config.BaseFile}else{Join-Path $Directory $config.BaseFile}
if(!$Output){$Output=Join-Path $Directory (([IO.Path]::GetFileNameWithoutExtension($basePath))+'_newversion.xlsx')}
if(Test-Path -LiteralPath $Output){throw "Output already exists: $Output. Select another output path to preserve prior exports."}
if([IO.Path]::GetFullPath($sourcePath) -eq [IO.Path]::GetFullPath($basePath)){throw 'Source and base must differ.'}
$source=Open-Workbook $sourcePath
$base=Open-Workbook $basePath
$temp=$null
try {
 foreach($name in @('ReadMe','framework','data scores','levels')){if(!$base.Sheets.Contains($name)){throw "Base is missing $name"}}
 $fw=$base.Sheets['framework'];$data=$base.Sheets['data scores']
 $frameworkColumnCount=$fw.Rows[0].Cells.Count
 if($fw.Rows[0].Cells['A'] -ne 'code' -or $fw.Rows[0].Cells['E'] -ne 'parent' -or $data.Rows[1].Cells['A'] -ne 'unit code'){throw 'Unsupported base template. Adapt export logic to the new ReadMe before continuing.'}
 function Cell-Style($Doc,$Ref){$cell=$Doc.SelectSingleNode("//*[local-name()='sheetData']/*[local-name()='row']/*[local-name()='c' and @r='$Ref']");if($cell -and $cell.HasAttribute('s')){$cell.GetAttribute('s')}else{'0'}}
 $frameworkStyle=Cell-Style $fw.Xml 'B2'
 $countryHeaderStyle=Cell-Style $data.Xml 'A2';$yearHeaderStyle=Cell-Style $data.Xml 'B2'
 $codeHeaderStyle=Cell-Style $data.Xml 'C2';$identityStyle=Cell-Style $data.Xml 'A3';$scoreStyle=Cell-Style $data.Xml 'C3'
 $components=@($config.Components)
 $bySource=@{};$byCode=@{}
 foreach($c in $components){
  $key=Normalize $c.Source
  if(!$key -or !$c.Code -or $bySource.ContainsKey($key) -or $byCode.ContainsKey($c.Code)){throw 'Duplicate or empty component code/source mapping.'}
  $bySource[$key]=$c;$byCode[$c.Code]=$c
 }
 $countryMap=@{}
 if($config.CountrySheet){
  if(!$base.Sheets.Contains($config.CountrySheet)){throw 'Country mapping sheet not found.'}
  foreach($r in $base.Sheets[$config.CountrySheet].Rows | Select-Object -Skip 1){
   $name=$r.Cells[$config.CountryNameColumn];$iso=$r.Cells[$config.CountryCodeColumn]
   if($name -and $iso){
    $key=Normalize $name
    if($countryMap.ContainsKey($key) -and $countryMap[$key] -ne $iso){throw "Ambiguous country: $name"}
    $countryMap[$key]=$iso;$countryMap[(Normalize $iso)]=$iso
   }
  }
 }
 if($config.CountryAliases){foreach($p in $config.CountryAliases.PSObject.Properties){$countryMap[(Normalize $p.Name)]=$p.Value}}
 $records=[ordered]@{};$seenComponents=@{};$provenance=@{};$sourceSheets=@()
 function Add-Observation($Country,$Year,$Code,$Value,$Location){
  $countryKey=Normalize $Country
  if(!$countryMap.ContainsKey($countryKey)){throw "Unmapped country '$Country' at $Location. Add a reviewed country alias; do not guess ISO codes."}
  $iso=$countryMap[$countryKey]
  if("$Year" -notmatch '^\d{4}$'){throw "Invalid release year '$Year' at $Location"}
  $key="$iso|$Year"
  if(!$records.Contains($key)){$records[$key]=[ordered]@{Country=$iso;Year="$Year";Values=@{}}}
  if($records[$key].Values.ContainsKey($Code)){throw "Duplicate country/year/component: $key/$Code at $Location"}
  $records[$key].Values[$Code]=Numeric-Or-Missing $Value $Location
  $provenance["$key|$Code"]=$Location
  $seenComponents[$Code]=$true
 }
 foreach($plan in $config.Sheets){
  if(!$source.Sheets.Contains($plan.Name)){throw "Missing source sheet $($plan.Name)"}
  $sheet=$source.Sheets[$plan.Name];$sourceSheets+=$plan.Name
  $header=@($sheet.Rows | Where-Object Number -eq $plan.HeaderRow)
  if($header.Count -ne 1){throw "Missing header row in $($plan.Name)"}
  if($plan.Layout -eq 'wide'){
   $colMap=@{}
   foreach($col in $header[0].Cells.Keys){
    if($col -eq $plan.CountryColumn -or $col -eq $plan.YearColumn -or $col -in @($plan.IgnoredColumns)){continue}
    $h=Normalize $header[0].Cells[$col]
    if($h -in @($config.ExcludedHeaders | ForEach-Object {Normalize $_})){continue}
    if(!$bySource.ContainsKey($h)){throw "Unmapped source header '$($header[0].Cells[$col])' in $($plan.Name). Review new components before export."}
    $colMap[$col]=$bySource[$h].Code;$seenComponents[$bySource[$h].Code]=$true
   }
   foreach($row in $sheet.Rows | Where-Object { $_.Number -gt $plan.HeaderRow -and (!$plan.LastRow -or $_.Number -le $plan.LastRow) }){
    if($row.Number -in @($plan.IgnoredRows)){continue}
    $country=$row.Cells[$plan.CountryColumn]
    if(!$country){throw "Nonempty source row without a country: $($plan.Name)!$($row.Number)"}
    $year=if($plan.YearColumn){$row.Cells[$plan.YearColumn]}else{$plan.Year}
    foreach($col in $colMap.Keys){Add-Observation $country $year $colMap[$col] $row.Cells[$col] "$($plan.Name)!$col$($row.Number)"}
   }
  }elseif($plan.Layout -eq 'long'){
   foreach($row in $sheet.Rows | Where-Object { $_.Number -gt $plan.HeaderRow -and (!$plan.LastRow -or $_.Number -le $plan.LastRow) }){
    if($row.Number -in @($plan.IgnoredRows)){continue}
    $key=Normalize $row.Cells[$plan.ComponentColumn]
    if(!$bySource.ContainsKey($key)){throw "Unmapped long-format component '$key'"}
    $year=if($plan.YearColumn){$row.Cells[$plan.YearColumn]}else{$plan.Year}
    Add-Observation $row.Cells[$plan.CountryColumn] $year $bySource[$key].Code $row.Cells[$plan.ValueColumn] "$($plan.Name)!$($plan.ValueColumn)$($row.Number)"
   }
  }else{throw "Unsupported layout '$($plan.Layout)'. Normalize this source with a dedicated adapter."}
 }
 # For irregular/multi-block/transposed sources, an inspected adapter can supply
 # normalized records without forcing the workbook into a wide/long assumption.
 if($config.NormalizedFile){
  $normalized=Get-Content -LiteralPath (Join-Path $Directory $config.NormalizedFile) -Raw | ConvertFrom-Json
  foreach($r in $normalized){foreach($p in $r.Values.PSObject.Properties){
   if(!$byCode.ContainsKey($p.Name)){throw "Unmapped normalized component $($p.Name)"}
   Add-Observation $r.Country $r.Year $p.Name $p.Value $r.Evidence
  }}
 }
 $ignoredSheets=@($config.IgnoredSheets)
 foreach($sheetName in $source.Sheets.Keys){if($sheetName -notin $sourceSheets -and $sheetName -notin $ignoredSheets -and !$config.NormalizedFile){throw "Unreviewed source sheet '$sheetName'. Map it or explicitly exclude it with a reason in Notes."}}
 if(!$records.Count){throw 'No source observations were extracted.'}
 foreach($c in $components){if(!$seenComponents.ContainsKey($c.Code) -and !$c.PresenceEvidence){throw "Mapped component $($c.Code) was not found in the source."}}
 $styles=[xml](Read-ZipText $base.Zip 'xl/styles.xml');$styleCache=@{}
 $fillIds=@{}
 foreach($pair in @(@('new','FFC6EFCE'),@('missing','FFFFC7CE'))){
  $fill=$styles.CreateElement('fill',$ns);$pattern=$styles.CreateElement('patternFill',$ns);$pattern.SetAttribute('patternType','solid')
  $fg=$styles.CreateElement('fgColor',$ns);$fg.SetAttribute('rgb',$pair[1]);$bg=$styles.CreateElement('bgColor',$ns);$bg.SetAttribute('indexed','64')
  [void]$pattern.AppendChild($fg);[void]$pattern.AppendChild($bg);[void]$fill.AppendChild($pattern)
  $fillIds[$pair[0]]=$styles.styleSheet.fills.ChildNodes.Count;[void]$styles.styleSheet.fills.AppendChild($fill)
 }
 $styles.styleSheet.fills.SetAttribute('count',"$($styles.styleSheet.fills.ChildNodes.Count)")
 function Highlight-Row($Doc,$Row,$Status){
  for($i=1;$i -le $frameworkColumnCount;$i++){
   $col=Column-Name $i;$ref=$col+$Row.r
   $cell=$Row.SelectSingleNode("*[local-name()='c' and @r='$ref']")
   if(!$cell){Set-Cell $Doc $Row $col '' $frameworkStyle;$cell=$Row.LastChild}
   $old=$cell.GetAttribute('s');if(!$old){$old='0'}
   $cacheKey="$old|$Status"
   if(!$styleCache.ContainsKey($cacheKey)){
    $xf=$styles.styleSheet.cellXfs.ChildNodes[[int]$old].CloneNode($true)
    $xf.SetAttribute('fillId',"$($fillIds[$Status])");$xf.SetAttribute('applyFill','1')
    $styleCache[$cacheKey]=$styles.styleSheet.cellXfs.ChildNodes.Count;[void]$styles.styleSheet.cellXfs.AppendChild($xf)
   }
   $cell.SetAttribute('s',"$($styleCache[$cacheKey])")
  }
  # Excel requires cells in ascending column order.
  $cells=@($Row.ChildNodes);foreach($c in $cells){[void]$Row.RemoveChild($c)}
  foreach($c in $cells | Sort-Object @{Expression={($_.r -replace '\d','').Length}},@{Expression={$_.r -replace '\d',''}}){[void]$Row.AppendChild($c)}
 }
 $fwDoc=$fw.Xml;$fwData=$fwDoc.worksheet.sheetData
 # Remove only the comparison fills emitted by this exporter when an earlier
 # export is used as the next base. Restore its equivalent original style.
 foreach($cell in $fwData.SelectNodes(".//*[local-name()='c']")){
  $styleIndex=if($cell.HasAttribute('s')){[int]$cell.s}else{0}
  $xf=$styles.styleSheet.cellXfs.ChildNodes[$styleIndex]
  $fill=$styles.styleSheet.fills.ChildNodes[[int]$xf.fillId]
  if($fill.patternFill.fgColor.rgb -in @('FFC6EFCE','FFFFC7CE')){
   $signature=$xf.CloneNode($true);$signature.RemoveAttribute('fillId');$signature.RemoveAttribute('applyFill')
   for($j=0;$j -lt $styleIndex;$j++){
    $candidate=$styles.styleSheet.cellXfs.ChildNodes[$j].CloneNode($true)
    $candidateFill=$styles.styleSheet.fills.ChildNodes[[int]$candidate.fillId]
    if($candidateFill.patternFill.fgColor.rgb -in @('FFC6EFCE','FFFFC7CE')){continue}
    $candidate.RemoveAttribute('fillId');$candidate.RemoveAttribute('applyFill')
    if($candidate.OuterXml -eq $signature.OuterXml){$cell.SetAttribute('s',"$j");break}
   }
  }
 }
 $existingCodes=@{};$changes=@();$frameworkRows=[Collections.Generic.List[object]]::new()
 foreach($r in $fw.Rows | Select-Object -Skip 1){
  $code=$r.Cells['A'];if(!$code){throw 'Framework row lacks code.'}
  if($existingCodes.ContainsKey($code)){throw "Duplicate framework code $code"};$existingCodes[$code]=$true
  $node=$fwData.SelectSingleNode("*[local-name()='row' and @r='$($r.Number)']")
  if($byCode.ContainsKey($code)){
   $c=$byCode[$code]
   if($c.Name -and $r.Cells['B'] -cne $c.Name){$changes+=[ordered]@{Code=$code;Status='renamed';Before=$r.Cells['B'];After=$c.Name;Evidence=$c.Evidence};Set-Cell $fwDoc $node 'B' $c.Name}
   # Reviewed mappings can revise hierarchy without changing stable codes.
   foreach($entry in @(@('Level','D'),@('Parent','E'),@('Order','F'))){
    $property=$c.PSObject.Properties[$entry[0]]
    if($property -and "$($r.Cells[$entry[1]])" -ne "$($property.Value)"){Set-Cell $fwDoc $node $entry[1] $property.Value;$r.Cells[$entry[1]]="$($property.Value)"}
   }
  }else{Highlight-Row $fwDoc $node 'missing';$changes+=[ordered]@{Code=$code;Status='missing';Before=$r.Cells['B'];After=$r.Cells['B']}}
  $frameworkRows.Add($r)
 }
 $nextRow=($fw.Rows.Number | Measure-Object -Maximum).Maximum+1
 foreach($blankRow in @($fwData.ChildNodes | Where-Object {[int]$_.r -ge $nextRow})){[void]$fwData.RemoveChild($blankRow)}
 foreach($c in $components | Where-Object {!$existingCodes.ContainsKey($_.Code)}){
  if(!$c.Name -or !$c.Level -or !$c.Order){throw "New component $($c.Code) needs name, level and order."}
  $row=$fwDoc.CreateElement('row',$ns);$row.SetAttribute('r',"$nextRow")
  $cells=[ordered]@{A=$c.Code;B=$c.Name;C=$c.Description;D=$c.Level;E=$c.Parent;F=$c.Order;G="";H="";I="";J="";K=$c.Direction;L="";M="";N=$c.Type;O="";P=$c.Min;Q=$c.Max}
  foreach($col in $cells.Keys){Set-Cell $fwDoc $row $col $cells[$col] $frameworkStyle}
  Highlight-Row $fwDoc $row 'new';[void]$fwData.AppendChild($row)
  $frameworkRows.Add([pscustomobject]@{Number=$nextRow;Cells=$cells});$nextRow++
  $changes+=[ordered]@{Code=$c.Code;Status='new';After=$c.Name;Evidence=$c.Evidence}
 }
 $allCodes=@($frameworkRows | ForEach-Object {$_.Cells['A']})
 $parentMap=@{}
 foreach($r in $frameworkRows){
  $code=$r.Cells['A'];$parent=$r.Cells['E']
  if($parent -and $parent -notin $allCodes){throw "Unknown parent $parent for $code"}
  $parentMap[$code]=$parent
 }
 foreach($code in $allCodes){$visited=@{};$cursor=$code;while($cursor){if($visited.ContainsKey($cursor)){throw "Cycle in hierarchy at $code"};$visited[$cursor]=$true;$cursor=$parentMap[$cursor]}}
 $selectedLevels=@($base.Sheets['levels'].Rows | Where-Object {$_.Cells['C'] -eq 'x'} | ForEach-Object {Normalize $_.Cells['A']})
 $levelRanks=@{};foreach($r in $base.Sheets['levels'].Rows | Select-Object -Skip 1){$levelRanks[(Normalize $r.Cells['A'])]=[int]$r.Cells['B']}
 foreach($r in $frameworkRows){if(!$levelRanks.ContainsKey((Normalize $r.Cells['D']))){throw "Unknown framework level $($r.Cells['D'])"}}
 $dataCodes=@($frameworkRows | Where-Object {(Normalize $_.Cells['D']) -in $selectedLevels} | Sort-Object @{Expression={$levelRanks[(Normalize $_.Cells['D'])]}},Number | ForEach-Object {$_.Cells['A']})
 if(!$dataCodes.Count){throw 'No export levels selected in base.'}
 $dataDoc=$data.Xml;$sheetData=$dataDoc.worksheet.sheetData
 $noteRow=$sheetData.FirstChild.CloneNode($true)
 $sheetData.RemoveAll();[void]$sheetData.AppendChild($noteRow)
 $header=$dataDoc.CreateElement('row',$ns);$header.SetAttribute('r','2');[void]$sheetData.AppendChild($header)
 Set-Cell $dataDoc $header 'A' 'unit code' $countryHeaderStyle;Set-Cell $dataDoc $header 'B' 'year' $yearHeaderStyle
 for($i=0;$i -lt $dataCodes.Count;$i++){Set-Cell $dataDoc $header (Column-Name ($i+3)) $dataCodes[$i] $codeHeaderStyle}
 $expected=[Collections.Generic.List[object]]::new();$rn=3;$missingValues=0
 foreach($r in $records.Values | Sort-Object @{Expression={[int]$_.Year};Descending=$true},Country){
  $row=$dataDoc.CreateElement('row',$ns);$row.SetAttribute('r',"$rn");[void]$sheetData.AppendChild($row)
  Set-Cell $dataDoc $row 'A' $r.Country $identityStyle;Set-Cell $dataDoc $row 'B' $r.Year $identityStyle
  $values=@{}
  for($i=0;$i -lt $dataCodes.Count;$i++){
   $code=$dataCodes[$i];$v=if($r.Values.ContainsKey($code)){$r.Values[$code]}else{'n/a'}
   if($v -eq 'n/a'){$missingValues++}
   $values[(Column-Name ($i+3))]=$v
   Set-Cell $dataDoc $row (Column-Name ($i+3)) $v $scoreStyle
  }
  $expected.Add([pscustomobject]@{Country=$r.Country;Year=$r.Year;Values=$values});$rn++
 }
 $dataDoc.worksheet.dimension.SetAttribute('ref',"A1:$(Column-Name ($dataCodes.Count+2))$($rn-1)")
 $fwDoc.worksheet.dimension.SetAttribute('ref',"A1:$(Column-Name $frameworkColumnCount)$($nextRow-1)")
 $styles.styleSheet.cellXfs.SetAttribute('count',"$($styles.styleSheet.cellXfs.ChildNodes.Count)")
 $temp=Join-Path ([IO.Path]::GetDirectoryName([IO.Path]::GetFullPath($Output))) ([IO.Path]::GetRandomFileName()+'.xlsx')
 $targetStream=[IO.File]::Open($temp,'CreateNew','ReadWrite','None')
 $targetZip=[IO.Compression.ZipArchive]::new($targetStream,[IO.Compression.ZipArchiveMode]::Create)
 try{
  foreach($entry in $base.Zip.Entries){
   $dest=$targetZip.CreateEntry($entry.FullName);$inStream=$entry.Open();$outStream=$dest.Open()
   try{$inStream.CopyTo($outStream)}finally{$inStream.Dispose();$outStream.Dispose()}
  }
 }finally{$targetZip.Dispose()}
 $zip=[IO.Compression.ZipFile]::Open($temp,[IO.Compression.ZipArchiveMode]::Update)
 try{Write-Part $zip $fw.Part $fwDoc.OuterXml;Write-Part $zip $data.Part $dataDoc.OuterXml;Write-Part $zip 'xl/styles.xml' $styles.OuterXml}finally{$zip.Dispose()}
 # Reopen the actual saved workbook and compare every exported value.
 $check=Open-Workbook $temp
 try{
  $actual=@($check.Sheets['data scores'].Rows | Select-Object -Skip 2)
  if($actual.Count -ne $expected.Count){throw 'Export row-count validation failed.'}
  $checkedCells=0
  for($i=0;$i -lt $expected.Count;$i++){
   $a=$actual[$i].Cells;$e=$expected[$i]
   if($a['A'] -ne $e.Country -or $a['B'] -ne $e.Year){throw 'Export identity validation failed.'}
   foreach($col in $e.Values.Keys){if($a[$col] -cne $e.Values[$col]){throw "Value validation failed at $col$($actual[$i].Number)"};$checkedCells++}
  }
  $changedParts=@($fw.Part,$data.Part,'xl/styles.xml')
  $preservedParts=0
  foreach($entry in $base.Zip.Entries){
   if($entry.FullName -in $changedParts){continue}
   if((Part-Hash $base.Zip $entry.FullName) -cne (Part-Hash $check.Zip $entry.FullName)){throw "Unrelated workbook part changed: $($entry.FullName)"}
   $preservedParts++
  }
  foreach($change in $changes | Where-Object {$_.Status -in @('new','missing')}){
   $r=@($check.Sheets['framework'].Rows | Where-Object {$_.Cells['A'] -eq $change.Code})[0]
   $row=$check.Sheets['framework'].Xml.worksheet.sheetData.SelectSingleNode("*[local-name()='row' and @r='$($r.Number)']")
   foreach($cell in $row.c){$xf=$styles.styleSheet.cellXfs.ChildNodes[[int]$cell.s];if([int]$xf.fillId -ne $fillIds[$change.Status]){throw "Framework highlight verification failed: $($change.Code), $($cell.r), fill=$($xf.fillId), expected=$($fillIds[$change.Status])."}}
  }
 }finally{$check.Zip.Dispose()}
 # Compare overlapping base data to the source; revisions are reported, not overwritten.
 $overlapDifferences=@();$overlapCompared=0
 $baseHeader=$data.Rows[1].Cells
 foreach($r in $data.Rows | Select-Object -Skip 2){
  $key="$($r.Cells['A'])|$($r.Cells['B'])"
  if(!$records.Contains($key)){continue}
  foreach($col in $baseHeader.Keys){
   if($col -in @('A','B')){continue};$code=$baseHeader[$col]
   if(!$records[$key].Values.ContainsKey($code)){continue}
   $before=Numeric-Or-Missing $r.Cells[$col] "base!$col$($r.Number)";$after=$records[$key].Values[$code];$overlapCompared++
   $same=if($before -eq 'n/a' -or $after -eq 'n/a'){$before -eq $after}else{[math]::Abs([double]$before-[double]$after) -lt 1e-12}
   if(!$same){$overlapDifferences+=[ordered]@{Country=$r.Cells['A'];Year=$r.Cells['B'];Code=$code;Base=$before;Source=$after;SourceCell=$provenance["$key|$code"]}}
  }
 }
 $report=[ordered]@{
  Source=$config.SourceFile;Base=$config.BaseFile;Export=[IO.Path]::GetFileName($Output)
  Rows=$records.Count;Countries=@($records.Values.Country | Sort-Object -Unique).Count
  Years=@($records.Values.Year | Sort-Object -Unique);DataComponents=$dataCodes;FrameworkComponents=$allCodes.Count
  NewComponents=@($changes | Where-Object Status -eq 'new').Count
  MissingComponents=@($changes | Where-Object Status -eq 'missing').Count
  Changes=$changes;MissingDataValues=$missingValues
  VerifiedExportValues=$checkedCells;PreservedWorkbookParts=$preservedParts
  OverlapCompared=$overlapCompared;OverlapDifferences=$overlapDifferences
  Notes=$config.Notes
 }
 $reportPath=[IO.Path]::ChangeExtension($Output,'.report.json')
 $report | ConvertTo-Json -Depth 12 | Set-Content -LiteralPath $reportPath -Encoding UTF8
 Move-Item -LiteralPath $temp -Destination $Output;$temp=$null
 $report | ConvertTo-Json -Depth 12
}finally{
 $source.Zip.Dispose();$base.Zip.Dispose()
 if($temp -and (Test-Path -LiteralPath $temp)){Remove-Item -LiteralPath $temp}
}
