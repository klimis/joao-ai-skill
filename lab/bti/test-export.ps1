$ErrorActionPreference='Stop'
. "$PSScriptRoot\..\..\excel-utils.ps1"
$testDir=Join-Path (Join-Path $PSScriptRoot 'tests') ('conversion-tests-'+[guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory -Path $testDir)
$baseName='data-hub_BTI_Transformation_index_2024.xlsx'
$original=Open-Workbook (Join-Path $PSScriptRoot $baseName)
try {
 $fixture=Join-Path $testDir 'fixture-source.xlsx'
 $zip=[IO.Compression.ZipFile]::Open($fixture,[IO.Compression.ZipArchiveMode]::Create)
 try {foreach($e in $original.Zip.Entries){$d=$zip.CreateEntry($e.FullName);$a=$e.Open();$b=$d.Open();try{$a.CopyTo($b)}finally{$a.Dispose();$b.Dispose()}}}finally{$zip.Dispose()}
 $sourceSheet='ReadMe';$sourcePart=$original.Sheets[$sourceSheet].Part
 $ignored=@($original.Sheets.Keys | Where-Object {$_ -ne $sourceSheet})
}finally{$original.Zip.Dispose()}
function Make-Source($Rows){
 $sb=[Text.StringBuilder]::new();[void]$sb.Append('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>')
 $rn=1
 foreach($r in $Rows){[void]$sb.Append("<row r=`"$rn`">");$cn=0;foreach($v in $r){$ref=[char](65+$cn)+"$rn";$escaped=[Security.SecurityElement]::Escape("$v");[void]$sb.Append("<c r=`"$ref`" t=`"inlineStr`"><is><t>$escaped</t></is></c>");$cn++};[void]$sb.Append('</row>');$rn++}
 [void]$sb.Append('</sheetData></worksheet>')
 $zip=[IO.Compression.ZipFile]::Open($fixture,[IO.Compression.ZipArchiveMode]::Update)
 try{$zip.GetEntry($sourcePart).Delete();$e=$zip.CreateEntry($sourcePart);$w=[IO.StreamWriter]::new($e.Open());try{$w.Write($sb.ToString())}finally{$w.Dispose()}}finally{$zip.Dispose()}
}
$config=[ordered]@{
 SourceFile=$fixture;BaseFile=(Join-Path $PSScriptRoot $baseName)
 Sheets=@(@{Name=$sourceSheet;Layout='wide';HeaderRow=1;CountryColumn='A';YearColumn='B'})
 IgnoredSheets=$ignored;Components=@(
  @{Source='Existing score';Code='C1';Name='Stateness';Level='Criterion';Parent='P1';Order=1},
  @{Source='New score';Code='NEW_C18';Name='New criterion';Level='Criterion';Parent='P3';Order=6;Evidence='Synthetic test component'}
 );CountryAliases=@{Afghanistan='AFG';Albania='ALB'}
}
$mapPath=Join-Path $testDir 'mapping.json'
function Run-TestExport($Name){
 $config | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath $mapPath -Encoding UTF8
 $out=Join-Path $testDir "$Name.xlsx"
 & "$PSScriptRoot\..\..\export-indicator.ps1" -Directory $testDir -Mapping $mapPath -Output $out | Out-Null
 Get-Content -LiteralPath ([IO.Path]::ChangeExtension($out,'.report.json')) -Raw | ConvertFrom-Json
}
Make-Source @(@('country','year','Existing score','New score'),@('Afghanistan','2030','8','5'),@('Albania','2030','7','n.a.'))
$r=Run-TestExport 'wide'
if($r.Rows -ne 2 -or $r.NewComponents -ne 1 -or $r.MissingComponents -ne 74 -or $r.DataComponents[-1] -ne 'NEW_C18'){throw 'Wide/new/missing test failed.'}
Make-Source @(@('country','year','component','value'),@('Afghanistan','2030','Existing score','8'),@('Afghanistan','2030','New score','5'),@('Albania','2030','Existing score','7'),@('Albania','2030','New score','n.a.'))
$config.Sheets=@(@{Name=$sourceSheet;Layout='long';HeaderRow=1;CountryColumn='A';YearColumn='B';ComponentColumn='C';ValueColumn='D'})
$r=Run-TestExport 'long'
if($r.Rows -ne 2 -or $r.MissingDataValues -ne 43){throw 'Long/missing-value test failed.'}
$config.BaseFile=Join-Path $testDir 'wide.xlsx'
$r=Run-TestExport 'reuse'
if($r.NewComponents -ne 0){throw 'Repeated-base component detection failed.'}
$reuse=Open-Workbook (Join-Path $testDir 'reuse.xlsx')
try{
 $newRow=@($reuse.Sheets['framework'].Rows | Where-Object {$_.Cells['A'] -eq 'NEW_C18'})[0]
 $xmlrow=$reuse.Sheets['framework'].Xml.worksheet.sheetData.SelectSingleNode("*[local-name()='row' and @r='$($newRow.Number)']")
 $styles=[xml](Read-ZipText $reuse.Zip 'xl/styles.xml')
 foreach($c in $xmlrow.c){$xf=$styles.styleSheet.cellXfs.ChildNodes[[int]$c.s];$fill=$styles.styleSheet.fills.ChildNodes[[int]$xf.fillId];if($fill.patternFill.fgColor.rgb -eq 'FFC6EFCE'){throw 'Stale green highlighting was retained.'}}
}finally{$reuse.Zip.Dispose()}
Make-Source @(@('country','year','component','value'),@('Afghanistan','2030','Existing score','8'),@('Afghanistan','2030','Existing score','9'))
$failed=$false
try{Run-TestExport 'duplicate' | Out-Null}catch{if($_.Exception.Message -like '*Duplicate country/year/component*'){$failed=$true}else{throw}}
if(!$failed){throw 'Duplicate records were not rejected.'}
$config.Sheets=@();$config.NormalizedFile='normalized.json'
@(@{Country='Afghanistan';Year=2030;Values=@{C1='8';NEW_C18='5'};Evidence='Fixture cells C2:D2'}) | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath (Join-Path $testDir 'normalized.json') -Encoding UTF8
$r=Run-TestExport 'normalized'
if($r.Rows -ne 1){throw 'Normalized adapter test failed.'}
Write-Output 'PASS: wide layout, long layout, normalized adapter, new/missing highlighting, prior-export reuse, n/a normalization and duplicate rejection.'
Write-Output "Fixtures: $testDir"
