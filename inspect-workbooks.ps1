param([Parameter(Mandatory=$true)][string]$Directory)
$ErrorActionPreference='Stop'
. "$PSScriptRoot\excel-utils.ps1"
foreach($file in Get-ChildItem -LiteralPath $Directory -File -Filter *.xlsx) {
 if($file.Name -like '*_newversion*' -or $file.Name -like '~$*') { continue }
 $book=Open-Workbook $file.FullName
 try {
 foreach($name in $book.Sheets.Keys) {
   Write-Output "$($file.Name) / $name"
   $sheet=$book.Sheets[$name]
   Write-Output "Nonempty rows: $($sheet.Rows.Count)"
   $take=if($name -in @('framework','ReadMe','levels')){150}else{6}
   $sheet.Rows | Select-Object -First $take | ConvertTo-Json -Depth 5 -Compress
 }
 } finally { $book.Zip.Dispose() }
}
