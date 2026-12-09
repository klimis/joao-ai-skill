$ErrorActionPreference = 'Stop'
. "$PSScriptRoot\..\..\excel-utils.ps1"
$profiles = @()
foreach ($file in Get-ChildItem -LiteralPath $PSScriptRoot -File -Filter *.xlsx) {
    if ($file.Name -like '*_newversion*' -or $file.Name -like '~$*') { continue }
    $book = Open-Workbook $file.FullName
    try {
        $sheets = @()
        foreach ($name in $book.Sheets.Keys) {
            $sheet = $book.Sheets[$name]
            $sheets += [ordered]@{
                Name = $name
                Part = $sheet.Part
                Dimension = $sheet.Xml.worksheet.dimension.ref
                Merges = @($sheet.Xml.worksheet.mergeCells.mergeCell | ForEach-Object { $_.ref })
                Formulas = @($sheet.Xml.SelectNodes("//*[local-name()='c'][*[local-name()='f']]") | ForEach-Object { [ordered]@{Cell=$_.r;Formula=$_.f.InnerText;Cached=$_.v.InnerText} })
                Rows = @($sheet.Rows)
            }
        }
        $profiles += [ordered]@{
            File = $file.Name
            SHA256 = (Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256).Hash
            Sheets = $sheets
            DefinedNames = Read-ZipText $book.Zip 'xl/workbook.xml'
        }
    } finally { $book.Zip.Dispose() }
}
$profiles | ConvertTo-Json -Depth 15 | Set-Content -LiteralPath "$PSScriptRoot\inspection.json" -Encoding UTF8
foreach ($profile in $profiles) {
    Write-Output $profile.File
    foreach ($sheet in $profile.Sheets) {
        [pscustomobject]@{
            Sheet = $sheet.Name
            Dimension = $sheet.Dimension
            Merges = $sheet.Merges
            FormulaCount = $sheet.Formulas.Count
            Rows = if ($profile.File -like '*source*' -or $sheet.Name -in @('indice','levels','framework','Comments')) {
                if ($sheet.Name -eq 'Introduction' -or $sheet.Name -in @('indice','levels','framework','Comments')) { $sheet.Rows }
                else { @($sheet.Rows | ForEach-Object { [ordered]@{ Row=$_.Number; A=$_.Cells['A']; B=$_.Cells['B']; L=$_.Cells['L']; M=$_.Cells['M']; N=$_.Cells['N'] } }) }
            } else { @() }
        } | ConvertTo-Json -Depth 8 -Compress
    }
}
