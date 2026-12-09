Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.IO.Compression
function Read-ZipText($Zip, $Path) {
    $entry = $Zip.GetEntry($Path)
    if (!$entry) { return $null }
    $reader = [IO.StreamReader]::new($entry.Open())
    try { $reader.ReadToEnd() } finally { $reader.Dispose() }
}
function Open-Workbook($Path) {
    $stream = [IO.File]::Open($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, ([IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete))
    $zip = [IO.Compression.ZipArchive]::new($stream, [IO.Compression.ZipArchiveMode]::Read)
    $strings = [Collections.Generic.List[string]]::new()
    $raw = Read-ZipText $zip 'xl/sharedStrings.xml'
    if ($raw) {
        $xml = [xml]$raw
        foreach ($si in $xml.sst.si) { $strings.Add(($si.SelectNodes('.//*[local-name()="t"]') | ForEach-Object { $_.InnerText }) -join '') }
    }
    $wb = [xml](Read-ZipText $zip 'xl/workbook.xml')
    $rels = [xml](Read-ZipText $zip 'xl/_rels/workbook.xml.rels')
    $sheets = [ordered]@{}
    foreach ($sheet in $wb.workbook.sheets.sheet) {
        $rid = $sheet.GetAttribute('id','http://schemas.openxmlformats.org/officeDocument/2006/relationships')
        $target = ($rels.Relationships.Relationship | Where-Object Id -eq $rid).Target
        $part = if ($target.StartsWith('/')) { $target.TrimStart('/') } else { 'xl/' + $target }
        $doc = [xml](Read-ZipText $zip $part)
        $rows = [Collections.Generic.List[object]]::new()
        foreach ($row in $doc.worksheet.sheetData.row) {
            $cells = [ordered]@{}
            foreach ($c in $row.c) {
                $value = $c.v
                if ($c.t -eq 's') { $value = $strings[[int]$c.v] }
                elseif ($c.t -eq 'inlineStr') { $value = ($c.SelectNodes('.//*[local-name()="t"]') | ForEach-Object { $_.InnerText }) -join '' }
                if ($null -ne $value -and "$value" -ne '') { $cells[($c.r -replace '\d','')] = "$value" }
            }
            if ($cells.Count) { $rows.Add([pscustomobject]@{ Number=[int]$row.r; Cells=$cells }) }
        }
        $sheets[$sheet.name] = [pscustomobject]@{ Part=$part; Xml=$doc; Rows=$rows }
    }
    [pscustomobject]@{ Zip=$zip; Sheets=$sheets; Path=$Path }
}
