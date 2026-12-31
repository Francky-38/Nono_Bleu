#Requires -Version 5.1
param([switch]$SelfTest)

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

function Read-TestConfigText {
    param([string]$LiteralPath)
    $bytes = [System.IO.File]::ReadAllBytes($LiteralPath)
    if ($bytes.Length -ge 3 -and $bytes[0] -eq 239 -and $bytes[1] -eq 187 -and $bytes[2] -eq 191) {
        return [System.Text.Encoding]::UTF8.GetString($bytes, 3, $bytes.Length - 3)
    }
    if ($bytes.Length -ge 2 -and $bytes[0] -eq 255 -and $bytes[1] -eq 254) {
        return [System.Text.Encoding]::Unicode.GetString($bytes, 2, $bytes.Length - 2)
    }
    $utf8Strict = New-Object System.Text.UTF8Encoding $false, $true
    try {
        return $utf8Strict.GetString($bytes)
    }
    catch {
        return [System.Text.Encoding]::GetEncoding(1252).GetString($bytes)
    }
}

function Import-TestConfigHashtable {
    param([string]$LiteralPath)
    if (-not (Test-Path -LiteralPath $LiteralPath -PathType Leaf)) {
        return $null
    }
    $resolved = [System.IO.Path]::GetFullPath($LiteralPath)
    $configDir = [System.IO.Path]::GetDirectoryName($resolved)
    $text = Read-TestConfigText -LiteralPath $resolved
    $dirLiteral = $configDir.Replace("'", "''")
    $text = $text.Replace('$PSScriptRoot', "'$dirLiteral'")
    $result = & ([scriptblock]::Create($text))
    if ($result -is [hashtable]) {
        return $result
    }
    return $null
}

$script:NonoRoot = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
. (Join-Path $script:NonoRoot 'Commandes_Hautes\suivi-commandes\lib\CommandePlansBe.ps1')
$script:DriveFolderId = '11nl3tQe32R8ekwBKgJCap41laZ9MooJx'
$script:DriveFolderUrl = 'https://drive.google.com/drive/folders/11nl3tQe32R8ekwBKgJCap41laZ9MooJx?usp=drive_link'
$script:PilotageConfig = Import-TestConfigHashtable -LiteralPath (Join-Path $script:NonoRoot '_CONFIG\commandes.ps1')
$script:LiaisonConfig = Import-TestConfigHashtable -LiteralPath (Join-Path $script:NonoRoot '_CONFIG\plani_prod.ps1')
$script:DefaultUrl1 = 'https://ivecogroup.sharepoint.com/sites/INDICATEURSPilotages/Documents partages/Rédacteurs technique/SAISIE_Pilotages.xlsm'
$script:DefaultUrl2 = 'https://ivecogroup.sharepoint.com/sites/TableaudeliaisonEPMBEHS2/Shared Documents/EPM_BE/Tableau de liaison EPM & BE HS.xlsm'
if ($null -ne $script:PilotageConfig -and $script:PilotageConfig.ContainsKey('PilotagePath') -and -not [string]::IsNullOrWhiteSpace([string]$script:PilotageConfig.PilotagePath)) {
    $script:DefaultUrl1 = ([string]$script:PilotageConfig.PilotagePath).Trim()
}
if ($null -ne $script:LiaisonConfig -and $script:LiaisonConfig.ContainsKey('LiaisonPath') -and -not [string]::IsNullOrWhiteSpace([string]$script:LiaisonConfig.LiaisonPath)) {
    $script:DefaultUrl2 = ([string]$script:LiaisonConfig.LiaisonPath).Trim()
}
$script:ExcelFunctionNames = @(
    'ConvertTo-DirectSharePointUrl',
    'Get-WorkbookCandidates',
    'ConvertTo-CellText',
    'Get-WorksheetByName',
    'Get-RangeTextList',
    'Get-WorkbookFolderUrl',
    'Get-WorkbookSheetNames',
    'Add-ExcelFileNames',
    'Get-FolderXlsmNames',
    'Format-WorkbookProbe',
    'Read-ExcelJobs'
)

function ConvertTo-DirectSharePointUrl {
    param([string]$Url)
    try {
        $uri = [Uri]$Url.Trim()
    }
    catch {
        return $null
    }
    $path = $uri.AbsolutePath
    if ($path -match '(?i)^/:x:/r/(.+)$') {
        $decoded = [Uri]::UnescapeDataString($Matches[1])
        return ($uri.Scheme + '://' + $uri.Host + '/' + $decoded)
    }
    return $null
}

function Get-WorkbookCandidates {
    param([string]$Url)
    $list = New-Object System.Collections.Generic.List[string]
    $trimmed = $Url.Trim()
    if (-not [string]::IsNullOrWhiteSpace($trimmed)) {
        [void]$list.Add($trimmed)
    }
    $direct = ConvertTo-DirectSharePointUrl $trimmed
    if (-not [string]::IsNullOrWhiteSpace($direct) -and -not $list.Contains($direct)) {
        [void]$list.Add($direct)
    }
    return @($list.ToArray())
}

function ConvertTo-ExcelColumnIndex {
    param([string]$Text)
    $value = ([string]$Text).Trim()
    if ($value -match '^\d+$') {
        $number = [int]$value
        if ($number -lt 1) {
            throw "Colonne invalide : $Text"
        }
        return $number
    }
    if ($value -notmatch '^[A-Za-z]+$') {
        throw "Colonne invalide : $Text"
    }
    $number = 0
    foreach ($ch in $value.ToUpperInvariant().ToCharArray()) {
        $number = ($number * 26) + ([int][char]$ch - 64)
    }
    if ($number -lt 1) {
        throw "Colonne invalide : $Text"
    }
    return $number
}

function ConvertTo-CellText {
    param($Value)
    if ($null -eq $Value) {
        return ''
    }
    return ([string]$Value).Trim()
}

function Get-WorksheetByName {
    param($Workbook, [string]$Name)
    $wanted = $Name.Trim()
    foreach ($sheet in @($Workbook.Worksheets)) {
        if ([string]$sheet.Name -eq $wanted) {
            return $sheet
        }
    }
    foreach ($sheet in @($Workbook.Worksheets)) {
        if ([string]$sheet.Name.Trim().Equals($wanted, [System.StringComparison]::OrdinalIgnoreCase)) {
            return $sheet
        }
    }
    return $null
}

function Get-RangeTextList {
    param($Worksheet, [int]$Column, [int]$LastRow)
    $list = New-Object System.Collections.Generic.List[string]
    if ($LastRow -lt 1) {
        return @()
    }
    if ($LastRow -eq 1) {
        return @(ConvertTo-CellText $Worksheet.Cells.Item(1, $Column).Value2)
    }
    $data = $Worksheet.Range($Worksheet.Cells.Item(1, $Column), $Worksheet.Cells.Item($LastRow, $Column)).Value2
    for ($row = 1; $row -le $LastRow; $row++) {
        $item = $null
        if ($data -is [System.Array]) {
            $item = $data.GetValue($row, 1)
        }
        else {
            $item = $data
        }
        [void]$list.Add((ConvertTo-CellText $item))
    }
    return @($list.ToArray())
}

function Get-WorkbookFolderUrl {
    param([string]$Url)

    $source = ([string]$Url).Trim()
    $direct = ConvertTo-DirectSharePointUrl $source
    if (-not [string]::IsNullOrWhiteSpace($direct)) {
        $source = $direct
    }
    $query = $source.IndexOf('?')
    if ($query -ge 0) {
        $source = $source.Substring(0, $query)
    }
    $source = $source.TrimEnd('/', '\')
    $slash = [Math]::Max($source.LastIndexOf('/'), $source.LastIndexOf('\'))
    if ($slash -le 0) {
        return ''
    }
    return $source.Substring(0, $slash)
}

function Get-WorkbookSheetNames {
    param($Workbook)

    $names = New-Object System.Collections.Generic.List[string]
    foreach ($sheet in @($Workbook.Worksheets)) {
        $name = ([string]$sheet.Name).Trim()
        if (-not [string]::IsNullOrWhiteSpace($name)) {
            [void]$names.Add($name)
        }
    }
    return [pscustomobject]@{ Names = @($names.ToArray()) }
}

function Add-ExcelFileNames {
    param($Target, $Value, [int]$Depth = 0)

    if ($Depth -gt 5 -or $null -eq $Value -or $Value -is [ValueType]) {
        return
    }
    if ($Value -is [string]) {
        $leaf = [System.IO.Path]::GetFileName($Value.Trim())
        if ($leaf -like '*.xlsm' -and -not $Target.Contains($leaf)) {
            [void]$Target.Add($leaf)
        }
        return
    }
    foreach ($item in @($Value)) {
        if ($item -is [string] -or $item -is [Array]) {
            Add-ExcelFileNames -Target $Target -Value $item -Depth ($Depth + 1)
        }
    }
}

function Get-FolderXlsmNames {
    param($Excel, [string]$Folder)

    $folder = ([string]$Folder).Trim().TrimEnd('/', '\')
    $names = New-Object System.Collections.Generic.List[string]
    $detail = ''
    if ([string]::IsNullOrWhiteSpace($folder)) {
        return [pscustomobject]@{ Folder = ''; Names = @(); Detail = 'Dossier vide.' }
    }

    $local = ($folder -match '^[A-Za-z]:\\') -or $folder.StartsWith('\\')
    if ($local -and (Test-Path -LiteralPath $folder -PathType Container)) {
        foreach ($file in @(Get-ChildItem -LiteralPath $folder -Filter '*.xlsm' -File -ErrorAction SilentlyContinue | Sort-Object Name)) {
            if (-not $names.Contains($file.Name)) {
                [void]$names.Add($file.Name)
            }
        }
    }
    elseif ($null -ne $Excel) {
        $pattern = ($folder + '/*.xlsm').Replace('\', '/').Replace('"', '""')
        try {
            $found = $Excel.ExecuteExcel4Macro(('FILES("' + $pattern + '")'))
            Add-ExcelFileNames -Target $names -Value $found
        }
        catch {
            $detail = $_.Exception.Message
        }
    }

    $sorted = @($names.ToArray() | Sort-Object)
    return [pscustomobject]@{ Folder = $folder; Names = $sorted; Detail = $detail }
}

function Format-WorkbookProbe {
    param(
        [string]$FileName,
        $SheetNames,
        [string]$Folder,
        $XlsmNames,
        [string]$Detail
    )

    $lines = New-Object System.Collections.Generic.List[string]
    if (-not [string]::IsNullOrWhiteSpace($FileName)) {
        [void]$lines.Add('Fichier ouvert : ' + $FileName)
    }
    $sheets = @($SheetNames)
    if ($sheets.Count -eq 0) {
        [void]$lines.Add('Onglets : (aucun)')
    }
    else {
        [void]$lines.Add('Onglets : ' + ($sheets -join ', '))
    }
    [void]$lines.Add('Dossier : ' + $Folder)
    $files = @($XlsmNames)
    if ($files.Count -eq 0) {
        $note = 'Fichiers .xlsm : (aucun'
        if (-not [string]::IsNullOrWhiteSpace($Detail)) {
            $note += ' — ' + $Detail
        }
        [void]$lines.Add($note + ')')
    }
    else {
        [void]$lines.Add('Fichiers .xlsm :')
        foreach ($name in $files) {
            [void]$lines.Add('  ' + $name)
        }
    }
    return ($lines.ToArray() -join [Environment]::NewLine)
}

function Read-ExcelJobs {
    param($Jobs)

    $results = New-Object System.Collections.Generic.List[object]
    $excel = $null
    $started = $false
    $previousAlerts = $true
    try {
        try {
            $excel = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
        }
        catch {
            $excel = New-Object -ComObject Excel.Application
            $started = $true
            $excel.Visible = $false
        }
        try { $previousAlerts = $excel.DisplayAlerts } catch { $previousAlerts = $true }
        $excel.DisplayAlerts = $false
        try { $excel.AskToUpdateLinks = $false } catch { }
        try { $excel.AutomationSecurity = 3 } catch { }

        foreach ($job in @($Jobs)) {
            $workbook = $null
            try {
                $opened = $null
                $lastError = 'Ouverture impossible.'
                foreach ($candidate in @(Get-WorkbookCandidates -Url ([string]$job.Url))) {
                    try {
                        $opened = $excel.Workbooks.Open($candidate, 0, $true)
                        break
                    }
                    catch {
                        $lastError = $_.Exception.Message
                    }
                }
                if ($null -eq $opened) {
                    throw $lastError
                }
                $workbook = $opened
                $sheetInfo = Get-WorkbookSheetNames -Workbook $workbook
                $folderInfo = Get-FolderXlsmNames -Excel $excel -Folder ([string]$workbook.Path)
                if (@($folderInfo.Names).Count -eq 0) {
                    $fromUrl = Get-FolderXlsmNames -Excel $excel -Folder (Get-WorkbookFolderUrl ([string]$job.Url))
                    if (@($fromUrl.Names).Count -gt 0 -or [string]::IsNullOrWhiteSpace([string]$folderInfo.Folder)) {
                        $folderInfo = $fromUrl
                    }
                }
                $probe = Format-WorkbookProbe -FileName ([string]$workbook.Name) -SheetNames $sheetInfo.Names -Folder ([string]$folderInfo.Folder) -XlsmNames $folderInfo.Names -Detail ([string]$folderInfo.Detail)
                $sheet = Get-WorksheetByName -Workbook $workbook -Name ([string]$job.Sheet)
                if ($null -eq $sheet) {
                    throw (("Onglet introuvable : {0}." -f $job.Sheet) + [Environment]::NewLine + $probe)
                }

                $maxRow = 1
                foreach ($column in @($job.Columns)) {
                    $last = [int]$sheet.Cells.Item($sheet.Rows.Count, [int]$column).End(-4162).Row
                    if ($last -gt $maxRow) {
                        $maxRow = $last
                    }
                }
                $columns = @{}
                foreach ($column in @($job.Columns)) {
                    $columns["$column"] = @(Get-RangeTextList -Worksheet $sheet -Column ([int]$column) -LastRow $maxRow)
                }
                $orderColumn = [string]@($job.Columns)[0]
                $count = 0
                foreach ($value in @($columns[$orderColumn])) {
                    if (-not [string]::IsNullOrWhiteSpace([string]$value)) {
                        $count++
                    }
                }
                [void]$results.Add([pscustomobject]@{
                    Ok      = $true
                    Message = (("Onglet {0} : {1} valeur(s) en colonne {2}." -f $job.Sheet, $count, $orderColumn) + [Environment]::NewLine + $probe)
                    Columns = $columns
                })
            }
            catch {
                [void]$results.Add([pscustomobject]@{
                    Ok      = $false
                    Message = $_.Exception.Message
                    Columns = @{}
                })
            }
            finally {
                if ($null -ne $workbook) {
                    try { $workbook.Close($false) | Out-Null } catch { }
                    try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($workbook) } catch { }
                }
            }
        }
    }
    catch {
        while ($results.Count -lt @($Jobs).Count) {
            [void]$results.Add([pscustomobject]@{
                Ok      = $false
                Message = $_.Exception.Message
                Columns = @{}
            })
        }
    }
    finally {
        if ($null -ne $excel) {
            try { $excel.DisplayAlerts = $previousAlerts } catch { }
            if ($started) {
                try { $excel.Quit() } catch { }
            }
            try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel) } catch { }
        }
        [GC]::Collect()
    }

    return [pscustomobject]@{ Results = @($results.ToArray()) }
}

function Find-CommandeDetails {
    param(
        [string]$Order,
        [string[]]$Orders,
        [string[]]$Followers,
        [string[]]$RaBes,
        [string[]]$Assistants,
        [string[]]$LiaisonOrders,
        [string[]]$Problems,
        [string[]]$Solutions
    )

    $suiveur = ''
    $rabe = ''
    $assistant = ''
    $limit = $Orders.Count
    for ($i = 0; $i -lt $limit; $i++) {
        if ([string]::IsNullOrWhiteSpace($Orders[$i])) {
            continue
        }
        if (-not $Orders[$i].Equals($Order, [System.StringComparison]::OrdinalIgnoreCase)) {
            continue
        }
        if ($i -lt $Followers.Count) { $suiveur = [string]$Followers[$i] }
        if ($i -lt $RaBes.Count) { $rabe = [string]$RaBes[$i] }
        if ($i -lt $Assistants.Count) { $assistant = [string]$Assistants[$i] }
        break
    }

    $items = New-Object System.Collections.Generic.List[object]
    $liaisonLimit = [Math]::Min($LiaisonOrders.Count, [Math]::Min($Problems.Count, $Solutions.Count))
    for ($i = 0; $i -lt $liaisonLimit; $i++) {
        if ([string]::IsNullOrWhiteSpace($LiaisonOrders[$i])) {
            continue
        }
        if (-not $LiaisonOrders[$i].Equals($Order, [System.StringComparison]::OrdinalIgnoreCase)) {
            continue
        }
        if ([string]::IsNullOrWhiteSpace($Problems[$i]) -and [string]::IsNullOrWhiteSpace($Solutions[$i])) {
            continue
        }
        [void]$items.Add([pscustomobject]@{
            Probleme = [string]$Problems[$i]
            Solution = [string]$Solutions[$i]
        })
    }

    return [pscustomobject]@{
        Suiveur   = $suiveur
        RaBe      = $rabe
        Assistant = $assistant
        Items     = @($items.ToArray())
    }
}

function New-ExcelRunspace {
    $session = [System.Management.Automation.Runspaces.InitialSessionState]::CreateDefault()
    foreach ($name in $script:ExcelFunctionNames) {
        $command = Get-Command -Name $name -CommandType Function
        $entry = New-Object System.Management.Automation.Runspaces.SessionStateFunctionEntry($name, $command.ScriptBlock)
        [void]$session.Commands.Add($entry)
    }
    $runspace = [runspacefactory]::CreateRunspace($session)
    $runspace.ApartmentState = 'STA'
    $runspace.Open()
    return $runspace
}

function Get-ColumnValues {
    param($Result, [int]$Column)
    if ($null -eq $Result -or -not $Result.Ok) {
        return @()
    }
    $key = "$Column"
    if (-not $Result.Columns.ContainsKey($key)) {
        return @()
    }
    return @($Result.Columns[$key])
}

function New-ReadJobs {
    return @(
        [pscustomobject]@{
            Url     = $script:Url1.Text
            Sheet   = $script:Sheet1.Text
            Columns = @(
                (ConvertTo-ExcelColumnIndex $script:ColOrder1.Text),
                (ConvertTo-ExcelColumnIndex $script:ColFollower.Text),
                (ConvertTo-ExcelColumnIndex $script:ColRaBe.Text),
                (ConvertTo-ExcelColumnIndex $script:ColAssistant.Text)
            )
        }
        [pscustomobject]@{
            Url     = $script:Url2.Text
            Sheet   = $script:Sheet2.Text
            Columns = @(
                (ConvertTo-ExcelColumnIndex $script:ColOrder2.Text),
                (ConvertTo-ExcelColumnIndex $script:ColProblem.Text),
                (ConvertTo-ExcelColumnIndex $script:ColSolution.Text)
            )
        }
    )
}

function Add-Journal {
    param(
        [string]$Text,
        [System.Drawing.Color]$Color = ([System.Drawing.Color]::Black),
        $Box = $null
    )
    if ($null -eq $Box) {
        $Box = $script:Journal
    }
    $Box.SelectionStart = $Box.TextLength
    $Box.SelectionColor = $Color
    $Box.AppendText(('[{0}] {1}{2}' -f (Get-Date -Format 'HH:mm:ss'), $Text, [Environment]::NewLine))
    $Box.ScrollToCaret()
}

function Get-MaqOutputPath {
    param([string]$DocumentPath)
    $documentPath = ([string]$DocumentPath).Trim().Trim('"')
    if ([string]::IsNullOrWhiteSpace($documentPath)) {
        return ''
    }
    $directory = [System.IO.Path]::GetDirectoryName($documentPath)
    $name = [System.IO.Path]::GetFileNameWithoutExtension($documentPath)
    $extension = [System.IO.Path]::GetExtension($documentPath)
    if ([string]::IsNullOrWhiteSpace($extension)) {
        $extension = '.pptx'
    }
    if ([string]::IsNullOrWhiteSpace($directory)) {
        return ($name + '_sortie' + $extension)
    }
    return (Join-Path $directory ($name + '_sortie' + $extension))
}

function Read-MaqSlideXml {
    param(
        [string]$Path,
        [string]$EntryName = 'ppt/slides/slide1.xml'
    )
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $entry = $zip.GetEntry($EntryName)
        if ($null -eq $entry) {
            throw "Première page introuvable dans $Path"
        }
        $reader = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
        try { return $reader.ReadToEnd() }
        finally { $reader.Dispose() }
    }
    finally {
        $zip.Dispose()
    }
}

function Get-MaqSlideDocument {
    param([string]$Xml)
    $document = New-Object System.Xml.XmlDocument
    $document.PreserveWhitespace = $true
    $document.LoadXml($Xml)
    $ns = New-Object System.Xml.XmlNamespaceManager($document.NameTable)
    $ns.AddNamespace('a', 'http://schemas.openxmlformats.org/drawingml/2006/main')
    $ns.AddNamespace('p', 'http://schemas.openxmlformats.org/presentationml/2006/main')
    $ns.AddNamespace('r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
    return [pscustomobject]@{ Document = $document; Ns = $ns }
}

function Get-MaqShapeBox {
    param($Shape, $Ns)
    $off = $Shape.SelectSingleNode('p:spPr/a:xfrm/a:off', $Ns)
    $ext = $Shape.SelectSingleNode('p:spPr/a:xfrm/a:ext', $Ns)
    if ($null -eq $off -or $null -eq $ext) {
        return $null
    }
    return [pscustomobject]@{
        X  = [int64]$off.GetAttribute('x')
        Y  = [int64]$off.GetAttribute('y')
        Cx = [int64]$ext.GetAttribute('cx')
        Cy = [int64]$ext.GetAttribute('cy')
    }
}

function Test-MaqSameZone {
    param(
        $Left,
        $Right,
        [int64]$ToleranceX = 180000,
        [int64]$ToleranceY = 180000,
        [int64]$ToleranceCx = 180000,
        [int64]$ToleranceCy = 180000
    )
    if ($null -eq $Left -or $null -eq $Right) {
        return $false
    }
    return ([Math]::Abs($Left.X - $Right.X) -le $ToleranceX -and [Math]::Abs($Left.Y - $Right.Y) -le $ToleranceY -and [Math]::Abs($Left.Cx - $Right.Cx) -le $ToleranceCx -and [Math]::Abs($Left.Cy - $Right.Cy) -le $ToleranceCy)
}

function Get-MaqPackageEntries {
    param(
        [string]$Path,
        [string]$Pattern
    )
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $names = New-Object System.Collections.Generic.List[string]
        foreach ($entry in $zip.Entries) {
            if ($entry.FullName -match $Pattern) {
                [void]$names.Add($entry.FullName)
            }
        }
        Write-Output -NoEnumerate $names
    }
    finally {
        $zip.Dispose()
    }
}

function Find-MaqTitledShape {
    param($Document, $Ns, [string]$Title)
    # Repere par le nom de l'element (volet Selection de PowerPoint), puis par le titre (texte de remplacement) a defaut.
    foreach ($attributeName in @('name', 'title')) {
        foreach ($path in @('//p:sp', '//p:pic', '//p:cxnSp', '//p:grpSp')) {
            $shapes = $Document.SelectNodes($path, $Ns)
            if ($null -eq $shapes) { continue }
            foreach ($shape in $shapes) {
                $mark = $null
                foreach ($relative in @('p:nvSpPr/p:cNvPr', 'p:nvPicPr/p:cNvPr', 'p:nvCxnSpPr/p:cNvPr', 'p:nvGrpSpPr/p:cNvPr')) {
                    $mark = $shape.SelectSingleNode($relative, $Ns)
                    if ($null -ne $mark) { break }
                }
                if ($null -ne $mark -and $mark.GetAttribute($attributeName) -eq $Title) {
                    return $shape
                }
            }
        }
    }
    return $null
}

function Set-MaqShapeId {
    param($Shape, $Ns, [string]$Id)
    foreach ($relative in @('p:nvSpPr/p:cNvPr', 'p:nvPicPr/p:cNvPr', 'p:nvCxnSpPr/p:cNvPr', 'p:nvGrpSpPr/p:cNvPr')) {
        $mark = $Shape.SelectSingleNode($relative, $Ns)
        if ($null -ne $mark) {
            $mark.SetAttribute('id', $Id)
            return
        }
    }
}

function Get-MaqNextShapeId {
    param($Document, $Ns)
    $next = 1
    $marks = $Document.SelectNodes('//p:cNvPr', $Ns)
    if ($null -eq $marks) { return $next }
    foreach ($mark in $marks) {
        $id = 0
        if ([int]::TryParse($mark.GetAttribute('id'), [ref]$id) -and $id -ge $next) {
            $next = $id + 1
        }
    }
    return $next
}

function ConvertTo-MaqXmlText {
    param($Document)
    $xml = $Document.OuterXml
    if (-not $xml.StartsWith('<?xml')) {
        $xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + $xml
    }
    return $xml
}

function Write-MaqZipText {
    param($Zip, [string]$EntryName, [string]$Xml)
    $entry = $Zip.GetEntry($EntryName)
    if ($null -eq $entry) {
        throw "Entrée absente du fichier : $EntryName"
    }
    $entry.Delete()
    $created = $Zip.CreateEntry($EntryName)
    $stream = $created.Open()
    try {
        $bytes = (New-Object System.Text.UTF8Encoding $false).GetBytes($Xml)
        $stream.Write($bytes, 0, $bytes.Length)
    }
    finally {
        $stream.Dispose()
    }
}

function Find-MaqZoneShape {
    param(
        $Document,
        $Ns,
        $Box,
        [int64]$ToleranceX = 180000,
        [int64]$ToleranceY = 180000,
        [int64]$ToleranceCx = 180000,
        [int64]$ToleranceCy = 180000
    )
    $best = $null
    $bestScore = [int64]::MaxValue
    $shapes = $Document.SelectNodes('//p:sp', $Ns)
    if ($null -eq $shapes) { return $null }
    foreach ($shape in $shapes) {
        $candidate = Get-MaqShapeBox -Shape $shape -Ns $Ns
        if (-not (Test-MaqSameZone -Left $Box -Right $candidate -ToleranceX $ToleranceX -ToleranceY $ToleranceY -ToleranceCx $ToleranceCx -ToleranceCy $ToleranceCy)) { continue }
        $score = [Math]::Abs($Box.X - $candidate.X) + [Math]::Abs($Box.Y - $candidate.Y) + [Math]::Abs($Box.Cx - $candidate.Cx) + [Math]::Abs($Box.Cy - $candidate.Cy)
        if ($score -lt $bestScore) {
            $best = $shape
            $bestScore = $score
        }
    }
    return $best
}

function Get-MaqMasterTitledShape {
    param(
        [string]$TemplatePath,
        [string]$Title
    )
    $masters = Get-MaqPackageEntries -Path $TemplatePath -Pattern '^ppt/slideMasters/slideMaster\d+\.xml$'
    foreach ($entryName in $masters) {
        $master = Get-MaqSlideDocument -Xml (Read-MaqSlideXml -Path $TemplatePath -EntryName $entryName)
        $shape = Find-MaqTitledShape -Document $master.Document -Ns $master.Ns -Title $Title
        if ($null -ne $shape) {
            return [pscustomobject]@{ Shape = $shape; Ns = $master.Ns }
        }
    }
    return $null
}

function Add-MaqMasterPageShape {
    param(
        [Parameter(Mandatory = $true)][string]$TemplatePath,
        [Parameter(Mandatory = $true)][string]$OutputPath
    )
    $pageShape = Get-MaqMasterTitledShape -TemplatePath $TemplatePath -Title 'Page'
    if ($null -eq $pageShape) {
        throw "Zone 'Page' introuvable dans le masque de Maquette_GX."
    }
    $replacements = New-Object System.Collections.Generic.List[object]
    foreach ($title in @('Titre', 'Redacteur')) {
        $source = Get-MaqMasterTitledShape -TemplatePath $TemplatePath -Title $title
        if ($null -eq $source) {
            throw "Zone '$title' introuvable dans le masque de Maquette_GX."
        }
        $box = Get-MaqShapeBox -Shape $source.Shape -Ns $source.Ns
        if ($null -eq $box) {
            throw "Zone '$title' sans emplacement dans le masque de Maquette_GX."
        }
        $toleranceX = [int64]72000
        $toleranceY = [int64]72000
        $toleranceCx = [int64]180000
        if ($title -eq 'Titre') {
            $toleranceX = [int64]360000
            $toleranceY = [int64]108000
            $toleranceCx = [int64]720000
        }
        [void]$replacements.Add([pscustomobject]@{ Title = $title; Source = $source; Box = $box; ToleranceX = $toleranceX; ToleranceY = $toleranceY; ToleranceCx = $toleranceCx })
    }
    $pageAdded = 0
    $pagePresent = 0
    $replaced = 0
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::Open($OutputPath, [System.IO.Compression.ZipArchiveMode]::Update)
    try {
        $destMasters = New-Object System.Collections.Generic.List[string]
        foreach ($entry in $zip.Entries) {
            if ($entry.FullName -match '^ppt/slideMasters/slideMaster\d+\.xml$') {
                [void]$destMasters.Add($entry.FullName)
            }
        }
        if ($destMasters.Count -eq 0) {
            throw 'Masque de diapositive introuvable dans Doc_PP.'
        }
        foreach ($entryName in $destMasters) {
            $entry = $zip.GetEntry($entryName)
            $reader = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
            try { $xml = $reader.ReadToEnd() }
            finally { $reader.Dispose() }
            $dest = Get-MaqSlideDocument -Xml $xml
            foreach ($item in $replacements) {
                $target = Find-MaqZoneShape -Document $dest.Document -Ns $dest.Ns -Box $item.Box -ToleranceX $item.ToleranceX -ToleranceY $item.ToleranceY -ToleranceCx $item.ToleranceCx
                if ($null -eq $target) {
                    $mmX = $item.ToleranceX / 36000
                    $mmY = $item.ToleranceY / 36000
                    $mmCx = $item.ToleranceCx / 36000
                    throw "Aucune zone du masque de Doc_PP ne correspond à '$($item.Title)' (écart admis : $mmX mm en X, $mmY mm en Y, $mmCx mm en largeur)."
                }
                $targetId = ''
                $targetMark = $target.SelectSingleNode('p:nvSpPr/p:cNvPr', $dest.Ns)
                if ($null -ne $targetMark) {
                    $targetId = $targetMark.GetAttribute('id')
                }
                $importedZone = $dest.Document.ImportNode($item.Source.Shape, $true)
                if (-not [string]::IsNullOrWhiteSpace($targetId)) {
                    Set-MaqShapeId -Shape $importedZone -Ns $dest.Ns -Id $targetId
                }
                [void]$target.ParentNode.ReplaceChild($importedZone, $target)
                $replaced++
            }
            if ($null -ne (Find-MaqTitledShape -Document $dest.Document -Ns $dest.Ns -Title 'Page')) {
                $pagePresent++
            }
            else {
                $imported = $dest.Document.ImportNode($pageShape.Shape, $true)
                Set-MaqShapeId -Shape $imported -Ns $dest.Ns -Id ([string](Get-MaqNextShapeId -Document $dest.Document -Ns $dest.Ns))
                $tree = $dest.Document.SelectSingleNode('/p:sldMaster/p:cSld/p:spTree', $dest.Ns)
                if ($null -eq $tree) {
                    throw 'Arborescence du masque introuvable.'
                }
                $ext = $null
                foreach ($child in @($tree.ChildNodes)) {
                    if ($child.LocalName -eq 'extLst') { $ext = $child }
                }
                if ($null -ne $ext) {
                    [void]$tree.InsertBefore($imported, $ext)
                }
                else {
                    [void]$tree.AppendChild($imported)
                }
                $pageAdded++
            }
            Write-MaqZipText -Zip $zip -EntryName $entryName -Xml (ConvertTo-MaqXmlText $dest.Document)
        }
    }
    finally {
        $zip.Dispose()
    }
    return [pscustomobject]@{ Added = $pageAdded; Present = $pagePresent; Replaced = $replaced }
}

function Export-MaqTitleShape {
    param(
        [Parameter(Mandatory = $true)][string]$TemplatePath,
        [Parameter(Mandatory = $true)][string]$DocumentPath,
        [Parameter(Mandatory = $true)][string]$OutputPath,
        [string]$Title = 'Titre_pr'
    )
    if (-not (Test-Path -LiteralPath $TemplatePath -PathType Leaf)) {
        throw "Maquette_GX introuvable : $TemplatePath"
    }
    if (-not (Test-Path -LiteralPath $DocumentPath -PathType Leaf)) {
        throw "Doc_PP introuvable : $DocumentPath"
    }
    if ([string]::IsNullOrWhiteSpace($OutputPath)) {
        throw 'Indiquez le fichier de sortie.'
    }
    $sourceFull = [System.IO.Path]::GetFullPath($DocumentPath)
    $outputFull = [System.IO.Path]::GetFullPath($OutputPath)
    if ($sourceFull.Equals($outputFull, [System.StringComparison]::OrdinalIgnoreCase)) {
        throw 'Le fichier de sortie doit être différent de Doc_PP.'
    }
    $templateSlide = Get-MaqSlideDocument -Xml (Read-MaqSlideXml -Path $TemplatePath)
    $sourceShape = Find-MaqTitledShape -Document $templateSlide.Document -Ns $templateSlide.Ns -Title $Title
    $sourceBox = $null
    if ($null -ne $sourceShape) {
        $sourceBox = Get-MaqShapeBox -Shape $sourceShape -Ns $templateSlide.Ns
    }
    if ($null -eq $sourceShape -or $null -eq $sourceBox) {
        throw "Zone de texte '$Title' introuvable sur la première page de Maquette_GX."
    }
    $documentSlide = Get-MaqSlideDocument -Xml (Read-MaqSlideXml -Path $DocumentPath)
    $targetShape = $null
    foreach ($shape in @($documentSlide.Document.SelectNodes('//p:sp', $documentSlide.Ns))) {
        $box = Get-MaqShapeBox -Shape $shape -Ns $documentSlide.Ns
        if (Test-MaqSameZone -Left $sourceBox -Right $box) {
            $targetShape = $shape
            break
        }
    }
    if ($null -eq $targetShape) {
        throw "Aucune zone de texte de Doc_PP ne correspond à '$Title' (écart admis : 5 mm)."
    }
    $targetMark = $targetShape.SelectSingleNode('p:nvSpPr/p:cNvPr', $documentSlide.Ns)
    $targetId = ''
    if ($null -ne $targetMark) {
        $targetId = $targetMark.GetAttribute('id')
    }
    $imported = $documentSlide.Document.ImportNode($sourceShape, $true)
    if (-not [string]::IsNullOrWhiteSpace($targetId)) {
        $importedMark = $imported.SelectSingleNode('p:nvSpPr/p:cNvPr', $documentSlide.Ns)
        if ($null -ne $importedMark) {
            $importedMark.SetAttribute('id', $targetId)
        }
    }
    [void]$targetShape.ParentNode.ReplaceChild($imported, $targetShape)
    $xml = $documentSlide.Document.OuterXml
    if (-not $xml.StartsWith('<?xml')) {
        $xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + $xml
    }
    $directory = [System.IO.Path]::GetDirectoryName($outputFull)
    if (-not [string]::IsNullOrWhiteSpace($directory) -and -not (Test-Path -LiteralPath $directory)) {
        New-Item -ItemType Directory -Path $directory -Force | Out-Null
    }
    Copy-Item -LiteralPath $sourceFull -Destination $outputFull -Force
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::Open($outputFull, [System.IO.Compression.ZipArchiveMode]::Update)
    try {
        $entryName = 'ppt/slides/slide1.xml'
        $entry = $zip.GetEntry($entryName)
        if ($null -eq $entry) {
            throw 'Première page absente du fichier de sortie.'
        }
        Write-MaqZipText -Zip $zip -EntryName $entryName -Xml $xml
    }
    finally {
        $zip.Dispose()
    }
    $page = Add-MaqMasterPageShape -TemplatePath $TemplatePath -OutputPath $outputFull
    return [pscustomobject]@{
        Path        = $outputFull
        PageAdded   = $page.Added
        PagePresent = $page.Present
        Replaced    = $page.Replaced
    }
}

function Start-MaqGxExport {
    $template = $script:MaqTemplateBox.Text.Trim().Trim('"')
    $document = $script:MaqDocBox.Text.Trim().Trim('"')
    $output = $script:MaqOutputBox.Text.Trim().Trim('"')
    if ([string]::IsNullOrWhiteSpace($output)) {
        $output = Get-MaqOutputPath $document
        $script:MaqOutputBox.Text = $output
    }
    try {
        Add-Journal -Text 'Remplacement de la zone Titre_pr...' -Color ([System.Drawing.Color]::DarkGreen) -Box $script:MaqJournal
        $written = Export-MaqTitleShape -TemplatePath $template -DocumentPath $document -OutputPath $output
        if ($written.PageAdded -gt 0) {
            Add-Journal -Text 'Zone Page ajoutée au masque.' -Color ([System.Drawing.Color]::DarkGreen) -Box $script:MaqJournal
        }
        else {
            Add-Journal -Text 'Zone Page déjà présente sur le masque.' -Color ([System.Drawing.Color]::DarkBlue) -Box $script:MaqJournal
        }
        Add-Journal -Text 'Zones Titre et Redacteur remplacées sur le masque.' -Color ([System.Drawing.Color]::DarkGreen) -Box $script:MaqJournal
        Add-Journal -Text "Fichier écrit : $($written.Path)" -Color ([System.Drawing.Color]::DarkGreen) -Box $script:MaqJournal
    }
    catch {
        Add-Journal -Text $_.Exception.Message -Color ([System.Drawing.Color]::DarkRed) -Box $script:MaqJournal
    }
}

function Start-BeRecovery {
    $box = $script:BeJournal
    $script:BeList.Items.Clear()
    $script:BeFileBox.Text = ''
    $path = $script:BeFolderBox.Text.Trim().Trim('"')
    $ft = @(Get-BeFtList -Text $script:BeFtBox.Text)
    if ([string]::IsNullOrWhiteSpace($path)) {
        [System.Windows.Forms.MessageBox]::Show("Indiquez le dossier de l'affaire.", 'Application de test', 'OK', 'Information') | Out-Null
        return
    }
    if ($ft.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show('Indiquez au moins un numéro de FT.', 'Application de test', 'OK', 'Information') | Out-Null
        return
    }
    $script:BeRunButton.Enabled = $false
    $script:BeTab.UseWaitCursor = $true
    [System.Windows.Forms.Application]::DoEvents()
    $total = [System.Diagnostics.Stopwatch]::StartNew()
    try {
        $file = $null
        if (Test-Path -LiteralPath $path -PathType Leaf) {
            $file = Get-Item -LiteralPath $path
        }
        elseif (Test-Path -LiteralPath $path -PathType Container) {
            $order = Get-BeOrderFromPath $path
            if ($order -eq '') {
                throw "Aucun n° de commande (ex. 202501643SA) dans le chemin : $path"
            }
            Add-Journal -Text ("Commande du chemin : {0}" -f $order) -Box $box
            $found = Find-BeWorkbook -Folder $path -Order $order
            if ($null -eq $found.File) {
                $names = ''
                if (@($found.Found).Count -gt 0) { $names = ' Fichiers .xlsm du dossier : ' + (@($found.Found) -join ', ') }
                throw ("Aucun fichier .xlsm contenant {0} dans son nom dans ce dossier (sous-dossiers non parcourus) : aucun traitement.{1}" -f $order, $names)
            }
            $file = $found.File
            if ($found.Candidates -gt 1) {
                Add-Journal -Text ("{0} fichiers correspondent : le plus récent est retenu." -f $found.Candidates) -Box $box
            }
        }
        else {
            throw "Dossier introuvable : $path"
        }
        $script:BeFileBox.Text = $file.FullName
        Add-Journal -Text ("Fichier : {0} (modifié le {1:dd/MM/yyyy HH:mm})" -f $file.Name, $file.LastWriteTime) -Box $box

        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        $sheet = Read-XlsxSheetCells -Path $file.FullName -SheetName 'Synthèse'
        Add-Journal -Text ("Onglet Synthèse lu en mémoire : {0} cellule(s), {1} ligne(s) ({2:N1} s, sans Excel)." -f $sheet.Cells.Count, $sheet.MaxRow, $watch.Elapsed.TotalSeconds) -Box $box
        $layout = Find-BeSyntheseLayout -Cells $sheet.Cells -MaxRow $sheet.MaxRow -MaxColumn $sheet.MaxColumn
        foreach ($note in $layout.Notes) {
            $noteColor = [System.Drawing.Color]::DarkGreen
            if ($note.Warning) { $noteColor = [System.Drawing.Color]::DarkOrange }
            Add-Journal -Text $note.Text -Color $noteColor -Box $box
        }
        $result = Get-BeSynthesePlans -Cells $sheet.Cells -LastRow $sheet.MaxRow -Ft $ft -HeaderRow $layout.HeaderRow -FirstRow $layout.FirstRow -FirstOrderColumn $layout.FirstOrderColumn

        $orderText = @($result.Orders | ForEach-Object { '{0} ({1})' -f $_.Name, (ConvertTo-BeColumnLetter $_.Column) }) -join ', '
        Add-Journal -Text ("{0} CT ; commandes : {1} ; plans en colonne {2}." -f $result.CtCount, $orderText, (ConvertTo-BeColumnLetter $result.PlanColumn)) -Box $box
        $script:BeList.BeginUpdate()
        try {
            foreach ($item in $result.Rows) {
                $row = New-Object System.Windows.Forms.ListViewItem([string]$item.Ft)
                [void]$row.SubItems.Add([string]$item.Commande)
                [void]$row.SubItems.Add([string]$item.Caractere)
                [void]$row.SubItems.Add([string]$item.Plan)
                [void]$script:BeList.Items.Add($row)
            }
        }
        finally { $script:BeList.EndUpdate() }
        foreach ($stat in $result.FtStats) {
            $color = [System.Drawing.Color]::DarkGreen
            if ($stat.Plans -eq 0) { $color = [System.Drawing.Color]::DarkOrange }
            Add-Journal -Text ("FT {0} : {1} ligne(s) dans le tableau, {2} plan(s) retenu(s)." -f $stat.Ft, $stat.Lignes, $stat.Plans) -Color $color -Box $box
        }
        if ($result.FtStats.Count -gt 1) {
            Add-Journal -Text ("Total : {0} FT, {1} plan(s)." -f $result.FtStats.Count, $result.Rows.Count) -Color ([System.Drawing.Color]::DarkGreen) -Box $box
        }
    }
    catch {
        Add-Journal -Text $_.Exception.Message -Color ([System.Drawing.Color]::DarkRed) -Box $box
    }
    finally {
        $total.Stop()
        Add-Journal -Text ("Temps de traitement : {0:N2} s" -f $total.Elapsed.TotalSeconds) -Color ([System.Drawing.Color]::DarkBlue) -Box $box
        $script:BeTab.UseWaitCursor = $false
        $script:BeRunButton.Enabled = $true
    }
}

function Show-OrderResult {
    $order = $script:OrderBox.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($order)) {
        [System.Windows.Forms.MessageBox]::Show('Indiquez un numéro de commande.', 'Application de test', 'OK', 'Information') | Out-Null
        return
    }
    if ($null -eq $script:File1 -or $null -eq $script:File2 -or -not $script:File1.Ok -or -not $script:File2.Ok) {
        Add-Journal -Text 'Lecture incomplète : corrigez les adresses ou les onglets, puis relancez.' -Color ([System.Drawing.Color]::DarkRed)
        return
    }

    $details = Find-CommandeDetails -Order $order `
        -Orders (Get-ColumnValues $script:File1 (ConvertTo-ExcelColumnIndex $script:ColOrder1.Text)) `
        -Followers (Get-ColumnValues $script:File1 (ConvertTo-ExcelColumnIndex $script:ColFollower.Text)) `
        -RaBes (Get-ColumnValues $script:File1 (ConvertTo-ExcelColumnIndex $script:ColRaBe.Text)) `
        -Assistants (Get-ColumnValues $script:File1 (ConvertTo-ExcelColumnIndex $script:ColAssistant.Text)) `
        -LiaisonOrders (Get-ColumnValues $script:File2 (ConvertTo-ExcelColumnIndex $script:ColOrder2.Text)) `
        -Problems (Get-ColumnValues $script:File2 (ConvertTo-ExcelColumnIndex $script:ColProblem.Text)) `
        -Solutions (Get-ColumnValues $script:File2 (ConvertTo-ExcelColumnIndex $script:ColSolution.Text))

    $script:FollowerBox.Text = $details.Suiveur
    $script:RaBeBox.Text = $details.RaBe
    $script:AssistantBox.Text = $details.Assistant
    $script:DemandList.Items.Clear()
    foreach ($item in @($details.Items)) {
        $row = New-Object System.Windows.Forms.ListViewItem([string]$item.Probleme)
        [void]$row.SubItems.Add([string]$item.Solution)
        [void]$script:DemandList.Items.Add($row)
    }
    if ([string]::IsNullOrWhiteSpace($details.Suiveur)) {
        Add-Journal -Text ("Aucun suiveur pour {0}." -f $order)
    }
    else {
        Add-Journal -Text ("Suiveur de {0} : {1} — RA BE : {2} — Assistant BE : {3}" -f $order, $details.Suiveur, $details.RaBe, $details.Assistant) -Color ([System.Drawing.Color]::DarkGreen)
    }
    Add-Journal -Text ("{0} demande(s) pour {1}." -f @($details.Items).Count, $order)
}

function Start-ExcelRead {
    param([switch]$LookupAfter)
    if ($script:ReadBusy) {
        return
    }
    try {
        $jobs = @(New-ReadJobs)
    }
    catch {
        Add-Journal -Text $_.Exception.Message -Color ([System.Drawing.Color]::DarkRed)
        return
    }

    $script:ReadBusy = $true
    $script:LookupAfter = [bool]$LookupAfter
    $script:FetchButton.Enabled = $false
    $script:ReadStarted = Get-Date
    Add-Journal -Text 'Ouverture des classeurs...'
    $runspace = New-ExcelRunspace
    $powershell = [powershell]::Create()
    $powershell.Runspace = $runspace
    [void]$powershell.AddCommand('Read-ExcelJobs').AddParameter('Jobs', $jobs)
    $script:ReadRunspace = $runspace
    $script:ReadPs = $powershell
    $script:ReadHandle = $powershell.BeginInvoke()
    $script:PollTimer.Start()
}

function Stop-ExcelRead {
    $script:PollTimer.Stop()
    if ($null -ne $script:ReadPs) {
        try { $script:ReadPs.Stop() } catch { }
        try { $script:ReadPs.Dispose() } catch { }
    }
    if ($null -ne $script:ReadRunspace) {
        try { $script:ReadRunspace.Close() } catch { }
        try { $script:ReadRunspace.Dispose() } catch { }
    }
    $script:ReadPs = $null
    $script:ReadRunspace = $null
    $script:ReadHandle = $null
    $script:ReadBusy = $false
    if ($null -ne $script:FetchButton) {
        $script:FetchButton.Enabled = $true
    }
}

function Complete-ExcelRead {
    $script:PollTimer.Stop()
    $package = $null
    $failure = $null
    try {
        if ($script:ReadPs.Streams.Error.Count -gt 0) {
            $failure = [string]$script:ReadPs.Streams.Error[0].Exception.Message
        }
        $returned = @($script:ReadPs.EndInvoke($script:ReadHandle))
        if ($returned.Count -gt 0) {
            $package = $returned[0]
        }
    }
    catch {
        $failure = $_.Exception.Message
    }
    finally {
        try { $script:ReadPs.Dispose() } catch { }
        try { $script:ReadRunspace.Close() } catch { }
        try { $script:ReadRunspace.Dispose() } catch { }
        $script:ReadPs = $null
        $script:ReadRunspace = $null
        $script:ReadHandle = $null
        $script:ReadBusy = $false
        $script:FetchButton.Enabled = $true
    }

    if (-not [string]::IsNullOrWhiteSpace($failure)) {
        Add-Journal -Text $failure -Color ([System.Drawing.Color]::DarkRed)
    }
    $results = @()
    if ($null -ne $package -and $null -ne $package.Results) {
        $results = @($package.Results)
    }
    $script:File1 = $null
    $script:File2 = $null
    if ($results.Count -gt 0) { $script:File1 = $results[0] }
    if ($results.Count -gt 1) { $script:File2 = $results[1] }
    foreach ($pair in @(
        @{ Title = 'Fichier 1'; Result = $script:File1 },
        @{ Title = 'Fichier 2'; Result = $script:File2 }
    )) {
        if ($null -eq $pair.Result) {
            Add-Journal -Text ($pair.Title + ' : pas de résultat.') -Color ([System.Drawing.Color]::DarkRed)
            continue
        }
        $color = [System.Drawing.Color]::DarkGreen
        if (-not $pair.Result.Ok) {
            $color = [System.Drawing.Color]::DarkRed
        }
        Add-Journal -Text ($pair.Title + ' : ' + [string]$pair.Result.Message) -Color $color
    }
    if ($script:LookupAfter) {
        Show-OrderResult
    }
}

function Update-ExcelRead {
    if (-not $script:ReadBusy -or $null -eq $script:ReadHandle) {
        return
    }
    if (((Get-Date) - $script:ReadStarted).TotalSeconds -gt 120) {
        Add-Journal -Text "Délai dépassé (120 s) pendant l'ouverture Excel." -Color ([System.Drawing.Color]::DarkRed)
        Stop-ExcelRead
        return
    }
    if ($script:ReadHandle.IsCompleted) {
        Complete-ExcelRead
    }
}

function New-BeTestWorkbook {
    # Classeur de test minimal (zip OpenXML) : onglet "Autre" et, si demandé, onglet "Synthèse".
    param([string]$Path, [bool]$WithSynthese)
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $main = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
    $sheets = '<sheet name="Autre" sheetId="1" r:id="rId1"/>'
    $rels = '<Relationship Id="rId1" Target="worksheets/sheet1.xml"/>'
    $entries = New-Object System.Collections.Generic.List[object]
    [void]$entries.Add(@('xl/worksheets/sheet1.xml', "<worksheet $main><sheetData><row r=`"1`"><c r=`"A1`" t=`"inlineStr`"><is><t>rien</t></is></c></row></sheetData></worksheet>"))
    if ($WithSynthese) {
        $sheets += '<sheet name="Synthèse" sheetId="2" r:id="rId2"/>'
        $rels += '<Relationship Id="rId2" Target="/xl/worksheets/sheet2.xml"/>'
        $strings = @('CT1', 'CT2', 'X', 'x', 'P1 / P2', 'P3 P1', 'P9', 'P5', '202501643SA', '202501644SA', 'Plans', 'VARIANTE')
        $sst = ($strings | ForEach-Object { "<si><t>$_</t></si>" }) -join ''
        [void]$entries.Add(@('xl/sharedStrings.xml', "<sst $main>$sst</sst>"))
        $rowsXml = '<row r="7"><c r="T7" t="s"><v>8</v></c><c r="U7" t="s"><v>9</v></c><c r="V7" t="s"><v>10</v></c></row>' +
            '<row r="8"><c r="A8" t="s"><v>11</v></c></row>' +
            '<row r="9"><c r="A9" t="s"><v>0</v></c><c r="Q9"><v>740110</v></c><c r="T9" t="s"><v>2</v></c><c r="V9" t="s"><v>4</v></c></row>' +
            '<row r="10"><c r="Q10"><v>740110</v></c><c r="V10" t="inlineStr"><is><r><t>P3 </t></r><r><t>P1</t></r></is></c></row>' +
            '<row r="11"><c r="A11" t="s"><v>1</v></c><c r="Q11"><v>740111</v></c><c r="U11" t="s"><v>3</v></c><c r="V11" t="s"><v>6</v></c></row>' +
            '<row r="12"><c r="Q12"><v>740110</v></c><c r="V12" t="s"><v>7</v></c></row>'
        [void]$entries.Add(@('xl/worksheets/sheet2.xml', "<worksheet $main><sheetData>$rowsXml</sheetData></worksheet>"))
    }
    $relNs = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
    [void]$entries.Add(@('xl/workbook.xml', "<workbook $main $relNs><sheets>$sheets</sheets></workbook>"))
    [void]$entries.Add(@('xl/_rels/workbook.xml.rels', "<Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`">$rels</Relationships>"))
    $zip = [System.IO.Compression.ZipFile]::Open($Path, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($pair in $entries) {
            $entry = $zip.CreateEntry([string]$pair[0])
            $writer = New-Object System.IO.StreamWriter($entry.Open(), (New-Object System.Text.UTF8Encoding $false))
            try { $writer.Write([string]$pair[1]) } finally { $writer.Dispose() }
        }
    }
    finally { $zip.Dispose() }
}


function Get-DriveOAuthPath {
    return (Join-Path (Join-Path $script:NonoRoot '_DATA') 'google_drive_oauth.json')
}

function Get-DriveJsonText {
    param($Object, [string]$Name)
    if ($null -eq $Object) {
        return ''
    }
    $property = $Object.PSObject.Properties[$Name]
    if ($null -eq $property -or $null -eq $property.Value) {
        return ''
    }
    return ([string]$property.Value).Trim()
}

function Get-DriveOAuthStatus {
    param([string]$LiteralPath = '')
    if ([string]::IsNullOrWhiteSpace($LiteralPath)) {
        $LiteralPath = Get-DriveOAuthPath
    }
    if (-not (Test-Path -LiteralPath $LiteralPath -PathType Leaf)) {
        return [pscustomobject]@{
            Ok           = $false
            Mode         = ''
            Path         = $LiteralPath
            Message      = ("Dépôt Drive impossible : un lien de partage ne permet pas d'écrire dans le dossier. Fichier d'identifiants OAuth absent : {0}. Ce fichier local doit contenir access_token, ou bien client_id, client_secret et refresh_token. Aucun envoi n'a été fait." -f $LiteralPath)
            AccessToken  = ''
            ClientId     = ''
            ClientSecret = ''
            RefreshToken = ''
        }
    }
    try {
        $json = [System.IO.File]::ReadAllText($LiteralPath) | ConvertFrom-Json
    }
    catch {
        return [pscustomobject]@{
            Ok           = $false
            Mode         = ''
            Path         = $LiteralPath
            Message      = ("Dépôt Drive impossible : le fichier d'identifiants est illisible ({0}). Aucun envoi n'a été fait." -f $LiteralPath)
            AccessToken  = ''
            ClientId     = ''
            ClientSecret = ''
            RefreshToken = ''
        }
    }
    $access = Get-DriveJsonText -Object $json -Name 'access_token'
    $clientId = Get-DriveJsonText -Object $json -Name 'client_id'
    $clientSecret = Get-DriveJsonText -Object $json -Name 'client_secret'
    $refresh = Get-DriveJsonText -Object $json -Name 'refresh_token'
    if (-not [string]::IsNullOrWhiteSpace($clientId) -and -not [string]::IsNullOrWhiteSpace($clientSecret) -and -not [string]::IsNullOrWhiteSpace($refresh)) {
        return [pscustomobject]@{
            Ok           = $true
            Mode         = 'refresh'
            Path         = $LiteralPath
            Message      = ''
            AccessToken  = ''
            ClientId     = $clientId
            ClientSecret = $clientSecret
            RefreshToken = $refresh
        }
    }
    if (-not [string]::IsNullOrWhiteSpace($access)) {
        return [pscustomobject]@{
            Ok           = $true
            Mode         = 'access'
            Path         = $LiteralPath
            Message      = ''
            AccessToken  = $access
            ClientId     = ''
            ClientSecret = ''
            RefreshToken = ''
        }
    }
    $missing = New-Object System.Collections.Generic.List[string]
    if ([string]::IsNullOrWhiteSpace($clientId)) { [void]$missing.Add('client_id') }
    if ([string]::IsNullOrWhiteSpace($clientSecret)) { [void]$missing.Add('client_secret') }
    if ([string]::IsNullOrWhiteSpace($refresh)) { [void]$missing.Add('refresh_token') }
    return [pscustomobject]@{
        Ok           = $false
        Mode         = ''
        Path         = $LiteralPath
        Message      = ("Dépôt Drive impossible : le fichier {0} ne contient pas d'identifiants utilisables. Il manque access_token, ou bien : {1}. Aucun envoi n'a été fait." -f $LiteralPath, ($missing -join ', '))
        AccessToken  = ''
        ClientId     = ''
        ClientSecret = ''
        RefreshToken = ''
    }
}

function Get-DriveAccessToken {
    param($Status)
    if ($Status.Mode -eq 'access') {
        return [pscustomobject]@{ Ok = $true; Token = [string]$Status.AccessToken; Message = '' }
    }
    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        $body = 'client_id={0}&client_secret={1}&refresh_token={2}&grant_type=refresh_token' -f `
            [Uri]::EscapeDataString([string]$Status.ClientId), `
            [Uri]::EscapeDataString([string]$Status.ClientSecret), `
            [Uri]::EscapeDataString([string]$Status.RefreshToken)
        $response = Invoke-RestMethod -Method Post -Uri 'https://oauth2.googleapis.com/token' -ContentType 'application/x-www-form-urlencoded' -Body $body
        $token = [string]$response.access_token
        if ([string]::IsNullOrWhiteSpace($token)) {
            return [pscustomobject]@{ Ok = $false; Token = ''; Message = "Dépôt Drive impossible : le renouvellement OAuth n'a pas renvoyé de jeton d'accès. Aucun envoi n'a été fait." }
        }
        return [pscustomobject]@{ Ok = $true; Token = $token; Message = '' }
    }
    catch {
        return [pscustomobject]@{ Ok = $false; Token = ''; Message = ("Dépôt Drive impossible : échec du renouvellement du jeton OAuth ({0}). Aucun envoi n'a été fait." -f $_.Exception.Message) }
    }
}

function Read-DriveHttpError {
    param($ErrorRecord)
    $detail = [string]$ErrorRecord.Exception.Message
    $response = $ErrorRecord.Exception.Response
    if ($null -ne $response) {
        try {
            $reader = New-Object System.IO.StreamReader($response.GetResponseStream())
            try {
                $body = $reader.ReadToEnd()
                if (-not [string]::IsNullOrWhiteSpace($body)) {
                    $detail = $body
                }
            }
            finally {
                $reader.Close()
            }
        }
        catch {
        }
    }
    if ($detail.Length -gt 400) {
        $detail = $detail.Substring(0, 400)
    }
    return $detail
}

function Send-FileToGoogleDrive {
    param(
        [string]$FilePath,
        [string]$AccessToken,
        [string]$FolderId
    )
    $fileName = [System.IO.Path]::GetFileName($FilePath)
    $fileBytes = [System.IO.File]::ReadAllBytes($FilePath)
    $boundary = 'nono' + [guid]::NewGuid().ToString('N')
    $metadata = (@{ name = $fileName; parents = @($FolderId) } | ConvertTo-Json -Compress)
    $utf8 = New-Object System.Text.UTF8Encoding $false
    $prefix = $utf8.GetBytes(("--{0}`r`nContent-Type: application/json; charset=UTF-8`r`n`r`n{1}`r`n--{0}`r`nContent-Type: application/octet-stream`r`n`r`n" -f $boundary, $metadata))
    $suffix = $utf8.GetBytes(("`r`n--{0}--`r`n" -f $boundary))
    $payload = New-Object byte[] ($prefix.Length + $fileBytes.Length + $suffix.Length)
    [System.Buffer]::BlockCopy($prefix, 0, $payload, 0, $prefix.Length)
    [System.Buffer]::BlockCopy($fileBytes, 0, $payload, $prefix.Length, $fileBytes.Length)
    [System.Buffer]::BlockCopy($suffix, 0, $payload, ($prefix.Length + $fileBytes.Length), $suffix.Length)

    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    $request = [System.Net.HttpWebRequest]::Create('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&fields=id,name,webViewLink')
    $request.Method = 'POST'
    $request.Headers.Add('Authorization', ('Bearer ' + $AccessToken))
    $request.ContentType = ('multipart/related; boundary=' + $boundary)
    $request.ContentLength = $payload.Length
    $request.Timeout = 120000
    $stream = $request.GetRequestStream()
    try {
        $stream.Write($payload, 0, $payload.Length)
    }
    finally {
        $stream.Close()
    }
    $response = $request.GetResponse()
    try {
        $reader = New-Object System.IO.StreamReader($response.GetResponseStream())
        try {
            $json = $reader.ReadToEnd() | ConvertFrom-Json
        }
        finally {
            $reader.Close()
        }
    }
    finally {
        $response.Close()
    }
    return $json
}

function Start-DriveUpload {
    $box = $script:DriveJournal
    $path = $script:DriveFileBox.Text.Trim().Trim('"')
    if ([string]::IsNullOrWhiteSpace($path) -or -not (Test-Path -LiteralPath $path -PathType Leaf)) {
        [System.Windows.Forms.MessageBox]::Show('Sélectionnez un fichier à déposer.', 'Application de test', 'OK', 'Information') | Out-Null
        return
    }
    $status = Get-DriveOAuthStatus
    if (-not $status.Ok) {
        Add-Journal -Text $status.Message -Color ([System.Drawing.Color]::DarkRed) -Box $box
        [System.Windows.Forms.MessageBox]::Show($status.Message, 'Application de test', 'OK', 'Warning') | Out-Null
        return
    }
    $script:DriveUploadButton.Enabled = $false
    $script:DriveTab.UseWaitCursor = $true
    [System.Windows.Forms.Application]::DoEvents()
    try {
        Add-Journal -Text ('Préparation du dépôt de ' + [System.IO.Path]::GetFileName($path) + '...') -Box $box
        $token = Get-DriveAccessToken -Status $status
        if (-not $token.Ok) {
            Add-Journal -Text $token.Message -Color ([System.Drawing.Color]::DarkRed) -Box $box
            [System.Windows.Forms.MessageBox]::Show($token.Message, 'Application de test', 'OK', 'Warning') | Out-Null
            return
        }
        $uploaded = Send-FileToGoogleDrive -FilePath $path -AccessToken $token.Token -FolderId $script:DriveFolderId
        $link = [string]$uploaded.webViewLink
        $id = [string]$uploaded.id
        $done = ('Fichier déposé dans le dossier Drive : {0}' -f [string]$uploaded.name)
        if (-not [string]::IsNullOrWhiteSpace($id)) {
            $done = $done + ' (id ' + $id + ')'
        }
        if (-not [string]::IsNullOrWhiteSpace($link)) {
            $done = $done + ' ' + $link
        }
        Add-Journal -Text $done -Color ([System.Drawing.Color]::DarkGreen) -Box $box
    }
    catch {
        $detail = Read-DriveHttpError -ErrorRecord $_
        $message = ("Dépôt Drive impossible : {0} Aucun envoi réussi n'est confirmé." -f $detail)
        Add-Journal -Text $message -Color ([System.Drawing.Color]::DarkRed) -Box $box
        [System.Windows.Forms.MessageBox]::Show($message, 'Application de test', 'OK', 'Error') | Out-Null
    }
    finally {
        $script:DriveUploadButton.Enabled = $true
        $script:DriveTab.UseWaitCursor = $false
    }
}


function Get-TrigAutomationPath {
    return (Join-Path (Join-Path $script:NonoRoot '_DATA') 'trig_nono_automation.json')
}

function Get-TrigAutomationStatus {
    param([string]$LiteralPath = '')
    if ([string]::IsNullOrWhiteSpace($LiteralPath)) {
        $LiteralPath = Get-TrigAutomationPath
    }
    if (-not (Test-Path -LiteralPath $LiteralPath -PathType Leaf)) {
        return [pscustomobject]@{
            Ok         = $false
            Path       = $LiteralPath
            Message    = ("L'automation n'est pas encore configurée : fichier local absent : {0}. Il devra contenir webhook_url et key. Aucun envoi n'a été fait." -f $LiteralPath)
            WebhookUrl = ''
            Key        = ''
        }
    }
    try {
        $json = [System.IO.File]::ReadAllText($LiteralPath) | ConvertFrom-Json
    }
    catch {
        return [pscustomobject]@{
            Ok         = $false
            Path       = $LiteralPath
            Message    = ("L'automation n'est pas encore configurée : le fichier {0} est illisible. Aucun envoi n'a été fait." -f $LiteralPath)
            WebhookUrl = ''
            Key        = ''
        }
    }
    $url = Get-DriveJsonText -Object $json -Name 'webhook_url'
    $key = Get-DriveJsonText -Object $json -Name 'key'
    $missing = New-Object System.Collections.Generic.List[string]
    if ([string]::IsNullOrWhiteSpace($url)) { [void]$missing.Add('webhook_url') }
    if ([string]::IsNullOrWhiteSpace($key)) { [void]$missing.Add('key') }
    if ($missing.Count -gt 0) {
        return [pscustomobject]@{
            Ok         = $false
            Path       = $LiteralPath
            Message    = ("L'automation n'est pas encore configurée : le fichier {0} est incomplet. Champs manquants : {1}. Aucun envoi n'a été fait." -f $LiteralPath, ($missing -join ', '))
            WebhookUrl = ''
            Key        = ''
        }
    }
    $uri = $null
    if (-not [Uri]::TryCreate($url, [UriKind]::Absolute, [ref]$uri) -or ($uri.Scheme -ne 'https' -and $uri.Scheme -ne 'http')) {
        return [pscustomobject]@{
            Ok         = $false
            Path       = $LiteralPath
            Message    = ("L'automation n'est pas encore configurée : webhook_url de {0} n'est pas une adresse http ou https. Aucun envoi n'a été fait." -f $LiteralPath)
            WebhookUrl = ''
            Key        = ''
        }
    }
    return [pscustomobject]@{
        Ok         = $true
        Path       = $LiteralPath
        Message    = ''
        WebhookUrl = $url
        Key        = $key
    }
}

function Hide-TrigSecret {
    param([string]$Text, [string]$Secret)
    if ([string]::IsNullOrEmpty($Text) -or [string]::IsNullOrEmpty($Secret)) {
        return $Text
    }
    return $Text.Replace($Secret, '***')
}

function Send-TrigAutomationWebhook {
    param(
        [string]$WebhookUrl,
        [string]$Key,
        [string]$FileName
    )
    $payloadText = (@{
        source = 'Application de test'
        action = 'lancer'
        file   = [string]$FileName
    } | ConvertTo-Json -Compress)
    $utf8 = New-Object System.Text.UTF8Encoding $false
    $payload = $utf8.GetBytes($payloadText)
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    $request = [System.Net.HttpWebRequest]::Create($WebhookUrl)
    $request.Method = 'POST'
    $request.Headers.Add('Authorization', ('Bearer ' + $Key))
    $request.ContentType = 'application/json; charset=UTF-8'
    $request.ContentLength = $payload.Length
    $request.Timeout = 60000
    $stream = $request.GetRequestStream()
    try {
        $stream.Write($payload, 0, $payload.Length)
    }
    finally {
        $stream.Close()
    }
    $response = $request.GetResponse()
    try {
        $status = [int]$response.StatusCode
        $reader = New-Object System.IO.StreamReader($response.GetResponseStream())
        try {
            $body = $reader.ReadToEnd()
        }
        finally {
            $reader.Close()
        }
    }
    finally {
        $response.Close()
    }
    return [pscustomobject]@{
        StatusCode = $status
        Body       = (Hide-TrigSecret -Text $body -Secret $Key)
    }
}

function Start-TrigAutomation {
    $box = $script:DriveJournal
    $status = Get-TrigAutomationStatus
    if (-not $status.Ok) {
        Add-Journal -Text $status.Message -Color ([System.Drawing.Color]::DarkRed) -Box $box
        [System.Windows.Forms.MessageBox]::Show($status.Message, 'Application de test', 'OK', 'Warning') | Out-Null
        return
    }
    $fileName = ''
    $selected = $script:DriveFileBox.Text.Trim().Trim('"')
    if (-not [string]::IsNullOrWhiteSpace($selected)) {
        $fileName = [System.IO.Path]::GetFileName($selected)
    }
    $script:TrigAutomationButton.Enabled = $false
    $script:DriveTab.UseWaitCursor = $true
    [System.Windows.Forms.Application]::DoEvents()
    try {
        Add-Journal -Text "Envoi de la demande de lancement de l'automation..." -Box $box
        $result = Send-TrigAutomationWebhook -WebhookUrl $status.WebhookUrl -Key $status.Key -FileName $fileName
        Add-Journal -Text ("Demande de lancement envoyée au webhook (HTTP {0})." -f $result.StatusCode) -Color ([System.Drawing.Color]::DarkGreen) -Box $box
    }
    catch {
        $detail = Hide-TrigSecret -Text (Read-DriveHttpError -ErrorRecord $_) -Secret $status.Key
        $message = ("Lancement de l'automation impossible : {0} Aucun lancement réussi n'est confirmé." -f $detail)
        Add-Journal -Text $message -Color ([System.Drawing.Color]::DarkRed) -Box $box
        [System.Windows.Forms.MessageBox]::Show($message, 'Application de test', 'OK', 'Error') | Out-Null
    }
    finally {
        $script:TrigAutomationButton.Enabled = $true
        $script:DriveTab.UseWaitCursor = $false
    }
}

function Invoke-SelfTest {
    $sample = Find-CommandeDetails -Order '202601215SA' `
        -Orders @('Commande', '202601215SA', '202600463SA') `
        -Followers @('Suiveur', 'Dupont', 'Martin') `
        -RaBes @('Entete', 'Alice', 'Bob') `
        -Assistants @('Entete', 'Paul', 'Luc') `
        -LiaisonOrders @('Commande', '202601215SA', '202601215SA', 'AUTRE') `
        -Problems @('Entete', 'Fuite', 'Bruit', 'Hors sujet') `
        -Solutions @('Entete', 'Joint', 'Reglage', 'Rien')
    if ($sample.Suiveur -ne 'Dupont' -or $sample.RaBe -ne 'Alice' -or $sample.Assistant -ne 'Paul') { throw 'Suiveur inattendu.' }
    if (@($sample.Items).Count -ne 2) { throw 'Nombre de demandes inattendu.' }
    if ($sample.Items[0].Probleme -ne 'Fuite' -or $sample.Items[1].Solution -ne 'Reglage') { throw 'Demandes inattendues.' }
    if ($script:DefaultUrl1 -notlike '*SAISIE_Pilotages.xlsm') { throw "PilotagePath inattendu : $($script:DefaultUrl1)" }
    if ($script:DefaultUrl2 -notlike '*Tableau de liaison EPM & BE HS.xlsm') { throw "LiaisonPath inattendu : $($script:DefaultUrl2)" }
    $sharing = 'https://ivecogroup.sharepoint.com/:x:/r/sites/INDICATEURSPilotages/Documents%20partages/R%C3%A9dacteurs%20technique/SAISIE_Pilotages.xlsm?d=w351a5f15787141c98b6527364b6859fb&csf=1&web=1&e=kYRf8J'
    $direct = ConvertTo-DirectSharePointUrl $sharing
    if ($direct -notlike '*/SAISIE_Pilotages.xlsm') { throw "Adresse directe inattendue : $direct" }
    $folder = Get-WorkbookFolderUrl $sharing
    if ($folder -notlike '*/Rédacteurs technique') { throw "Dossier inattendu : $folder" }
    $probeDir = Join-Path $env:TEMP ('xlsm-probe-' + [guid]::NewGuid().ToString('n'))
    New-Item -ItemType Directory -Path $probeDir | Out-Null
    try {
        foreach ($name in @('B_autre.xlsm', 'A_pilotage.xlsm', 'note.txt')) {
            [IO.File]::WriteAllBytes((Join-Path $probeDir $name), @())
        }
        $listed = Get-FolderXlsmNames -Excel $null -Folder $probeDir
        $joined = @($listed.Names) -join ','
        if ($joined -ne 'A_pilotage.xlsm,B_autre.xlsm') { throw "Liste xlsm inattendue : $joined" }
        $text = Format-WorkbookProbe -FileName 'A_pilotage.xlsm' -SheetNames @('Sheet1', 'Synthèse') -Folder $probeDir -XlsmNames $listed.Names -Detail ''
        if ($text -notmatch 'Onglets : Sheet1, Synthèse' -or $text -notmatch 'A_pilotage\.xlsm') { throw 'Journal de sonde inattendu.' }
    }
    finally {
        Remove-Item -LiteralPath $probeDir -Recurse -Force -ErrorAction SilentlyContinue
    }
    if ((ConvertTo-ExcelColumnIndex 'R') -ne 18) { throw 'Colonne R.' }
    if ((ConvertTo-ExcelColumnIndex '5') -ne 5) { throw 'Colonne 5.' }
    $core = Join-Path $script:NonoRoot 'Préparation_export\compare_export\lib\NomenclatureCompareCore.ps1'
    . $core
    $probe = Join-Path $env:TEMP ('evol-plan-' + [guid]::NewGuid().ToString('n'))
    $market = Join-Path $probe 'marche'
    $folder = Join-Path $market '12- Dossier Suivi Marche'
    New-Item -ItemType Directory -Path $folder -Force | Out-Null
    try {
        $decoy = New-Object System.Collections.Generic.List[object]
        [void]$decoy.Add([string[]]@('FLF : ZZZZZZZZZZ', '', ''))
        $sheet = New-Object System.Collections.Generic.List[object]
        [void]$sheet.Add([string[]]@('avant FLF : ABCDEFGHIJ suite FLF : ZZZZZZZZZZ', '', ''))
        [void]$sheet.Add([string[]]@('', '9000', 'Plan-A'))
        [void]$sheet.Add([string[]]@('', '100', 'Ignore'))
        [void]$sheet.Add([string[]]@('FLF : ZYXWVUTSRQ', '', ''))
        [void]$sheet.Add([string[]]@('', '9001', 'Plan-B'))
        $book = [Nono.XlsxMemoryIO]::WriteTwoSheets('Autre', $decoy, 3, 'decomposition_dossier', $sheet, 3)
        $constit = Join-Path $folder 'fiche.xlsx'
        [System.IO.File]::WriteAllBytes($constit, $book)
        $pairs = Get-IndicePlanConstitPairs -Path $constit
        if ($pairs.Count -ne 2) { throw "Correspondances inattendues : $($pairs.Count)" }
        if ($pairs[0].CY -ne 'ABCDEFGHIJ' -or $pairs[0].Plan -ne 'Plan-A') { throw 'Première correspondance inattendue.' }
        if ($pairs[1].CY -ne 'ZYXWVUTSRQ' -or $pairs[1].Plan -ne 'Plan-B') { throw 'Seconde correspondance inattendue.' }
        $rows = New-Object System.Collections.Generic.List[object]
        [void]$rows.Add([string[]]@('CY', 'Plan'))
        foreach ($pair in $pairs) {
            [void]$rows.Add([string[]]@([string]$pair.CY, [string]$pair.Plan))
        }
        $outBytes = [Nono.XlsxMemoryIO]::WriteNamedSheet('INDICE_PLAN', $rows, 2)
        $readBack = [Nono.XlsxMemoryIO]::ReadNamedSheet($outBytes, 'INDICE_PLAN', 2)
        if ($readBack.Count -ne 3) { throw "sortie.xlsx inattendue : $($readBack.Count) ligne(s)." }
        if ($readBack[1][0] -ne 'ABCDEFGHIJ' -or $readBack[2][1] -ne 'Plan-B') { throw 'Contenu INDICE_PLAN inattendu.' }
    }
    finally {
        Remove-Item -LiteralPath $probe -Recurse -Force -ErrorAction SilentlyContinue
    }
    $beRoot = Join-Path $env:TEMP ('be-test-' + [guid]::NewGuid().ToString('n'))
    $beDir = Join-Path $beRoot 'Affaire\202501643SA'
    New-Item -ItemType Directory -Path $beDir -Force | Out-Null
    try {
        if ((Get-BeOrderFromPath $beDir) -ne '202501643SA') { throw 'N° de commande du chemin inattendu.' }
        $good = Join-Path $beDir 'BE 202501643SA v2.xlsm'
        $old = Join-Path $beDir 'BE 202501643SA v1.xlsm'
        $decoy = Join-Path $beDir 'Autre 202401111SA.xlsm'
        New-BeTestWorkbook -Path $old -WithSynthese $false
        New-BeTestWorkbook -Path $good -WithSynthese $true
        New-BeTestWorkbook -Path $decoy -WithSynthese $false
        New-BeTestWorkbook -Path (Join-Path $beDir '~$BE 202501643SA v3.xlsm') -WithSynthese $false
        (Get-Item -LiteralPath $old).LastWriteTime = (Get-Date).AddDays(-3)
        (Get-Item -LiteralPath $good).LastWriteTime = (Get-Date).AddDays(-1)
        (Get-Item -LiteralPath $decoy).LastWriteTime = Get-Date
        $found = Find-BeWorkbook -Folder $beDir -Order '202501643SA'
        if ($null -eq $found.File -or $found.File.Name -ne 'BE 202501643SA v2.xlsm' -or $found.Candidates -ne 2) { throw 'Fichier BE inattendu.' }
        $subDir = Join-Path $beRoot 'Affaire\202509999SA'
        New-Item -ItemType Directory -Path (Join-Path $subDir 'sous') -Force | Out-Null
        New-BeTestWorkbook -Path (Join-Path $subDir 'sous\BE 202509999SA.xlsm') -WithSynthese $true
        if ($null -ne (Find-BeWorkbook -Folder $subDir -Order '202509999SA').File) { throw 'Les sous-dossiers ne doivent pas être parcourus.' }
        $sheet = Read-XlsxSheetCells -Path $good -SheetName 'Synthese'
        $layoutOk = Find-BeSyntheseLayout -Cells $sheet.Cells -MaxRow $sheet.MaxRow -MaxColumn $sheet.MaxColumn
        if ($layoutOk.FirstRow -ne 9 -or $layoutOk.FirstOrderColumn -ne 20 -or $layoutOk.HeaderRow -ne 7 -or @($layoutOk.Notes | Where-Object { $_.Warning }).Count -ne 0) { throw 'Repères attendus (ligne 9, colonne T) non confirmés.' }
        $shift = @{}
        $shift['3:1'] = 'Titre'; $shift['11:1'] = 'Variante'
        $shift['4:21'] = '202509999SA'; $shift['7:23'] = '202501643SA'; $shift['7:24'] = 'Plans'
        $shift['12:1'] = 'CT1'; $shift['12:17'] = '740110'; $shift['12:23'] = 'X'; $shift['12:24'] = 'P1 / P7'
        $layoutShift = Find-BeSyntheseLayout -Cells $shift -MaxRow 12 -MaxColumn 24
        if ($layoutShift.FirstRow -ne 12 -or $layoutShift.FirstOrderColumn -ne 23 -or $layoutShift.HeaderRow -ne 7 -or @($layoutShift.Notes | Where-Object { $_.Warning }).Count -ne 2) { throw 'Recalage des repères inattendu.' }
        $shifted = Get-BeSynthesePlans -Cells $shift -LastRow 12 -Ft '740110' -HeaderRow $layoutShift.HeaderRow -FirstRow $layoutShift.FirstRow -FirstOrderColumn $layoutShift.FirstOrderColumn
        if ((@($shifted.Rows | ForEach-Object { $_.Plan }) -join ',') -ne 'P1,P7' -or $shifted.PlanColumn -ne 24) { throw 'Plans après recalage inattendus.' }
        $layoutNone = Find-BeSyntheseLayout -Cells @{} -MaxRow 0 -MaxColumn 0
        if ($layoutNone.FirstRow -ne 9 -or $layoutNone.FirstOrderColumn -ne 20 -or @($layoutNone.Notes | Where-Object { $_.Warning }).Count -ne 2) { throw 'Repères absents : valeurs par défaut attendues.' }
        $result = Get-BeSynthesePlans -Cells $sheet.Cells -LastRow $sheet.MaxRow -Ft '740110'
        if (@($result.Orders).Count -ne 2 -or $result.PlanColumn -ne 22 -or $result.CtCount -ne 2 -or $result.FtRows -ne 3) { throw 'Structure de Synthèse inattendue.' }
        $text = (@($result.Rows | ForEach-Object { '{0}/{1}/{2}' -f $_.Commande, $_.Caractere, $_.Plan }) -join ';')
        $expected = '202501643SA/X/P1;202501643SA/X/P2;202501643SA/X/P3;202501644SA/x/P5'
        if ($text -ne $expected) { throw "Plans inattendus : $text" }
        if ((@(Get-BeFtList -Text 'a, b;c  A / d') -join '|') -ne 'a|b|c|d') { throw 'Liste de FT inattendue.' }
        $multi = Get-BeSynthesePlans -Cells (Read-XlsxSheetCells -Path $good -SheetName 'Synthèse').Cells -LastRow $sheet.MaxRow -Ft @('740110', '740111 999999')
        $multiText = (@($multi.Rows | ForEach-Object { '{0}/{1}/{2}/{3}' -f $_.Ft, $_.Commande, $_.Caractere, $_.Plan }) -join ';')
        if ($multiText -ne ($expected.Split(';') | ForEach-Object { '740110/' + $_ } | Out-String).Trim().Replace("`r`n", ';') + ';740111/202501644SA/x/P9') { throw "Plans multi-FT inattendus : $multiText" }
        $stat = @($multi.FtStats | ForEach-Object { '{0}:{1}:{2}' -f $_.Ft, $_.Lignes, $_.Plans }) -join ','
        if ($stat -ne '740110:3:4,740111:1:1,999999:0:0') { throw "Statistiques par FT inattendues : $stat" }
        $none = Get-BeSynthesePlans -Cells (Read-XlsxSheetCells -Path $good -SheetName 'Synthèse').Cells -LastRow 12 -Ft '999999'
        if (@($none.Rows).Count -ne 0) { throw 'FT inconnue : aucun plan attendu.' }
        $failed = $false
        try { [void](Read-XlsxSheetCells -Path $good -SheetName 'Absent') } catch { $failed = ($_.Exception.Message -like "*introuvable*Onglets*") }
        if (-not $failed) { throw 'Onglet absent : erreur attendue.' }
    }
    finally {
        Remove-Item -LiteralPath $beRoot -Recurse -Force -ErrorAction SilentlyContinue
    }
    if ($script:DriveFolderId -ne '11nl3tQe32R8ekwBKgJCap41laZ9MooJx') { throw 'Identifiant du dossier Drive inattendu.' }
    $driveMissingPath = Join-Path $env:TEMP ('drive-oauth-absent-' + [guid]::NewGuid().ToString('n') + '.json')
    $driveMissing = Get-DriveOAuthStatus -LiteralPath $driveMissingPath
    if ($driveMissing.Ok) { throw 'Identifiants Drive absents : échec attendu.' }
    if ($driveMissing.Message -notmatch "Aucun envoi n'a été fait") { throw 'Message Drive sans identifiants inattendu.' }
    $drivePartialPath = Join-Path $env:TEMP ('drive-oauth-partiel-' + [guid]::NewGuid().ToString('n') + '.json')
    $driveReadyPath = Join-Path $env:TEMP ('drive-oauth-pret-' + [guid]::NewGuid().ToString('n') + '.json')
    try {
        [System.IO.File]::WriteAllText($drivePartialPath, '{"client_id":"exemple-client"}')
        $drivePartial = Get-DriveOAuthStatus -LiteralPath $drivePartialPath
        if ($drivePartial.Ok) { throw 'Identifiants Drive incomplets : échec attendu.' }
        if ($drivePartial.Message -notmatch 'client_secret' -or $drivePartial.Message -notmatch 'refresh_token') { throw 'Champs Drive manquants non signalés.' }
        if ($drivePartial.Message -match 'exemple-client') { throw 'Une valeur d''identifiant Drive ne doit pas être affichée.' }
        [System.IO.File]::WriteAllText($driveReadyPath, '{"access_token":"jeton-factice"}')
        $driveReady = Get-DriveOAuthStatus -LiteralPath $driveReadyPath
        if (-not $driveReady.Ok -or $driveReady.Mode -ne 'access') { throw 'Jeton Drive local non reconnu.' }
        if ($driveReady.Message -match 'jeton-factice') { throw 'Le jeton Drive ne doit pas être affiché.' }
    }
    finally {
        Remove-Item -LiteralPath $drivePartialPath -Force -ErrorAction SilentlyContinue
        Remove-Item -LiteralPath $driveReadyPath -Force -ErrorAction SilentlyContinue
    }
    $trigMissingPath = Join-Path $env:TEMP ('trig-automation-absent-' + [guid]::NewGuid().ToString('n') + '.json')
    $trigMissing = Get-TrigAutomationStatus -LiteralPath $trigMissingPath
    if ($trigMissing.Ok) { throw 'Automation absente : échec attendu.' }
    if ($trigMissing.Message -notmatch "L'automation n'est pas encore configurée" -or $trigMissing.Message -notmatch "Aucun envoi n'a été fait") { throw 'Message automation absente inattendu.' }
    $trigPartialPath = Join-Path $env:TEMP ('trig-automation-partiel-' + [guid]::NewGuid().ToString('n') + '.json')
    $trigReadyPath = Join-Path $env:TEMP ('trig-automation-pret-' + [guid]::NewGuid().ToString('n') + '.json')
    try {
        [System.IO.File]::WriteAllText($trigPartialPath, '{"webhook_url":"https://exemple.invalid/hook"}')
        $trigPartial = Get-TrigAutomationStatus -LiteralPath $trigPartialPath
        if ($trigPartial.Ok) { throw 'Automation incomplète : échec attendu.' }
        if ($trigPartial.Message -notmatch 'key') { throw 'Champ key manquant non signalé.' }
        if ($trigPartial.Message -match 'exemple.invalid') { throw 'Une valeur d''automation ne doit pas être affichée.' }
        [System.IO.File]::WriteAllText($trigReadyPath, '{"webhook_url":"https://exemple.invalid/hook","key":"cle-factice"}')
        $trigReady = Get-TrigAutomationStatus -LiteralPath $trigReadyPath
        if (-not $trigReady.Ok) { throw 'Configuration automation locale non reconnue.' }
        if ($trigReady.Message -match 'cle-factice') { throw 'La clé automation ne doit pas être affichée.' }
        $hidden = Hide-TrigSecret -Text 'erreur cle-factice' -Secret 'cle-factice'
        if ($hidden -match 'cle-factice') { throw 'La clé automation doit être masquée.' }
    }
    finally {
        Remove-Item -LiteralPath $trigPartialPath -Force -ErrorAction SilentlyContinue
        Remove-Item -LiteralPath $trigReadyPath -Force -ErrorAction SilentlyContinue
    }
    'logique ok'
    'direct=' + $direct
}

if ($SelfTest) {
    Invoke-SelfTest
    return
}

$script:ReadBusy = $false
$script:File1 = $null
$script:File2 = $null
$script:PollTimer = New-Object System.Windows.Forms.Timer
$script:PollTimer.Interval = 400
$script:PollTimer.Add_Tick({ Update-ExcelRead })

$form = New-Object System.Windows.Forms.Form
$form.Text = 'Application de test'
$form.StartPosition = 'CenterScreen'
$form.FormBorderStyle = 'FixedDialog'
$form.MaximizeBox = $false
$form.ClientSize = New-Object System.Drawing.Size(940, 700)
$form.Font = New-Object System.Drawing.Font('Segoe UI', 9)
$form.BackColor = [System.Drawing.Color]::White

$iconPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'nono bleu.ico'
if (Test-Path -LiteralPath $iconPath -PathType Leaf) {
    $form.Icon = New-Object System.Drawing.Icon($iconPath)
}

function Add-FieldLabel {
    param([string]$Text, [int]$X, [int]$Y)
    $label = New-Object System.Windows.Forms.Label
    $label.Text = $Text
    $label.AutoSize = $true
    $label.Location = New-Object System.Drawing.Point($X, $Y)
    [void]$script:UiParent.Controls.Add($label)
    return $label
}

function Add-FieldBox {
    param([string]$Text, [int]$X, [int]$Y, [int]$Width, [int]$Height = 23)
    $box = New-Object System.Windows.Forms.TextBox
    $box.Text = $Text
    $box.Location = New-Object System.Drawing.Point($X, $Y)
    $box.Size = New-Object System.Drawing.Size($Width, $Height)
    [void]$script:UiParent.Controls.Add($box)
    return $box
}

$tabs = New-Object System.Windows.Forms.TabControl
$tabs.Location = New-Object System.Drawing.Point(8, 8)
$tabs.Size = New-Object System.Drawing.Size(924, 684)
$tabs.Padding = New-Object System.Drawing.Point(12, 6)
[void]$form.Controls.Add($tabs)

$drivePage = New-Object System.Windows.Forms.TabPage
$drivePage.Text = 'test Trig_NONO'
$drivePage.BackColor = [System.Drawing.Color]::White
$drivePage.UseVisualStyleBackColor = $false
$script:DriveTab = $drivePage
[void]$tabs.TabPages.Add($drivePage)

$bePage = New-Object System.Windows.Forms.TabPage
$bePage.Text = 'Récup info dans fic BE'
$bePage.BackColor = [System.Drawing.Color]::White
$bePage.UseVisualStyleBackColor = $false
$script:BeTab = $bePage
[void]$tabs.TabPages.Add($bePage)
$maqPage = New-Object System.Windows.Forms.TabPage
$maqPage.Text = 'Maq-GX'
$maqPage.BackColor = [System.Drawing.Color]::White
$maqPage.UseVisualStyleBackColor = $false
$networkPage = New-Object System.Windows.Forms.TabPage
$networkPage.Text = 'Fic sur réseau'
$networkPage.BackColor = [System.Drawing.Color]::White
$networkPage.UseVisualStyleBackColor = $false
[void]$tabs.TabPages.Add($maqPage)
[void]$tabs.TabPages.Add($networkPage)
function Get-CompareRefFormColor {
    param([string]$ConfigPath, [System.Drawing.Color]$Fallback)
    if (-not (Test-Path -LiteralPath $ConfigPath -PathType Leaf)) { return $Fallback }
    try {
        $loaded = & { param($path) . $path } $ConfigPath
        if ($loaded -is [hashtable] -and $loaded.ContainsKey('FormBackColor')) {
            $color = [System.Drawing.Color]::FromName([string]$loaded.FormBackColor)
            if ($color.A -gt 0) { return $color }
        }
    }
    catch {
    }
    return $Fallback
}

function Start-CompareRefSop {
    param([string]$ConfigPath)
    $scriptPath = Join-Path $script:NonoRoot 'Recherche_ref-SOP\DataDoc\Scripts\Compare-ReferencesExcel.ps1'
    if (-not (Test-Path -LiteralPath $scriptPath -PathType Leaf)) {
        [System.Windows.Forms.MessageBox]::Show("Script introuvable :`n$scriptPath", 'Compare Ref SOP', 'OK', 'Warning') | Out-Null
        return
    }
    try {
        $argumentString = '-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "{0}" -ConfigPath "{1}"' -f $scriptPath, $ConfigPath
        Start-Process -FilePath 'powershell.exe' -WorkingDirectory (Split-Path -Parent $scriptPath) `
            -WindowStyle Hidden -ArgumentList $argumentString | Out-Null
    }
    catch {
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Compare Ref SOP', 'OK', 'Error') | Out-Null
    }
}

$compareRefPage = New-Object System.Windows.Forms.TabPage
$compareRefPage.Text = 'Compare Ref SOP'
$compareRefPage.BackColor = [System.Drawing.Color]::White
$compareRefPage.UseVisualStyleBackColor = $false
[void]$tabs.TabPages.Add($compareRefPage)

$compareRefTabs = New-Object System.Windows.Forms.TabControl
$compareRefTabs.Location = New-Object System.Drawing.Point(16, 16)
$compareRefTabs.Size = New-Object System.Drawing.Size(400, 120)
$compareRefTabs.Padding = New-Object System.Drawing.Point(12, 4)
[void]$compareRefPage.Controls.Add($compareRefTabs)

$compareRefConfigRoot = Join-Path $script:NonoRoot '_CONFIG'
$compareRefDefinitions = @(
    @{ Tab = 'EG';    Config = 'datadoc_EG.ps1' },
    @{ Tab = 'NG';    Config = 'datadoc_NG.ps1' },
    @{ Tab = 'Local'; Config = 'datadoc_L.ps1' }
)
foreach ($definition in $compareRefDefinitions) {
    $configPath = Join-Path $compareRefConfigRoot ([string]$definition.Config)
    $subPage = New-Object System.Windows.Forms.TabPage
    $subPage.Text = [string]$definition.Tab
    $subPage.BackColor = (Get-CompareRefFormColor -ConfigPath $configPath -Fallback ([System.Drawing.Color]::White))
    $subPage.UseVisualStyleBackColor = $false

    $compareButton = New-Object System.Windows.Forms.Button
    $compareButton.Text = 'Compare Ref SOP - ' + [string]$definition.Tab
    $compareButton.Location = New-Object System.Drawing.Point(12, 14)
    $compareButton.Size = New-Object System.Drawing.Size(250, 30)
    $compareButton.UseVisualStyleBackColor = $false
    $compareButton.BackColor = [System.Drawing.Color]::FromArgb(230, 242, 252)
    $compareButton.Tag = $configPath
    $compareButton.Add_Click({ param($sender, $e) Start-CompareRefSop -ConfigPath ([string]$sender.Tag) })
    [void]$subPage.Controls.Add($compareButton)
    [void]$compareRefTabs.TabPages.Add($subPage)
}
$script:UiParent = $networkPage

[void](Add-FieldLabel -Text 'Fichier 1 — pilotage, suiveur de marché' -X 16 -Y 12)
$script:Url1 = Add-FieldBox -Text $script:DefaultUrl1 -X 16 -Y 32 -Width 908 -Height 44
$script:Url1.Multiline = $true
$script:Url1.ScrollBars = 'Vertical'
$script:Url1.Size = New-Object System.Drawing.Size(908, 44)
[void](Add-FieldLabel -Text 'Onglet' -X 16 -Y 86)
$script:Sheet1 = Add-FieldBox -Text 'Sheet1' -X 70 -Y 82 -Width 140
[void](Add-FieldLabel -Text 'Col. commande' -X 230 -Y 86)
$script:ColOrder1 = Add-FieldBox -Text 'J' -X 320 -Y 82 -Width 50
[void](Add-FieldLabel -Text 'Col. suiveur' -X 390 -Y 86)
$script:ColFollower = Add-FieldBox -Text 'P' -X 470 -Y 82 -Width 50
[void](Add-FieldLabel -Text 'Col. RA BE' -X 540 -Y 86)
$script:ColRaBe = Add-FieldBox -Text 'A' -X 615 -Y 82 -Width 40
[void](Add-FieldLabel -Text 'Col. Assistant BE' -X 670 -Y 86)
$script:ColAssistant = Add-FieldBox -Text 'B' -X 800 -Y 82 -Width 40

[void](Add-FieldLabel -Text 'Fichier 2 — demandes liées à la commande' -X 16 -Y 118)
$script:Url2 = Add-FieldBox -Text $script:DefaultUrl2 -X 16 -Y 138 -Width 908 -Height 44
$script:Url2.Multiline = $true
$script:Url2.ScrollBars = 'Vertical'
$script:Url2.Size = New-Object System.Drawing.Size(908, 44)
[void](Add-FieldLabel -Text 'Onglet' -X 16 -Y 192)
$script:Sheet2 = Add-FieldBox -Text 'Q & A' -X 70 -Y 188 -Width 140
[void](Add-FieldLabel -Text 'Col. commande' -X 230 -Y 192)
$script:ColOrder2 = Add-FieldBox -Text 'B' -X 320 -Y 188 -Width 50
[void](Add-FieldLabel -Text 'Col. problème' -X 390 -Y 192)
$script:ColProblem = Add-FieldBox -Text 'I' -X 480 -Y 188 -Width 50
[void](Add-FieldLabel -Text 'Col. solution' -X 550 -Y 192)
$script:ColSolution = Add-FieldBox -Text 'R' -X 640 -Y 188 -Width 50

[void](Add-FieldLabel -Text 'N° de commande' -X 16 -Y 228)
$script:OrderBox = Add-FieldBox -Text '' -X 130 -Y 224 -Width 220
$script:FetchButton = New-Object System.Windows.Forms.Button
$script:FetchButton.Text = 'Récupérer'
$script:FetchButton.Location = New-Object System.Drawing.Point(364, 222)
$script:FetchButton.Size = New-Object System.Drawing.Size(220, 28)
$script:FetchButton.BackColor = [System.Drawing.Color]::FromArgb(230, 242, 252)
$script:FetchButton.Add_Click({ Start-ExcelRead -LookupAfter })
[void]$script:UiParent.Controls.Add($script:FetchButton)

[void](Add-FieldLabel -Text 'Suiveur de marché' -X 16 -Y 264)
$script:FollowerBox = Add-FieldBox -Text '' -X 140 -Y 260 -Width 160
$script:FollowerBox.ReadOnly = $true
[void](Add-FieldLabel -Text 'RA BE' -X 316 -Y 264)
$script:RaBeBox = Add-FieldBox -Text '' -X 370 -Y 260 -Width 160
$script:RaBeBox.ReadOnly = $true
[void](Add-FieldLabel -Text 'Assistant BE' -X 546 -Y 264)
$script:AssistantBox = Add-FieldBox -Text '' -X 640 -Y 260 -Width 284
$script:AssistantBox.ReadOnly = $true

$script:DemandList = New-Object System.Windows.Forms.ListView
$script:DemandList.Location = New-Object System.Drawing.Point(16, 292)
$script:DemandList.Size = New-Object System.Drawing.Size(908, 180)
$script:DemandList.View = 'Details'
$script:DemandList.FullRowSelect = $true
$script:DemandList.GridLines = $true
[void]$script:DemandList.Columns.Add('Problème', 440)
[void]$script:DemandList.Columns.Add('Solution', 440)
[void]$script:UiParent.Controls.Add($script:DemandList)

[void](Add-FieldLabel -Text 'Journal' -X 16 -Y 482)
$script:Journal = New-Object System.Windows.Forms.RichTextBox
$script:Journal.ReadOnly = $true
$script:Journal.Location = New-Object System.Drawing.Point(16, 502)
$script:Journal.Size = New-Object System.Drawing.Size(908, 122)
$script:Journal.BackColor = [System.Drawing.Color]::White
$script:Journal.Font = New-Object System.Drawing.Font('Consolas', 9)
[void]$script:UiParent.Controls.Add($script:Journal)

$script:UiParent = $bePage

[void](Add-FieldLabel -Text "Dossier de l'affaire (ou fichier .xlsm)" -X 16 -Y 12)
$script:BeFolderBox = Add-FieldBox -Text '' -X 16 -Y 32 -Width 780
$script:BeFolderBrowse = New-Object System.Windows.Forms.Button
$script:BeFolderBrowse.Text = 'Parcourir...'
$script:BeFolderBrowse.Location = New-Object System.Drawing.Point(806, 30)
$script:BeFolderBrowse.Size = New-Object System.Drawing.Size(100, 27)
$script:BeFolderBrowse.UseVisualStyleBackColor = $false
$script:BeFolderBrowse.BackColor = [System.Drawing.Color]::FromArgb(230, 242, 252)
$script:BeFolderBrowse.Add_Click({
    $dialog = New-Object System.Windows.Forms.FolderBrowserDialog
    $dialog.Description = "Dossier de l'affaire"
    if (Test-Path -LiteralPath $script:BeFolderBox.Text.Trim().Trim('"') -PathType Container) {
        $dialog.SelectedPath = $script:BeFolderBox.Text.Trim().Trim('"')
    }
    if ($dialog.ShowDialog() -eq 'OK') {
        $script:BeFolderBox.Text = $dialog.SelectedPath
    }
})
[void]$script:UiParent.Controls.Add($script:BeFolderBrowse)

$beFtDefault = '740110'
if ($null -ne $script:PilotageConfig -and $script:PilotageConfig.ContainsKey('FtListe')) {
    $beFtConfigured = @(Get-BeFtList -Text $script:PilotageConfig.FtListe)
    if ($beFtConfigured.Count -gt 0) { $beFtDefault = ($beFtConfigured -join ', ') }
}
[void](Add-FieldLabel -Text 'FT (FtListe dans _CONFIG\commandes.ps1)' -X 16 -Y 70)
$script:BeFtBox = Add-FieldBox -Text $beFtDefault -X 230 -Y 66 -Width 400
$script:BeRunButton = New-Object System.Windows.Forms.Button
$script:BeRunButton.Text = 'Récupérer les plans'
$script:BeRunButton.Location = New-Object System.Drawing.Point(646, 64)
$script:BeRunButton.Size = New-Object System.Drawing.Size(260, 28)
$script:BeRunButton.UseVisualStyleBackColor = $false
$script:BeRunButton.BackColor = [System.Drawing.Color]::FromArgb(230, 242, 252)
$script:BeRunButton.Add_Click({ Start-BeRecovery })
[void]$script:UiParent.Controls.Add($script:BeRunButton)

[void](Add-FieldLabel -Text 'Fichier BE' -X 16 -Y 106)
$script:BeFileBox = Add-FieldBox -Text '' -X 90 -Y 102 -Width 816
$script:BeFileBox.ReadOnly = $true

$script:BeList = New-Object System.Windows.Forms.ListView
$script:BeList.Location = New-Object System.Drawing.Point(16, 134)
$script:BeList.Size = New-Object System.Drawing.Size(890, 330)
$script:BeList.View = 'Details'
$script:BeList.FullRowSelect = $true
$script:BeList.GridLines = $true
[void]$script:BeList.Columns.Add('FT', 90)
[void]$script:BeList.Columns.Add('Commande', 150)
[void]$script:BeList.Columns.Add('Caractère', 80)
[void]$script:BeList.Columns.Add('Plan', 540)
[void]$script:UiParent.Controls.Add($script:BeList)

[void](Add-FieldLabel -Text 'Journal' -X 16 -Y 472)
$script:BeJournal = New-Object System.Windows.Forms.RichTextBox
$script:BeJournal.ReadOnly = $true
$script:BeJournal.Location = New-Object System.Drawing.Point(16, 494)
$script:BeJournal.Size = New-Object System.Drawing.Size(890, 128)
$script:BeJournal.BackColor = [System.Drawing.Color]::White
$script:BeJournal.Font = New-Object System.Drawing.Font('Consolas', 9)
[void]$script:UiParent.Controls.Add($script:BeJournal)

$script:UiParent = $drivePage

[void](Add-FieldLabel -Text 'Fichier à déposer' -X 16 -Y 12)
$script:DriveFileBox = Add-FieldBox -Text '' -X 16 -Y 32 -Width 780
$script:DriveFileBrowse = New-Object System.Windows.Forms.Button
$script:DriveFileBrowse.Text = 'Parcourir...'
$script:DriveFileBrowse.Location = New-Object System.Drawing.Point(806, 30)
$script:DriveFileBrowse.Size = New-Object System.Drawing.Size(100, 27)
$script:DriveFileBrowse.UseVisualStyleBackColor = $false
$script:DriveFileBrowse.BackColor = [System.Drawing.Color]::FromArgb(230, 242, 252)
$script:DriveFileBrowse.Add_Click({
    $dialog = New-Object System.Windows.Forms.OpenFileDialog
    $dialog.Filter = 'Tous les fichiers (*.*)|*.*'
    $dialog.FileName = [System.IO.Path]::GetFileName($script:DriveFileBox.Text)
    if ($dialog.ShowDialog() -eq 'OK') {
        $script:DriveFileBox.Text = $dialog.FileName
    }
})
[void]$script:UiParent.Controls.Add($script:DriveFileBrowse)

[void](Add-FieldLabel -Text 'Dossier Google Drive' -X 16 -Y 70)
$script:DriveFolderBox = Add-FieldBox -Text $script:DriveFolderUrl -X 16 -Y 90 -Width 890
$script:DriveFolderBox.ReadOnly = $true

$script:DriveHelp = New-Object System.Windows.Forms.Label
$script:DriveHelp.Text = "Le lien de partage ne permet pas d'écrire. Le dépôt utilise le fichier local _DATA\google_drive_oauth.json (access_token, ou client_id, client_secret et refresh_token)."
$script:DriveHelp.Location = New-Object System.Drawing.Point(16, 122)
$script:DriveHelp.Size = New-Object System.Drawing.Size(890, 36)
[void]$script:UiParent.Controls.Add($script:DriveHelp)

$script:DriveUploadButton = New-Object System.Windows.Forms.Button
$script:DriveUploadButton.Text = 'Déposer sur Google Drive'
$script:DriveUploadButton.Location = New-Object System.Drawing.Point(16, 166)
$script:DriveUploadButton.Size = New-Object System.Drawing.Size(260, 32)
$script:DriveUploadButton.UseVisualStyleBackColor = $false
$script:DriveUploadButton.BackColor = [System.Drawing.Color]::FromArgb(230, 242, 252)
$script:DriveUploadButton.Add_Click({ Start-DriveUpload })
[void]$script:UiParent.Controls.Add($script:DriveUploadButton)

$script:TrigAutomationButton = New-Object System.Windows.Forms.Button
$script:TrigAutomationButton.Text = "Lancer l'automation"
$script:TrigAutomationButton.Location = New-Object System.Drawing.Point(288, 166)
$script:TrigAutomationButton.Size = New-Object System.Drawing.Size(220, 32)
$script:TrigAutomationButton.UseVisualStyleBackColor = $false
$script:TrigAutomationButton.BackColor = [System.Drawing.Color]::FromArgb(230, 242, 252)
$script:TrigAutomationButton.Add_Click({ Start-TrigAutomation })
[void]$script:UiParent.Controls.Add($script:TrigAutomationButton)

$script:TrigAutomationHelp = New-Object System.Windows.Forms.Label
$script:TrigAutomationHelp.Text = "L'automation se lance seulement si le fichier local _DATA\trig_nono_automation.json contient webhook_url et key. Un bouton ne surveille pas l'arrivée d'un fichier dans Drive."
$script:TrigAutomationHelp.Location = New-Object System.Drawing.Point(16, 204)
$script:TrigAutomationHelp.Size = New-Object System.Drawing.Size(890, 32)
[void]$script:UiParent.Controls.Add($script:TrigAutomationHelp)

[void](Add-FieldLabel -Text 'Journal' -X 16 -Y 240)
$script:DriveJournal = New-Object System.Windows.Forms.RichTextBox
$script:DriveJournal.ReadOnly = $true
$script:DriveJournal.Location = New-Object System.Drawing.Point(16, 260)
$script:DriveJournal.Size = New-Object System.Drawing.Size(890, 342)
$script:DriveJournal.BackColor = [System.Drawing.Color]::White
$script:DriveJournal.Font = New-Object System.Drawing.Font('Consolas', 9)
[void]$script:UiParent.Controls.Add($script:DriveJournal)

$script:UiParent = $maqPage
$tabs.SelectedTab = $drivePage

[void](Add-FieldLabel -Text 'Maquette_GX' -X 16 -Y 12)
$script:MaqTemplateBox = Add-FieldBox -Text 'C:\Users\franc\Projects\__Test\Maquette_GX-FT-.pptx' -X 16 -Y 32 -Width 780
$script:MaqTemplateBrowse = New-Object System.Windows.Forms.Button
$script:MaqTemplateBrowse.Text = 'Parcourir...'
$script:MaqTemplateBrowse.Location = New-Object System.Drawing.Point(806, 30)
$script:MaqTemplateBrowse.Size = New-Object System.Drawing.Size(100, 27)
$script:MaqTemplateBrowse.UseVisualStyleBackColor = $false
$script:MaqTemplateBrowse.BackColor = [System.Drawing.Color]::FromArgb(230, 242, 252)
$script:MaqTemplateBrowse.Add_Click({
    $dialog = New-Object System.Windows.Forms.OpenFileDialog
    $dialog.Filter = 'PowerPoint (*.pptx;*.pptm)|*.pptx;*.pptm'
    $dialog.FileName = [System.IO.Path]::GetFileName($script:MaqTemplateBox.Text)
    if ($dialog.ShowDialog() -eq 'OK') {
        $script:MaqTemplateBox.Text = $dialog.FileName
    }
})
[void]$script:UiParent.Controls.Add($script:MaqTemplateBrowse)

[void](Add-FieldLabel -Text 'Doc_PP' -X 16 -Y 68)
$script:MaqDocBox = Add-FieldBox -Text 'C:\Users\franc\Projects\__Test\P2 FT61322 PORTILLON STANDARD.pptx' -X 16 -Y 88 -Width 780
$script:MaqDocBrowse = New-Object System.Windows.Forms.Button
$script:MaqDocBrowse.Text = 'Parcourir...'
$script:MaqDocBrowse.Location = New-Object System.Drawing.Point(806, 86)
$script:MaqDocBrowse.Size = New-Object System.Drawing.Size(100, 27)
$script:MaqDocBrowse.UseVisualStyleBackColor = $false
$script:MaqDocBrowse.BackColor = [System.Drawing.Color]::FromArgb(230, 242, 252)
$script:MaqDocBrowse.Add_Click({
    $dialog = New-Object System.Windows.Forms.OpenFileDialog
    $dialog.Filter = 'PowerPoint (*.pptx;*.pptm)|*.pptx;*.pptm'
    $dialog.FileName = [System.IO.Path]::GetFileName($script:MaqDocBox.Text)
    if ($dialog.ShowDialog() -eq 'OK') {
        $script:MaqDocBox.Text = $dialog.FileName
    }
})
[void]$script:UiParent.Controls.Add($script:MaqDocBrowse)

[void](Add-FieldLabel -Text 'Fichier de sortie' -X 16 -Y 124)
$script:MaqOutputBox = Add-FieldBox -Text (Get-MaqOutputPath $script:MaqDocBox.Text) -X 16 -Y 144 -Width 780
$script:MaqDocBox.Add_TextChanged({
    $script:MaqOutputBox.Text = Get-MaqOutputPath $script:MaqDocBox.Text
})
$script:MaqOutputBrowse = New-Object System.Windows.Forms.Button
$script:MaqOutputBrowse.Text = 'Parcourir...'
$script:MaqOutputBrowse.Location = New-Object System.Drawing.Point(806, 142)
$script:MaqOutputBrowse.Size = New-Object System.Drawing.Size(100, 27)
$script:MaqOutputBrowse.UseVisualStyleBackColor = $false
$script:MaqOutputBrowse.BackColor = [System.Drawing.Color]::FromArgb(230, 242, 252)
$script:MaqOutputBrowse.Add_Click({
    $dialog = New-Object System.Windows.Forms.SaveFileDialog
    $dialog.Filter = 'PowerPoint (*.pptx)|*.pptx|PowerPoint macro (*.pptm)|*.pptm'
    $dialog.FileName = [System.IO.Path]::GetFileName($script:MaqOutputBox.Text)
    if ($dialog.ShowDialog() -eq 'OK') {
        $script:MaqOutputBox.Text = $dialog.FileName
    }
})
[void]$script:UiParent.Controls.Add($script:MaqOutputBrowse)

$script:MaqRunButton = New-Object System.Windows.Forms.Button
$script:MaqRunButton.Text = 'Lancer le traitement'
$script:MaqRunButton.Location = New-Object System.Drawing.Point(16, 184)
$script:MaqRunButton.Size = New-Object System.Drawing.Size(890, 32)
$script:MaqRunButton.UseVisualStyleBackColor = $false
$script:MaqRunButton.BackColor = [System.Drawing.Color]::FromArgb(255, 205, 205)
$script:MaqRunButton.Add_Click({ Start-MaqGxExport })
[void]$script:UiParent.Controls.Add($script:MaqRunButton)

[void](Add-FieldLabel -Text 'Journal' -X 16 -Y 226)
$script:MaqJournal = New-Object System.Windows.Forms.RichTextBox
$script:MaqJournal.ReadOnly = $true
$script:MaqJournal.Location = New-Object System.Drawing.Point(16, 248)
$script:MaqJournal.Size = New-Object System.Drawing.Size(890, 354)
$script:MaqJournal.BackColor = [System.Drawing.Color]::White
$script:MaqJournal.Font = New-Object System.Drawing.Font('Consolas', 9)
[void]$script:UiParent.Controls.Add($script:MaqJournal)

$form.Add_Shown({
    $form.BeginInvoke([action]{
        $driveStatus = Get-DriveOAuthStatus
        if ($driveStatus.Ok) {
            Add-Journal -Text ('Identifiants Drive locaux trouvés : ' + $driveStatus.Path) -Color ([System.Drawing.Color]::DarkGreen) -Box $script:DriveJournal
        }
        else {
            Add-Journal -Text $driveStatus.Message -Color ([System.Drawing.Color]::DarkRed) -Box $script:DriveJournal
        }
        $trigStatus = Get-TrigAutomationStatus
        if ($trigStatus.Ok) {
            Add-Journal -Text ('Configuration automation locale trouvée : ' + $trigStatus.Path) -Color ([System.Drawing.Color]::DarkGreen) -Box $script:DriveJournal
        }
        else {
            Add-Journal -Text $trigStatus.Message -Color ([System.Drawing.Color]::DarkRed) -Box $script:DriveJournal
        }
        Add-Journal -Text "Test d'accès aux deux fichiers..."
        Start-ExcelRead
    }) | Out-Null
})
$form.Add_FormClosing({
    # La lecture Excel en arriere-plan peut etre bloquee dans un appel COM (SharePoint) :
    # la fenetre disparait tout de suite, l'arret propre se poursuit ensuite.
    $form.Hide()
    Stop-ExcelRead
})
[void]$form.ShowDialog()
$form.Dispose()
