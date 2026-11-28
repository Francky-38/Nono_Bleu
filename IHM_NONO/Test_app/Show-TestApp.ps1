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

function Start-EvolPlanExport {
    $oldMarket = $script:EvolOldMarketBox.Text.Trim()
    $market = $script:EvolMarketBox.Text.Trim()
    $rawName = $script:EvolConstitBox.Text.Trim().Trim('"')
    if ([string]::IsNullOrWhiteSpace($oldMarket) -or -not (Test-Path -LiteralPath $oldMarket -PathType Container)) {
        Add-Journal -Text "Dossier de l'ancien marché introuvable." -Color ([System.Drawing.Color]::DarkRed) -Box $script:EvolJournal
        return
    }
    if ([string]::IsNullOrWhiteSpace($market) -or -not (Test-Path -LiteralPath $market -PathType Container)) {
        Add-Journal -Text 'Dossier du nouveau marché introuvable.' -Color ([System.Drawing.Color]::DarkRed) -Box $script:EvolJournal
        return
    }
    $fileName = [System.IO.Path]::GetFileName($rawName)
    if ([string]::IsNullOrWhiteSpace($fileName)) {
        Add-Journal -Text 'Indiquez le nom du fichier de constit.' -Color ([System.Drawing.Color]::DarkRed) -Box $script:EvolJournal
        return
    }
    $constit = Join-Path (Join-Path $market '12- Dossier Suivi Marche') $fileName
    if (-not (Test-Path -LiteralPath $constit -PathType Leaf)) {
        Add-Journal -Text "Fichier de constit introuvable : $constit" -Color ([System.Drawing.Color]::DarkRed) -Box $script:EvolJournal
        return
    }

    try {
        $core = Join-Path $script:NonoRoot 'Préparation_export\compare_export\lib\NomenclatureCompareCore.ps1'
        . $core
        Add-Journal -Text "Lecture des plans et de $fileName..." -Color ([System.Drawing.Color]::DarkGreen) -Box $script:EvolJournal
        $warnings = New-Object System.Collections.Generic.List[string]
        $sheet = Build-EvolPlansSheet -OldMarketPath $oldMarket -NewMarketPath $market -ConstitPath $constit -Warnings $warnings
        foreach ($warning in $warnings) {
            Add-Journal -Text $warning -Color ([System.Drawing.Color]::DarkOrange) -Box $script:EvolJournal
        }
        $grid = New-Object System.Collections.Generic.List[object]
        [void]$grid.Add($sheet.Header)
        foreach ($line in $sheet.Rows) {
            [void]$grid.Add($line)
        }
        $output = Join-Path (Join-Path $market '12- Dossier Suivi Marche') 'sortie.xlsx'
        $bytes = [Nono.XlsxMemoryIO]::WriteNamedSheet('EvolPlans', $grid, 14)
        if (Test-Path -LiteralPath $output) {
            Remove-Item -LiteralPath $output -Force
        }
        [System.IO.File]::WriteAllBytes($output, $bytes)
        Add-Journal -Text ("EvolPlans : {0} ancien(s), {1} nouveau(x), {2} évolution(s)." -f $sheet.Removed, $sheet.Added, $sheet.Evolved) -Color ([System.Drawing.Color]::DarkBlue) -Box $script:EvolJournal
        Add-Journal -Text "Fichier écrit : $output" -Color ([System.Drawing.Color]::DarkGreen) -Box $script:EvolJournal
    }
    catch {
        Add-Journal -Text $_.Exception.Message -Color ([System.Drawing.Color]::DarkRed) -Box $script:EvolJournal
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

$evolPage = New-Object System.Windows.Forms.TabPage
$evolPage.Text = 'Evol plan'
$evolPage.BackColor = [System.Drawing.Color]::White
$evolPage.UseVisualStyleBackColor = $false
$networkPage = New-Object System.Windows.Forms.TabPage
$networkPage.Text = 'Fic sur réseau'
$networkPage.BackColor = [System.Drawing.Color]::White
$networkPage.UseVisualStyleBackColor = $false
[void]$tabs.TabPages.Add($evolPage)
[void]$tabs.TabPages.Add($networkPage)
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

$script:UiParent = $evolPage
$tabs.SelectedTab = $evolPage

[void](Add-FieldLabel -Text "Dossier de l'ancien Marché" -X 16 -Y 12)
$script:EvolOldMarketBox = Add-FieldBox -Text "C:\Users\franc\Projects\__Exemple d'arbo_pour Nono_bleu\Exemple Marche sur serveur\AIDE BUS\ALCIS TOULOUSE 12M 22P GAZ ADAS 202501643SA" -X 16 -Y 32 -Width 780
$script:EvolOldBrowseButton = New-Object System.Windows.Forms.Button
$script:EvolOldBrowseButton.Text = 'Parcourir...'
$script:EvolOldBrowseButton.Location = New-Object System.Drawing.Point(806, 30)
$script:EvolOldBrowseButton.Size = New-Object System.Drawing.Size(100, 27)
$script:EvolOldBrowseButton.UseVisualStyleBackColor = $false
$script:EvolOldBrowseButton.BackColor = [System.Drawing.Color]::FromArgb(230, 242, 252)
$script:EvolOldBrowseButton.Add_Click({
    $dialog = New-Object System.Windows.Forms.FolderBrowserDialog
    $dialog.Description = "Dossier de l'ancien marché"
    $dialog.ShowNewFolderButton = $false
    if ($dialog.ShowDialog() -eq 'OK') {
        $script:EvolOldMarketBox.Text = $dialog.SelectedPath
    }
})
[void]$script:UiParent.Controls.Add($script:EvolOldBrowseButton)

[void](Add-FieldLabel -Text 'Dossier du nouveau Marché' -X 16 -Y 68)
$script:EvolMarketBox = Add-FieldBox -Text "C:\Users\franc\Projects\__Exemple d'arbo_pour Nono_bleu\Exemple Marche sur serveur\AIDE BUS\ANGERS 12M ADAS 202600463SA" -X 16 -Y 88 -Width 780
$script:EvolBrowseButton = New-Object System.Windows.Forms.Button
$script:EvolBrowseButton.Text = 'Parcourir...'
$script:EvolBrowseButton.Location = New-Object System.Drawing.Point(806, 86)
$script:EvolBrowseButton.Size = New-Object System.Drawing.Size(100, 27)
$script:EvolBrowseButton.UseVisualStyleBackColor = $false
$script:EvolBrowseButton.BackColor = [System.Drawing.Color]::FromArgb(230, 242, 252)
$script:EvolBrowseButton.Add_Click({
    $dialog = New-Object System.Windows.Forms.FolderBrowserDialog
    $dialog.Description = 'Dossier du nouveau marché'
    $dialog.ShowNewFolderButton = $false
    if ($dialog.ShowDialog() -eq 'OK') {
        $script:EvolMarketBox.Text = $dialog.SelectedPath
    }
})
[void]$script:UiParent.Controls.Add($script:EvolBrowseButton)

[void](Add-FieldLabel -Text 'Nom du fichier de constit' -X 16 -Y 124)
$script:EvolConstitBox = Add-FieldBox -Text 'Exemple de FDC.xlsx' -X 210 -Y 120 -Width 420
[void](Add-FieldLabel -Text 'à côté de COLONNE C et PLAN ELEC — onglet decomposition_dossier' -X 16 -Y 150)

$script:EvolRunButton = New-Object System.Windows.Forms.Button
$script:EvolRunButton.Text = 'Générer sortie.xlsx'
$script:EvolRunButton.Location = New-Object System.Drawing.Point(16, 178)
$script:EvolRunButton.Size = New-Object System.Drawing.Size(890, 32)
$script:EvolRunButton.UseVisualStyleBackColor = $false
$script:EvolRunButton.BackColor = [System.Drawing.Color]::FromArgb(255, 205, 205)
$script:EvolRunButton.Add_Click({ Start-EvolPlanExport })
[void]$script:UiParent.Controls.Add($script:EvolRunButton)

[void](Add-FieldLabel -Text 'Journal' -X 16 -Y 220)
$script:EvolJournal = New-Object System.Windows.Forms.RichTextBox
$script:EvolJournal.ReadOnly = $true
$script:EvolJournal.Location = New-Object System.Drawing.Point(16, 242)
$script:EvolJournal.Size = New-Object System.Drawing.Size(890, 360)
$script:EvolJournal.BackColor = [System.Drawing.Color]::White
$script:EvolJournal.Font = New-Object System.Drawing.Font('Consolas', 9)
[void]$script:UiParent.Controls.Add($script:EvolJournal)

$form.Add_Shown({
    $form.BeginInvoke([action]{
        Add-Journal -Text "Test d'accès aux deux fichiers..."
        Start-ExcelRead
    }) | Out-Null
})
$form.Add_FormClosing({
    Stop-ExcelRead
})
[void]$form.ShowDialog()
$form.Dispose()
