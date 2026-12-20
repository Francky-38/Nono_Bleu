#Requires -Version 5.1
# Plans (couples FT / n° de plan) d'une affaire, lus dans le fichier BE (.xlsm) de son dossier, onglet "Synthèse".
# Le classeur est lu sans Excel (c'est un zip), en lecture seule, même s'il est ouvert dans Excel.
# Utilisé par la ramasse des commandes (CommandeCore.ps1) et par l'onglet "Récup info dans fic BE" de l'Application de test.
# Liste des FT recherchées : _CONFIG\commandes.ps1 (FtListe).

function ConvertTo-BeColumnIndex {
    param([string]$Letters)
    $number = 0
    foreach ($ch in ([string]$Letters).Trim().ToUpperInvariant().ToCharArray()) {
        if ($ch -lt 'A' -or $ch -gt 'Z') {
            throw "Colonne invalide : $Letters"
        }
        $number = ($number * 26) + ([int]$ch - 64)
    }
    if ($number -lt 1) {
        throw "Colonne invalide : $Letters"
    }
    return $number
}
function ConvertTo-BeColumnLetter {
    param([int]$Index)
    $letters = ''
    while ($Index -gt 0) {
        $rest = ($Index - 1) % 26
        $letters = [string][char](65 + $rest) + $letters
        $Index = [int][Math]::Floor(($Index - 1) / 26)
    }
    return $letters
}

function Get-BeFtList {
    # Liste de FT (séparées par virgule, point-virgule, / ou espace), sans doublon, dans l'ordre saisi.
    param($Text)
    $list = New-Object System.Collections.Generic.List[string]
    foreach ($item in @($Text)) {
        foreach ($part in [regex]::Split([string]$item, '[\s/;,]+')) {
            $ft = $part.Trim()
            if ($ft.Length -gt 0 -and -not ($list -contains $ft)) {
                [void]$list.Add($ft)
            }
        }
    }
    return @($list.ToArray())
}

function Get-BeOrderFromPath {
    # N° de commande (ex. 202501643SA) lu dans le chemin : la dernière occurrence, la plus proche du dossier.
    param([string]$Path)
    $found = ''
    foreach ($match in [regex]::Matches([string]$Path, '(?<!\d)\d{9}[A-Za-z]{2}(?![A-Za-z])')) {
        $found = $match.Value.ToUpperInvariant()
    }
    return $found
}

function Find-BeWorkbook {
    # Fichier .xlsm dont le nom contient le n° de commande ; plusieurs : le plus récent.
    # Recherche dans le dossier uniquement (pas dans les sous-dossiers) : aucun fichier trouvé = aucun traitement.
    param([string]$Folder, [string]$Order)
    $result = [pscustomobject]@{ File = $null; Candidates = 0; Found = @() }
    $all = @(Get-ChildItem -LiteralPath $Folder -Filter '*.xlsm' -File -ErrorAction SilentlyContinue |
        Where-Object { -not $_.Name.StartsWith('~$') })
    $result.Found = @($all | ForEach-Object { $_.Name })
    $matching = @($all | Where-Object { $_.Name.IndexOf($Order, [System.StringComparison]::OrdinalIgnoreCase) -ge 0 } |
        Sort-Object -Property LastWriteTime -Descending)
    if ($matching.Count -gt 0) {
        $result.File = $matching[0]
        $result.Candidates = $matching.Count
    }
    return $result
}

function Get-BeCell {
    param($Cells, [int]$Row, [int]$Column)
    $key = "${Row}:${Column}"
    if ($Cells.ContainsKey($key)) {
        return [string]$Cells[$key]
    }
    return ''
}

function Get-OpenXmlText {
    # Texte d'un <si> ou <is> : <t> direct ou <r><t>, sans le texte phonétique (<rPh>).
    param($Element, $NameT, $NameR)
    $builder = New-Object System.Text.StringBuilder
    foreach ($child in $Element.Elements()) {
        if ($child.Name -eq $NameT) {
            [void]$builder.Append($child.Value)
        }
        elseif ($child.Name -eq $NameR) {
            foreach ($part in $child.Elements($NameT)) {
                [void]$builder.Append($part.Value)
            }
        }
    }
    return $builder.ToString()
}

function Read-XlsxSheetCells {
    # Lit un onglet d'un classeur .xlsx/.xlsm sans Excel (le fichier est un zip) : lecture seule, partage autorisé.
    # Retourne les cellules non vides dans une table "ligne:colonne" -> texte.
    param([string]$Path, [string]$SheetName)

    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    Add-Type -AssemblyName System.Xml.Linq
    $main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    $nameT = [System.Xml.Linq.XName]::Get('t', $main)
    $nameR = [System.Xml.Linq.XName]::Get('r', $main)
    $nameV = [System.Xml.Linq.XName]::Get('v', $main)
    $nameIs = [System.Xml.Linq.XName]::Get('is', $main)
    $element = [System.Xml.XmlNodeType]::Element
    $settings = New-Object System.Xml.XmlReaderSettings
    $settings.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit

    $stream = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    $zip = $null
    try {
        try {
            $zip = New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Read)
        }
        catch {
            throw "Classeur illisible sans Excel (fichier protégé ou corrompu) : $Path"
        }

        $workbookEntry = $zip.GetEntry('xl/workbook.xml')
        $relsEntry = $zip.GetEntry('xl/_rels/workbook.xml.rels')
        if ($null -eq $workbookEntry -or $null -eq $relsEntry) {
            throw 'Classeur illisible (workbook.xml).'
        }
        $workbookDoc = New-Object System.Xml.XmlDocument
        $entryStream = $workbookEntry.Open()
        try { $workbookDoc.Load($entryStream) } finally { $entryStream.Dispose() }
        $relsDoc = New-Object System.Xml.XmlDocument
        $entryStream = $relsEntry.Open()
        try { $relsDoc.Load($entryStream) } finally { $entryStream.Dispose() }

        $sheetNames = New-Object System.Collections.Generic.List[string]
        $relId = ''
        $options = [System.Globalization.CompareOptions]'IgnoreCase,IgnoreNonSpace'
        foreach ($node in @($workbookDoc.GetElementsByTagName('sheet'))) {
            $name = ([string]$node.GetAttribute('name')).Trim()
            [void]$sheetNames.Add($name)
            if ($relId -eq '' -and [string]::Compare($name, $SheetName.Trim(), [System.Globalization.CultureInfo]::InvariantCulture, $options) -eq 0) {
                $relId = [string]$node.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
            }
        }
        if ($relId -eq '') {
            throw ("Onglet '{0}' introuvable. Onglets : {1}" -f $SheetName, ($sheetNames.ToArray() -join ', '))
        }
        $target = ''
        foreach ($rel in @($relsDoc.GetElementsByTagName('Relationship'))) {
            if ([string]$rel.GetAttribute('Id') -eq $relId) {
                $target = ([string]$rel.GetAttribute('Target')).Replace('\', '/').TrimStart('/')
            }
        }
        if ($target -eq '') {
            throw "Onglet '$SheetName' sans relation dans le classeur."
        }
        if (-not $target.StartsWith('xl/')) {
            $target = 'xl/' + $target
        }
        $sheetEntry = $zip.GetEntry($target)
        if ($null -eq $sheetEntry) {
            throw "Feuille introuvable dans le classeur : $target"
        }

        $shared = New-Object System.Collections.Generic.List[string]
        $sharedEntry = $zip.GetEntry('xl/sharedStrings.xml')
        if ($null -ne $sharedEntry) {
            $entryStream = $sharedEntry.Open()
            try {
                $reader = [System.Xml.XmlReader]::Create($entryStream, $settings)
                try {
                    [void]$reader.MoveToContent()
                    while (-not $reader.EOF) {
                        if ($reader.NodeType -eq $element -and $reader.LocalName -eq 'si') {
                            $item = [System.Xml.Linq.XNode]::ReadFrom($reader)
                            [void]$shared.Add((Get-OpenXmlText -Element $item -NameT $nameT -NameR $nameR))
                        }
                        else {
                            [void]$reader.Read()
                        }
                    }
                }
                finally { $reader.Dispose() }
            }
            finally { $entryStream.Dispose() }
        }

        $cells = @{}
        $columnCache = @{}
        $maxRow = 0
        $maxColumn = 0
        $entryStream = $sheetEntry.Open()
        try {
            $reader = [System.Xml.XmlReader]::Create($entryStream, $settings)
            try {
                [void]$reader.MoveToContent()
                while (-not $reader.EOF) {
                    if ($reader.NodeType -ne $element -or $reader.LocalName -ne 'c') {
                        [void]$reader.Read()
                        continue
                    }
                    $cell = [System.Xml.Linq.XNode]::ReadFrom($reader)
                    $refAttribute = $cell.Attribute('r')
                    if ($null -eq $refAttribute) { continue }
                    $ref = [string]$refAttribute.Value
                    if ($ref -notmatch '^([A-Za-z]+)(\d+)$') { continue }
                    $letters = $Matches[1].ToUpperInvariant()
                    $row = [int]$Matches[2]
                    if (-not $columnCache.ContainsKey($letters)) {
                        $columnCache[$letters] = ConvertTo-BeColumnIndex $letters
                    }
                    $column = [int]$columnCache[$letters]

                    $type = ''
                    $typeAttribute = $cell.Attribute('t')
                    if ($null -ne $typeAttribute) { $type = [string]$typeAttribute.Value }
                    $text = ''
                    if ($type -eq 'inlineStr') {
                        $inline = $cell.Element($nameIs)
                        if ($null -ne $inline) {
                            $text = Get-OpenXmlText -Element $inline -NameT $nameT -NameR $nameR
                        }
                    }
                    else {
                        $valueNode = $cell.Element($nameV)
                        if ($null -ne $valueNode) {
                            $raw = [string]$valueNode.Value
                            if ($type -eq 's') {
                                $index = 0
                                if ([int]::TryParse($raw, [ref]$index) -and $index -ge 0 -and $index -lt $shared.Count) {
                                    $text = $shared[$index]
                                }
                            }
                            else {
                                $text = $raw
                            }
                        }
                    }
                    $text = $text.Trim()
                    if ($text.Length -eq 0) { continue }
                    $cells["${row}:${column}"] = $text
                    if ($row -gt $maxRow) { $maxRow = $row }
                    if ($column -gt $maxColumn) { $maxColumn = $column }
                }
            }
            finally { $reader.Dispose() }
        }
        finally { $entryStream.Dispose() }

        return [pscustomobject]@{ Cells = $cells; MaxRow = $maxRow; MaxColumn = $maxColumn }
    }
    finally {
        if ($null -ne $zip) { $zip.Dispose() }
        $stream.Dispose()
    }
}

function Find-BeSyntheseLayout {
    # Contrôle (et recale si besoin) les repères de l'onglet Synthèse à l'ouverture du fichier :
    # - 1re ligne des CT = ligne qui suit la cellule "VARIANTE" (colonne A, en descendant depuis A1) ; attendu : 9 ;
    # - 1re colonne des commandes = 1re cellule contenant un n° de commande (9 chiffres + SA), en allant vers la droite depuis A7 ; attendu : T.
    param(
        $Cells,
        [int]$MaxRow,
        [int]$MaxColumn,
        [int]$ExpectedFirstRow = 9,
        [int]$ExpectedFirstOrderColumn = 20,
        [int]$HeaderRow = 7
    )

    $notes = New-Object System.Collections.Generic.List[object]
    $addNote = {
        param([string]$Text, [bool]$Warning)
        [void]$notes.Add([pscustomobject]@{ Text = $Text; Warning = $Warning })
    }

    $variantRow = 0
    for ($row = 1; $row -le $MaxRow -and $variantRow -eq 0; $row++) {
        if ((Get-BeCell -Cells $Cells -Row $row -Column 1).Equals('VARIANTE', [System.StringComparison]::OrdinalIgnoreCase)) { $variantRow = $row }
    }
    for ($row = 1; $row -le $MaxRow -and $variantRow -eq 0; $row++) {
        if ((Get-BeCell -Cells $Cells -Row $row -Column 1).IndexOf('VARIANTE', [System.StringComparison]::OrdinalIgnoreCase) -ge 0) { $variantRow = $row }
    }
    $firstRow = $ExpectedFirstRow
    if ($variantRow -eq 0) {
        & $addNote ("Cellule VARIANTE introuvable en colonne A : début des CT conservé en ligne {0}." -f $ExpectedFirstRow) $true
    }
    elseif (($variantRow + 1) -eq $ExpectedFirstRow) {
        & $addNote ("Début des CT confirmé : ligne {0} (VARIANTE en A{1})." -f $ExpectedFirstRow, $variantRow) $false
    }
    else {
        $firstRow = $variantRow + 1
        & $addNote ("Début des CT recalé : ligne {0} au lieu de {1} (VARIANTE en A{2})." -f $firstRow, $ExpectedFirstRow, $variantRow) $true
    }

    $orderPattern = '^\d{9}SA$'
    $firstColumn = 0
    for ($column = 1; $column -le $MaxColumn; $column++) {
        if ((Get-BeCell -Cells $Cells -Row $HeaderRow -Column $column) -match $orderPattern) {
            $firstColumn = $column
            break
        }
    }
    $firstOrderColumn = $ExpectedFirstOrderColumn
    if ($firstColumn -eq 0) {
        & $addNote ("Aucun n° de commande (9 chiffres + SA) trouvé en ligne {0} : début des commandes conservé en colonne {1}." -f $HeaderRow, (ConvertTo-BeColumnLetter $ExpectedFirstOrderColumn)) $true
    }
    else {
        $firstOrderColumn = $firstColumn
        $letter = ConvertTo-BeColumnLetter $firstColumn
        if ($firstColumn -eq $ExpectedFirstOrderColumn) {
            & $addNote ("Début des commandes confirmé : colonne {0} (ligne {1})." -f $letter, $HeaderRow) $false
        }
        else {
            & $addNote ("Début des commandes recalé : colonne {0} au lieu de {1} (ligne {2})." -f $letter, (ConvertTo-BeColumnLetter $ExpectedFirstOrderColumn), $HeaderRow) $true
        }
    }

    return [pscustomobject]@{
        FirstRow         = $firstRow
        FirstOrderColumn = $firstOrderColumn
        HeaderRow        = $HeaderRow
        Notes            = @($notes.ToArray())
    }
}

function Get-BeSynthesePlans {
    # Tableau de l'onglet Synthèse : CT en colonne A (à partir de la ligne 9, les lignes suivantes d'un CT ont la colonne A vide),
    # commandes en ligne 7 à partir de la colonne T, FT en colonne Q, plans dans la colonne qui suit les commandes.
    # 1) le caractère de chaque commande, posé sur la ligne du CT, est reporté sur toutes les lignes de ce CT (en mémoire) ;
    # 2) pour chaque FT demandée, puis chaque commande : lignes de cette FT ayant un caractère -> plans de la colonne des plans (séparés par espace ou /).
    param(
        $Cells,
        [int]$LastRow,
        [string[]]$Ft,
        [int]$HeaderRow = 7,
        [int]$FirstRow = 9,
        [int]$CtColumn = 1,
        [int]$FtColumn = 17,
        [int]$FirstOrderColumn = 20
    )

    $ftWanted = @(Get-BeFtList -Text $Ft)
    if ($ftWanted.Count -eq 0) {
        throw 'Indiquez au moins un numéro de FT.'
    }
    $ftIndex = @{}
    foreach ($wanted in $ftWanted) { $ftIndex[$wanted] = $true }

    $orders = New-Object System.Collections.Generic.List[object]
    $column = $FirstOrderColumn
    while ($true) {
        $header = (Get-BeCell -Cells $Cells -Row $HeaderRow -Column $column) -replace '\s+', ' '
        if ($header -notmatch '^\d{8,}') { break }
        [void]$orders.Add([pscustomobject]@{ Column = $column; Name = $header.Split(' ')[0] })
        $column++
    }
    if ($orders.Count -eq 0) {
        throw ("Aucune commande en ligne {0} à partir de la colonne {1}." -f $HeaderRow, (ConvertTo-BeColumnLetter $FirstOrderColumn))
    }
    $planColumn = $column

    $ctCount = 0
    $current = $null
    for ($row = $FirstRow; $row -le $LastRow; $row++) {
        if ((Get-BeCell -Cells $Cells -Row $row -Column $CtColumn).Length -gt 0) {
            $ctCount++
            $current = @{}
            foreach ($order in $orders) {
                $current[[int]$order.Column] = Get-BeCell -Cells $Cells -Row $row -Column $order.Column
            }
        }
        if ($null -eq $current) { continue }
        foreach ($order in $orders) {
            $mark = [string]$current[[int]$order.Column]
            if ($mark.Length -gt 0) {
                $Cells["${row}:$($order.Column)"] = $mark
            }
        }
    }

    $ftRows = New-Object System.Collections.Generic.List[object]
    for ($row = $FirstRow; $row -le $LastRow; $row++) {
        $ftText = Get-BeCell -Cells $Cells -Row $row -Column $FtColumn
        if ($ftText.Length -eq 0) { continue }
        $rowFts = New-Object System.Collections.Generic.List[string]
        foreach ($token in [regex]::Split($ftText, '[\s/;,]+')) {
            if ($token.Length -gt 0 -and $ftIndex.ContainsKey($token) -and -not $rowFts.Contains($token)) {
                [void]$rowFts.Add($token)
            }
        }
        if ($rowFts.Count -eq 0) { continue }
        $plans = New-Object System.Collections.Generic.List[string]
        foreach ($part in [regex]::Split((Get-BeCell -Cells $Cells -Row $row -Column $planColumn), '[\s/]+')) {
            $plan = $part.Trim()
            if ($plan.Length -gt 0) { [void]$plans.Add($plan) }
        }
        [void]$ftRows.Add([pscustomobject]@{ Row = $row; Fts = @($rowFts.ToArray()); Plans = @($plans.ToArray()) })
    }

    $rows = New-Object System.Collections.Generic.List[object]
    $stats = New-Object System.Collections.Generic.List[object]
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($wanted in $ftWanted) {
        $lineCount = 0
        $planCount = 0
        foreach ($ftRow in $ftRows) {
            if ($ftRow.Fts -contains $wanted) { $lineCount++ }
        }
        foreach ($order in $orders) {
            foreach ($ftRow in $ftRows) {
                if ($ftRow.Fts -notcontains $wanted) { continue }
                $mark = Get-BeCell -Cells $Cells -Row $ftRow.Row -Column $order.Column
                if ($mark.Length -eq 0) { continue }
                foreach ($plan in $ftRow.Plans) {
                    if ($seen.Add("$wanted|$($order.Name)|$mark|$plan")) {
                        [void]$rows.Add([pscustomobject]@{ Ft = $wanted; Commande = $order.Name; Caractere = $mark; Plan = $plan })
                        $planCount++
                    }
                }
            }
        }
        [void]$stats.Add([pscustomobject]@{ Ft = $wanted; Lignes = $lineCount; Plans = $planCount })
    }

    return [pscustomobject]@{
        Orders     = @($orders.ToArray())
        PlanColumn = $planColumn
        CtCount    = $ctCount
        FtRows     = $ftRows.Count
        FtStats    = @($stats.ToArray())
        Rows       = @($rows.ToArray())
    }
}

function Get-BePlansForAffaire {
    # Fichier BE du dossier d'une affaire -> couples FT / plan, par commande.
    # Le n° de commande servant à repérer le fichier est lu dans le chemin du dossier, puis dans $Orders (commandes de l'affaire).
    # Retourne Found = $false si le dossier ne contient aucun .xlsm portant ce n° dans son nom (cas normal : aucun traitement).
    # Lève une exception si le fichier BE existe mais n'est pas lisible (onglet Synthèse absent, fichier protégé...).
    param(
        [string]$Folder,
        [string[]]$Orders = @(),
        [string[]]$Ft
    )

    $result = [pscustomobject]@{
        Found    = $false
        File     = ''
        ByOrder  = @{}
        Notes    = @()
        PlanRows = 0
    }
    if ([string]::IsNullOrWhiteSpace($Folder) -or -not (Test-Path -LiteralPath $Folder -PathType Container)) {
        return $result
    }

    $candidates = New-Object System.Collections.Generic.List[string]
    $fromPath = Get-BeOrderFromPath $Folder
    if ($fromPath.Length -gt 0) { [void]$candidates.Add($fromPath) }
    foreach ($order in @($Orders)) {
        $text = ([string]$order).Trim()
        if ($text.Length -gt 0 -and -not ($candidates -contains $text)) { [void]$candidates.Add($text) }
    }
    $file = $null
    foreach ($candidate in $candidates) {
        $found = Find-BeWorkbook -Folder $Folder -Order $candidate
        if ($null -ne $found.File) { $file = $found.File; break }
    }
    if ($null -eq $file) {
        return $result
    }
    $result.Found = $true
    $result.File = $file.FullName

    $sheet = Read-XlsxSheetCells -Path $file.FullName -SheetName 'Synthèse'
    $layout = Find-BeSyntheseLayout -Cells $sheet.Cells -MaxRow $sheet.MaxRow -MaxColumn $sheet.MaxColumn
    $result.Notes = @($layout.Notes | Where-Object { $_.Warning } | ForEach-Object { [string]$_.Text })
    $plans = Get-BeSynthesePlans -Cells $sheet.Cells -LastRow $sheet.MaxRow -Ft $Ft -HeaderRow $layout.HeaderRow -FirstRow $layout.FirstRow -FirstOrderColumn $layout.FirstOrderColumn

    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($row in @($plans.Rows)) {
        $orderKey = ([string]$row.Commande).Trim().ToUpperInvariant()
        if (-not $seen.Add("$orderKey|$($row.Ft)|$($row.Plan)")) { continue }
        if (-not $result.ByOrder.ContainsKey($orderKey)) {
            $result.ByOrder[$orderKey] = New-Object System.Collections.Generic.List[object]
        }
        [void]$result.ByOrder[$orderKey].Add([pscustomobject]@{ Ft = [string]$row.Ft; Plan = [string]$row.Plan })
        $result.PlanRows++
    }
    return $result
}