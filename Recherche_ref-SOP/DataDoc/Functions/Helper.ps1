<#
.SYNOPSIS
    Exemple de fonction PowerShell réutilisable

.DESCRIPTION
    Cette fonction démontre la structure recommandée pour les fonctions du projet

.PARAMETER Message
    Le message à afficher

.EXAMPLE
    Get-WelcomeMessage -Message "Bienvenue!"
#>

<#
.SYNOPSIS
    Récupère la version du projet depuis les tags Git

.DESCRIPTION
    Utilise git describe pour obtenir le tag le plus récent du projet

.EXAMPLE
    Get-ProjectVersion
#>

function Get-ProjectVersion {
    try {
        $projectRoot = Split-Path -Path $PSScriptRoot -Parent
        $gitCommand = Get-Command -Name git -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($gitCommand) {
            $startInfo = New-Object System.Diagnostics.ProcessStartInfo
            $startInfo.FileName = $gitCommand.Source
            $startInfo.Arguments = 'describe --tags --abbrev=0'
            $startInfo.WorkingDirectory = $projectRoot
            $startInfo.UseShellExecute = $false
            $startInfo.CreateNoWindow = $true
            $startInfo.RedirectStandardOutput = $true
            $startInfo.RedirectStandardError = $true

            $process = New-Object System.Diagnostics.Process
            $process.StartInfo = $startInfo
            [void]$process.Start()
            $latestTag = $process.StandardOutput.ReadToEnd().Trim()
            [void]$process.StandardError.ReadToEnd()
            $process.WaitForExit()

            if ($process.ExitCode -eq 0 -and -not [string]::IsNullOrWhiteSpace($latestTag)) {
                return ($latestTag -replace '^v', '')
            }
        }
    }
    catch {
    }
    return $Global:ProjectVersion
}

function Get-WelcomeMessage {
    param(
        [string]$Message = "Bienvenue !"
    )

    Write-Host $Message -ForegroundColor DarkCyan
}

<#
.SYNOPSIS
    Affiche les informations du système

.DESCRIPTION
    Récupère et affiche les informations système

.EXAMPLE
    Get-SystemInfo
#>

function Get-SystemInfo {
    Write-Host "`n--- Informations Système ---" -ForegroundColor DarkYellow
    Write-Host "Nom d'hôte: $(hostname)" -ForegroundColor Black
    Write-Host "PowerShell: $($PSVersionTable.PSVersion)" -ForegroundColor Black
    Write-Host "OS: $([System.Environment]::OSVersion.VersionString)" -ForegroundColor Black
    Write-Host "Utilisateur: $($env:USERNAME)" -ForegroundColor Black
    Write-Host "Répertoire: $(Get-Location)" -ForegroundColor Black
}


<#
.SYNOPSIS
    Construit les index de recherche en mémoire à partir des entrées brutes (usage interne)

.DESCRIPTION
    Crée ReferenceIndex, AffaireIndex et PagesFlat pour la recherche rapide.
#>
function Build-SearchIndexes {
    param([Parameter(Mandatory=$true)] $AllEntries)

    $ReferenceIndex = @{}
    $AffaireIndex = @{}
    $PagesFlat = @()

    foreach ($Entry in $AllEntries) {
        $Affaire = $Entry.Affaire
        if (-not $AffaireIndex.ContainsKey($Affaire)) {
            $AffaireIndex[$Affaire] = @()
        }

        foreach ($Page in $Entry.Pages) {
            # Extraire les valeurs des références pour stocker uniquement les strings
            $ReferenceValues = @($Page.References | ForEach-Object { $_.Value })
            
            $PageKey = @{
                Affaire = $Entry.Affaire
                Poste = $Entry.Poste
                SOP = $Entry.SOP
                Path = $Entry.Path
                DateModification = $Entry.DateModification
                Auteur = $Entry.Auteur
                PageName = $Page.Name
                References = $ReferenceValues  # Stocker les valeurs uniquement pour la recherche
                ReferenceDetails = $Page.References  # Garder les détails (Value+Type) pour les affichages
                PageNumber = if ($Page.Name -match 'slide(\d+)') { [int]$Matches[1] } else { 0 }
            }

            $PagesFlat += $PageKey
            $AffaireIndex[$Affaire] += $PageKey

            foreach ($RefDetail in $Page.References) {
                $RefValue = $RefDetail.Value
                if (-not $ReferenceIndex.ContainsKey($RefValue)) {
                    $ReferenceIndex[$RefValue] = @()
                }
                $ReferenceIndex[$RefValue] += $PageKey
            }
        }
    }

    return @{
        AllEntries = $AllEntries
        ReferenceIndex = $ReferenceIndex
        AffaireIndex = $AffaireIndex
        PagesFlat = $PagesFlat
    }
}

<#
.SYNOPSIS
    Charge les données pré-indexées depuis un fichier ZIP

.DESCRIPTION
    Extrait le CLIXML du ZIP et charge les index en memoire (format genere par le Drainer / Export-PptxReferencesFromTree)

.PARAMETER DataPath
    Chemin du fichier ZIP (avec ou sans extension .zip)

.EXAMPLE
    $SearchIndex = New-SearchIndex -DataPath "D:\W\Iveco\RefServeur"
#>

function New-SearchIndex {
    param(
        [string]$DataPath
    )

    $StartLoadTime = Get-Date
    Write-Host "Chargement des donnees ZIP..." -ForegroundColor DarkYellow

    $ZipPath = if ([System.IO.Path]::HasExtension($DataPath)) { $DataPath } else { "$DataPath.zip" }
    if (-not (Test-Path $ZipPath)) {
        Write-Host "Erreur: Le fichier '$ZipPath' n'existe pas" -ForegroundColor Red
        return $null
    }

    try {
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $ZipArchive = [System.IO.Compression.ZipFile]::OpenRead($ZipPath)
        try {
            $ClixmlEntry = $ZipArchive.Entries | Where-Object { $_.Name -like "*.clixml" } | Select-Object -First 1
            if (-not $ClixmlEntry) {
                Write-Host "Erreur: Aucun fichier .clixml dans l'archive ZIP" -ForegroundColor Red
                return $null
            }
            $TempFile = [System.IO.Path]::GetTempFileName()
            $TempClixml = [System.IO.Path]::ChangeExtension($TempFile, "clixml")
            Remove-Item $TempFile -Force -ErrorAction SilentlyContinue
            $EntryStream = $ClixmlEntry.Open()
            try {
                $FileStream = [System.IO.File]::Create($TempClixml)
                try {
                    $EntryStream.CopyTo($FileStream)
                }
                finally {
                    $FileStream.Close()
                }
            }
            finally {
                $EntryStream.Close()
            }
            try {
                $SearchIndex = Import-Clixml -Path $TempClixml
            }
            finally {
                Remove-Item $TempClixml -Force -ErrorAction SilentlyContinue
            }
        }
        finally {
            $ZipArchive.Dispose()
        }
    }
    catch {
        Write-Host "Erreur lors du chargement: $_" -ForegroundColor Red
        return $null
    }

    $LoadTime = (Get-Date) - $StartLoadTime
    Write-Host "  Donnees chargees: $($SearchIndex.PagesFlat.Count) pages, $($SearchIndex.ReferenceIndex.Count) references uniques" -ForegroundColor DarkCyan
    Write-Host "  Temps de chargement: $($LoadTime.TotalSeconds) secondes" -ForegroundColor DarkCyan

    return $SearchIndex
}

<#
.SYNOPSIS
    Retourne l'ensemble des references de type 'H' pour un marche (Affaire)

.PARAMETER SearchIndex
    Index de recherche charge par New-SearchIndex

.PARAMETER Affaire
    Nom de l'affaire/marche
#>
function Get-MarketHReferences {
    param(
        [Parameter(Mandatory=$true)] $SearchIndex,
        [Parameter(Mandatory=$true)] [string]$Affaire
    )
    $Result = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    if (-not $SearchIndex.AffaireIndex -or -not $SearchIndex.AffaireIndex.ContainsKey($Affaire)) {
        return @($Result)
    }
    foreach ($Page in $SearchIndex.AffaireIndex[$Affaire]) {
        $Details = $Page.ReferenceDetails
        if (-not $Details) { $Details = @() }
        foreach ($RefDetail in $Details) {
            $Val = if ($RefDetail.Value) { $RefDetail.Value } elseif ($RefDetail["Value"]) { $RefDetail["Value"] } else { $null }
            $Typ = if ($RefDetail.Type) { $RefDetail.Type } elseif ($RefDetail["Type"]) { $RefDetail["Type"] } else { $null }
            if ($Val -and $Typ -eq "H") {
                [void]$Result.Add($Val)
            }
        }
    }
    return @($Result)
}

if (-not ([System.Management.Automation.PSTypeName]'Nono.CommandeModeleScanner').Type) {
    Add-Type -TypeDefinition @'
using System;
using System.Collections;
using System.IO;
using System.Text;

namespace Nono {
    public static class CommandeModeleScanner {
        public static int Scan(Stream input, IDictionary byAffaire, IDictionary byNumero) {
            int filled = 0;
            StreamReader reader = new StreamReader(input, new UTF8Encoding(false), true, 65536, true);
            try {
                if (!SkipToCommandesArray(reader)) {
                    return 0;
                }

                while (true) {
                    int c = SkipWs(reader);
                    if (c == -1 || c == ']') {
                        break;
                    }
                    if (c == ',') {
                        continue;
                    }
                    if (c != '{') {
                        SkipValueFrom(reader, c);
                        continue;
                    }

                    string obj = ReadBalancedObject(reader);
                    string modele = GetStringProp(obj, "Modele");
                    if (string.IsNullOrWhiteSpace(modele)) {
                        continue;
                    }

                    string affaire = GetStringProp(obj, "AffaireDossier");
                    string numero = GetStringProp(obj, "NumeroCommande");
                    if (!string.IsNullOrWhiteSpace(affaire)) {
                        byAffaire[affaire.Trim().ToUpperInvariant()] = modele;
                    }
                    if (!string.IsNullOrWhiteSpace(numero)) {
                        byNumero[numero.Trim().ToUpperInvariant()] = modele;
                    }
                    filled++;
                }
            }
            finally {
                reader.Dispose();
            }
            return filled;
        }

        static int SkipWs(StreamReader reader) {
            int c;
            while ((c = reader.Read()) != -1) {
                if (!char.IsWhiteSpace((char)c)) {
                    return c;
                }
            }
            return -1;
        }

        static string ReadJsonString(StreamReader reader) {
            StringBuilder sb = new StringBuilder();
            int c;
            while ((c = reader.Read()) != -1) {
                if (c == '"') {
                    break;
                }
                if (c != '\\') {
                    sb.Append((char)c);
                    continue;
                }
                int n = reader.Read();
                if (n == -1) {
                    break;
                }
                switch (n) {
                    case '"': sb.Append('"'); break;
                    case '\\': sb.Append('\\'); break;
                    case '/': sb.Append('/'); break;
                    case 'b': sb.Append('\b'); break;
                    case 'f': sb.Append('\f'); break;
                    case 'n': sb.Append('\n'); break;
                    case 'r': sb.Append('\r'); break;
                    case 't': sb.Append('\t'); break;
                    case 'u':
                        int code = 0;
                        for (int i = 0; i < 4; i++) {
                            int h = reader.Read();
                            if (h == -1) {
                                break;
                            }
                            code = (code << 4) + Uri.FromHex((char)h);
                        }
                        sb.Append((char)code);
                        break;
                    default:
                        sb.Append((char)n);
                        break;
                }
            }
            return sb.ToString();
        }

        static string DecodeJsonString(string json, int start, out int end) {
            StringBuilder sb = new StringBuilder();
            int i = start;
            while (i < json.Length) {
                char ch = json[i++];
                if (ch == '"') {
                    break;
                }
                if (ch != '\\') {
                    sb.Append(ch);
                    continue;
                }
                if (i >= json.Length) {
                    break;
                }
                char n = json[i++];
                switch (n) {
                    case '"': sb.Append('"'); break;
                    case '\\': sb.Append('\\'); break;
                    case '/': sb.Append('/'); break;
                    case 'b': sb.Append('\b'); break;
                    case 'f': sb.Append('\f'); break;
                    case 'n': sb.Append('\n'); break;
                    case 'r': sb.Append('\r'); break;
                    case 't': sb.Append('\t'); break;
                    case 'u':
                        int code = 0;
                        for (int k = 0; k < 4 && i < json.Length; k++) {
                            code = (code << 4) + Uri.FromHex(json[i++]);
                        }
                        sb.Append((char)code);
                        break;
                    default:
                        sb.Append(n);
                        break;
                }
            }
            end = i;
            return sb.ToString();
        }

        static string GetStringProp(string json, string name) {
            string needle = "\"" + name + "\"";
            int i = 0;
            while (i < json.Length) {
                int p = json.IndexOf(needle, i, StringComparison.Ordinal);
                if (p < 0) {
                    return null;
                }
                int q = p + needle.Length;
                while (q < json.Length && char.IsWhiteSpace(json[q])) {
                    q++;
                }
                if (q >= json.Length || json[q] != ':') {
                    i = p + 1;
                    continue;
                }
                q++;
                while (q < json.Length && char.IsWhiteSpace(json[q])) {
                    q++;
                }
                if (q < json.Length && json[q] == '"') {
                    int end;
                    return DecodeJsonString(json, q + 1, out end);
                }
                return null;
            }
            return null;
        }

        static string ReadBalancedObject(StreamReader reader) {
            StringBuilder sb = new StringBuilder();
            sb.Append('{');
            int depth = 1;
            bool inString = false;
            bool escape = false;
            int c;
            while ((c = reader.Read()) != -1) {
                sb.Append((char)c);
                if (inString) {
                    if (escape) {
                        escape = false;
                    }
                    else if (c == '\\') {
                        escape = true;
                    }
                    else if (c == '"') {
                        inString = false;
                    }
                    continue;
                }
                if (c == '"') {
                    inString = true;
                }
                else if (c == '{') {
                    depth++;
                }
                else if (c == '}') {
                    depth--;
                    if (depth == 0) {
                        break;
                    }
                }
            }
            return sb.ToString();
        }

        static void SkipBalanced(StreamReader reader, char open, char close) {
            int depth = 1;
            bool inString = false;
            bool escape = false;
            int c;
            while ((c = reader.Read()) != -1) {
                if (inString) {
                    if (escape) {
                        escape = false;
                    }
                    else if (c == '\\') {
                        escape = true;
                    }
                    else if (c == '"') {
                        inString = false;
                    }
                    continue;
                }
                if (c == '"') {
                    inString = true;
                }
                else if (c == open) {
                    depth++;
                }
                else if (c == close) {
                    depth--;
                    if (depth == 0) {
                        return;
                    }
                }
            }
        }

        static void SkipValueFrom(StreamReader reader, int first) {
            if (first == '"') {
                ReadJsonString(reader);
                return;
            }
            if (first == '{') {
                SkipBalanced(reader, '{', '}');
                return;
            }
            if (first == '[') {
                SkipBalanced(reader, '[', ']');
                return;
            }
            int c;
            while ((c = reader.Peek()) != -1) {
                if (c == ',' || c == '}' || c == ']' || char.IsWhiteSpace((char)c)) {
                    return;
                }
                reader.Read();
            }
        }

        static bool SkipToCommandesArray(StreamReader reader) {
            int c = SkipWs(reader);
            if (c != '{') {
                return false;
            }
            while (true) {
                c = SkipWs(reader);
                if (c == -1 || c == '}') {
                    return false;
                }
                if (c == ',') {
                    continue;
                }
                if (c != '"') {
                    SkipValueFrom(reader, c);
                    continue;
                }
                string key = ReadJsonString(reader);
                c = SkipWs(reader);
                if (c != ':') {
                    return false;
                }
                c = SkipWs(reader);
                if (string.Equals(key, "Commandes", StringComparison.Ordinal) && c == '[') {
                    return true;
                }
                SkipValueFrom(reader, c);
            }
        }
    }
}
'@
}

function Get-SopCommandeModeleLookup {
    param(
        [string]$ZipPath
    )

    $lookup = @{
        ByAffaire   = @{}
        ByNumero    = @{}
        Status      = 'OK'
        Detail      = ''
        ModeleCount = 0
    }

    if ([string]::IsNullOrWhiteSpace($ZipPath)) {
        $lookup.Status = 'Absent'
        $lookup.Detail = 'CommandesDbPath non configure'
        return $lookup
    }
    if (-not (Test-Path -LiteralPath $ZipPath)) {
        $lookup.Status = 'Introuvable'
        $lookup.Detail = $ZipPath
        return $lookup
    }

    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $archive = $null
    $stream = $null
    try {
        $archive = [System.IO.Compression.ZipFile]::OpenRead($ZipPath)
        $entry = @($archive.Entries | Where-Object { $_.Name -eq 'commandes-db.json' }) | Select-Object -First 1
        if ($null -eq $entry) {
            $lookup.Status = 'Incomplet'
            $lookup.Detail = 'commandes-db.json absent du ZIP'
            return $lookup
        }

        $stream = $entry.Open()
        [void][Nono.CommandeModeleScanner]::Scan($stream, $lookup.ByAffaire, $lookup.ByNumero)

        $lookup.ModeleCount = @($lookup.ByAffaire.Keys).Count
        if ($lookup.ModeleCount -eq 0) {
            $lookup.Status = 'Vide'
            $lookup.Detail = 'Aucun modele dans commandes-db.json'
        }
        else {
            $lookup.Detail = "$($lookup.ModeleCount) affaire(s) avec modele"
        }
    }
    catch {
        Write-Host "Impossible de charger les modeles commandes : $($_.Exception.Message)" -ForegroundColor DarkYellow
        $lookup.Status = 'Erreur'
        $lookup.Detail = $_.Exception.Message
    }
    finally {
        if ($null -ne $stream) { $stream.Dispose() }
        if ($null -ne $archive) { $archive.Dispose() }
    }

    return $lookup
}

function Resolve-SopCommandeModele {
    param(
        [string]$Affaire,
        $Lookup
    )

    if ($null -eq $Lookup -or [string]::IsNullOrWhiteSpace($Affaire)) {
        return ''
    }

    $key = $Affaire.Trim().ToUpperInvariant()
    if ($Lookup.ByAffaire.ContainsKey($key)) {
        return [string]$Lookup.ByAffaire[$key]
    }
    if ($Lookup.ByNumero.ContainsKey($key)) {
        return [string]$Lookup.ByNumero[$key]
    }

    if ($key -match '(\d+[A-Z0-9]*S[AB])$') {
        $numero = $Matches[1]
        if ($Lookup.ByNumero.ContainsKey($numero)) {
            return [string]$Lookup.ByNumero[$numero]
        }
    }

    foreach ($numero in @($Lookup.ByNumero.Keys)) {
        if ($key.Contains($numero)) {
            return [string]$Lookup.ByNumero[$numero]
        }
    }

    return ''
}

function Get-DataDocAuteurLookup {
    $lookup = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([StringComparer]::OrdinalIgnoreCase)
    $nonoRoot = Split-Path -Parent (Split-Path -Parent (Split-Path -Parent $PSScriptRoot))
    $csvPath = Join-Path $nonoRoot '_DATA\Auteurs.csv'
    if (-not (Test-Path -LiteralPath $csvPath -PathType Leaf)) {
        return $lookup
    }

    $lines = [System.IO.File]::ReadAllLines($csvPath, [System.Text.UTF8Encoding]::new($true))
    $first = $true
    foreach ($line in $lines) {
        if ([string]::IsNullOrWhiteSpace($line)) {
            continue
        }
        $parts = $line.Split(';')
        if ($parts.Count -lt 2) {
            continue
        }
        $pa = $parts[0].Trim()
        $nom = $parts[1].Trim()
        if ($first) {
            $first = $false
            if ($pa -eq 'PA') {
                continue
            }
        }
        if ([string]::IsNullOrWhiteSpace($pa) -or [string]::IsNullOrWhiteSpace($nom)) {
            continue
        }
        if (-not $lookup.ContainsKey($pa)) {
            $lookup[$pa] = $nom
        }
    }

    return $lookup
}

function Resolve-DataDocAuteurName {
    param(
        [AllowNull()]
        [string]$Pa,
        $Lookup
    )

    if ([string]::IsNullOrWhiteSpace($Pa)) {
        return ''
    }
    $key = $Pa.Trim()
    if ($null -ne $Lookup -and $Lookup.ContainsKey($key)) {
        return [string]$Lookup[$key]
    }
    return $key
}

function Get-DataDocCommandeNumber {
    param(
        [AllowNull()]
        [string]$Marche
    )

    if ([string]::IsNullOrWhiteSpace($Marche)) {
        return ''
    }
    $text = $Marche.Trim()
    if ($text.Length -le 11) {
        return $text
    }
    return $text.Substring($text.Length - 11)
}

function Get-DataDocCommandeTokens {
    param([string]$Text)

    $found = New-Object System.Collections.Generic.List[string]
    foreach ($part in ([string]$Text -split ';')) {
        $token = $part.Trim()
        if (-not [string]::IsNullOrWhiteSpace($token)) {
            [void]$found.Add($token)
        }
    }
    $result = New-Object string[] $found.Count
    for ($i = 0; $i -lt $found.Count; $i++) {
        $result[$i] = $found[$i]
    }
    Write-Output -NoEnumerate $result
}

function Test-DataDocCommandeSelected {
    param(
        [AllowNull()][string]$Commande,
        $Tokens
    )

    $tokenList = $Tokens
    if ($null -eq $tokenList) { return $true }
    if ($tokenList -is [string]) { $tokenList = @($tokenList) }
    $pending = 0
    foreach ($token in $tokenList) {
        if (-not [string]::IsNullOrWhiteSpace([string]$token)) { $pending++ }
    }
    if ($pending -eq 0) { return $true }

    $value = ([string]$Commande).Trim()
    if ([string]::IsNullOrWhiteSpace($value)) { return $false }
    foreach ($token in $tokenList) {
        $wanted = ([string]$token).Trim()
        if ([string]::IsNullOrWhiteSpace($wanted)) { continue }
        if ($value.Equals($wanted, [System.StringComparison]::OrdinalIgnoreCase)) { return $true }
        if ($value.Length -ge 6 -and $wanted.Length -ge 6) {
            if ($value.StartsWith($wanted, [System.StringComparison]::OrdinalIgnoreCase)) { return $true }
            if ($wanted.StartsWith($value, [System.StringComparison]::OrdinalIgnoreCase)) { return $true }
        }
    }
    return $false
}

function Get-DataDocCommandeBilanText {
    param($Grid, $Tokens)

    $tokenList = $Tokens
    if ($tokenList -is [string]) { $tokenList = @($tokenList) }
    $lines = New-Object System.Collections.Generic.List[string]
    $hitCount = 0
    $asked = 0
    foreach ($token in $tokenList) {
        $wanted = ([string]$token).Trim()
        if ([string]::IsNullOrWhiteSpace($wanted)) { continue }
        $asked++
        $rows = 0
        if ($null -ne $Grid) {
            foreach ($row in $Grid.Rows) {
                if ($row.IsNewRow) { continue }
                $commande = [string]$row.Cells[1].Value
                if (Test-DataDocCommandeSelected -Commande $commande -Tokens @($wanted)) {
                    $rows++
                }
            }
        }
        if ($rows -gt 0) {
            $hitCount++
            [void]$lines.Add($wanted + ' : ' + $rows + ' ligne(s)')
        }
        else {
            [void]$lines.Add($wanted + ' : absente')
        }
    }
    $title = 'Commandes trouv' + [char]233 + 'es : ' + $hitCount + ' / ' + $asked
    if ($lines.Count -eq 0) { return $title }
    return ($title + "`r`n`r`n" + ($lines.ToArray() -join "`r`n"))
}

<#
.SYNOPSIS
    Interface interactive de recherche de références

.DESCRIPTION
    Affiche un menu interactif pour rechercher des références dans le fichier XML

.PARAMETER DataPath
    Chemin du fichier ZIP (base sans extension ou chemin complet .zip)

.EXAMPLE
    Show-SearchGui -DataPath "D:\W\Iveco\RefServeur"
#>

function Sort-DataDocReferenceGrid {
    param($Grid)

    if ($null -eq $Grid) { return }
    $count = 0
    try { $count = $Grid.Rows.Count } catch { return }
    if ($count -lt 2) { return }

    $items = New-Object System.Collections.Generic.List[object]
    $index = 0
    foreach ($row in $Grid.Rows) {
        if ($row.IsNewRow) { continue }
        $values = New-Object 'object[]' 10
        for ($c = 0; $c -lt 10; $c++) {
            $values[$c] = $row.Cells[$c].Value
        }
        $page = 0
        [void][int]::TryParse(([string]$values[5]), [ref]$page)
        $dateText = [string]$values[7]
        if ([string]::IsNullOrWhiteSpace($dateText)) { $dateText = '' }
        [void]$items.Add([pscustomobject]@{
            Date = $dateText
            Page = $page
            Order = $index
            Values = $values
        })
        $index++
    }

    $sorted = @($items | Sort-Object -Property @{ Expression = 'Date'; Descending = $true }, @{ Expression = 'Page'; Descending = $false }, @{ Expression = 'Order'; Descending = $false })
    $Grid.Rows.Clear()
    foreach ($item in $sorted) {
        $rowIndex = $Grid.Rows.Add()
        for ($c = 0; $c -lt 10; $c++) {
            $Grid.Rows[$rowIndex].Cells[$c].Value = $item.Values[$c]
        }
    }
    try {
        $Grid.Columns['Date'].HeaderCell.SortGlyphDirection = [System.Windows.Forms.SortOrder]::Descending
    }
    catch { }
}

function Show-SearchGui {
    param(
        [string]$DataPath,
        $LoadingUi = $null
    )

    # Charger la configuration (celle du lanceur si deja resolue)
    if (-not [string]::IsNullOrWhiteSpace($global:DataDocConfigPath) -and (Test-Path -LiteralPath $global:DataDocConfigPath)) {
        . $global:DataDocConfigPath
    }
    else {
        $ConfigPath = Join-Path -Path (Split-Path -Path $PSScriptRoot -Parent) -ChildPath "..\..\_CONFIG\datadoc_EG.ps1"
        $ConfigPath = [System.IO.Path]::GetFullPath($ConfigPath)
        if (Test-Path -Path $ConfigPath) {
            $global:DataDocConfigPath = $ConfigPath
            . $ConfigPath
        }
    }


    # Charger les assemblies
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing

    $guiLoadingPath = Join-Path -Path $PSScriptRoot -ChildPath "GuiLoading.ps1"
    if (-not (Get-Command New-DataDocLoadingUi -ErrorAction SilentlyContinue) -and (Test-Path -LiteralPath $guiLoadingPath)) {
        . $guiLoadingPath
    }

    if ([string]::IsNullOrEmpty($DataPath)) {
        $DataPath = $Config.ExtractXmlDataPath
    }

    if ($null -eq $LoadingUi) {
        $iconPath = Join-Path -Path (Split-Path -Path $PSScriptRoot -Parent) -ChildPath "nono bleu.ico"
        $LoadingUi = New-DataDocLoadingUi -Title ("Recherche SOP avec r" + [char]233 + "f" + [char]233 + "rence") -Width 1360 -Height 575 -IconPath $iconPath
        Show-DataDocLoadingUi -Context $LoadingUi
    }

    if (-not (Test-DataDocLoadingUiOpen -Context $LoadingUi)) {
        return
    }

    $Form = $LoadingUi.Form
    $Form.Size = New-Object System.Drawing.Size(1360, 575)
    if ($null -ne $Config -and $Config.ContainsKey('FormBackColor')) {
        $Form.BackColor = [System.Drawing.Color]::($Config.FormBackColor)
    }

    $ZipPath = if ([System.IO.Path]::HasExtension($DataPath)) { $DataPath } else { "$DataPath.zip" }
    if (-not (Test-Path $ZipPath)) {
        [System.Windows.Forms.MessageBox]::Show("Erreur: Le fichier ZIP '$ZipPath' n'existe pas", "Erreur", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
        Close-DataDocLoadingUi -Context $LoadingUi
        return
    }

    Update-DataDocLoadingUi -Context $LoadingUi -Text 'Chargement de la base...'
    $refLoadStart = Get-Date
    $SearchIndex = New-SearchIndex -DataPath $DataPath
    $refLoadSeconds = [Math]::Round(((Get-Date) - $refLoadStart).TotalSeconds, 1)
    if ($null -eq $SearchIndex) {
        [System.Windows.Forms.MessageBox]::Show("Impossible de charger l'index de recherche.", "Erreur", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
        Close-DataDocLoadingUi -Context $LoadingUi
        return
    }
    $ReferenceIndex = $SearchIndex.ReferenceIndex
    $AffaireIndex = $SearchIndex.AffaireIndex
    $PagesFlat = $SearchIndex.PagesFlat

    $commandeDbPath = ''
    if ($null -ne $Config -and $Config.ContainsKey('CommandesDbPath')) {
        $commandeDbPath = [string]$Config.CommandesDbPath
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    Update-DataDocLoadingUi -Context $LoadingUi -Text ('Chargement des mod' + [char]232 + 'les...')
    $CommandeModeleLookup = Get-SopCommandeModeleLookup -ZipPath $commandeDbPath
    $AuteurLookup = Get-DataDocAuteurLookup

    $Version = Get-ProjectVersion
    $Form.Text = "Recherche SOP avec r" + [char]233 + "f" + [char]233 + "rence - V$Version"
    $IconPath = Join-Path -Path (Split-Path -Path $PSScriptRoot -Parent) -ChildPath "nono bleu.ico"
    if ($null -eq $Form.Icon -and (Test-Path -Path $IconPath)) {
        Set-DataDocFormIcon -Form $Form -IconPath $IconPath
    }

    Update-DataDocLoadingUi -Context $LoadingUi -Text ('Pr' + [char]233 + "paration de l'interface...")

    # Panel supérieur (recherche) :
    # Référence(s) | Crit. Marché | Page/Doc (empilés) | tt/partie (empilés) | boutons | icône | Base
    $SearchPanel = New-Object System.Windows.Forms.Panel
    $SearchPanel.Location = New-Object System.Drawing.Point(10, 10)
    $SearchPanel.Size = New-Object System.Drawing.Size(1320, 58)
    $SearchPanel.BackColor = [System.Drawing.Color]::White
    $SearchPanel.BorderStyle = "Fixed3D"
    
    # Ajouter une info-bulle sur le SearchPanel avec le nom du développeur
    $ToolTip = New-Object System.Windows.Forms.ToolTip
    $ToolTip.SetToolTip($SearchPanel, "D" + [char]233 + "velopp" + [char]233 + " par : Franck Ginhoux")

    # Label pour Références
    $Label = New-Object System.Windows.Forms.Label
    $Label.Text = "R" + [char]233 + "f" + [char]233 + "rence(s):"
    $Label.Location = New-Object System.Drawing.Point(8, 18)
    $Label.Size = New-Object System.Drawing.Size(95, 20)
    $Label.Font = New-Object System.Drawing.Font("Arial", 10, [System.Drawing.FontStyle]::Bold)

    # TextBox pour Références
    $TextBox = New-Object System.Windows.Forms.TextBox
    $TextBox.Location = New-Object System.Drawing.Point(103, 16)
    $TextBox.Size = New-Object System.Drawing.Size(344, 25)
    $TextBox.Font = New-Object System.Drawing.Font("Arial", 10)

    # Label pour Crit. Marché
    $LabelMarket = New-Object System.Windows.Forms.Label
    $LabelMarket.Text = "Crit. March" + [char]233 + ":"
    $LabelMarket.Location = New-Object System.Drawing.Point(456, 18)
    $LabelMarket.Size = New-Object System.Drawing.Size(95, 20)
    $LabelMarket.Font = New-Object System.Drawing.Font("Arial", 10, [System.Drawing.FontStyle]::Bold)

    # Ajouter une info-bulle sur le LabelMarket pour aider à la saisie
    $ToolTip = New-Object System.Windows.Forms.ToolTip
    $ToolTip.SetToolTip($LabelMarket, "_ pour exclure le crit" + [char]232 + "re")

    # TextBox pour Crit. Marché
    $TextBoxMarket = New-Object System.Windows.Forms.TextBox
    $TextBoxMarket.Location = New-Object System.Drawing.Point(554, 16)
    $TextBoxMarket.Size = New-Object System.Drawing.Size(72, 25)
    $TextBoxMarket.Font = New-Object System.Drawing.Font("Arial", 10)

    $LabelCmd = New-Object System.Windows.Forms.Label
    $LabelCmd.Text = "Cmd(s):"
    $LabelCmd.Location = New-Object System.Drawing.Point(634, 18)
    $LabelCmd.Size = New-Object System.Drawing.Size(62, 20)
    $LabelCmd.Font = New-Object System.Drawing.Font("Arial", 10, [System.Drawing.FontStyle]::Bold)
    $ToolTip.SetToolTip($LabelCmd, "Plusieurs commandes separees par ;")

    $TextBoxCmd = New-Object System.Windows.Forms.TextBox
    $TextBoxCmd.Location = New-Object System.Drawing.Point(698, 16)
    $TextBoxCmd.Size = New-Object System.Drawing.Size(187, 25)
    $TextBoxCmd.Font = New-Object System.Drawing.Font("Arial", 10)

    $script:SopSearchByDoc = $false
    $script:SopSearchByPartie = $false

    # Groupe Page / Doc (empilés) — Panel séparé pour l'exclusivité des radios
    $PanelPageDoc = New-Object System.Windows.Forms.Panel
    $PanelPageDoc.Location = New-Object System.Drawing.Point(893, 4)
    $PanelPageDoc.Size = New-Object System.Drawing.Size(60, 50)
    $PanelPageDoc.BackColor = [System.Drawing.Color]::White

    $RadioPage = New-Object System.Windows.Forms.RadioButton
    $RadioPage.Text = "Page"
    $RadioPage.Location = New-Object System.Drawing.Point(0, 2)
    $RadioPage.Size = New-Object System.Drawing.Size(58, 20)
    $RadioPage.Font = New-Object System.Drawing.Font("Arial", 9)
    $RadioPage.Checked = $true
    $RadioPage.Add_CheckedChanged({
        if ($RadioPage.Checked) { $script:SopSearchByDoc = $false }
    })

    $RadioDoc = New-Object System.Windows.Forms.RadioButton
    $RadioDoc.Text = "Doc"
    $RadioDoc.Location = New-Object System.Drawing.Point(0, 26)
    $RadioDoc.Size = New-Object System.Drawing.Size(58, 20)
    $RadioDoc.Font = New-Object System.Drawing.Font("Arial", 9)
    $RadioDoc.Checked = $false
    $RadioDoc.Add_CheckedChanged({
        if ($RadioDoc.Checked) { $script:SopSearchByDoc = $true }
    })

    $PanelPageDoc.Controls.Add($RadioPage)
    $PanelPageDoc.Controls.Add($RadioDoc)

    # Groupe tt / partie (empilés) — réservé pour usage futur
    $PanelTtPartie = New-Object System.Windows.Forms.Panel
    $PanelTtPartie.Location = New-Object System.Drawing.Point(959, 4)
    $PanelTtPartie.Size = New-Object System.Drawing.Size(70, 50)
    $PanelTtPartie.BackColor = [System.Drawing.Color]::White

    $RadioTt = New-Object System.Windows.Forms.RadioButton
    $RadioTt.Text = "tt"
    $RadioTt.Location = New-Object System.Drawing.Point(0, 2)
    $RadioTt.Size = New-Object System.Drawing.Size(68, 20)
    $RadioTt.Font = New-Object System.Drawing.Font("Arial", 9)
    $RadioTt.Checked = $true
    $RadioTt.Add_CheckedChanged({
        if ($RadioTt.Checked) { $script:SopSearchByPartie = $false }
    })

    $RadioPartie = New-Object System.Windows.Forms.RadioButton
    $RadioPartie.Text = "partie"
    $RadioPartie.Location = New-Object System.Drawing.Point(0, 26)
    $RadioPartie.Size = New-Object System.Drawing.Size(68, 20)
    $RadioPartie.Font = New-Object System.Drawing.Font("Arial", 9)
    $RadioPartie.Checked = $false
    $RadioPartie.Add_CheckedChanged({
        if ($RadioPartie.Checked) { $script:SopSearchByPartie = $true }
    })

    $PanelTtPartie.Controls.Add($RadioTt)
    $PanelTtPartie.Controls.Add($RadioPartie)

    $ToolTipMode = New-Object System.Windows.Forms.ToolTip
    $ToolTipMode.SetToolTip($RadioPage, "Les references doivent etre sur la meme slide.")
    $ToolTipMode.SetToolTip($RadioDoc, "Les references peuvent etre sur des slides differentes du meme PPTX. Colonne Page = 1.")
    $ToolTipMode.SetToolTip($RadioTt, "Toutes les references recherchees doivent etre presentes.")
    $ToolTipMode.SetToolTip($RadioPartie, "Au moins une des references recherchees suffit (correspondance partielle).")

    # Bouton Rechercher
    $SearchButton = New-Object System.Windows.Forms.Button
    $SearchButton.Text = "Rechercher"
    $SearchButton.Location = New-Object System.Drawing.Point(1035, 12)
    $SearchButton.Size = New-Object System.Drawing.Size(100, 30)
    $SearchButton.BackColor = [System.Drawing.Color]::FromArgb(255, 205, 205)
    $SearchButton.UseVisualStyleBackColor = $false
    $SearchButton.Font = New-Object System.Drawing.Font("Arial", 10, [System.Drawing.FontStyle]::Bold)
    $SearchButton.FlatStyle = "Flat"

    $ChanceButton = New-Object System.Windows.Forms.Button
    $ChanceButton.Location = New-Object System.Drawing.Point(1141, 15)
    $ChanceButton.Size = New-Object System.Drawing.Size(24, 24)
    $ChanceButton.FlatStyle = "Flat"
    $ChanceButton.FlatAppearance.BorderSize = 0
    $ChanceButton.BackColor = [System.Drawing.Color]::White
    $ChanceButton.Cursor = [System.Windows.Forms.Cursors]::Hand
    $ChancePath = Join-Path -Path (Split-Path -Path $PSScriptRoot -Parent) -ChildPath "chance.png"
    if (Test-Path -LiteralPath $ChancePath) {
        $ChanceSrc = [System.Drawing.Image]::FromFile($ChancePath)
        $ChanceBmp = New-Object System.Drawing.Bitmap 20, 20
        $ChanceGfx = [System.Drawing.Graphics]::FromImage($ChanceBmp)
        $ChanceGfx.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
        $ChanceGfx.DrawImage($ChanceSrc, 0, 0, 20, 20)
        $ChanceGfx.Dispose()
        $ChanceSrc.Dispose()
        $ChanceButton.Image = $ChanceBmp
        $ChanceButton.ImageAlign = [System.Drawing.ContentAlignment]::MiddleCenter
    }
    else {
        $ChanceButton.Text = "?"
        $ChanceButton.Font = New-Object System.Drawing.Font("Arial", 9, [System.Drawing.FontStyle]::Bold)
    }
    $ToolTipMode.SetToolTip($ChanceButton, "D" + [char]233 + "velopp" + [char]233 + " par Franck Ginhoux")

    $LogoBox = New-Object System.Windows.Forms.PictureBox
    $LogoBox.Size = New-Object System.Drawing.Size(30, 30)
    $LogoBox.Location = New-Object System.Drawing.Point(1169, 12)
    $LogoBox.SizeMode = [System.Windows.Forms.PictureBoxSizeMode]::Zoom
    $LogoBox.Cursor = [System.Windows.Forms.Cursors]::Help
    $LogoBox.BackColor = $SearchPanel.BackColor
    $LogoPath = Join-Path -Path (Split-Path -Path $PSScriptRoot -Parent) -ChildPath "nono bleu.png"
    if (-not (Test-Path -LiteralPath $LogoPath -PathType Leaf)) {
        $LogoPath = $IconPath
    }
    if (Test-Path -LiteralPath $LogoPath -PathType Leaf) {
        $LoadedLogo = [System.Drawing.Image]::FromFile($LogoPath)
        $LogoBox.Image = New-Object System.Drawing.Bitmap($LoadedLogo)
        $LoadedLogo.Dispose()
    }
    $LogoToolTip = New-Object System.Windows.Forms.ToolTip
    $LogoToolTip.AutoPopDelay = 8000
    $LogoToolTip.InitialDelay = 200
    $LogoToolTip.SetToolTip($LogoBox, 'R' + [char]233 + 'alis' + [char]233 + ' par Franck Ginhoux')

    # Label info base de données
    $BaseInfoLabel = New-Object System.Windows.Forms.Label
    $BaseInfoLabel.Text = "Base : $($Config.BaseName)"
    $BaseInfoLabel.Location = New-Object System.Drawing.Point(1202, 12)
    $BaseInfoLabel.Size = New-Object System.Drawing.Size(112, 30)
    $BaseInfoLabel.Font = New-Object System.Drawing.Font("Arial", 9, [System.Drawing.FontStyle]::Italic)
    $BaseInfoLabel.TextAlign = "MiddleRight"
    $BaseInfoLabel.ForeColor = [System.Drawing.Color]::DarkGray

    $SearchPanel.Controls.Add($Label)
    $SearchPanel.Controls.Add($TextBox)
    $SearchPanel.Controls.Add($LabelMarket)
    $SearchPanel.Controls.Add($TextBoxMarket)
    $SearchPanel.Controls.Add($LabelCmd)
    $SearchPanel.Controls.Add($TextBoxCmd)
    $SearchPanel.Controls.Add($PanelPageDoc)
    $SearchPanel.Controls.Add($PanelTtPartie)
    $SearchPanel.Controls.Add($SearchButton)
    $SearchPanel.Controls.Add($ChanceButton)
    $SearchPanel.Controls.Add($LogoBox)
    $SearchPanel.Controls.Add($BaseInfoLabel)

    # DataGridView pour les résultats
    $DataGridView = New-Object System.Windows.Forms.DataGridView
    $DataGridView.Location = New-Object System.Drawing.Point(10, 78)
    $DataGridView.Size = New-Object System.Drawing.Size(1320, 412)
    $DataGridView.AllowUserToAddRows = $false
    $DataGridView.AllowUserToDeleteRows = $false
    $DataGridView.ReadOnly = $true
    $DataGridView.SelectionMode = "FullRowSelect"
    $DataGridView.BackgroundColor = [System.Drawing.Color]::White
    $DataGridView.GridColor = [System.Drawing.Color]::LightGray
    $DataGridView.Font = New-Object System.Drawing.Font("Arial", 9)

    # Ajouter les colonnes
    $DataGridView.ColumnCount = 10
    $DataGridView.Columns[0].Name = "March" + [char]233
    $DataGridView.Columns[0].Width = 200
    $DataGridView.Columns[1].Name = "Commande"
    $DataGridView.Columns[1].Width = 110
    $DataGridView.Columns[2].Name = "Mod" + [char]232 + "le"
    $DataGridView.Columns[2].Width = 200
    $DataGridView.Columns[3].Name = "Poste"
    $DataGridView.Columns[3].Width = 180
    $DataGridView.Columns[4].Name = "SOP"
    $DataGridView.Columns[4].Width = 180
    $DataGridView.Columns[5].Name = "Page"
    $DataGridView.Columns[5].Width = 50
    $DataGridView.Columns[6].Name = "Auteur"
    $DataGridView.Columns[6].Width = 125
    $DataGridView.Columns[7].Name = "Date"
    $DataGridView.Columns[7].Width = 130
    $DataGridView.Columns[8].Name = "Nb Ref"
    $DataGridView.Columns[8].Width = 70
    $DataGridView.Columns[9].Name = "PathPptx"
    $DataGridView.Columns[9].Visible = $false  # Masquer cette colonne

    # En-tête
    $DataGridView.ColumnHeadersDefaultCellStyle.BackColor = [System.Drawing.Color]::DarkBlue
    $DataGridView.ColumnHeadersDefaultCellStyle.ForeColor = [System.Drawing.Color]::White
    $DataGridView.ColumnHeadersDefaultCellStyle.Font = New-Object System.Drawing.Font("Arial", 10, [System.Drawing.FontStyle]::Bold)

    $openStamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $pageCount = @($PagesFlat).Count
    $refCount = 0
    if ($null -ne $ReferenceIndex) {
        $refCount = @($ReferenceIndex.Keys).Count
    }
    $affaireCount = 0
    if ($null -ne $AffaireIndex) {
        $affaireCount = @($AffaireIndex.Keys).Count
    }
    $cmdStatus = 'OK'
    $cmdDetail = $commandeDbPath
    $cmdStats = ''
    if ($null -ne $CommandeModeleLookup -and $CommandeModeleLookup.ContainsKey('Status')) {
        $cmdStatus = [string]$CommandeModeleLookup.Status
        if ($CommandeModeleLookup.ContainsKey('Detail') -and -not [string]::IsNullOrWhiteSpace([string]$CommandeModeleLookup.Detail)) {
            $cmdDetail = [string]$CommandeModeleLookup.Detail
        }
        if ($CommandeModeleLookup.ContainsKey('ModeleCount')) {
            $cmdStats = "$([int]$CommandeModeleLookup.ModeleCount) modele(s)"
        }
    }
    if ($cmdStatus -eq 'OK' -and -not [string]::IsNullOrWhiteSpace($commandeDbPath)) {
        $cmdDetail = $commandeDbPath
    }

    $script:SopBaseOpenJournal = @(
        [PSCustomObject]@{
            Marche = 'RefServeur'
            Modele = 'OK'
            Sop    = $ZipPath
            Date   = $openStamp
            Stats  = "$pageCount pages / $refCount refs / $affaireCount affaires (${refLoadSeconds}s)"
        }
        [PSCustomObject]@{
            Marche = 'Commandes'
            Modele = $cmdStatus
            Sop    = $cmdDetail
            Date   = $openStamp
            Stats  = $cmdStats
        }
    )

    foreach ($row in @($script:SopBaseOpenJournal)) {
        [void]$DataGridView.Rows.Add($row.Marche, '', $row.Modele, '', $row.Sop, '', '', $row.Date, $row.Stats, '')
    }

    # Événement du bouton Rechercher
    $SearchButton.Add_Click({
        $SearchInput = $TextBox.Text.Trim()
        
        if ([string]::IsNullOrEmpty($SearchInput)) {
            [System.Windows.Forms.MessageBox]::Show("Veuillez entrer une ou plusieurs references a rechercher (separees par ;)", "Attention", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
            return
        }

        # Diviser les références par ';' et nettoyer chaque terme
        $SearchTerms = @($SearchInput -split ';' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
        
        if ($SearchTerms.Count -eq 0) {
            [System.Windows.Forms.MessageBox]::Show("Veuillez entrer une ou plusieurs references valides", "Attention", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
            return
        }

        # Récupérer le critère marché
        $MarketCriteria = $TextBoxMarket.Text.Trim()
        $IsNegativeMarketFilter = $false
        $MarketFilterValue = ""
        
        if (-not [string]::IsNullOrEmpty($MarketCriteria)) {
            # Vérifier si c'est un filtre négatif (commence par _)
            if ($MarketCriteria.StartsWith("_")) {
                $IsNegativeMarketFilter = $true
                $MarketFilterValue = $MarketCriteria.Substring(1)
            } else {
                $IsNegativeMarketFilter = $false
                $MarketFilterValue = $MarketCriteria
            }
        }

        $CommandeTokens = Get-DataDocCommandeTokens -Text $TextBoxCmd.Text

        $Form.Text = "Recherche En cours..."
        $DataGridView.Rows.Clear()
        $FoundCount = 0
        
        $SearchStartTime = Get-Date

        if ($script:SopSearchByDoc) {
            $pagesByPath = @{}
            foreach ($Page in @($PagesFlat)) {
                if ($null -eq $Page) { continue }
                $pathKey = [string]$Page.Path
                if ([string]::IsNullOrWhiteSpace($pathKey)) { continue }
                if (-not $pagesByPath.ContainsKey($pathKey)) {
                    $pagesByPath[$pathKey] = New-Object System.Collections.Generic.List[object]
                }
                [void]$pagesByPath[$pathKey].Add($Page)
            }

            foreach ($pathKey in @($pagesByPath.Keys)) {
                $pagesOfDoc = $pagesByPath[$pathKey]
                if ($pagesOfDoc.Count -eq 0) { continue }
                $sample = $pagesOfDoc[0]

                $AffaireMatchesMarketFilter = $true
                if (-not [string]::IsNullOrEmpty($MarketFilterValue)) {
                    if ($IsNegativeMarketFilter) {
                        $AffaireMatchesMarketFilter = -not ($sample.Affaire -like "*$MarketFilterValue*")
                    } else {
                        $AffaireMatchesMarketFilter = $sample.Affaire -like "*$MarketFilterValue*"
                    }
                }
                if (-not $AffaireMatchesMarketFilter) { continue }

                $allRefValues = New-Object System.Collections.Generic.List[string]
                foreach ($Page in $pagesOfDoc) {
                    foreach ($refValue in @($Page.References)) {
                        if ($null -ne $refValue -and "$refValue" -ne "") {
                            [void]$allRefValues.Add([string]$refValue)
                        }
                    }
                }

                $unionText = $allRefValues -join " "
                $MatchedCount = 0
                foreach ($Term in $SearchTerms) {
                    if ($unionText -like "*$Term*") {
                        $MatchedCount++
                    }
                }

                # tt = toutes les refs ; partie = au moins une ref
                if ($script:SopSearchByPartie) {
                    if ($MatchedCount -lt 1) { continue }
                } else {
                    if ($MatchedCount -lt $SearchTerms.Count) { continue }
                }

                $NbRefInDoc = @($allRefValues | Select-Object -Unique).Count
                $Percentage = 0
                if ($NbRefInDoc -gt 0) {
                    $Percentage = [math]::Round(($MatchedCount / $NbRefInDoc) * 100)
                }
                $RefCount = "$Percentage% ($MatchedCount/$NbRefInDoc)"
                if ($script:SopSearchByPartie) {
                    $RefCount = "$RefCount $MatchedCount/$($SearchTerms.Count)"
                }

                $modeleDoc = Resolve-SopCommandeModele -Affaire $sample.Affaire -Lookup $CommandeModeleLookup
                $auteurDoc = Resolve-DataDocAuteurName -Pa $sample.Auteur -Lookup $AuteurLookup
                $commandeDoc = Get-DataDocCommandeNumber -Marche $sample.Affaire
                if (-not (Test-DataDocCommandeSelected -Commande $commandeDoc -Tokens $CommandeTokens)) { continue }
                $DataGridView.Rows.Add($sample.Affaire, $commandeDoc, $modeleDoc, $sample.Poste, $sample.SOP, 1, $auteurDoc, $sample.DateModification, $RefCount, $sample.Path)
                $FoundCount++
            }
        }
        else {

        # Optimisation avec index: si une seule référence, utiliser l'index direct
        if ($SearchTerms.Count -eq 1) {
            # Recherche simple rapide par index (identique en tt ou partie)
            $Term = $SearchTerms[0]
            $MatchedPages = if ($ReferenceIndex -ne $null) { $ReferenceIndex[$Term] } else { $null }
            
            if ($MatchedPages) {
                foreach ($Page in $MatchedPages) {
                    # Appliquer le filtre marché
                    $AffaireMatchesMarketFilter = $true
                    if (-not [string]::IsNullOrEmpty($MarketFilterValue)) {
                        if ($IsNegativeMarketFilter) {
                            $AffaireMatchesMarketFilter = -not ($Page.Affaire -like "*$MarketFilterValue*")
                        } else {
                            $AffaireMatchesMarketFilter = $Page.Affaire -like "*$MarketFilterValue*"
                        }
                    }
                    
                    if ($AffaireMatchesMarketFilter) {
                        $NbRefInPage = $Page.References.Count
                        $Percentage = [math]::Round((1 / $NbRefInPage) * 100)
                        $RefCount = "$Percentage% (1/$NbRefInPage)"
                        if ($script:SopSearchByPartie) {
                            $RefCount = "$RefCount 1/$($SearchTerms.Count)"
                        }
                        
                        $modelePage = Resolve-SopCommandeModele -Affaire $Page.Affaire -Lookup $CommandeModeleLookup
                        $auteurPage = Resolve-DataDocAuteurName -Pa $Page.Auteur -Lookup $AuteurLookup
                        $commandePage = Get-DataDocCommandeNumber -Marche $Page.Affaire
                        if (-not (Test-DataDocCommandeSelected -Commande $commandePage -Tokens $CommandeTokens)) { continue }
                        $DataGridView.Rows.Add($Page.Affaire, $commandePage, $modelePage, $Page.Poste, $Page.SOP, $Page.PageNumber, $auteurPage, $Page.DateModification, $RefCount, $Page.Path)
                        $FoundCount++
                    }
                }
            }
        } else {
            # Recherche multi-référence : tt = toutes les refs ; partie = au moins une
            foreach ($Page in $PagesFlat) {
                # Appliquer le filtre marché
                $AffaireMatchesMarketFilter = $true
                if (-not [string]::IsNullOrEmpty($MarketFilterValue)) {
                    if ($IsNegativeMarketFilter) {
                        $AffaireMatchesMarketFilter = -not ($Page.Affaire -like "*$MarketFilterValue*")
                    } else {
                        $AffaireMatchesMarketFilter = $Page.Affaire -like "*$MarketFilterValue*"
                    }
                }
                
                if (-not $AffaireMatchesMarketFilter) {
                    continue
                }
                
                $MatchedCount = 0
                $ReferencesText = $Page.References -join " "
                foreach ($Term in $SearchTerms) {
                    if ($ReferencesText -like "*$Term*") {
                        $MatchedCount++
                    }
                }

                if ($script:SopSearchByPartie) {
                    if ($MatchedCount -lt 1) { continue }
                } else {
                    if ($MatchedCount -lt $SearchTerms.Count) { continue }
                }

                $NbRefInPage = $Page.References.Count
                $Percentage = 0
                if ($NbRefInPage -gt 0) {
                    $Percentage = [math]::Round(($MatchedCount / $NbRefInPage) * 100)
                }
                $RefCount = "$Percentage% ($MatchedCount/$NbRefInPage)"
                if ($script:SopSearchByPartie) {
                    $RefCount = "$RefCount $MatchedCount/$($SearchTerms.Count)"
                }
                
                $modeleMulti = Resolve-SopCommandeModele -Affaire $Page.Affaire -Lookup $CommandeModeleLookup
                $auteurMulti = Resolve-DataDocAuteurName -Pa $Page.Auteur -Lookup $AuteurLookup
                $commandeMulti = Get-DataDocCommandeNumber -Marche $Page.Affaire
                if (-not (Test-DataDocCommandeSelected -Commande $commandeMulti -Tokens $CommandeTokens)) { continue }
                $DataGridView.Rows.Add($Page.Affaire, $commandeMulti, $modeleMulti, $Page.Poste, $Page.SOP, $Page.PageNumber, $auteurMulti, $Page.DateModification, $RefCount, $Page.Path)
                $FoundCount++
            }
        }

        }

        # Trier par DateModification (décroissant - plus récentes en haut)
        if ($DataGridView.Rows.Count -gt 0) {
            Sort-DataDocReferenceGrid -Grid $DataGridView
        }
        if ($CommandeTokens.Length -gt 0) {
            $bilan = Get-DataDocCommandeBilanText -Grid $DataGridView -Tokens $CommandeTokens
            [System.Windows.Forms.MessageBox]::Show($bilan, 'Bilan des commandes', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
        }
        
        $SearchDuration = (Get-Date) - $SearchStartTime
        $Form.Text = "Recherche SOP avec r" + [char]233 + "f" + [char]233 + "rence [$FoundCount resultat(s) en $($SearchDuration.TotalMilliseconds)ms] V$Version"
    
    })

    # Événement du bouton Réinitialiser
    $ChanceButton.Add_Click({
        $clipText = ""
        try {
            if ([System.Windows.Forms.Clipboard]::ContainsText()) {
                $clipText = [System.Windows.Forms.Clipboard]::GetText()
            }
        }
        catch {
            $clipText = ""
        }

        $clipText = ($clipText -replace '[\r\n]+', ' ').Trim()
        if ([string]::IsNullOrWhiteSpace($clipText)) {
            [System.Windows.Forms.MessageBox]::Show("Le presse-papiers ne contient pas de texte.", "Attention", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
            return
        }

        $TextBox.Text = $clipText
        $TextBoxMarket.Text = ""
        $TextBoxCmd.Text = ""
        $RadioPage.Checked = $true
        $script:SopSearchByDoc = $false
        $RadioTt.Checked = $true
        $script:SopSearchByPartie = $false
        $SearchButton.PerformClick()

        if ($DataGridView.Rows.Count -eq 0) {
            return
        }

        $FilePath = [string]$DataGridView.Rows[0].Cells[9].Value
        $index = 0
        try { $index = [int]$DataGridView.Rows[0].Cells[5].Value } catch { $index = 0 }

        if ([string]::IsNullOrWhiteSpace($FilePath) -or -not (Test-Path -LiteralPath $FilePath)) {
            [System.Windows.Forms.MessageBox]::Show("Fichier introuvable : $FilePath", "Erreur", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
            return
        }

        $pp = $null
        $presentation = $null
        try {
            $pp = New-Object -ComObject PowerPoint.Application
            $pp.Visible = -1
            $presentation = $pp.Presentations.Open($FilePath)
            if ($index -gt 0) {
                $pp.ActiveWindow.View.GotoSlide($index)
            }
        }
        catch {
            [System.Windows.Forms.MessageBox]::Show("Erreur lors de l'ouverture: $_", "Erreur", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
        }
        finally {
            if ($presentation) { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($presentation) | Out-Null }
            if ($pp) { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($pp) | Out-Null }
            [GC]::Collect()
            [GC]::WaitForPendingFinalizers()
        }
    })

    # Événement Enter dans la textbox
    $TextBox.Add_KeyDown({
        if ($_.KeyCode -eq "Return") {
            $SearchButton.PerformClick()
        }
    })

    # Événement double-clic sur une cellule de la colonne SOP pour ouvrir le fichier
    $DataGridView.Add_CellDoubleClick({
        $RowIndex = $_.RowIndex
        
        # Colonne 0 = Marché (Affaire)
        if ($_.ColumnIndex -eq 0) {
            $Affaire = $DataGridView.Rows[$RowIndex].Cells[0].Value
            
            # Construire le chemin du dossier Affaire
            $AffairePath = Join-Path -Path $Config.ExtractionRootPath -ChildPath $Affaire
            
            if (Test-Path $AffairePath) {
                try {
                    Invoke-Item $AffairePath
                }
                catch {
                    [System.Windows.Forms.MessageBox]::Show("Erreur lors de l'ouverture du dossier Marche: $_", "Erreur", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
                }
            } else {
                [System.Windows.Forms.MessageBox]::Show("Dossier Marche non trouve: $AffairePath", "Erreur", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
            }
        }
        
        # Colonne 3 = Poste
        if ($_.ColumnIndex -eq 3) {
            $Affaire = $DataGridView.Rows[$RowIndex].Cells[0].Value
            $Poste = $DataGridView.Rows[$RowIndex].Cells[3].Value
            
            # Construire le chemin du dossier Poste
            # Essayer d'abord avec le premier sous-chemin de la config
            $PostePath = $null
            foreach ($SubPath in $Config.SubPathStructures) {
                $PossiblePath = Join-Path -Path $Config.ExtractionRootPath -ChildPath $Affaire | Join-Path -ChildPath $SubPath | Join-Path -ChildPath $Poste
                if (Test-Path $PossiblePath) {
                    $PostePath = $PossiblePath
                    break
                }
            }
            
            # Si pas trouvé avec SubPathStructures, essayer directement dans l'Affaire
            if (-not $PostePath) {
                $PostePath = Join-Path -Path $Config.ExtractionRootPath -ChildPath $Affaire | Join-Path -ChildPath $Poste
            }
            
            if (Test-Path $PostePath) {
                try {
                    Invoke-Item $PostePath
                }
                catch {
                    [System.Windows.Forms.MessageBox]::Show("Erreur lors de l'ouverture du dossier Poste: $_", "Erreur", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
                }
            } else {
                [System.Windows.Forms.MessageBox]::Show("Dossier Poste non trouve: $PostePath", "Erreur", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
            }
        }
        
        # Colonne 4 = SOP
        if ($_.ColumnIndex -eq 4) {
            $FilePath = $DataGridView.Rows[$RowIndex].Cells[9].Value
            
            if (Test-Path $FilePath) {
                try {
                    Invoke-Item $FilePath
                }
                catch {
                    [System.Windows.Forms.MessageBox]::Show("Erreur lors de l'ouverture: $_", "Erreur", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
                }
            } else {
                [System.Windows.Forms.MessageBox]::Show("Fichier non trouve: $FilePath", "Erreur", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
            }
        }
        
        # Colonne 5 = Page
        if ($_.ColumnIndex -eq 5) {
            $FilePath = $DataGridView.Rows[$RowIndex].Cells[9].Value
            $index = $DataGridView.Rows[$RowIndex].Cells[5].Value
            
            if (Test-Path $FilePath) {
                try {
                    $pp = New-Object -ComObject PowerPoint.Application
                    $pp.Visible = -1
                    $presentation = $pp.Presentations.Open($FilePath)
                    $pp.ActiveWindow.View.GotoSlide($index)
                }
                catch {
                    [System.Windows.Forms.MessageBox]::Show("Erreur lors de l'ouverture: $_", "Erreur", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
                }
                finally {
                    # Libérer les objets COM
                    if ($presentation) { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($presentation) | Out-Null }
                    if ($pp) { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($pp) | Out-Null }
                    [GC]::Collect()
                    [GC]::WaitForPendingFinalizers()
                }
            } else {
                [System.Windows.Forms.MessageBox]::Show("Fichier non trouve: $FilePath", "Erreur", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
            }
        }
        
    })

    <# Événement MouseMove pour afficher le chemin du fichier en survolant la colonne SOP
    $DataGridView.Add_MouseMove({
        $HitTest = $DataGridView.HitTest($_.X, $_.Y)
        
        if ($HitTest.ColumnIndex -eq 2 -and $HitTest.RowIndex -ge 0) {
            $RowIndex = $HitTest.RowIndex
            $PageNum = $DataGridView.Rows[$HitTest.RowIndex].Cells[3].Value
            $FilePath = $DataGridView.Rows[$HitTest.RowIndex].Cells[7].Value
            $Form.Text = "Chemin: " + $FilePath + " | Page: " + $PageNum
        } else {
            $SearchCount = $DataGridView.Rows.Count
            $Form.Text = "Recherche de References - Projet Iveco [$SearchCount resultat(s)]"
        }
    })
    #>
    
    # Ajouter les contrôles à la forme
    $Form.Controls.Add($SearchPanel)
    $Form.Controls.Add($DataGridView)

    Update-DataDocLoadingUi -Context $LoadingUi
    Complete-DataDocLoadingUi -Context $LoadingUi
    Invoke-DataDocLoadingUiLoop -Context $LoadingUi
}


function Export-PptxTextContent {
    param(
        [string]$PptxPath,
        [string]$OutputPath = ""
    )

    # Vérifier que le fichier existe
    if (-not (Test-Path -Path $PptxPath)) {
        Write-Host "Erreur: Le fichier '$PptxPath' n'existe pas" -ForegroundColor Red
        return
    }

    # Déterminer le dossier de sortie
    if ([string]::IsNullOrEmpty($OutputPath)) {
        $OutputPath = Split-Path -Path $PptxPath
    }

    $ArchiveName = [System.IO.Path]::GetFileNameWithoutExtension($PptxPath)
    $OutputFile = Join-Path -Path $OutputPath -ChildPath "$($ArchiveName)_contenu.xml"
    
    Write-Host "`nTraitement du fichier PPTX..." -ForegroundColor DarkYellow
    Write-Host "Source: $PptxPath" -ForegroundColor DarkCyan
    Write-Host "Sortie: $OutputFile" -ForegroundColor DarkCyan

    # Créer un dossier temporaire
    $TempDir = Join-Path -Path $env:TEMP -ChildPath "PPTX_Extract_$(Get-Random)"
    New-Item -ItemType Directory -Path $TempDir -Force | Out-Null
    
    try {
        # Extraire l'archive PPTX (c'est un ZIP)
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        [System.IO.Compression.ZipFile]::ExtractToDirectory($PptxPath, $TempDir)
        
        # Créer le fichier XML de sortie
        $XmlOutput = New-Object System.Xml.XmlDocument
        $Root = $XmlOutput.CreateElement("Contenu")
        $XmlOutput.AppendChild($Root) | Out-Null
        
        # Parcourir les fichiers XML dans ppt\slides
        $SlidesPath = Join-Path -Path $TempDir -ChildPath "ppt\slides"
        
        if (Test-Path -Path $SlidesPath) {
            $XmlFiles = Get-ChildItem -Path $SlidesPath -Filter "*.xml" -ErrorAction SilentlyContinue
            
            $TextCount = 0
            foreach ($XmlFile in $XmlFiles) {
                Write-Host "  - Traitement de $($XmlFile.Name)..." -ForegroundColor DarkGray
                
                try {
                    $XmlContent = [System.Xml.XmlDocument]::new()
                    $XmlContent.Load($XmlFile.FullName)
                    
                    # Récupérer tous les nœuds <a:t> avec gestion du namespace
                    $NamespaceManager = New-Object System.Xml.XmlNamespaceManager($XmlContent.NameTable)
                    $NamespaceManager.AddNamespace("a", "http://schemas.openxmlformats.org/drawingml/2006/main")
                    $TextNodes = $XmlContent.SelectNodes("//a:t", $NamespaceManager)
                    
                    foreach ($TextNode in $TextNodes) {
                        $Text = $TextNode.InnerText.Trim()
                        
                        # Vérifier si le texte est une référence valide
                        # Format: [TRS]?\d{5,10} (optionnellement T, R ou S suivi de 5 à 10 chiffres)
                        if ($Text -match '^[TRS]?\d{5,10}$') {
                            $Entry = $XmlOutput.CreateElement("Entree")
                            
                            $PathElem = $XmlOutput.CreateElement("CheminArchive")
                            $PathElem.InnerText = [System.IO.Path]::GetDirectoryName($PptxPath)
                            $Entry.AppendChild($PathElem) | Out-Null
                            
                            $NameElem = $XmlOutput.CreateElement("NomArchive")
                            $NameElem.InnerText = [System.IO.Path]::GetFileName($PptxPath)
                            $Entry.AppendChild($NameElem) | Out-Null
                            
                            $FileElem = $XmlOutput.CreateElement("NomFichierXml")
                            $FileElem.InnerText = $XmlFile.Name
                            $Entry.AppendChild($FileElem) | Out-Null
                            
                            $TextElem = $XmlOutput.CreateElement("Reference")
                            $TextElem.InnerText = $Text
                            $Entry.AppendChild($TextElem) | Out-Null
                            
                            $Root.AppendChild($Entry) | Out-Null
                            $TextCount++
                        }
                    }
                }
                catch {
                    Write-Host "    Erreur lors du traitement de $($XmlFile.Name): $_" -ForegroundColor Red
                }
            }
            
            # Sauvegarder le fichier XML
            $XmlOutput.Save($OutputFile)
            Write-Host "`nOK - Traitement termine!" -ForegroundColor Green
            Write-Host "  - Nombre de textes extraits: $TextCount" -ForegroundColor DarkCyan
            Write-Host "  - Fichier de sortie: $OutputFile" -ForegroundColor DarkCyan
        }
        else {
            Write-Host "Erreur: Le dossier 'ppt\slides' n'a pas ete trouve dans l'archive" -ForegroundColor Red
        }
    }
    catch {
        Write-Host "Erreur lors du traitement: $_" -ForegroundColor Red
    }
    finally {
        # Nettoyer le dossier temporaire
        Remove-Item -Path $TempDir -Recurse -Force -ErrorAction SilentlyContinue
    }
}

<#
.SYNOPSIS
    Ouvre un fichier PowerPoint à la page spécifiée via VBScript

.DESCRIPTION
    Crée un VBScript temporaire pour ouvrir PowerPoint à la slide spécifique
    Cette approche est plus fiable que la COM PowerPoint directe

.PARAMETER FilePath
    Chemin complet du fichier PPTX

.PARAMETER SlideNumber
    Numéro de la slide à afficher

.EXAMPLE
    Open-PowerPointAtSlide -FilePath "D:\file.pptx" -SlideNumber 5
#>

function Open-PowerPointAtSlide {
    param(
        [string]$FilePath,
        [int]$SlideNumber
    )
    
    # Vérifier que le fichier existe
    if (-not (Test-Path $FilePath)) {
        [System.Windows.Forms.MessageBox]::Show("Fichier non trouve: $FilePath", "Erreur", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
        return
    }

    # Créer un script VBScript temporaire
    $VBScriptPath = Join-Path $env:TEMP "PowerPoint_Goto_$([System.Guid]::NewGuid()).vbs"
    
    $VBScript = @"
Dim objPPT, objPresentation, slideNum

Set objPPT = CreateObject("PowerPoint.Application")
objPPT.Visible = True

' Ouvrir la présentation
Set objPresentation = objPPT.Presentations.Open("$FilePath", , , msoTrue)

' Attendre le chargement complet
WScript.Sleep(2000)

' Aller à la slide
slideNum = CInt($SlideNumber)

' DEBUG: Afficher la valeur pour vérifier
' MsgBox "Slide Number: " & slideNum & " Total Slides: " & objPresentation.Slides.Count

If slideNum <= objPresentation.Slides.Count And slideNum > 0 Then
    On Error Resume Next
    
    ' Configurer le diaporama pour démarrer à cette slide
    With objPresentation.SlideShowSettings
        .StartingSlide = CInt(slideNum)
        .EndingSlide = CInt(slideNum)
        .ShowType = 3  ' Normal view (pas plein écran)
        .Run  ' Lancer le diaporama
    End With
    
    On Error GoTo 0
Else
    MsgBox "Slide " & slideNum & " invalide. Total: " & objPresentation.Slides.Count
End If

' Garder PowerPoint ouvert
Set objPresentation = Nothing
Set objPPT = Nothing
"@

    # Écrire le VBScript
    Set-Content -Path $VBScriptPath -Value $VBScript -Encoding ASCII
    
    try {
        # Exécuter le VBScript en mode non-interactif
        & cmd /c "cscript.exe //nologo `"$VBScriptPath`""
    }
    catch {
        [System.Windows.Forms.MessageBox]::Show("Erreur lors de l'ouverture: $_", "Erreur", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    }
    finally {
        # Nettoyer le fichier temporaire
        Start-Sleep -Milliseconds 1000
        Remove-Item -Path $VBScriptPath -Force -ErrorAction SilentlyContinue
    }
}

function New-CompiledPresentation {
    <#
    .SYNOPSIS
    Cree une presentation PowerPoint compilee en copiant des slides depuis plusieurs sources vers un modele.

    .DESCRIPTION
    Cette fonction copie le modele vierge vers le chemin de sortie, puis y ajoute des slides
    selectionnees a partir de fichiers PPTX source selon une table descriptive.

    .PARAMETER ModelePath
    Chemin du modele PPTX vierge (contient uniquement les masques)

    .PARAMETER OutputFileName
    Nom du fichier de sortie PPTX

    .PARAMETER OutputPath
    Chemin du dossier de sortie

    .PARAMETER Pages
    Tableau contenant les pages a copier. Chaque element doit avoir :
    - Source : Chemin du fichier PPTX source
    - PageSource : Numero de la page a copier (1-indexed)

    .EXAMPLE
    $Pages = @(
        @{ Source = "C:\Source1.pptx"; PageSource = 2 },
        @{ Source = "C:\Source2.pptx"; PageSource = 3 }
    )
    New-CompiledPresentation -ModelePath "C:\Model.pptx" `
                             -OutputFileName "Compiled.pptx" `
                             -OutputPath "C:\Output" `
                             -Pages $Pages
    #>
    param(
        [Parameter(Mandatory = $true)]
        [string]$ModelePath,

        [Parameter(Mandatory = $true)]
        [string]$OutputFileName,

        [Parameter(Mandatory = $true)]
        [string]$OutputPath,

        [Parameter(Mandatory = $true)]
        [array]$Pages
    )

    # Validation des parametres
    if (-not (Test-Path $ModelePath)) {
        Write-Error "Le modele n'existe pas."
        return
    }

    if (-not (Test-Path $OutputPath)) {
        Write-Error "Le dossier de sortie n'existe pas."
        return
    }

    # Chemin complet du fichier de sortie
    $OutputFilePath = Join-Path $OutputPath $OutputFileName

    try {
        # Copier le modele vers le chemin de sortie
        Copy-Item -Path $ModelePath -Destination $OutputFilePath -Force
        Write-Host "Modele copie vers : $OutputFilePath" -ForegroundColor Green

        # Charger PowerPoint COM
        $PPTApp = New-Object -ComObject PowerPoint.Application
        $PPTApp.Visible = 1  # PowerPoint ne permet pas de masquer la fenetre

        # Ouvrir la presentation de compilation
        $FullOutputPath = [System.IO.Path]::GetFullPath($OutputFilePath)
        $CompilationPres = $PPTApp.Presentations.Open($FullOutputPath)

        # Supprimer la premiere page vierge du modele
        if ($CompilationPres.Slides.Count -gt 0) {
            $CompilationPres.Slides(1).Delete()
        }

        Write-Host "Compilation en cours..." -ForegroundColor DarkCyan

        foreach ($Page in $Pages) {
            $SourceFile = $Page.Source
            $SourcePageNum = $Page.PageSource

            # Verifier l'existence du fichier source
            if (-not (Test-Path $SourceFile)) {
                Write-Warning "Fichier source non trouve. Ignore."
                continue
            }

            try {
                # Ouvrir le fichier source
                $FullSourcePath = [System.IO.Path]::GetFullPath($SourceFile)
                $SourcePres = $PPTApp.Presentations.Open($FullSourcePath)

                # Verifier que le numero de page existe
                if ($SourcePageNum -gt $SourcePres.Slides.Count -or $SourcePageNum -lt 1) {
                    Write-Warning "La page n'existe pas. Ignore."
                    $SourcePres.Close()
                    continue
                }

                # Copier la slide
                $SourceSlide = $SourcePres.Slides($SourcePageNum)
                
                # Copier vers le presse-papiers et coller dans la compilation
                $SourceSlide.Copy()
                $CompilationPres.Slides.Paste() | Out-Null
                
                $FileName = [System.IO.Path]::GetFileName($SourceFile)
                Write-Host "Page $SourcePageNum de $FileName copiee" -ForegroundColor Green

                # Fermer le fichier source
                $SourcePres.Close()
            }
            catch {
                $ErrorMsg = $_
                Write-Error "Erreur lors du traitement : $ErrorMsg"
            }
        }

        # Sauvegarder la presentation de compilation
        $CompilationPres.Save()
        Write-Host "Presentation compilee sauvegardee" -ForegroundColor Green

        # Fermer et nettoyer
        $CompilationPres.Close()
        $PPTApp.Quit()
    }
    catch {
        $ErrorMsg = $_
        Write-Error "Erreur lors de la compilation : $ErrorMsg"
    }
    finally {
        # Liberer les ressources COM
        if ($null -ne $CompilationPres) {
            [System.Runtime.InteropServices.Marshal]::ReleaseComObject($CompilationPres) | Out-Null
        }
        if ($null -ne $PPTApp) {
            [System.Runtime.InteropServices.Marshal]::ReleaseComObject($PPTApp) | Out-Null
        }
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
}

<#
.SYNOPSIS
    Interface graphique de recherche de texte a la volee dans les PPTX

.DESCRIPTION
    Affiche une interface WinForms qui recherche un texte saisi par l'utilisateur
    directement dans le contenu des fichiers PPTX de l'arborescence (memes fichiers
    et meme configuration que le Drainer). Aucune base n'est generee :
    les fichiers sont parcourus a la volee et les resultats sont ajoutes a la liste
    au fur et a mesure de leur decouverte.

.EXAMPLE
    Show-LiveTextSearchGui
#>
function Show-LiveTextSearchGui {
    param(
        [string]$RootPath = "",
        [array]$SubPathStructures = @(),
        $LoadingUi = $null
    )

    # Charger la configuration (celle du lanceur si deja resolue)
    if (-not (Get-Command Import-DataDocConfig -ErrorAction SilentlyContinue)) {
        $resolveConfig = Join-Path -Path $PSScriptRoot -ChildPath 'Resolve-ConfigPath.ps1'
        if (Test-Path -LiteralPath $resolveConfig) {
            . $resolveConfig
        }
    }
    if (-not [string]::IsNullOrWhiteSpace($global:DataDocConfigPath) -and (Test-Path -LiteralPath $global:DataDocConfigPath)) {
        $Config = Import-DataDocConfig -Path $global:DataDocConfigPath
    }
    else {
        $ConfigPath = Join-Path -Path (Split-Path -Path $PSScriptRoot -Parent) -ChildPath "..\..\_CONFIG\datadoc_EG.ps1"
        $ConfigPath = [System.IO.Path]::GetFullPath($ConfigPath)
        if (Test-Path -LiteralPath $ConfigPath) {
            $global:DataDocConfigPath = $ConfigPath
            $Config = Import-DataDocConfig -Path $ConfigPath
        }
    }


    # Charger les assemblies
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    Add-Type -AssemblyName System.IO.Compression.FileSystem

    $guiLoadingPath = Join-Path -Path $PSScriptRoot -ChildPath "GuiLoading.ps1"
    if (-not (Get-Command New-DataDocLoadingUi -ErrorAction SilentlyContinue) -and (Test-Path -LiteralPath $guiLoadingPath)) {
        . $guiLoadingPath
    }

    if ([string]::IsNullOrEmpty($RootPath)) {
        $RootPath = $Config.ExtractionRootPath
    }
    $SubPathStructures = @($SubPathStructures)
    if ($SubPathStructures.Count -eq 0) {
        $SubPathStructures = @($Config.SubPathStructures)
    }
    if ($SubPathStructures.Count -eq 0) {
        $SubPathStructures = @("")
    }

    if ($null -eq $LoadingUi) {
        $iconPath = Join-Path -Path (Split-Path -Path $PSScriptRoot -Parent) -ChildPath "nono bleu.ico"
        $LoadingUi = New-DataDocLoadingUi -Title ("Recherche de texte a la vol" + [char]233 + "e") -Width 1380 -Height 600 -IconPath $iconPath
        Show-DataDocLoadingUi -Context $LoadingUi
    }

    if (-not (Test-DataDocLoadingUiOpen -Context $LoadingUi)) {
        return
    }

    $Form = $LoadingUi.Form
    $Form.Size = New-Object System.Drawing.Size(1380, 600)
    if ($null -ne $Config -and $Config.ContainsKey('FormBackColor')) {
        $Form.BackColor = [System.Drawing.Color]::($Config.FormBackColor)
    }

    if (-not (Test-Path -Path $RootPath)) {
        [System.Windows.Forms.MessageBox]::Show("Erreur: Le chemin racine '$RootPath' n'existe pas", "Erreur", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
        Close-DataDocLoadingUi -Context $LoadingUi
        return
    }

    $State = @{ Cancel = $false; Running = $false }

    $Version = Get-ProjectVersion
    $Form.Text = "Recherche de texte a la vol" + [char]233 + "e - V$Version"
    $IconPath = Join-Path -Path (Split-Path -Path $PSScriptRoot -Parent) -ChildPath "nono bleu.ico"
    if ($null -eq $Form.Icon -and (Test-Path -Path $IconPath)) {
        Set-DataDocFormIcon -Form $Form -IconPath $IconPath
    }

    Update-DataDocLoadingUi -Context $LoadingUi -Text ('Pr' + [char]233 + "paration de l'interface...")

    # Panel superieur (recherche)
    $SearchPanel = New-Object System.Windows.Forms.Panel
    $SearchPanel.Location = New-Object System.Drawing.Point(10, 10)
    $SearchPanel.Size = New-Object System.Drawing.Size(1340, 60)
    $SearchPanel.BackColor = [System.Drawing.Color]::White
    $SearchPanel.BorderStyle = "Fixed3D"

    $ToolTip = New-Object System.Windows.Forms.ToolTip
    $ToolTip.SetToolTip($SearchPanel, "D" + [char]233 + "velopp" + [char]233 + " par : Franck Ginhoux")

    # Label pour le texte recherche
    $Label = New-Object System.Windows.Forms.Label
    $Label.Text = "Texte :"
    $Label.Location = New-Object System.Drawing.Point(10, 15)
    $Label.Size = New-Object System.Drawing.Size(60, 20)
    $Label.Font = New-Object System.Drawing.Font("Arial", 10, [System.Drawing.FontStyle]::Bold)

    # TextBox pour le texte recherche
    $TextBox = New-Object System.Windows.Forms.TextBox
    $TextBox.Location = New-Object System.Drawing.Point(75, 15)
    $TextBox.Size = New-Object System.Drawing.Size(540, 25)
    $TextBox.Font = New-Object System.Drawing.Font("Arial", 10)

    # Label pour Crit. Marche
    $LabelMarket = New-Object System.Windows.Forms.Label
    $LabelMarket.Text = "Crit. March" + [char]233 + ":"
    $LabelMarket.Location = New-Object System.Drawing.Point(627, 15)
    $LabelMarket.Size = New-Object System.Drawing.Size(95, 20)
    $LabelMarket.Font = New-Object System.Drawing.Font("Arial", 10, [System.Drawing.FontStyle]::Bold)

    $ToolTipMarket = New-Object System.Windows.Forms.ToolTip
    $ToolTipMarket.SetToolTip($LabelMarket, "_ pour exclure le crit" + [char]232 + "re")

    # TextBox pour Crit. Marche
    $TextBoxMarket = New-Object System.Windows.Forms.TextBox
    $TextBoxMarket.Location = New-Object System.Drawing.Point(730, 15)
    $TextBoxMarket.Size = New-Object System.Drawing.Size(196, 25)
    $TextBoxMarket.Font = New-Object System.Drawing.Font("Arial", 10)

    # Bouton Rechercher
    $SearchButton = New-Object System.Windows.Forms.Button
    $SearchButton.Text = "Rechercher"
    $SearchButton.Location = New-Object System.Drawing.Point(938, 10)
    $SearchButton.Size = New-Object System.Drawing.Size(100, 30)
    $SearchButton.BackColor = [System.Drawing.Color]::FromArgb(255, 205, 205)
    $SearchButton.UseVisualStyleBackColor = $false
    $SearchButton.Font = New-Object System.Drawing.Font("Arial", 10, [System.Drawing.FontStyle]::Bold)
    $SearchButton.FlatStyle = "Flat"

    # Bouton Arreter
    $StopButton = New-Object System.Windows.Forms.Button
    $StopButton.Text = "Arr" + [char]234 + "ter"
    $StopButton.Location = New-Object System.Drawing.Point(1048, 10)
    $StopButton.Size = New-Object System.Drawing.Size(90, 30)
    $StopButton.BackColor = [System.Drawing.Color]::LightSalmon
    $StopButton.Font = New-Object System.Drawing.Font("Arial", 10, [System.Drawing.FontStyle]::Bold)
    $StopButton.FlatStyle = "Flat"
    $StopButton.Enabled = $false

    # Logo nono bleu + info-bulle
    $LogoBox = New-Object System.Windows.Forms.PictureBox
    $LogoBox.Size = New-Object System.Drawing.Size(30, 30)
    $LogoBox.Location = New-Object System.Drawing.Point(1150, 10)
    $LogoBox.SizeMode = [System.Windows.Forms.PictureBoxSizeMode]::Zoom
    $LogoBox.Cursor = [System.Windows.Forms.Cursors]::Help
    $LogoBox.BackColor = $SearchPanel.BackColor
    $LogoPath = Join-Path -Path (Split-Path -Path $PSScriptRoot -Parent) -ChildPath "nono bleu.png"
    if (-not (Test-Path -LiteralPath $LogoPath -PathType Leaf)) {
        $LogoPath = $IconPath
    }
    if (Test-Path -LiteralPath $LogoPath -PathType Leaf) {
        $LoadedLogo = [System.Drawing.Image]::FromFile($LogoPath)
        $LogoBox.Image = New-Object System.Drawing.Bitmap($LoadedLogo)
        $LoadedLogo.Dispose()
    }
    $LogoToolTip = New-Object System.Windows.Forms.ToolTip
    $LogoToolTip.AutoPopDelay = 8000
    $LogoToolTip.InitialDelay = 200
    $LogoToolTip.SetToolTip($LogoBox, 'R' + [char]233 + 'alis' + [char]233 + ' par Franck Ginhoux')

    # Label info base
    $BaseInfoLabel = New-Object System.Windows.Forms.Label
    $BaseInfoLabel.Text = "Serveur : $($Config.BaseName)"
    $BaseInfoLabel.Location = New-Object System.Drawing.Point(1190, 10)
    $BaseInfoLabel.Size = New-Object System.Drawing.Size(140, 30)
    $BaseInfoLabel.Font = New-Object System.Drawing.Font("Arial", 11, [System.Drawing.FontStyle]::Italic)
    $BaseInfoLabel.TextAlign = "MiddleRight"
    $BaseInfoLabel.ForeColor = [System.Drawing.Color]::DarkGray

    $SearchPanel.Controls.Add($Label)
    $SearchPanel.Controls.Add($TextBox)
    $SearchPanel.Controls.Add($LabelMarket)
    $SearchPanel.Controls.Add($TextBoxMarket)
    $SearchPanel.Controls.Add($SearchButton)
    $SearchPanel.Controls.Add($StopButton)
    $SearchPanel.Controls.Add($LogoBox)
    $SearchPanel.Controls.Add($BaseInfoLabel)

    # DataGridView pour les resultats
    $DataGridView = New-Object System.Windows.Forms.DataGridView
    $DataGridView.Location = New-Object System.Drawing.Point(10, 80)
    $DataGridView.Size = New-Object System.Drawing.Size(1340, 430)
    $DataGridView.AllowUserToAddRows = $false
    $DataGridView.AllowUserToDeleteRows = $false
    $DataGridView.ReadOnly = $true
    $DataGridView.SelectionMode = "FullRowSelect"
    $DataGridView.BackgroundColor = [System.Drawing.Color]::White
    $DataGridView.GridColor = [System.Drawing.Color]::LightGray
    $DataGridView.Font = New-Object System.Drawing.Font("Arial", 9)

    $DataGridView.ColumnCount = 8
    $DataGridView.Columns[0].Name = "March" + [char]233
    $DataGridView.Columns[0].Width = 250
    $DataGridView.Columns[1].Name = "Commande"
    $DataGridView.Columns[1].Width = 110
    $DataGridView.Columns[2].Name = "Poste"
    $DataGridView.Columns[2].Width = 200
    $DataGridView.Columns[3].Name = "SOP"
    $DataGridView.Columns[3].Width = 220
    $DataGridView.Columns[4].Name = "Page"
    $DataGridView.Columns[4].Width = 50
    $DataGridView.Columns[5].Name = "Date"
    $DataGridView.Columns[5].Width = 130
    $DataGridView.Columns[6].Name = "Extrait"
    $DataGridView.Columns[6].Width = 320
    $DataGridView.Columns[7].Name = "PathPptx"
    $DataGridView.Columns[7].Visible = $false

    $DataGridView.ColumnHeadersDefaultCellStyle.BackColor = [System.Drawing.Color]::DarkBlue
    $DataGridView.ColumnHeadersDefaultCellStyle.ForeColor = [System.Drawing.Color]::White
    $DataGridView.ColumnHeadersDefaultCellStyle.Font = New-Object System.Drawing.Font("Arial", 10, [System.Drawing.FontStyle]::Bold)

    # Label de statut (progression)
    $StatusLabel = New-Object System.Windows.Forms.Label
    $StatusLabel.Location = New-Object System.Drawing.Point(10, 520)
    $StatusLabel.Size = New-Object System.Drawing.Size(1340, 30)
    $StatusLabel.Font = New-Object System.Drawing.Font("Arial", 9)
    $StatusLabel.TextAlign = "MiddleLeft"
    $StatusLabel.Text = "Pr" + [char]234 + "t."

    # Fonction interne : extraire le texte de chaque slide d'un PPTX
    $GetSlidesText = {
        param([string]$PptxPath)

        $Result = @()
        $ZipArchive = $null
        try {
            $ZipArchive = [System.IO.Compression.ZipFile]::OpenRead($PptxPath)
            $SlidesEntries = $ZipArchive.Entries | Where-Object { $_.FullName -like "ppt/slides/slide*.xml" }
            foreach ($SlideEntry in $SlidesEntries) {
                try {
                    $Stream = $SlideEntry.Open()
                    $XmlContent = [System.Xml.XmlDocument]::new()
                    $XmlContent.Load($Stream)
                    $Stream.Close()

                    $NamespaceManager = New-Object System.Xml.XmlNamespaceManager($XmlContent.NameTable)
                    $NamespaceManager.AddNamespace("a", "http://schemas.openxmlformats.org/drawingml/2006/main")
                    $TextNodes = $XmlContent.SelectNodes("//a:t", $NamespaceManager)

                    $Builder = New-Object System.Text.StringBuilder
                    foreach ($TextNode in $TextNodes) {
                        [void]$Builder.Append($TextNode.InnerText)
                        [void]$Builder.Append(" ")
                    }

                    $PageNumber = if ($SlideEntry.Name -match 'slide(\d+)') { [int]$Matches[1] } else { 0 }
                    $Result += [PSCustomObject]@{
                        PageNumber = $PageNumber
                        Text = $Builder.ToString()
                    }
                }
                catch { }
            }
        }
        catch { }
        finally {
            if ($ZipArchive) { $ZipArchive.Dispose() }
        }
        return $Result
    }

    # Evenement du bouton Rechercher
    $SearchButton.Add_Click({
        if ($State.Running) { return }

        $SearchInput = $TextBox.Text.Trim()
        if ([string]::IsNullOrEmpty($SearchInput)) {
            [System.Windows.Forms.MessageBox]::Show("Veuillez entrer un texte a rechercher", "Attention", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
            return
        }

        # Critere marche (filtre sur le nom de l'affaire)
        $MarketCriteria = $TextBoxMarket.Text.Trim()
        $IsNegativeMarketFilter = $false
        $MarketFilterValue = ""
        if (-not [string]::IsNullOrEmpty($MarketCriteria)) {
            if ($MarketCriteria.StartsWith("_")) {
                $IsNegativeMarketFilter = $true
                $MarketFilterValue = $MarketCriteria.Substring(1)
            } else {
                $MarketFilterValue = $MarketCriteria
            }
        }

        # Preparer l'UI pour la recherche
        $State.Cancel = $false
        $State.Running = $true
        $SearchButton.Enabled = $false
        $StopButton.Enabled = $true
        $DataGridView.Rows.Clear()
        $FoundCount = 0
        $FilesScanned = 0
        $SearchStartTime = Get-Date

        try {
            # Etape 1 : dossiers Affaires (terminant par SA ou SB)
            $AffairesFolders = @(Get-ChildItem -Path $RootPath -Directory -ErrorAction SilentlyContinue |
                               Where-Object { $_.Name -match '(SA|SB)$' })

            if ($AffairesFolders.Count -eq 0) {
                [System.Windows.Forms.MessageBox]::Show(
                    "Aucun dossier Affaire (SA/SB) trouve dans :`n$RootPath",
                    "Attention",
                    [System.Windows.Forms.MessageBoxButtons]::OK,
                    [System.Windows.Forms.MessageBoxIcon]::Warning
                ) | Out-Null
            }

            foreach ($AffaireFolder in $AffairesFolders) {
                if ($State.Cancel) { break }

                # Filtre marche sur le nom de l'affaire
                if (-not [string]::IsNullOrEmpty($MarketFilterValue)) {
                    if ($IsNegativeMarketFilter) {
                        if ($AffaireFolder.Name -like "*$MarketFilterValue*") { continue }
                    } else {
                        if (-not ($AffaireFolder.Name -like "*$MarketFilterValue*")) { continue }
                    }
                }

                foreach ($SubPath in $SubPathStructures) {
                    if ($State.Cancel) { break }

                    $PostesPath = if ([string]::IsNullOrEmpty($SubPath)) {
                        $AffaireFolder.FullName
                    } else {
                        Join-Path -Path $AffaireFolder.FullName -ChildPath $SubPath
                    }
                    if (-not (Test-Path -Path $PostesPath)) { continue }

                    $PostesFolders = Get-ChildItem -Path $PostesPath -Directory -ErrorAction SilentlyContinue
                    foreach ($PosteFolder in $PostesFolders) {
                        if ($State.Cancel) { break }

                        $FilesInPoste = Get-ChildItem -Path $PosteFolder.FullName -Filter "*.pptx" -ErrorAction SilentlyContinue
                        foreach ($PptxFile in $FilesInPoste) {
                            if ($State.Cancel) { break }

                            $FilesScanned++
                            $StatusLabel.Text = "Analyse : $($PptxFile.Name)  |  Fichiers scrut" + [char]233 + "s : $FilesScanned  |  R" + [char]233 + "sultats : $FoundCount"

                            $DateMod = $PptxFile.LastWriteTime.ToString("yyyy-MM-dd HH:mm:ss")

                            $Slides = & $GetSlidesText -PptxPath $PptxFile.FullName
                            foreach ($Slide in $Slides) {
                                if ($State.Cancel) { break }

                                $idx = $Slide.Text.IndexOf($SearchInput, [System.StringComparison]::OrdinalIgnoreCase)
                                if ($idx -ge 0) {
                                    # Construire un extrait autour de la correspondance
                                    $Start = [Math]::Max(0, $idx - 30)
                                    $Len = [Math]::Min($Slide.Text.Length - $Start, $SearchInput.Length + 60)
                                    $Snippet = $Slide.Text.Substring($Start, $Len).Trim() -replace '\s+', ' '
                                    if ($Start -gt 0) { $Snippet = "..." + $Snippet }

                                    $commandeLive = Get-DataDocCommandeNumber -Marche $AffaireFolder.Name
                                    $DataGridView.Rows.Add(
                                        $AffaireFolder.Name,
                                        $commandeLive,
                                        $PosteFolder.Name,
                                        $PptxFile.Name,
                                        $Slide.PageNumber,
                                        $DateMod,
                                        $Snippet,
                                        $PptxFile.FullName
                                    ) | Out-Null
                                    $FoundCount++
                                }
                            }

                            # Rafraichir l'interface au fur et a mesure (resultats a la volee)
                            [System.Windows.Forms.Application]::DoEvents()
                        }
                    }
                }
            }
        }
        finally {
            # Trier par date decroissante (plus recentes en haut)
            if ($DataGridView.Rows.Count -gt 0) {
                $DataGridView.Sort($DataGridView.Columns["Date"], [System.ComponentModel.ListSortDirection]::Descending)
            }

            $State.Running = $false
            $SearchButton.Enabled = $true
            $StopButton.Enabled = $false

            $SearchDuration = (Get-Date) - $SearchStartTime
            $EndMsg = if ($State.Cancel) { "Recherche interrompue" } else { "Recherche termin" + [char]233 + "e" }
            $StatusLabel.Text = "$EndMsg  |  Fichiers scrut" + [char]233 + "s : $FilesScanned  |  R" + [char]233 + "sultats : $FoundCount  |  Dur" + [char]233 + "e : $([math]::Round($SearchDuration.TotalSeconds, 1))s"
            $Form.Text = "Recherche de texte a la vol" + [char]233 + "e [$FoundCount resultat(s)] - V$Version"
        }
    })

    # Evenement du bouton Arreter
    $StopButton.Add_Click({
        $State.Cancel = $true
    })

    # Evenement Enter dans la textbox
    $TextBox.Add_KeyDown({
        if ($_.KeyCode -eq "Return") {
            $SearchButton.PerformClick()
        }
    })

    # Double-clic : ouvrir dossier marche / poste / fichier / slide
    $DataGridView.Add_CellDoubleClick({
        $RowIndex = $_.RowIndex
        if ($RowIndex -lt 0) { return }

        # Colonne 0 = Marche (Affaire)
        if ($_.ColumnIndex -eq 0) {
            $Affaire = $DataGridView.Rows[$RowIndex].Cells[0].Value
            $AffairePath = Join-Path -Path $Config.ExtractionRootPath -ChildPath $Affaire
            if (Test-Path $AffairePath) {
                try { Invoke-Item $AffairePath }
                catch { [System.Windows.Forms.MessageBox]::Show("Erreur lors de l'ouverture du dossier Marche: $_", "Erreur", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) }
            } else {
                [System.Windows.Forms.MessageBox]::Show("Dossier Marche non trouve: $AffairePath", "Erreur", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
            }
        }

        # Colonne 2 = Poste
        if ($_.ColumnIndex -eq 2) {
            $Affaire = $DataGridView.Rows[$RowIndex].Cells[0].Value
            $Poste = $DataGridView.Rows[$RowIndex].Cells[2].Value
            $PostePath = $null
            foreach ($SubPath in $Config.SubPathStructures) {
                $PossiblePath = Join-Path -Path $Config.ExtractionRootPath -ChildPath $Affaire | Join-Path -ChildPath $SubPath | Join-Path -ChildPath $Poste
                if (Test-Path $PossiblePath) { $PostePath = $PossiblePath; break }
            }
            if (-not $PostePath) {
                $PostePath = Join-Path -Path $Config.ExtractionRootPath -ChildPath $Affaire | Join-Path -ChildPath $Poste
            }
            if (Test-Path $PostePath) {
                try { Invoke-Item $PostePath }
                catch { [System.Windows.Forms.MessageBox]::Show("Erreur lors de l'ouverture du dossier Poste: $_", "Erreur", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) }
            } else {
                [System.Windows.Forms.MessageBox]::Show("Dossier Poste non trouve: $PostePath", "Erreur", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
            }
        }

        # Colonne 3 = SOP (ouvrir le fichier)
        if ($_.ColumnIndex -eq 3) {
            $FilePath = $DataGridView.Rows[$RowIndex].Cells[7].Value
            if (Test-Path $FilePath) {
                try { Invoke-Item $FilePath }
                catch { [System.Windows.Forms.MessageBox]::Show("Erreur lors de l'ouverture: $_", "Erreur", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) }
            } else {
                [System.Windows.Forms.MessageBox]::Show("Fichier non trouve: $FilePath", "Erreur", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
            }
        }

        # Colonne 4 = Page (ouvrir PowerPoint a la slide)
        if ($_.ColumnIndex -eq 4) {
            $FilePath = $DataGridView.Rows[$RowIndex].Cells[7].Value
            $index = $DataGridView.Rows[$RowIndex].Cells[4].Value
            if (Test-Path $FilePath) {
                try {
                    $pp = New-Object -ComObject PowerPoint.Application
                    $pp.Visible = -1
                    $presentation = $pp.Presentations.Open($FilePath)
                    $pp.ActiveWindow.View.GotoSlide($index)
                }
                catch { [System.Windows.Forms.MessageBox]::Show("Erreur lors de l'ouverture: $_", "Erreur", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) }
                finally {
                    if ($presentation) { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($presentation) | Out-Null }
                    if ($pp) { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($pp) | Out-Null }
                    [GC]::Collect()
                    [GC]::WaitForPendingFinalizers()
                }
            } else {
                [System.Windows.Forms.MessageBox]::Show("Fichier non trouve: $FilePath", "Erreur", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
            }
        }
    })

    # Arreter proprement la recherche si la fenetre se ferme
    $Form.Add_FormClosing({
        $State.Cancel = $true
    })

    # Ajouter les controles a la forme
    $Form.Controls.Add($SearchPanel)
    $Form.Controls.Add($DataGridView)
    $Form.Controls.Add($StatusLabel)

    Update-DataDocLoadingUi -Context $LoadingUi
    Complete-DataDocLoadingUi -Context $LoadingUi
    Invoke-DataDocLoadingUiLoop -Context $LoadingUi
}
