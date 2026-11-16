<#
.SYNOPSIS
    Resout le chemin du fichier de configuration DataDoc (_CONFIG).

.DESCRIPTION
    Utilise -ConfigPath si fourni, sinon Nono_bleu\_CONFIG\datadoc_EG.ps1.
    Enregistre le chemin dans $global:DataDocConfigPath.
    Le caller doit ensuite executer: . $ConfigPath
#>
function Resolve-DataDocConfigPath {
    param(
        [string]$ConfigPath = "",
        [string]$ScriptRoot = $PSScriptRoot
    )

    if ([string]::IsNullOrWhiteSpace($ConfigPath)) {
        $dir = $ScriptRoot
        $projectsRoot = $null
        for ($i = 0; $i -lt 8; $i++) {
            if (Test-Path -LiteralPath (Join-Path $dir '_CONFIG') -PathType Container) {
                $projectsRoot = $dir
                break
            }
            $parent = Split-Path -Parent $dir
            if ([string]::IsNullOrWhiteSpace($parent) -or $parent -eq $dir) { break }
            $dir = $parent
        }
        if (-not $projectsRoot) {
            $projectsRoot = 'C:\Users\franc\Projects\Nono_bleu'
        }
        $ConfigPath = Join-Path $projectsRoot '_CONFIG\datadoc_EG.ps1'
    }
    elseif (-not [System.IO.Path]::IsPathRooted($ConfigPath)) {
        $ConfigPath = Join-Path -Path $ScriptRoot -ChildPath $ConfigPath
    }

    $ConfigPath = [System.IO.Path]::GetFullPath($ConfigPath)
    if (-not (Test-Path -LiteralPath $ConfigPath)) {
        throw "Fichier de configuration introuvable: $ConfigPath"
    }

    $global:DataDocConfigPath = $ConfigPath
    return $ConfigPath
}

function Get-DataDocConfigFileText {
    param(
        [Parameter(Mandatory = $true)]
        [string]$LiteralPath
    )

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

function Import-DataDocConfig {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        throw "Fichier de configuration introuvable: $Path"
    }

    $resolved = [System.IO.Path]::GetFullPath($Path)
    $configDir = [System.IO.Path]::GetDirectoryName($resolved)
    $text = Get-DataDocConfigFileText -LiteralPath $resolved
    $dirLiteral = $configDir.Replace("'", "''")
    $text = $text.Replace('$PSScriptRoot', "'$dirLiteral'")

    $result = & ([scriptblock]::Create($text))
    if ($result -is [hashtable]) {
        return $result
    }

    throw "La configuration n'a pas renvoye de table : $resolved"
}
