# Configuration Drainer — onglet SOPT
# Emplacement : Nono_bleu\_CONFIG

$ProjectsRoot = Split-Path -Parent $PSScriptRoot

$Config = @{
    BaseName              = 'SOPT'
    FormBackColor         = 'LightYellow'
    SoptRootPath          = 'https://ifrann01wbcp02v/Fichier/SOPT'
    # Source cochee a l'ouverture : Csv (fichier) ou Folder (dossier / URL)
    SoptSource            = 'Csv'
    SoptCsvPath           = 'X:\PUBLIC\ICT\Event Extraction\ExportSOPT.csv'
    ReferenceRegexPattern = '[THRS]?\d{5,10}'
    ExtractXmlData        = 'SOPT'
    ExtractXmlDataPath    = (Join-Path $ProjectsRoot '_DATA\SOPT')
    # SOP sans reference (lignes vides) : ignorees par defaut
    KeepEmptySops         = $false
}

$Config
