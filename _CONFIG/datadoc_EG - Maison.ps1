# Configuration DataDoc — Globale (ramasse Drainer + consultation SearchGui)
# Emplacement : Nono_bleu\_CONFIG

$ProjectsRoot = Split-Path -Parent $PSScriptRoot

$Global:ProjectName = 'MY-Project-PowerShell'
$Global:ProjectVersion = '11.1.2'
$Global:ProjectAuthor = 'Franck Ginhoux'

$Config = @{
    Environment            = 'Development'
    LogLevel               = 'Info'
    LogFile                = '.\Logs\project.log'
    BaseName               = 'EG'
    FormBackColor          = 'AliceBlue'
    ExtractionRootPath     = "C:\Users\franc\Projects\__Exemple d'arbo_pour Nono_bleu\Exemple Marche sur serveur\AIDE BUS"
    ReferenceRegexPattern  = '[THRS]?\d{5,10}'
    ExtractXmlData         = 'RefServeur_EG'
    ExtractXmlDataPath     = (Join-Path $ProjectsRoot '_DATA\RefServeur_EG')
    SubPathStructures      = @(
        '01-Dossiers ligne EL-EG\LIGNE EG0'
    )
    ExcelTypeColumn        = 4
    ExcelReferenceColumn   = 12
	CommandesDbPath        = (Join-Path $ProjectsRoot '_DATA\commandes-db.zip')
}

$Config
