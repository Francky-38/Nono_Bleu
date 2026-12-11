# Configuration ramasse Commandes — profil Iveco
# Emplacement : Nono_bleu\_CONFIG (copier vers commandes.ps1 pour activer)

$Config = @{
    BaseName        = 'Commandes'
    RootFolder      = 'X:\PUBLIC\ETUDES\MARCHE_BUS\SUIVI MARCHE BUS'
    RootFolderLarge = 'X:\PUBLIC\ETUDES\MARCHE_BUS\SUIVI RESEAUX'
    MethodeFolder   = 'X:\PUBLIC\FAB\AIDE_BUS'
    PilotagePath     = 'https://ivecogroup.sharepoint.com/sites/INDICATEURSPilotages/Documents partages/Rédacteurs technique/SAISIE_Pilotages.xlsm'
    CidPath          = 'X:\PUBLIC\FAB\AIDE_BUS\ZZZ SUIVI AGO\Pilotage CID 2026\SUIVI des CID 2026 .xlsm'
    ExportClientPath = 'X:\PUBLIC\ICT\Event Extraction\ExportClient.csv'
    ZipPath          = 'C:\Users\F88109A\OneDrive - Iveco Group\Documents\Dev\Nono_bleu\_DATA\commandes-db.zip'
}

$Config
