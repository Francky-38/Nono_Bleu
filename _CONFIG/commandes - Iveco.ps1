# Configuration ramasse Commandes — profil Iveco
# Emplacement : Nono_bleu\_CONFIG (copier vers commandes.ps1 pour activer)

# FtListe : FT recherchees dans la colonne Q de l'onglet Synthese du fichier BE (.xlsm du dossier de l'affaire) pour relever les couples FT / n de plan.
#   Utilisee par la ramasse Commandes (Drainer) et par l'Application de test (Recup info dans fic BE). Vide : plans non recherches.

$Config = @{
    BaseName        = 'Commandes'
    RootFolder      = 'X:\PUBLIC\ETUDES\MARCHE_BUS\SUIVI MARCHE BUS'
    RootFolderLarge = 'X:\PUBLIC\ETUDES\MARCHE_BUS\SUIVI RESEAUX'
    MethodeFolder   = 'X:\PUBLIC\FAB\AIDE_BUS'
    PilotagePath     = 'https://ivecogroup.sharepoint.com/sites/INDICATEURSPilotages/Documents partages/Rédacteurs technique/SAISIE_Pilotages.xlsm'
    CidPath          = 'X:\PUBLIC\FAB\AIDE_BUS\ZZZ SUIVI AGO\Pilotage CID 2026\SUIVI des CID 2026 .xlsm'
    ExportClientPath = 'X:\PUBLIC\ICT\Event Extraction\ExportClient.csv'
    FtListe          = @('740110','726090','705080','700110')
    ZipPath          = 'C:\Users\F88109A\OneDrive - Iveco Group\Documents\Dev\Nono_bleu\_DATA\commandes-db.zip'
}

$Config
