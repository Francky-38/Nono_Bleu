# Configuration ramasse Commandes (Drainer) — source unique des chemins
# Emplacement : Nono_bleu\_CONFIG
# Consommée aussi par suivi-commandes (via Get-CommandeDefaults)

$ProjectsRoot = Split-Path -Parent $PSScriptRoot

# FtListe : FT recherchees dans la colonne Q de l'onglet Synthese du fichier BE (.xlsm du dossier de l'affaire) pour relever les couples FT / n de plan.
#   Utilisee par la ramasse Commandes (Drainer) et par l'Application de test (Recup info dans fic BE). Vide : plans non recherches.

$Config = @{
    BaseName        = 'Commandes'
    RootFolder      ="C:\Users\franc\Projects\__Donnees_test_pour_Nono_bleu\Données sur serveur X\SUIVI MARCHE BUS"
    RootFolderLarge = "C:\Users\franc\Projects\__Donnees_test_pour_Nono_bleu\Données sur serveur X\SUIVI RESEAUX"
    MethodeFolder   = "C:\Users\franc\Projects\__Donnees_test_pour_Nono_bleu\Données sur serveur X\AIDE BUS"
    PilotagePath     = 'C:\Users\franc\Projects\__Donnees_test_pour_Nono_bleu\Données intranet\test_pilotage.xlsm'
    CidPath          = 'C:\Users\franc\Projects\__Donnees_test_pour_Nono_bleu\Données sur serveur X\AIDE BUS\ZZZ SUIVI AGO\Pilotage CID 2026\SUIVI des CID 2026 .xlsm'
    ExportClientPath = 'C:\Users\franc\Projects\__Donnees_test_pour_Nono_bleu\Données sur serveur X\ICT\Event Extraction\ExportClient.csv'
    FtListe          = @('740110','726090','705080','700110')
    ZipPath          = (Join-Path $ProjectsRoot '_DATA\commandes-db.zip')
}

$Config
