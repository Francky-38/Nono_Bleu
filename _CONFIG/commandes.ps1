# Configuration ramasse Commandes (Drainer) — source unique des chemins
# Emplacement : Nono_bleu\_CONFIG
# Consommée aussi par suivi-commandes (via Get-CommandeDefaults)

$ProjectsRoot = Split-Path -Parent $PSScriptRoot

$Config = @{
    BaseName        = 'Commandes'
    RootFolder      ="C:\Users\franc\Projects\__Donnees_test_pour_Nono_bleu\Données sur serveur X\SUIVI MARCHE BUS"
    RootFolderLarge = "C:\Users\franc\Projects\__Donnees_test_pour_Nono_bleu\Données sur serveur X\SUIVI RESEAUX"
    MethodeFolder   = "C:\Users\franc\Projects\__Donnees_test_pour_Nono_bleu\Données sur serveur X\AIDE BUS"
    PilotagePath     = 'C:\Users\franc\Projects\__Donnees_test_pour_Nono_bleu\Données intranet\test_pilotage.xlsm'
    CidPath          = 'C:\Users\franc\Projects\__Donnees_test_pour_Nono_bleu\Données sur serveur X\AIDE BUS\ZZZ SUIVI AGO\Pilotage CID 2026\SUIVI des CID 2026 .xlsm'
    ExportClientPath = 'C:\Users\franc\Projects\__Donnees_test_pour_Nono_bleu\Données sur serveur X\ICT\Event Extraction\ExportClient.csv'
    ZipPath          = (Join-Path $ProjectsRoot '_DATA\commandes-db.zip')
}

$Config
