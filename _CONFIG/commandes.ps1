# Configuration ramasse Commandes (Drainer) — source unique des chemins
# Emplacement : Nono_bleu\_CONFIG
# Consommée aussi par suivi-commandes (via Get-CommandeDefaults)

$ProjectsRoot = Split-Path -Parent $PSScriptRoot

$Config = @{
    BaseName        = 'Commandes'
    RootFolder      = "C:\Users\franc\Projects\__Exemple d'arbo_pour Nono_bleu\Exemple Marche sur serveur\SUIVI MARCHE BUS"
    RootFolderLarge = "C:\Users\franc\Projects\__Exemple d'arbo_pour Nono_bleu\Exemple Marche sur serveur\SUIVI RESEAUX"
    MethodeFolder   = "C:\Users\franc\Projects\__Exemple d'arbo_pour Nono_bleu\Exemple Marche sur serveur\AIDE BUS"
    PilotagePath     = 'https://ivecogroup.sharepoint.com/sites/INDICATEURSPilotages/Documents partages/Rédacteurs technique/SAISIE_Pilotages.xlsm'
    CidPath          = 'X:\PUBLIC\FAB\AIDE_BUS\ZZZ SUIVI AGO\Pilotage CID 2026\SUIVI des CID 2026 .xlsm'
    ExportClientPath = 'C:\Users\franc\Projects\__Test\ExportClient.csv'
    ZipPath          = (Join-Path $ProjectsRoot '_DATA\commandes-db.zip')
}

$Config
