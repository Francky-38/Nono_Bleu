# Configuration ramasse Commandes (Drainer) — source unique des chemins
# Emplacement : Nono_bleu\_CONFIG
# Consommée aussi par suivi-commandes (via Get-CommandeDefaults)

$ProjectsRoot = Split-Path -Parent $PSScriptRoot

$Config = @{
    BaseName        = 'Commandes'
    RootFolder      = "C:\Users\franc\Projects\__Exemple d'arbo_pour Nono_bleu\Exemple Marche sur serveur\SUIVI MARCHE BUS"
    RootFolderLarge = "C:\Users\franc\Projects\__Exemple d'arbo_pour Nono_bleu\Exemple Marche sur serveur\SUIVI RESEAUX"
    MethodeFolder   = "C:\Users\franc\Projects\__Exemple d'arbo_pour Nono_bleu\Exemple Marche sur serveur\AIDE BUS"
    PilotagePath     = ''
    ExportClientPath = 'C:\Users\franc\Projects\__Test\ExportClient.csv'
    ZipPath          = (Join-Path $ProjectsRoot '_DATA\commandes-db.zip')
}

$Config
