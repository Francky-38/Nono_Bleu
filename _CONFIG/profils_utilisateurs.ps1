# Profil de configuration selon le nom d'utilisateur Windows (comparaison insensible a la casse)
# Emplacement : Nono_bleu\_CONFIG
# Utilise par IHM_NONO au lancement : si le fichier temoin actif (<FichierTemoin>.ps1) n'est pas identique a sa
# variante "<FichierTemoin> - <Profil>.ps1", la Configuration est lancee en arriere plan (Show-ConfigProfileGui.ps1 -Profile <Profil>).
# Profils possibles : Maison, Iveco. Utilisateur absent de la liste : aucun controle.

$Config = @{
    ProfilParUtilisateur = @{
        'francky' = 'Maison'
        'F88109A' = 'Iveco'
    }
    FichierTemoin        = '_nono_bleu'
}

$Config
