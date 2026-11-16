# Configuration Plani_prod — profil Iveco
# Emplacement : Nono_bleu\_CONFIG (copier vers plani_prod.ps1 pour activer)
# OutputPath : dossier, ou chemin complet du fichier .html.
# Le chemin peut etre en dehors de Nono_bleu.
# TractionDir : dossier des classeurs dont le nom finit par EG0, EL0 ou NG0.
# Chaque classeur alimente _DATA\Traction EG0.csv, Traction EL0.csv ou Traction NG0.csv.
# Dossier poste Iveco a remplacer si les classeurs ne sont pas ceux de test.

$Config = @{
    OutputPath = 'X:\PUBLIC\PUBLIC\FGI\Plani_prod.html'
    TractionDir = 'X:\PUBLIC\FAB\MEC_ANNY'
}

$Config
