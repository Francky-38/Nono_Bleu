# Configuration du Planificateur NONO
# Emplacement : Nono_bleu\_CONFIG (fichier commun aux profils Maison / Iveco, sans variante)
#
# Le Planificateur tourne tant que son application est ouverte (elle est lancee par IHM_NONO) :
# il n'utilise pas le Planificateur de taches Windows.
#
# RattrapageMinutes : si le planificateur demarre apres l'heure prevue, la tache est quand meme lancee
#   si le retard ne depasse pas cette duree (0 = jamais de rattrapage).
# DemarrageAvecIhm : lance automatiquement le Planificateur (reduit dans la barre des taches) au demarrage d'IHM_NONO.
#
# Taches :
#   Id                 identifiant unique (sert a memoriser le dernier lancement)
#   Nom                libelle affiche
#   Actif              $true / $false (peut aussi etre coche / decoche dans la fenetre)
#   Jours              'Tous' ou une liste parmi Lun, Mar, Mer, Jeu, Ven, Sam, Dim
#   Heures             liste d'heures au format 'HH:mm'
#   Script             script .ps1 a lancer (chemin relatif a Nono_bleu, ou absolu)
#   Arguments          arguments passes au script
#   SuccesCodes        codes de sortie consideres comme un succes (defaut : 0)
#   AvertissementCodes codes de sortie consideres comme "termine avec avertissements"
#   SuccesTexte        ligne exacte qui doit apparaitre dans la sortie pour confirmer le succes (facultatif)
#   DureeMaxMinutes    la tache est arretee au-dela de cette duree (defaut : 120)

$Config = @{
    RattrapageMinutes = 60
    DemarrageAvecIhm  = $true
    Taches            = @(
        @{
            Id                 = 'drainer-commandes'
            Nom                = 'Drainer - Commandes'
            Actif              = $true
            Jours              = 'Tous'
            Heures             = @('07:30')
            Script             = '_ROBOTS\drainer\Build-CommandeDatabase.ps1'
            Arguments          = @('-Force')
            SuccesCodes        = @(0)
            AvertissementCodes = @(2)
            DureeMaxMinutes    = 90
        }
        @{
            Id              = 'maj-plani'
            Nom             = 'Maj_Plani'
            Actif           = $true
            Jours           = 'Tous'
            Heures          = @('08:00', '14:00')
            Script          = 'Plani_prod\Maj_Plani_IHM.ps1'
            Arguments       = @('-AutoClose')
            SuccesTexte     = 'Termine.'
            DureeMaxMinutes = 30
        }
        @{
            Id              = 'drainer-sopt'
            Nom             = 'Drainer - SOPT'
            Actif           = $true
            Jours           = @('Lun')
            Heures          = @('07:45')
            Script          = '_ROBOTS\drainer\Build-SoptDatabase.ps1'
            Arguments       = @('-Force')
            DureeMaxMinutes = 120
        }
        @{
            Id              = 'drainer-eg'
            Nom             = 'Drainer - EG'
            Actif           = $true
            Jours           = @('Lun')
            Heures          = @('07:45')
            Script          = '_ROBOTS\drainer\Build-RefServeurDatabase.ps1'
            Arguments       = @('-Profile', 'EG', '-Force')
            DureeMaxMinutes = 120
        }
        @{
            Id              = 'drainer-ng'
            Nom             = 'Drainer - NG'
            Actif           = $true
            Jours           = @('Lun')
            Heures          = @('07:45')
            Script          = '_ROBOTS\drainer\Build-RefServeurDatabase.ps1'
            Arguments       = @('-Profile', 'NG', '-Force')
            DureeMaxMinutes = 120
        }
    )
}

$Config
