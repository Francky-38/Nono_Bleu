; Lanceur AutoHotkey v2 pour demarrer plusieurs scripts

scriptDir := A_ScriptDir

; Interpreteur en cours (portable Maison/Iveco), sinon chemins connus
ahkExe := A_AhkPath
if !FileExist(ahkExe) {
    candidates := [
        A_MyDocuments "\AutoHK\v2\AutoHotkey64.exe",
        "C:\Users\F88109A\OneDrive - Iveco Group\Documents\AutoHK\v2\AutoHotkey64.exe",
        "C:\Program Files\AutoHotkey\v2\AutoHotkey64.exe",
        "C:\Program Files\AutoHotkey\v2\AutoHotkey.exe"
    ]
    for candidate in candidates {
        if FileExist(candidate) {
            ahkExe := candidate
            break
        }
    }
}

if !FileExist(ahkExe) {
    MsgBox("AutoHotkey v2 introuvable sur ce poste.`nImpossible de lancer Mes_AHK.")
    ExitApp
}

; Liste des scripts a lancer
scripts := [
    scriptDir "\MATRIX-Log.ahk",
    scriptDir "\MATRIX-Recherche ref txt pp.ahk",
    scriptDir "\MATRIX-Recherche ref txt pp puis plan.ahk"
]

; Boucle pour lancer chaque script
for script in scripts {
    try {
        Run(Format('"{}" "{}"', ahkExe, script))
    } catch as e {
        MsgBox("Erreur lors du lancement de " script "`n" e.Message)
    }
}
