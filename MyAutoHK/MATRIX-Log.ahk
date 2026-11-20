; Script AutoHotkey v2 avec attente de couleur + timeout
#Include "fonctions.ahk"

; Coordonnées souris relatives à la fenêtre active
CoordMode("Mouse", "Window")
CoordMode("Pixel", "Window")

#HotIf WinActive("MatrixOne") 
SC029:: {
    ; Lancement du module Module-IdentPass.ahk
    scriptPath := A_ScriptDir "\Module-IdentPass.ahk"
    cmd := '"' . A_AhkPath . '" "' . scriptPath . '"'
    RunWait(cmd)
	Sleep(200)
    WinGetPos(&winX, &winY, &winW, &winH, "A")
	result := FoundImg(0, 0, winW, winH, A_ScriptDir "\img\iconConnexion.bmp",500)
	if (result.Found) {
		MouseMove(result.X+10, result.Y+10)
		Click("Left")
	} 
}
#HotIf

#HotIf WinActive("FICHE DE CONSTIT") || WinActive("SOPT") || WinActive("Gestion des EFC") || WinActive("QUALITE VEHICULE")
SC029:: {
    ; Lancement du module Module-IdentPass.ahk
    scriptPath := A_ScriptDir "\Module-IdentPass.ahk"
    cmd := '"' . A_AhkPath . '" "' . scriptPath . '"'
    RunWait(cmd)
	Sleep(200)
	Send("{Tab}")
	Send("{Enter}")
}
#HotIf
