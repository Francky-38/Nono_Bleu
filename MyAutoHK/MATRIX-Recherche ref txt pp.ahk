#Include "fonctions.ahk"

CoordMode("Mouse", "Window")
CoordMode("Pixel", "Window")


#HotIf WinActive("Matrix10")
^Enter:: {
    WinGetPos(&winX, &winY, &winW, &winH, "A")
	
	; Lancement du module Module-Recherche_ref_txt_pp.ahk
    scriptPath := A_ScriptDir "\Module-Recherche_ref_txt_pp.ahk"
    cmd := '"' . A_AhkPath . '" "' . scriptPath . '"'
    RunWait(cmd)
}
#HotIf