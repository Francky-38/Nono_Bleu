#Include "fonctions.ahk"

CoordMode("Mouse", "Window")
CoordMode("Pixel", "Window")

timeout := 5000 ; 5 secondes max
#HotIf WinActive("Matrix10")    
^+Enter:: {
    WinGetPos(&winX, &winY, &winW, &winH, "A")
	
	; Lancement du module Module-Recherche_ref_txt_pp.ahk
    scriptPath := A_ScriptDir "\Module-Recherche_ref_txt_pp.ahk"
    cmd := '"' . A_AhkPath . '" "' . scriptPath . '"'
    RunWait(cmd)  
    
	; Regarde si on est sur une ref de plan (on a l'iconMap_bgb.bmp)
	Sleep(600)
	result := FoundImg(0, 0, winW, winH, A_ScriptDir "\img\iconMap_bgb.bmp",150)
	if result.Found {
		MouseMove(result.X+40, result.Y+50), Click("Left")
		
	} else {	
		
		; On n'est pas sur une ref de plan => on Clic sur Structure Cas d'emploi
		;Sleep(500)
		result := FoundImg(0, 0, winW, winH, A_ScriptDir "\img\iconSmallPart_bgg.bmp;" A_ScriptDir "\img\iconSmallPart_bgb.bmp")
		if !result.Found 
			return MsgBox("Icône non trouvée.")
		MouseMove(result.X + 80, result.Y + 30), Click("Left")
		
		; Attente icone txt_Rel.bmp
		Sleep(500)
		result := FoundImg(0, 0, winW, winH, A_ScriptDir "\img\txt_Rel.bmp")
		if !result.Found 
			return MsgBox("Icône 'Rel' non trouvée.")
		
		; Cherche icone iconAscDown.bmp
		result := FoundImg(0, 0, winW, winH, A_ScriptDir "\img\iconAscDown.bmp",500)
		if result.Found {
			; Fait défiler jusqu'en bas
			startTime := A_TickCount
			While true {
				color := PixelGetColor(result.X+5, result.Y-5, "RGB")
				if (color = 0xCDCDCD)  
					break
				MouseMove(result.X+5, result.Y-5)
				Click("Left")
				if (A_TickCount - startTime > timeout) {
					MsgBox("Icône 'Rel' non trouvée.")
					return
				}
				Sleep(50) ; Pause pour éviter de surcharger le CPU
			}
		}
		
		; Va sur le dernier plan
		Sleep(500)
		; --- Paramètres ---
		iconePath := A_ScriptDir "\img\iconMap.bmp" ; Image à rechercher
		winW := A_ScreenWidth ; Largeur zone de recherche
		winH := A_ScreenHeight ; Hauteur zone de recherche

		; --- Variables ---
		maxY := -1
		bestX := 0
		bestY := 0
		searchTop := 0

		; --- Boucle de recherche ---
		Loop {
			found := ImageSearch(&posX, &posY, 0, searchTop, winW, winH, iconePath)
			if (found) {
				; Si cette occurrence est plus basse que la précédente, on la garde
				if (posY > maxY) {
					maxY := posY
					bestX := posX
					bestY := posY
				}
				; On décale la recherche juste sous l'image trouvée
				searchTop := posY + 1
				; Si on dépasse la zone, on arrête
				if (searchTop >= winH)
					break
			} else {
				break ; Plus d'occurrence trouvée
			}
		}
		if (maxY = -1) {
			; Pas de plan dan la fenètre centrale
			; Recherche Dessin/Famille menu à droite
			result := FoundImg(0, 0, winW, winH, A_ScriptDir "\img\iconDessin-Famille.bmp")
			if result.Found {
				MouseMove(result.X+3, result.Y+3), Click("Left")
				Sleep(1000)
				MouseMove(result.X+35, result.Y+30), Click("Left")
			} else {
				MsgBox "Aucun plan trouvée!"
				return
			}
		} else {
			
			MouseMove(bestX+3, bestY+3), Click("Left")
		
			; Attente icone iconMap.bmp
			Sleep(1000)
			result := FoundImg(0, 0, winW, winH, A_ScriptDir "\img\iconMap.bmp")
			if !result.Found 
				return MsgBox("Icône 'iconMap' non trouvée.")
			
			MouseMove(result.X+40, result.Y+50), Click("Left")
		}
	}
	
	; Attente icone iconPlus_bgg.bmp
    Sleep(1000)
	result := FoundImg(0, 0, winW, winH, A_ScriptDir "\img\iconPlus_bgg.bmp")
    if !result.Found 
        return MsgBox("Icône 'iconPlus_bgg' non trouvée.")
	MouseMove(result.X+7, result.Y+7), Click("Left")
	
	; clic sur no plan
	Sleep(200) 
	MouseMove(result.X+90, result.Y+7)
	Click("Left")
	
	; Cherche icone iconVisu.bmp
	Sleep(1000) 
	result := FoundImg(0, 0, winW, winH, A_ScriptDir "\img\iconVisu.bmp")
    if !result.Found 
        return MsgBox("Icône 'iconVisu' non trouvée.")
	MouseMove(result.X+10, result.Y+10), Click("Left")
	
	; Attente icone btOuvrir.bmp
    Sleep(200) 
	result := FoundImg(0, 0, winW, winH, A_ScriptDir "\img\btOuvrir.bmp")
    if !result.Found 
        return MsgBox("Icône 'btOuvrir' non trouvée.")
	Sleep (200)
	MouseMove(result.X+60, result.Y+15)
	Click "Down"
	Sleep (200)
	Click "Up"
}
#HotIf