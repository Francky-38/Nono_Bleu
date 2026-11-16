; --------------------
;  ----Fonctions-----
; --------------------

IsPixelColor(x,y,myColor,myTimeOut := 5000){
	startTime := A_TickCount
	While true {
        color := PixelGetColor(x, y, "RGB")
        if (color = myColor)  
            return true
        if (A_TickCount - startTime > myTimeOut) {
			return false
        }
        Sleep(50) ; Pause pour éviter de surcharger le CPU
    }
}

FoundImg(winX, winY, winW, winH, imgPath,myTimeOut := 5000){
	found := false
    imgX := 0
    imgY := 0
	startTime := A_TickCount
	mesImgPath := StrSplit(imgPath, ";")
	
	While true {
		for index, monPath in mesImgPath {
			monPath := Trim(monPath)
			if (monPath != "") {
				if ImageSearch(&posX, &posY, winX, winY, winW, winH, monPath){
				found := true
				imgX := posX
				imgY := posY
				break
				}
			}
		}	
        if (found or A_TickCount - startTime > myTimeOut) {
			break
        }
        Sleep(50) ; Pause pour éviter de surcharger le CPU
    }

	; On retourne un objet avec trois clés
    return { Found: found, X: imgX, Y: imgY }
}