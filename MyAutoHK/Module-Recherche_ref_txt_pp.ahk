#Include "fonctions.ahk"

 

global posX, posY, iconePath

WinGetPos(&winX, &winY, &winW, &winH, "A")

 

; Selection menu de recherche

result := FoundImg(0, 0, winW, winH, A_ScriptDir "\img\btRecherche.bmp")

if !(result.Found) {

                MsgBox("Icône non trouvée.")

                exit

                }

 

MouseMove(result.X+90, result.Y+10), Click("Left")

MouseMove(result.X+90, result.Y+50), Click("Left")

MouseMove(result.X+265, result.Y+80), Click("Left")

 

Sleep(1000)

result := FoundImg(0, 0, winW, winH, A_ScriptDir "\img\btRecherche_bgy.bmp", 1000)

if !result.Found {

                ; Tentative de reloggage

               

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

                               Sleep(800)

                               result := FoundImg(0, 0, winW, winH, A_ScriptDir "\img\btRecherche.bmp")

                               if !(result.Found) {

                                               MsgBox("Icône non trouvée.")

                                               exit

                                               }

                               MouseMove(result.X+90, result.Y+10), Click("Left")

                               MouseMove(result.X+90, result.Y+50), Click("Left")

                               MouseMove(result.X+265, result.Y+80), Click("Left")

                } else {

                               MsgBox("Champs de saisie ref non détecté!")

                               exit

                }

}

 

Sleep(1000)

result := FoundImg(0, 0, winW, winH, A_ScriptDir "\img\btRecherche_bgy.bmp", 1000)

if !result.Found {

                MsgBox("Champs de saisie ref non détecté!")

                exit

}

 

; Selectionne le champs de la ref

MouseMove(350, 220), Click("Left")

 

; Saisie de la ref (par un collé du pp)

Sleep(200)

Send("{Backspace}"), Send("^v") ; Ctrl + V

 

; Lancement de la recherche

Sleep(200)

MouseMove(460, 620), Click("Left")

 

; Attente de la fenêtre de resultat

Sleep(1000)

if !IsPixelColor(30, 183, 0x336699) {

                MsgBox("Fenêtre de resultat non détectée")

                exit

                }

; Clic sur le résultat (sur 3 lignes pour couvrir tous les cas)

MouseMove(110, 205), Click("Left")

MouseMove(110, 215), Click("Left")

MouseMove(110, 225), Click("Left")

 

; Ferme la fenètre de résultat de recherche

Sleep(500)

MouseMove(505, 615), Click("Left")