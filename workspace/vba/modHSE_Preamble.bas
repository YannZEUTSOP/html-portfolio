Attribute VB_Name = "modHSE_Preamble"
Option Explicit

' Helper: run everything from a single macro
Public Sub HSE_SetupAndRun()
    HSE_Run
    MsgBox "Base 'Fichier_Final_HSE' construite/mise à jour. Allez dans 'Remplissage Manuel' pour utiliser les boutons.", vbInformation
End Sub
