Attribute VB_Name = "OudinOpc"
Option Explicit

Public Function DossierDonnees() As String
    DossierDonnees = Environ$("LOCALAPPDATA") & "\OudinOpcRtd"
End Function

Public Sub Connecter(ByVal control As IRibbonControl)
    ReprendreCycleOpc
    LancerLecteur "--background", vbHide
End Sub

Public Sub LancerLecteur(ByVal arguments As String, Optional ByVal modeFenetre As VbAppWinStyle = vbNormalFocus)
    Dim executable As String
    executable = Environ$("LOCALAPPDATA") & "\OudinOpcExcel\Reader\Reader.exe"
    If Dir$(executable) = "" Then
        MsgBox "Lecteur introuvable. Relancer l'installation.", vbExclamation
        Exit Sub
    End If
    Shell """" & executable & """ " & arguments, modeFenetre
End Sub

Public Sub ChangerCompte(ByVal control As IRibbonControl)
    LancerLecteur "--change-account"
End Sub

Public Sub OublierCompte(ByVal control As IRibbonControl)
    If MsgBox("Effacer les identifiants OPC memorises sur ce poste ?", _
              vbQuestion + vbYesNo + vbDefaultButton2, "Oudin OPC") = vbYes Then
        LancerLecteur "--forget-account"
    End If
End Sub

Public Sub Deconnecter(ByVal control As IRibbonControl)
    Dim fichier As Integer
    SuspendreCycleOpc
    fichier = FreeFile
    On Error GoTo Echec
    Open DossierDonnees() & "\stop-reader" For Output As #fichier
    Close #fichier
    Exit Sub
Echec:
    MsgBox "Impossible d'envoyer la demande d'arret.", vbExclamation
End Sub

Public Sub Etat(ByVal control As IRibbonControl)
    Dim texte As String
    texte = EtatLecteurOpc()
    If Len(texte) = 0 Then texte = "Etat du lecteur indisponible."
    MsgBox texte & vbCrLf & vbCrLf & DiagnosticEcritureOpc(), vbInformation, "Oudin OPC"
End Sub

Public Function EtatLecteurOpc() As String
    Dim fichier As Integer
    Dim chemin As String
    chemin = DossierDonnees() & "\reader-status.txt"
    On Error GoTo Indisponible
    If Dir$(chemin) = "" Then Exit Function
    If DateDiff("s", FileDateTime(chemin), Now) > 50 Then Exit Function
    fichier = FreeFile
    Open chemin For Input Access Read Shared As #fichier
    Line Input #fichier, EtatLecteurOpc
    Close #fichier
    Exit Function
Indisponible:
    On Error Resume Next
    If fichier <> 0 Then Close #fichier
End Function
