Attribute VB_Name = "OudinOpc"
Option Explicit

Private Function DossierDonnees() As String
    DossierDonnees = Environ$("LOCALAPPDATA") & "\OudinOpcRtd"
End Function

Public Sub Connecter(ByVal control As IRibbonControl)
    LancerLecteur ""
End Sub

Private Sub LancerLecteur(ByVal arguments As String)
    Dim executable As String
    executable = Environ$("LOCALAPPDATA") & "\OudinOpcExcel\Reader\Reader.exe"
    If Dir$(executable) = "" Then
        MsgBox "Lecteur introuvable. Relancer l'installation.", vbExclamation
        Exit Sub
    End If
    Shell """" & executable & """ " & arguments, vbNormalFocus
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
    fichier = FreeFile
    On Error GoTo Echec
    Open DossierDonnees() & "\stop-reader" For Output As #fichier
    Close #fichier
    Exit Sub
Echec:
    MsgBox "Impossible d'envoyer la demande d'arret.", vbExclamation
End Sub

Public Sub Etat(ByVal control As IRibbonControl)
    Dim fichier As Integer
    Dim chemin As String
    Dim etatLecteur As String
    chemin = DossierDonnees() & "\reader-status.txt"
    On Error GoTo Indisponible
    If Dir$(chemin) = "" Then GoTo Indisponible
    fichier = FreeFile
    Open chemin For Input As #fichier
    Line Input #fichier, etatLecteur
    Close #fichier
    If Left$(etatLecteur, 8) = "Connecte" Then
        If DateDiff("s", FileDateTime(chemin), Now) > 50 Then
            etatLecteur = "Derniere lecture expiree. Verifier la fenetre du lecteur OPC."
        End If
    End If
    MsgBox etatLecteur, vbInformation, "Oudin OPC"
    Exit Sub
Indisponible:
    If fichier <> 0 Then Close #fichier
    MsgBox "Etat du lecteur indisponible.", vbInformation, "Oudin OPC"
End Sub
