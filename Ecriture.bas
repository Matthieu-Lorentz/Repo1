Attribute VB_Name = "OudinOpcCycle"
Option Explicit

Private Const DelaiCycle As Long = 1
Private dernierLot As Date
Private Const DelaiReponse As Long = 15
Private prochaineExecution As Date
Private planifie As Boolean
Private suspendu As Boolean
Private dejaLance As Boolean
Private derniereInvite As Date
Private demande As String
Private heureDemande As Date
Private feuilleDemande As Worksheet
Private lignesDemande As Collection
Private dernierDiagnostic As String

Public Function DiagnosticEcritureOpc() As String
    If Len(dernierDiagnostic) = 0 Then
        DiagnosticEcritureOpc = "Surveillance Excel non demarree. Verifier les macros du complement."
    Else
        DiagnosticEcritureOpc = dernierDiagnostic
    End If
End Function

Public Sub Auto_Open()
    Planifier
End Sub

Public Sub Auto_Close()
    On Error Resume Next
    If planifie Then Application.OnTime prochaineExecution, NomProcedure(), , False
    planifie = False
    AnnulerDemande
End Sub

Public Sub ReprendreCycleOpc()
    suspendu = False
    dejaLance = True
    derniereInvite = 0
    Planifier
End Sub

Public Sub SuspendreCycleOpc()
    suspendu = True
    AnnulerDemande
End Sub

Private Sub Planifier()
    If planifie Then Exit Sub
    prochaineExecution = DateAdd("s", DelaiCycle, Now)
    Application.OnTime prochaineExecution, NomProcedure()
    planifie = True
End Sub

Private Function NomProcedure() As String
    NomProcedure = "'" & ThisWorkbook.Name & "'!CycleOudinOpc"
End Function

Public Sub CycleOudinOpc()
    Dim feuille As Worksheet
    Dim dossier As String
    Dim fso As Object
    Dim etat As String

    planifie = False
    On Error GoTo EchecCycle
    Set fso = CreateObject("Scripting.FileSystemObject")
    dossier = DossierDonnees()
    If Len(demande) > 0 Then TraiterRetour fso
    If suspendu Then
        dernierDiagnostic = "Ecriture suspendue par Deconnecter."
        GoTo Fin
    End If

    Set feuille = FeuilleEcritureUnique()
    etat = EtatLecteurOpc()
    If etat = "Identifiants OPC UA requis." Then
        dernierDiagnostic = "Ecriture en attente des identifiants."
        If dejaLance Or Not feuille Is Nothing Or DemandesRtdActives(fso, dossier) Then
            If derniereInvite = 0 Then derniereInvite = DateAdd("s", -5, Now)
            If DateDiff("s", derniereInvite, Now) >= 5 Then
                derniereInvite = Now
                dejaLance = True
                LancerLecteur "--change-account"
            End If
        End If
    ElseIf Len(etat) = 0 Or etat = "Lecteur OPC arrete." Then
        dernierDiagnostic = "Ecriture en attente du lecteur OPC."
        If Not dejaLance Then
            If Not feuille Is Nothing Or DemandesRtdActives(fso, dossier) Then
                dejaLance = True
                LancerLecteur "--background", vbHide
            End If
        End If
    ElseIf Left$(etat, 8) = "Connecte" Then
        If Len(demande) = 0 And Not feuille Is Nothing Then
            If dernierLot = 0 Then dernierLot = DateAdd("s", -3600, Now)
            If DateDiff("s", dernierLot, Now) >= CadenceEcriture(feuille.Parent) Then
                dernierLot = Now
                PreparerLot fso, dossier, feuille
            End If
        ElseIf Len(demande) > 0 Then
            dernierDiagnostic = "Lot en attente de reponse OPC."
        End If
    Else
        dernierDiagnostic = "Ecriture suspendue. Session OPC indisponible."
    End If
Fin:
    Planifier
    Exit Sub
EchecCycle:
    dernierDiagnostic = "Erreur dans le cycle d'ecriture Excel " & Err.Number & " - " & Err.Description
    Resume Fin
End Sub

Private Function CadenceEcriture(ByVal classeur As Workbook) As Long
    Dim cellule As Range
    Dim valeur As Variant
    CadenceEcriture = DelaiCycle
    On Error GoTo Fin
    Set cellule = classeur.Names("OPC_Cadence_Ecriture_s").RefersToRange
    If cellule.CountLarge <> 1 Then Exit Function
    valeur = cellule.Value2
    If IsNumeric(valeur) Then
        If CDbl(valeur) >= 1 And CDbl(valeur) <= 3600 And _
           CDbl(valeur) = Fix(CDbl(valeur)) Then CadenceEcriture = CLng(valeur)
    End If
Fin:
End Function

Private Function DemandesRtdActives(ByVal fso As Object, ByVal dossier As String) As Boolean
    Dim fichier As Object
    If Not fso.FolderExists(dossier & "\requests") Then Exit Function
    For Each fichier In fso.GetFolder(dossier & "\requests").Files
        If LCase$(fso.GetExtensionName(fichier.Name)) = "txt" Then
            If DateDiff("s", fichier.DateLastModified, Now) <= 5 Then
                DemandesRtdActives = True
                Exit Function
            End If
        End If
    Next fichier
End Function

Private Function FeuilleEcritureUnique() As Worksheet
    Dim classeur As Workbook
    Dim feuille As Worksheet
    For Each classeur In Application.Workbooks
        Set feuille = Nothing
        On Error Resume Next
        Set feuille = classeur.Worksheets("Ecriture_OPCUA")
        On Error GoTo 0
        If Not feuille Is Nothing Then
            If Not FeuilleEcritureUnique Is Nothing Then
                Set FeuilleEcritureUnique = Nothing
                dernierDiagnostic = "Plusieurs feuilles Ecriture_OPCUA ouvertes. Garder un seul classeur d'ecriture."
                Exit Function
            End If
            Set FeuilleEcritureUnique = feuille
        End If
    Next classeur
    If FeuilleEcritureUnique Is Nothing Then
        dernierDiagnostic = "Aucune feuille Ecriture_OPCUA dans les classeurs ouverts."
    End If
End Function

Private Sub PreparerLot(ByVal fso As Object, ByVal dossier As String, ByVal feuille As Worksheet)
    Dim valeurs As Variant
    Dim entete As Long
    Dim derniere As Long
    Dim i As Long
    Dim flux As Object
    Dim lignes As Collection
    Dim lot As String
    Dim fichier As String
    Dim id As String
    Dim typeOpc As String
    Dim valeur As String
    Dim ponctuel As Boolean
    Dim champ As String

    derniere = feuille.Cells(feuille.Rows.Count, "A").End(xlUp).Row
    valeurs = feuille.Range("A1:H" & derniere).Value2
    entete = LigneEntete(valeurs)
    If entete = 0 Then
        dernierDiagnostic = "En-tetes non reconnus dans A:H sur les 10 premieres lignes."
        Exit Sub
    End If

    Set lignes = New Collection
    For i = entete + 1 To UBound(valeurs, 1)
        ponctuel = EstOui(valeurs(i, 6))
        If ponctuel Or EstOui(valeurs(i, 8)) Then
            id = TexteCellule(valeurs(i, 1))
            If Len(id) > 0 And Left$(TexteCellule(valeurs(i, 7)), 9) <> "INCERTAIN" Then
                typeOpc = TexteCellule(valeurs(i, 3))
                valeur = ValeurCellule(valeurs(i, 4), typeOpc)
                If IsError(valeurs(i, 4)) Or (Not EstTypeTexte(typeOpc) And Len(valeur) = 0) Then
                    If TexteCellule(valeurs(i, 7)) <> "ERREUR - Valeur vide ou invalide" Then
                        feuille.Cells(i, "G").Value2 = "ERREUR - Valeur vide ou invalide"
                    End If
                Else
                    champ = valeur
                    If EstTypeTexte(typeOpc) Then champ = EncoderTexte(valeur)
                    If SansSeparateur(id) And SansSeparateur(typeOpc) And SansSeparateur(champ) Then
                        lot = lot & id & vbTab & typeOpc & vbTab & champ & vbCrLf
                        lignes.Add Array(i, id, typeOpc, valeur, ponctuel, EstOui(valeurs(i, 8)))
                    End If
                End If
            End If
        End If
    Next i
    If lignes.Count = 0 Then
        dernierDiagnostic = "Feuille reconnue (en-tetes ligne " & entete & "). Aucun envoi eligible."
        Exit Sub
    End If

    dossier = dossier & "\write-jobs"
    If Not fso.FolderExists(dossier) Then fso.CreateFolder dossier
    fichier = dossier & "\" & fso.GetBaseName(fso.GetTempName())
    Set flux = fso.CreateTextFile(fichier & ".tmp", False, True)
    flux.Write lot
    flux.Close
    fso.MoveFile fichier & ".tmp", fichier & ".req"
    demande = fichier
    heureDemande = Now
    Set feuilleDemande = feuille
    Set lignesDemande = lignes
    dernierDiagnostic = lignes.Count & " ligne(s) transmise(s) au lecteur OPC."
End Sub

Private Function LigneEntete(ByRef valeurs As Variant) As Long
    Dim i As Long
    Dim permanence As String
    For i = 1 To UBound(valeurs, 1)
        If i > 10 Then Exit For
        permanence = EnteteNormalise(valeurs(i, 8))
        If EnteteNormalise(valeurs(i, 1)) = "NODEID" And _
           EnteteNormalise(valeurs(i, 3)) = "TYPE" And _
           EnteteNormalise(valeurs(i, 4)) = "VALEUR_A_ENVOYER" And _
           EnteteNormalise(valeurs(i, 6)) = "A_ENVOYER" And _
           EnteteNormalise(valeurs(i, 7)) = "STATUT" And _
           (permanence = "ENVOYER_EN_PERMANENCE" Or permanence = "ENVOYER_EN_PERMANCE") Then
            LigneEntete = i
            Exit Function
        End If
    Next i
End Function

Private Function EnteteNormalise(ByVal valeur As Variant) As String
    Dim texte As String
    texte = Trim$(Replace(TexteCellule(valeur), ChrW(160), " "))
    texte = UCase$(texte)
    texte = Replace(texte, ChrW(192), "A")
    EnteteNormalise = Replace(texte, " ", "_")
End Function

Private Sub TraiterRetour(ByVal fso As Object)
    Dim flux As Object
    Dim entree As Variant
    Dim resultats As Variant
    Dim actuel As Variant
    Dim i As Long
    Dim ligne As Long
    Dim statut As String
    Dim dernier As Long

    If fso.FileExists(demande & ".res") Then
        Set flux = fso.OpenTextFile(demande & ".res", 1, False, -1)
        resultats = Split(Replace(flux.ReadAll(), vbCr, ""), vbLf)
        flux.Close
    Else
        If DateDiff("s", heureDemande, Now) < DelaiReponse Then Exit Sub
        AnnulerDemande
        resultats = Array(vbNullString)
    End If

    On Error GoTo Nettoyer
    dernier = feuilleDemande.Cells(feuilleDemande.Rows.Count, "A").End(xlUp).Row
    If dernier < 2 Then GoTo Nettoyer
    actuel = feuilleDemande.Range("A1:H" & dernier).Value2
    For Each entree In lignesDemande
        ligne = entree(0)
        If ligne <= dernier Then
            If TexteCellule(actuel(ligne, 1)) = entree(1) And _
               TexteCellule(actuel(ligne, 3)) = entree(2) And _
               Not IsError(actuel(ligne, 4)) And _
               StrComp(ValeurCellule(actuel(ligne, 4), CStr(entree(2))), CStr(entree(3)), vbBinaryCompare) = 0 And _
               EstOui(actuel(ligne, 6)) = entree(4) And _
               EstOui(actuel(ligne, 8)) = entree(5) Then
                statut = "INCERTAIN - Reponse non recue"
                If i <= UBound(resultats) Then
                    If Len(resultats(i)) > 0 Then statut = resultats(i)
                End If
                If Left$(statut, 5) = "OK - " Then
                    If entree(4) Then
                        feuilleDemande.Cells(ligne, "F").Value2 = "NON"
                    ElseIf entree(5) Then
                        statut = "OK - permanent"
                    End If
                End If
                If TexteCellule(actuel(ligne, 7)) <> statut Then
                    feuilleDemande.Cells(ligne, "G").Value2 = statut
                End If
            End If
        End If
        i = i + 1
    Next entree
Nettoyer:
    On Error Resume Next
    If fso.FileExists(demande & ".res") Then fso.DeleteFile demande & ".res"
    demande = ""
    Set feuilleDemande = Nothing
    Set lignesDemande = Nothing
End Sub

Private Sub AnnulerDemande()
    If Len(demande) = 0 Then Exit Sub
    On Error Resume Next
    Kill demande & ".req"
End Sub

Private Function EstTypeTexte(ByVal typeOpc As String) As Boolean
    Select Case UCase$(typeOpc)
        Case "STRING", "TEXT", "TEXTE": EstTypeTexte = True
    End Select
End Function

Private Function ValeurCellule(ByVal valeur As Variant, ByVal typeOpc As String) As String
    If IsError(valeur) Or IsNull(valeur) Then Exit Function
    If EstTypeTexte(typeOpc) Then
        ValeurCellule = CStr(valeur)
    Else
        ValeurCellule = TexteCellule(valeur)
    End If
End Function

Private Function EncoderTexte(ByVal valeur As String) As String
    valeur = Replace(valeur, "\", "\\")
    valeur = Replace(valeur, vbTab, "\t")
    valeur = Replace(valeur, vbCr, "\r")
    EncoderTexte = Replace(valeur, vbLf, "\n")
End Function

Private Function SansSeparateur(ByVal valeur As String) As Boolean
    SansSeparateur = InStr(valeur, vbTab) = 0 And InStr(valeur, vbCr) = 0 And InStr(valeur, vbLf) = 0
End Function

Private Function EstOui(ByVal valeur As Variant) As Boolean
    EstOui = UCase$(TexteCellule(valeur)) = "OUI"
End Function

Private Function TexteCellule(ByVal valeur As Variant) As String
    If IsError(valeur) Or IsNull(valeur) Then Exit Function
    TexteCellule = Trim$(CStr(valeur))
End Function
