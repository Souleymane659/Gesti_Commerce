Attribute VB_Name = "modConnexion"
Option Explicit

' =============================================================================
' MODCONNEXION - Etape 2 : demarrage, menu principal, deconnexion
' -----------------------------------------------------------------------------
' Point d'entree unique de l'application :
'   - Workbook_Open (ThisWorkbook) appelle DemarrerApplication
'   - le bouton "SE CONNECTER" de la feuille ACCUEIL appelle DemarrerApplication
' Les formulaires metier (produits, ventes...) seront branches etape par etape
' dans OuvrirModule, avec controle de permission avant chaque ouverture.
' =============================================================================

Public Sub DemarrerApplication()
    If modSecurite.EstConnecte Then
        OuvrirMenuPrincipal
        Exit Sub
    End If
    modSecurite.ReinitialiserTentatives
    frmConnexion.Show
End Sub

Public Sub OuvrirMenuPrincipal()
    frmMenuPrincipal.Show
End Sub

Public Sub Deconnecter()
    If MsgBox("Voulez-vous vraiment vous deconnecter ?", vbYesNo + vbQuestion, _
        "Deconnexion") = vbNo Then Exit Sub

    modSecurite.Deconnexion

    On Error Resume Next
    Unload frmMenuPrincipal
    On Error GoTo 0

    DemarrerApplication
End Sub

Public Sub QuitterApplication()
    If MsgBox("Fermer l'application ?", vbYesNo + vbQuestion, "Quitter") = vbNo Then Exit Sub
    modSecurite.Deconnexion
    ThisWorkbook.Save
    Application.Quit
End Sub

' Ouvre un module fonctionnel apres verification des permissions.
Public Sub OuvrirModule(ByVal nomModule As String)
    If Not modSecurite.VerifierPermission(nomModule) Then
        MsgBox "Acces refuse : votre role (" & modSecurite.RoleCourant & ") " & _
            "ne permet pas d'ouvrir le module " & nomModule & ".", _
            vbExclamation, "Acces refuse"
        Journaliser "SECURITE", "ACCES_REFUSE", _
            modSecurite.UtilisateurCourant & " -> " & nomModule
        Exit Sub
    End If

    Select Case UCase$(nomModule)
        Case "DASHBOARD"
            modRapports.ActualiserDashboard
            ObtenirFeuille("DASHBOARD").Activate
        Case "PRODUITS"
            frmProduits.Show
        Case "STOCKS"
            frmStocks.Show
        Case "INVENTAIRES"
            frmInventaire.Show
        Case "CLIENTS"
            frmClients.Show
        Case "FOURNISSEURS"
            frmFournisseurs.Show
        Case "ACHATS"
            frmAchats.Show
        Case "VENTES"
            frmVentes.Show
        Case "CAISSE"
            frmCaisse.Show
        Case "DEPENSES"
            frmDepenses.Show
        Case "RAPPORTS"
            frmRapports.Show
        Case "PARAMETRES"
            MessageEtape nomModule, 9
        Case Else
            MessageEtape nomModule, 0
    End Select
End Sub

Private Sub MessageEtape(ByVal nomModule As String, ByVal numeroEtape As Long)
    Dim msg As String

    If numeroEtape = 0 Then
        msg = "Module inconnu : " & nomModule
    Else
        msg = "Le module " & nomModule & " sera installe a l'Etape " & numeroEtape & "." & _
            vbCrLf & "(Verification des permissions : OK pour votre role)"
    End If

    MsgBox msg, vbInformation, "Gestion Commerciale"
    Journaliser "NAVIGATION", "OUVERTURE_MODULE", nomModule
End Sub

' Ajoute (une seule fois) le bouton de demarrage sur la feuille ACCUEIL.
' Executable plusieurs fois sans doublon.
Public Sub InstallerBoutonAccueil()
    Dim f As Worksheet, btn As Button, existe As Boolean

    Set f = ObtenirFeuille("ACCUEIL")

    existe = False
    For Each btn In f.Buttons
        If InStr(1, btn.OnAction, "DemarrerApplication", vbTextCompare) > 0 Then
            existe = True
            Exit For
        End If
    Next btn
    If existe Then Exit Sub

    DeprotegerFeuille f
    Set btn = f.Buttons.Add(f.Range("C14").Left, f.Range("C14").Top, 180, 40)
    btn.OnAction = "DemarrerApplication"
    btn.Caption = "SE CONNECTER"
    btn.Font.Bold = True
    ProtegerFeuille f

    Journaliser "INSTALLATION", "BOUTON_ACCUEIL", "Bouton de connexion ajoute sur ACCUEIL"
End Sub
