Attribute VB_Name = "modInstallation"
Option Explicit

' =============================================================================
' MODINSTALLATION - Etape 1 : creation de la structure du classeur
' -----------------------------------------------------------------------------
' A executer UNE SEULE FOIS dans un classeur Excel vierge :
'   1. Ouvrir un nouveau classeur Excel
'   2. Alt+F11 pour ouvrir l'editeur VBA
'   3. Fichier > Importer un fichier > importer modInstallation.bas
'      puis modUtilitaires.bas
'   4. Placer le curseur dans InstallerApplication et appuyer sur F5
'   5. Enregistrer le classeur au format .xlsm
' =============================================================================
' MODE_DEVELOPPEMENT = True  : feuilles visibles et non protegees (facilite le
'                              developpement des etapes suivantes).
' MODE_DEVELOPPEMENT = False : feuilles techniques masquees + protegees
'                              (a activer en fin de projet).
Public Const MODE_DEVELOPPEMENT As Boolean = True

' Mot de passe de protection des feuilles (modifiable, ne pas diffuser)
Public Const MOT_DE_PASSE_FEUILLES As String = "GC2024!Secur"

' =============================================================================
' POINT D'ENTREE
' =============================================================================
Public Sub InstallerApplication()
    Dim reponse As VbMsgBoxResult

    reponse = MsgBox("Cette procedure va creer les feuilles, les tableaux " & _
        "structures et les donnees de base du logiciel." & vbCrLf & vbCrLf & _
        "Continuer ?", vbYesNo + vbQuestion, "Installation - Gestion Commerciale")
    If reponse = vbNo Then Exit Sub

    On Error GoTo GestionErreur
    Application.ScreenUpdating = False

    CreationFeuilles
    CreationTables
    InitialiserParametres
    CreerAdministrateurParDefaut
    MettreEnFormeAccueil
    MasquerFeuillesTechniques
    ProtegerFeuillesDonnees

    Application.ScreenUpdating = True
    ThisWorkbook.Save

    MsgBox "Installation terminee avec succes." & vbCrLf & vbCrLf & _
        "Feuilles creees : 19" & vbCrLf & _
        "Tableaux structures : 17" & vbCrLf & _
        "Compte administrateur par defaut : admin / admin123" & vbCrLf & _
        "(a changer des la premiere connexion - Etape 2).", _
        vbInformation, "Installation - Gestion Commerciale"
    Exit Sub

GestionErreur:
    Application.ScreenUpdating = True
    MsgBox "Erreur " & Err.Number & " pendant l'installation :" & vbCrLf & _
        Err.Description, vbCritical, "Installation - Gestion Commerciale"
End Sub

' =============================================================================
' FEUILLES
' =============================================================================
' Liste des feuilles, dans l'ordre impose par l'architecture.
Private Function NomsFeuilles() As Variant
    NomsFeuilles = Array("ACCUEIL", "DASHBOARD", "PRODUITS", "CLIENTS", _
        "FOURNISSEURS", "ACHATS", "DETAILS_ACHATS", "VENTES", "DETAILS_VENTES", _
        "STOCKS", "MOUVEMENTS_STOCK", "INVENTAIRES", "DETAILS_INVENTAIRES", _
        "CAISSE", "DEPENSES", "PAIEMENTS", "UTILISATEURS", "PARAMETRES", _
        "JOURNAL_ACTIVITES")
End Function

Private Sub CreationFeuilles()
    Dim noms As Variant, i As Long
    Dim f As Worksheet, fPrec As Worksheet

    noms = NomsFeuilles()

    For i = LBound(noms) To UBound(noms)
        If Not FeuilleExiste(CStr(noms(i))) Then
            Set f = ThisWorkbook.Worksheets.Add( _
                After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
            f.Name = CStr(noms(i))
        End If
    Next i

    ' Remise dans l'ordre impose
    Set fPrec = Nothing
    For i = LBound(noms) To UBound(noms)
        Set f = ThisWorkbook.Worksheets(CStr(noms(i)))
        If fPrec Is Nothing Then
            f.Move Before:=ThisWorkbook.Worksheets(1)
        Else
            f.Move After:=fPrec
        End If
        Set fPrec = f
    Next i
End Sub

' =============================================================================
' TABLEAUX STRUCTURES
' =============================================================================
' Definitions : NomFeuille | NomTable | En-tetes separes par ";"
' La premiere colonne est toujours "ID" (cle primaire numerique unique).
Private Function DefinitionsTables() As Variant
    DefinitionsTables = Array( _
        Array("PRODUITS", "tProduits", _
            "ID;CodeProduit;Designation;Categorie;Unite;PrixAchat;PrixVente;SeuilAlerte;Actif;DateCreation;DateModification"), _
        Array("CLIENTS", "tClients", _
            "ID;CodeClient;Nom;Telephone;Adresse;Email;Actif;DateCreation;DateModification"), _
        Array("FOURNISSEURS", "tFournisseurs", _
            "ID;CodeFournisseur;Nom;Telephone;Adresse;Email;Actif;DateCreation;DateModification"), _
        Array("ACHATS", "tAchats", _
            "ID;NumeroAchat;DateAchat;CodeFournisseur;MontantTotal;MontantPaye;MontantRestant;Statut;Observations;CodeUtilisateur"), _
        Array("DETAILS_ACHATS", "tDetailsAchats", _
            "ID;NumeroAchat;CodeProduit;Designation;Quantite;PrixUnitaire;MontantTotal"), _
        Array("VENTES", "tVentes", _
            "ID;NumeroVente;DateVente;CodeClient;MontantBrut;Remise;MontantTotal;MontantPaye;MontantRestant;ModePaiement;Statut;CodeUtilisateur"), _
        Array("DETAILS_VENTES", "tDetailsVentes", _
            "ID;NumeroVente;CodeProduit;Designation;Quantite;PrixUnitaire;Remise;MontantTotal;CoutAchatUnitaire;Benefice"), _
        Array("STOCKS", "tStocks", _
            "ID;CodeProduit;QuantiteDisponible;DerniereMAJ"), _
        Array("MOUVEMENTS_STOCK", "tMouvementsStock", _
            "ID;DateMouvement;TypeMouvement;CodeProduit;Quantite;StockAvant;StockApres;Origine;Reference;Observations;CodeUtilisateur"), _
        Array("INVENTAIRES", "tInventaires", _
            "ID;NumeroInventaire;DateInventaire;Statut;NombreLignes;NombreComptes;NombreEcarts;ValeurEcarts;Observations;SaisiPar;ValidePar;DateValidation;DateCreation;DateModification"), _
        Array("DETAILS_INVENTAIRES", "tInventaireLignes", _
            "ID;NumeroInventaire;CodeProduit;Designation;StockTheorique;StockCompte;Ecart;PrixAchat;ValeurEcart"), _
        Array("CAISSE", "tCaisse", _
            "ID;DateOperation;TypeOperation;Categorie;ModePaiement;Reference;Montant;Description;CodeUtilisateur"), _
        Array("DEPENSES", "tDepenses", _
            "ID;DateDepense;Categorie;Description;Montant;ModePaiement;ReferenceCaisse;CodeUtilisateur"), _
        Array("PAIEMENTS", "tPaiements", _
            "ID;DatePaiement;TypePaiement;CodeTiers;Reference;Montant;ModePaiement;Observations;CodeUtilisateur"), _
        Array("UTILISATEURS", "tUtilisateurs", _
            "ID;NomUtilisateur;MotDePasse;Role;Actif;DateCreation;DerniereConnexion"), _
        Array("PARAMETRES", "tParametres", _
            "Cle;Valeur;Description"), _
        Array("JOURNAL_ACTIVITES", "tJournal", _
            "ID;DateHeure;CodeUtilisateur;Module;Action;Details"))
End Function

Private Sub CreationTables()
    Dim defs As Variant, entetes As Variant
    Dim i As Long, j As Long, nCols As Long, nLignes As Long
    Dim f As Worksheet, lo As ListObject

    defs = DefinitionsTables()

    For i = LBound(defs) To UBound(defs)
        Set f = ThisWorkbook.Worksheets(CStr(defs(i)(0)))
        entetes = Split(CStr(defs(i)(2)), ";")
        nCols = UBound(entetes) - LBound(entetes) + 1

        Set lo = Nothing
        On Error Resume Next
        Set lo = f.ListObjects(CStr(defs(i)(1)))
        On Error GoTo 0

        If lo Is Nothing Then
            If f.ListObjects.Count > 0 Then
                ' Un ancien tableau existe sous un autre nom : on le reprend
                Set lo = f.ListObjects(1)
                lo.Name = CStr(defs(i)(1))
            Else
                Set lo = f.ListObjects.Add(xlSrcRange, _
                    f.Range("A1").Resize(1, nCols), , xlYes)
                lo.Name = CStr(defs(i)(1))
            End If
        End If

        ' Forcer les en-tetes exacts
        For j = LBound(entetes) To UBound(entetes)
            lo.HeaderRowRange.Cells(1, j - LBound(entetes) + 1).Value = CStr(entetes(j))
        Next j

        ' Aligner la largeur du tableau sur les en-tetes (sans perdre les donnees)
        nLignes = 1
        If Not lo.DataBodyRange Is Nothing Then
            If lo.DataBodyRange.Rows.Count > nLignes Then
                nLignes = lo.DataBodyRange.Rows.Count
            End If
        End If
        lo.Resize f.Range("A1").Resize(nLignes, nCols)

        ' Mise en forme
        With lo.HeaderRowRange
            .Font.Bold = True
            .Font.Color = RGB(255, 255, 255)
            .Interior.Color = RGB(31, 78, 120)
        End With
        lo.TableStyle = "TableStyleLight9"
        f.Columns.AutoFit

        On Error Resume Next
        f.Activate
        ActiveWindow.FreezePanes = False
        f.Range("A2").Select
        ActiveWindow.FreezePanes = True
        On Error GoTo 0
    Next i

    ThisWorkbook.Worksheets("ACCUEIL").Activate
End Sub

' =============================================================================
' DONNEES DE BASE
' =============================================================================
Private Sub InitialiserParametres()
    Dim lo As ListObject
    Dim defauts As Variant, i As Long

    Set lo = ObtenirTable("tParametres")

    defauts = Array( _
        Array("NomEntreprise", "MON ENTREPRISE", "Nom affiche sur les factures"), _
        Array("AdresseEntreprise", "", "Adresse de l'entreprise"), _
        Array("TelephoneEntreprise", "", "Telephone de l'entreprise"), _
        Array("EmailEntreprise", "", "Email de l'entreprise"), _
        Array("Devise", "FCFA", "Devise utilisee dans tout le logiciel"), _
        Array("PiedFacture", "Merci de votre confiance", "Mention au bas des factures"), _
        Array("InfosFactures", "Facture generate - Reglement a la commande", _
            "Informations legales affichees sur les factures"), _
        Array("CheminSauvegarde", ThisWorkbook.Path & Application.PathSeparator & "Sauvegardes", _
            "Dossier de sauvegarde automatique"), _
        Array("FrequenceSauvegardeMin", "30", "Frequence de sauvegarde automatique en minutes"), _
        Array("DerniereSauvegarde", "", "Date de la derniere sauvegarde effectuee"))

    For i = LBound(defauts) To UBound(defauts)
        If IndiceParam(CStr(defauts(i)(0))) = 0 Then
            With lo.ListRows.Add
                .Range(1, NumeroColonne(lo, "Cle")).Value = CStr(defauts(i)(0))
                .Range(1, NumeroColonne(lo, "Valeur")).Value = CStr(defauts(i)(1))
                .Range(1, NumeroColonne(lo, "Description")).Value = CStr(defauts(i)(2))
            End With
        End If
    Next i
End Sub

Private Sub CreerAdministrateurParDefaut()
    Dim lo As ListObject

    Set lo = ObtenirTable("tUtilisateurs")
    If lo.ListRows.Count > 0 Then Exit Sub

    With lo.ListRows.Add
        .Range(1, NumeroColonne(lo, "ID")).Value = ProchainID("tUtilisateurs")
        .Range(1, NumeroColonne(lo, "NomUtilisateur")).Value = "admin"
        .Range(1, NumeroColonne(lo, "MotDePasse")).Value = HacherTexte("admin123")
        .Range(1, NumeroColonne(lo, "Role")).Value = "ADMINISTRATEUR"
        .Range(1, NumeroColonne(lo, "Actif")).Value = True
        .Range(1, NumeroColonne(lo, "DateCreation")).Value = Now
    End With
End Sub

' =============================================================================
' MISE EN FORME ET SECURITE
' =============================================================================
Private Sub MettreEnFormeAccueil()
    Dim f As Worksheet

    Set f = ThisWorkbook.Worksheets("ACCUEIL")
    f.Cells.Clear

    With f.Range("A1:H5")
        .Merge
        .Value = "LOGICIEL DE GESTION COMMERCIALE"
        .Font.Name = "Segoe UI"
        .Font.Size = 26
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Interior.Color = RGB(31, 78, 120)
    End With

    With f.Range("A7:H8")
        .Merge
        .Value = "Application developpee sous Microsoft Excel / VBA - " & _
                 "Achats, Ventes, Stocks, Caisse, Depenses, Rapports."
        .Font.Name = "Segoe UI"
        .Font.Size = 12
        .Font.Color = RGB(31, 78, 120)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Interior.Color = RGB(221, 235, 247)
    End With

    With f.Range("A10:H11")
        .Merge
        .Value = "L'ecran de connexion et le menu principal seront installes a l'Etape 2 " & _
                 "(modSecurite + frmConnexion + frmMenuPrincipal)."
        .Font.Name = "Segoe UI"
        .Font.Size = 10
        .Font.Italic = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With

    f.Range("A:H").ColumnWidth = 14
    f.Activate
    f.Range("A1").Select
End Sub

Private Sub MasquerFeuillesTechniques()
    Dim noms As Variant, i As Long

    If MODE_DEVELOPPEMENT Then Exit Sub

    noms = NomsFeuilles()
    For i = LBound(noms) To UBound(noms)
        Select Case CStr(noms(i))
            Case "ACCUEIL", "DASHBOARD"
                ThisWorkbook.Worksheets(CStr(noms(i))).Visible = xlSheetVisible
            Case Else
                ThisWorkbook.Worksheets(CStr(noms(i))).Visible = xlSheetHidden
        End Select
    Next i
End Sub

Private Sub ProtegerFeuillesDonnees()
    Dim noms As Variant, i As Long, f As Worksheet

    If MODE_DEVELOPPEMENT Then Exit Sub

    noms = NomsFeuilles()
    For i = LBound(noms) To UBound(noms)
        Set f = ThisWorkbook.Worksheets(CStr(noms(i)))
        ProtegerFeuille f
    Next i
End Sub
