Attribute VB_Name = "modInventaire"
Option Explicit

' =============================================================================
' MODINVENTAIRE - Etape 10 : inventaire physique du stock
' -----------------------------------------------------------------------------
' Principe :
'   1. DemarrerInventaire  : fige le stock theorique de tous les produits actifs
'                            (une seule inventaire EN_COURS a la fois).
'   2. CompterProduit      : saisit la quantite reellement comptee, produit par
'                            produit (les lignes non comptees sont ignorees).
'   3. ValiderInventaire   : ajuste le stock reel a la quantite comptee via
'                            modStocks.AjusterStock (chaque ecart est historise
'                            dans tMouvementsStock - regle 7), calcule les ecarts
'                            valorises au prix d'achat et clot l'inventaire.
'   4. AnnulerInventaire   : possible uniquement avant validation.
' Un inventaire VALIDE ne peut pas etre annule : le stock a deja ete
' regularise ; une correction se fait par un nouvel inventaire ou un ajustement.
' =============================================================================

' Statuts d'un inventaire : EN_COURS, VALIDEE, ANNULEE

Private mDernierMessage As String

Public Property Get DernierMessage() As String
    DernierMessage = mDernierMessage
End Property

' =============================================================================
' CYCLE DE VIE
' =============================================================================
' Demarre un nouvel inventaire : cree l'en-tete + une ligne par produit actif
' avec le stock theorique fige. Renvoie le numero (INV-aaaa-0001), "" si echec.
Public Function DemarrerInventaire(Optional ByVal observations As String = "") As String
    Dim loDet As ListObject, loProd As ListObject
    Dim lr As ListRow
    Dim numero As String
    Dim i As Long, nbLignes As Long

    mDernierMessage = ""

    If Not EstConnecte Then
        mDernierMessage = "Aucune session ouverte."
        Exit Function
    End If

    If Len(InventaireEnCours()) > 0 Then
        mDernierMessage = "Un inventaire est deja en cours (" & InventaireEnCours() & _
            "). Terminez-le ou annulez-le avant d'en demarrer un nouveau."
        Exit Function
    End If

    Set loProd = ObtenirTable("tProduits")
    If loProd.DataBodyRange Is Nothing Then
        mDernierMessage = "Aucun produit enregistre : creez d'abord vos produits."
        Exit Function
    End If

    numero = GenererNumeroDocument("INV", "tInventaires", "NumeroInventaire")

    Set lr = AjouterEntree("tInventaires", Array( _
        Array("NumeroInventaire", numero), _
        Array("DateInventaire", Now), _
        Array("Statut", "EN_COURS"), _
        Array("NombreLignes", 0), _
        Array("NombreComptes", 0), _
        Array("NombreEcarts", 0), _
        Array("ValeurEcarts", 0), _
        Array("Observations", Trim$(observations)), _
        Array("SaisiPar", UtilisateurCourant)))

    ' Ligne figee pour chaque produit actif
    Set loDet = ObtenirTable("tInventaireLignes")
    nbLignes = 0
    For i = 1 To loProd.DataBodyRange.Rows.Count
        If CBool(LireValeur(loProd, i, "Actif")) Then
            nbLignes = nbLignes + 1
            AjouterEntree "tInventaireLignes", Array( _
                Array("NumeroInventaire", numero), _
                Array("CodeProduit", CStr(LireValeur(loProd, i, "CodeProduit"))), _
                Array("Designation", CStr(LireValeur(loProd, i, "Designation"))), _
                Array("StockTheorique", QuantiteDisponible(CStr(LireValeur(loProd, i, "CodeProduit")))), _
                Array("StockCompte", Empty), _
                Array("Ecart", 0), _
                Array("PrixAchat", LireValeur(loProd, i, "PrixAchat")), _
                Array("ValeurEcart", 0))
        End If
    Next i

    MettreAJourEntree lr, Array(Array("NombreLignes", nbLignes))

    Journaliser "INVENTAIRE", "INVENTAIRE_DEMARRE", numero & " - " & nbLignes & " produits"
    DemarrerInventaire = numero
End Function

' Enregistre la quantite comptee d'un produit pour l'inventaire en cours.
Public Function CompterProduit(ByVal numeroInventaire As String, _
    ByVal codeProduit As String, ByVal quantiteComptee As Double) As Boolean

    Dim lr As ListRow

    mDernierMessage = ""

    If Not InventaireOuvert(numeroInventaire) Then Exit Function

    If quantiteComptee < 0 Then
        mDernierMessage = "La quantite comptee ne peut pas etre negative."
        Exit Function
    End If

    Set lr = LigneInventaire(numeroInventaire, codeProduit)
    If lr Is Nothing Then
        mDernierMessage = "Le produit " & codeProduit & " ne fait pas partie de " & _
            "l'inventaire " & numeroInventaire & "."
        Exit Function
    End If

    MettreAJourEntree lr, Array(Array("StockCompte", quantiteComptee))

    Journaliser "INVENTAIRE", "COMPTE_ENREGISTRE", _
        numeroInventaire & " - " & codeProduit & " = " & quantiteComptee
    CompterProduit = True
End Function

' Valide l'inventaire : ajuste le stock a la quantite comptee (ecarts
' historises dans tMouvementsStock), valorise les ecarts au prix d'achat
' et clot l'inventaire.
Public Function ValiderInventaire(ByVal numeroInventaire As String) As Boolean
    Dim loDet As ListObject
    Dim lrInv As ListRow
    Dim i As Long
    Dim numero As String, code As String
    Dim compte As Double, stockActuel As Double, ecart As Double
    Dim prixAchat As Double
    Dim nbComptes As Long, nbEcarts As Long
    Dim valeurEcarts As Double

    mDernierMessage = ""

    If Not InventaireOuvert(numeroInventaire) Then Exit Function
    numero = UCase$(Trim$(numeroInventaire))

    nbComptes = 0: nbEcarts = 0: valeurEcarts = 0

    Set loDet = ObtenirTable("tInventaireLignes")
    If Not loDet.DataBodyRange Is Nothing Then
        For i = 1 To loDet.DataBodyRange.Rows.Count
            If CStr(LireValeur(loDet, i, "NumeroInventaire")) = numero Then

                ' Ligne non comptee : ignoree
                If IsNumeric(LireValeur(loDet, i, "StockCompte")) Then
                    code = CStr(LireValeur(loDet, i, "CodeProduit"))
                    compte = CDbl(LireValeur(loDet, i, "StockCompte"))
                    stockActuel = QuantiteDisponible(code)
                    ecart = compte - stockActuel
                    prixAchat = 0
                    If IsNumeric(LireValeur(loDet, i, "PrixAchat")) Then
                        prixAchat = CDbl(LireValeur(loDet, i, "PrixAchat"))
                    End If

                    nbComptes = nbComptes + 1

                    ' Regularisation du stock reel vers la quantite comptee
                    If ecart <> 0 Then
                        If Not modStocks.AjusterStock(code, compte, _
                            "Inventaire " & numero) Then
                            mDernierMessage = "Echec de l'ajustement du produit " & _
                                code & " : " & modStocks.DernierMessage
                            Journaliser "INVENTAIRE", "VALIDATION_INCOMPLETE", _
                                numero & " - " & code
                            Exit Function
                        End If
                        nbEcarts = nbEcarts + 1
                        valeurEcarts = valeurEcarts + (compte - stockActuel) * prixAchat
                    End If

                    ' Ecart calcule par rapport au stock theorique fige
                    MettreAJourEntree loDet.ListRows(i), Array( _
                        Array("Ecart", compte - CDbl(LireValeur(loDet, i, "StockTheorique"))), _
                        Array("ValeurEcart", (compte - stockActuel) * prixAchat))
                End If
            End If
        Next i
    End If

    If nbComptes = 0 Then
        mDernierMessage = "Aucune quantite comptee : saisissez au moins un produit avant de valider."
        Exit Function
    End If

    Set lrInv = LigneParValeur("tInventaires", "NumeroInventaire", numero)
    MettreAJourEntree lrInv, Array( _
        Array("Statut", "VALIDEE"), _
        Array("NombreComptes", nbComptes), _
        Array("NombreEcarts", nbEcarts), _
        Array("ValeurEcarts", valeurEcarts), _
        Array("ValidePar", UtilisateurCourant), _
        Array("DateValidation", Now))

    Journaliser "INVENTAIRE", "INVENTAIRE_VALIDE", _
        numero & " - " & nbComptes & " comptes, " & nbEcarts & " ecarts, valeur " & _
        Format$(valeurEcarts, "#,##0") & " " & DeviseCourante()

    ValiderInventaire = True
    mDernierMessage = "Inventaire " & numero & " valide : " & nbEcarts & _
        " ecart(s) regularise(s)."
End Function

' Annule un inventaire non encore valide.
Public Function AnnulerInventaire(ByVal numeroInventaire As String) As Boolean
    Dim lr As ListRow, lo As ListObject

    mDernierMessage = ""

    Set lr = LigneParValeur("tInventaires", "NumeroInventaire", _
        UCase$(Trim$(numeroInventaire)))
    If lr Is Nothing Then
        mDernierMessage = "Inventaire introuvable : " & numeroInventaire
        Exit Function
    End If

    Set lo = lr.Range.ListObject
    If CStr(LireValeur(lo, lr.Index, "Statut")) <> "EN_COURS" Then
        mDernierMessage = "Seul un inventaire EN_COURS peut etre annule. " & _
            "Un inventaire valide a deja regularise le stock."
        Exit Function
    End If

    MettreAJourEntree lr, Array(Array("Statut", "ANNULEE"))

    Journaliser "INVENTAIRE", "INVENTAIRE_ANNULE", UCase$(Trim$(numeroInventaire))
    AnnulerInventaire = True
End Function

' =============================================================================
' CONSULTATION
' =============================================================================
' Numero de l'inventaire EN_COURS, "" si aucun.
Public Function InventaireEnCours() As String
    Dim lo As ListObject, i As Long

    Set lo = ObtenirTable("tInventaires")
    If lo.DataBodyRange Is Nothing Then Exit Function

    For i = 1 To lo.DataBodyRange.Rows.Count
        If CStr(LireValeur(lo, i, "Statut")) = "EN_COURS" Then
            InventaireEnCours = CStr(LireValeur(lo, i, "NumeroInventaire"))
            Exit Function
        End If
    Next i
End Function

' Historique des inventaires, du plus recent au plus ancien.
' Colonnes : Numero, Date, Statut, Lignes, Comptes, Ecarts, ValeurEcarts, ValidePar.
' Renvoie Empty si aucun inventaire.
Public Function ListerInventaires(Optional ByVal maxLignes As Long = 30) As Variant
    Dim lo As ListObject
    Dim i As Long, n As Long, total As Long, debut As Long
    Dim donnees() As Variant

    Set lo = ObtenirTable("tInventaires")
    If lo.DataBodyRange Is Nothing Then Exit Function

    total = lo.DataBodyRange.Rows.Count
    If total = 0 Then Exit Function

    debut = 1
    If total > maxLignes Then debut = total - maxLignes + 1

    ReDim donnees(1 To total - debut + 1, 1 To 8)
    For i = total To debut Step -1
        n = n + 1
        donnees(n, 1) = CStr(LireValeur(lo, i, "NumeroInventaire"))
        donnees(n, 2) = LireValeur(lo, i, "DateInventaire")
        donnees(n, 3) = CStr(LireValeur(lo, i, "Statut"))
        donnees(n, 4) = LireValeur(lo, i, "NombreLignes")
        donnees(n, 5) = LireValeur(lo, i, "NombreComptes")
        donnees(n, 6) = LireValeur(lo, i, "NombreEcarts")
        donnees(n, 7) = LireValeur(lo, i, "ValeurEcarts")
        donnees(n, 8) = CStr(LireValeur(lo, i, "ValidePar"))
    Next i

    ListerInventaires = donnees
End Function

' Lignes d'un inventaire. Colonnes : Code, Designation, Theorique, Compte,
' Ecart, ValeurEcart. Renvoie Empty si aucune ligne.
Public Function LignesInventaire(ByVal numeroInventaire As String) As Variant
    Dim lo As ListObject
    Dim i As Long, n As Long
    Dim numero As String
    Dim donnees() As Variant
    Dim compte As Variant

    numero = UCase$(Trim$(numeroInventaire))
    Set lo = ObtenirTable("tInventaireLignes")
    If lo.DataBodyRange Is Nothing Then Exit Function

    n = 0
    For i = 1 To lo.DataBodyRange.Rows.Count
        If CStr(LireValeur(lo, i, "NumeroInventaire")) = numero Then n = n + 1
    Next i
    If n = 0 Then Exit Function

    ReDim donnees(1 To n, 1 To 6)
    n = 0
    For i = 1 To lo.DataBodyRange.Rows.Count
        If CStr(LireValeur(lo, i, "NumeroInventaire")) = numero Then
            n = n + 1
            donnees(n, 1) = CStr(LireValeur(lo, i, "CodeProduit"))
            donnees(n, 2) = CStr(LireValeur(lo, i, "Designation"))
            donnees(n, 3) = LireValeur(lo, i, "StockTheorique")
            compte = LireValeur(lo, i, "StockCompte")
            If IsNumeric(compte) Then
                donnees(n, 4) = CDbl(compte)
            Else
                donnees(n, 4) = ""
            End If
            donnees(n, 5) = LireValeur(lo, i, "Ecart")
            donnees(n, 6) = LireValeur(lo, i, "ValeurEcart")
        End If
    Next i

    LignesInventaire = donnees
End Function

' Progression du comptage : comptes / total.
Public Sub ProgressionInventaire(ByVal numeroInventaire As String, _
    ByRef comptes As Long, ByRef total As Long)

    Dim lo As ListObject, i As Long
    Dim numero As String

    comptes = 0: total = 0
    numero = UCase$(Trim$(numeroInventaire))

    Set lo = ObtenirTable("tInventaireLignes")
    If lo.DataBodyRange Is Nothing Then Exit Sub

    For i = 1 To lo.DataBodyRange.Rows.Count
        If CStr(LireValeur(lo, i, "NumeroInventaire")) = numero Then
            total = total + 1
            If IsNumeric(LireValeur(lo, i, "StockCompte")) Then comptes = comptes + 1
        End If
    Next i
End Sub

' =============================================================================
' PRIVE
' =============================================================================
Private Function InventaireOuvert(ByVal numeroInventaire As String) As Boolean
    Dim lr As ListRow, lo As ListObject

    If Not EstConnecte Then
        mDernierMessage = "Aucune session ouverte."
        Exit Function
    End If

    Set lr = LigneParValeur("tInventaires", "NumeroInventaire", _
        UCase$(Trim$(numeroInventaire)))
    If lr Is Nothing Then
        mDernierMessage = "Inventaire introuvable : " & numeroInventaire
        Exit Function
    End If

    Set lo = lr.Range.ListObject
    If CStr(LireValeur(lo, lr.Index, "Statut")) <> "EN_COURS" Then
        mDernierMessage = "L'inventaire " & numeroInventaire & _
            " n'est plus en cours (statut : " & LireValeur(lo, lr.Index, "Statut") & ")."
        Exit Function
    End If

    InventaireOuvert = True
End Function

' Ligne de comptage d'un produit pour un inventaire donne.
Private Function LigneInventaire(ByVal numeroInventaire As String, _
    ByVal codeProduit As String) As ListRow

    Dim lo As ListObject, i As Long
    Dim numero As String

    numero = UCase$(Trim$(numeroInventaire))
    Set lo = ObtenirTable("tInventaireLignes")
    If lo.DataBodyRange Is Nothing Then Exit Function

    For i = 1 To lo.DataBodyRange.Rows.Count
        If CStr(LireValeur(lo, i, "NumeroInventaire")) = numero And _
            StrComp(CStr(LireValeur(lo, i, "CodeProduit")), Trim$(codeProduit), _
            vbTextCompare) = 0 Then
            Set LigneInventaire = lo.ListRows(i)
            Exit Function
        End If
    Next i
End Function
