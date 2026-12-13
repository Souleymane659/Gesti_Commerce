Attribute VB_Name = "modStocks"
Option Explicit

' =============================================================================
' MODSTOCKS - Etape 3 : mouvements de stock, alertes, historisation
' -----------------------------------------------------------------------------
' Toute variation de quantite passe obligatoirement par ce module :
'   - tStocks porte la quantite disponible (source de verite)
'   - tMouvementsStock historise chaque mouvement (avant / apres) - regle 7
' Les ventes/achats (etapes 5-6) appelleront SortirStock / EntrerStock ; la
' regle 10 (blocage des ventes superieures au stock) est appliquee ici.
' =============================================================================

' Types de mouvement : ENTREE, SORTIE, AJUSTEMENT, RETOUR_CLIENT
' Origines : STOCK_INITIAL, ACHAT, VENTE, ANNULATION_VENTE, RETOUR_CLIENT,
'            ENTREE_MANUELLE, SORTIE_MANUELLE, AJUSTEMENT

Private mDernierMessage As String

Public Property Get DernierMessage() As String
    DernierMessage = mDernierMessage
End Property

' =============================================================================
' LECTURE
' =============================================================================
Public Function QuantiteDisponible(ByVal codeProduit As String) As Double
    Dim lo As ListObject, lr As ListRow

    Set lr = LigneParValeur("tStocks", "CodeProduit", codeProduit)
    If lr Is Nothing Then Exit Function

    Set lo = lr.Range.ListObject
    If IsNumeric(LireValeur(lo, lr.Index, "QuantiteDisponible")) Then
        QuantiteDisponible = CDbl(LireValeur(lo, lr.Index, "QuantiteDisponible"))
    End If
End Function

Public Function EtatStock(ByVal dispo As Double, ByVal seuil As Double) As String
    If dispo <= 0 Then
        EtatStock = "RUPTURE"
    ElseIf seuil > 0 And dispo <= seuil Then
        EtatStock = "SEUIL"
    Else
        EtatStock = "OK"
    End If
End Function

' =============================================================================
' MOUVEMENTS
' =============================================================================
Public Function EntrerStock(ByVal codeProduit As String, ByVal quantite As Double, _
    ByVal origine As String, ByVal reference As String, _
    Optional ByVal observations As String = "", _
    Optional ByVal typeMouvement As String = "ENTREE") As Boolean

    Dim stockAvant As Double, stockApres As Double

    mDernierMessage = ""

    If Not QuantiteValide(quantite) Then
        mDernierMessage = "Quantite invalide : " & quantite
        Exit Function
    End If

    stockAvant = QuantiteDisponible(codeProduit)
    stockApres = stockAvant + quantite

    EcrireStock codeProduit, stockApres
    HistoriserMouvement typeMouvement, codeProduit, quantite, stockAvant, _
        stockApres, origine, reference, observations

    EntrerStock = True
End Function

' Retour client : reintegration en stock (regle 3 appliquee aussi aux
' annulations de ventes, qui utiliseront cette voie a l'Etape 6).
Public Function RetourClientStock(ByVal codeProduit As String, ByVal quantite As Double, _
    ByVal reference As String, Optional ByVal observations As String = "") As Boolean

    RetourClientStock = EntrerStock(codeProduit, quantite, "RETOUR_CLIENT", _
        reference, observations, "RETOUR_CLIENT")
End Function

' Refuse toute sortie superieure au stock disponible (regle de gestion 10).
Public Function SortirStock(ByVal codeProduit As String, ByVal quantite As Double, _
    ByVal origine As String, ByVal reference As String, _
    Optional ByVal observations As String = "") As Boolean

    Dim stockAvant As Double, stockApres As Double

    mDernierMessage = ""

    If Not QuantiteValide(quantite) Then
        mDernierMessage = "Quantite invalide : " & quantite
        Exit Function
    End If

    stockAvant = QuantiteDisponible(codeProduit)
    If quantite > stockAvant Then
        mDernierMessage = "Stock insuffisant pour " & codeProduit & _
            " : disponible = " & stockAvant & ", demande = " & quantite & "."
        Journaliser "STOCKS", "SORTIE_REFUSEE", mDernierMessage
        Exit Function
    End If

    stockApres = stockAvant - quantite
    EcrireStock codeProduit, stockApres
    HistoriserMouvement "SORTIE", codeProduit, quantite, stockAvant, _
        stockApres, origine, reference, observations

    SortirStock = True
End Function

' Ajustement d'inventaire : on impose la quantite reelle comptee.
' L'ecart est historise (negatif ou positif) avec un motif obligatoire.
Public Function AjusterStock(ByVal codeProduit As String, _
    ByVal nouvelleQuantite As Double, ByVal motif As String) As Boolean

    Dim stockAvant As Double, ecart As Double

    mDernierMessage = ""

    If nouvelleQuantite < 0 Then
        mDernierMessage = "La quantite ajustee ne peut pas etre negative."
        Exit Function
    End If

    If Not TexteValide(motif) Then
        mDernierMessage = "Un motif est obligatoire pour un ajustement."
        Exit Function
    End If

    stockAvant = QuantiteDisponible(codeProduit)
    ecart = nouvelleQuantite - stockAvant

    If ecart = 0 Then
        mDernierMessage = "Aucune difference avec le stock actuel."
        Exit Function
    End If

    EcrireStock codeProduit, nouvelleQuantite
    HistoriserMouvement "AJUSTEMENT", codeProduit, ecart, stockAvant, _
        nouvelleQuantite, "AJUSTEMENT", "", motif

    AjusterStock = True
End Function

' =============================================================================
' ALERTES
' =============================================================================
Public Function CompterAlertes() As Long
    Dim lo As ListObject, i As Long
    Dim dispo As Double, seuil As Double, code As String

    Set lo = ObtenirTable("tProduits")
    If lo.DataBodyRange Is Nothing Then Exit Function

    For i = 1 To lo.DataBodyRange.Rows.Count
        If CBool(LireValeur(lo, i, "Actif")) Then
            code = CStr(LireValeur(lo, i, "CodeProduit"))
            dispo = QuantiteDisponible(code)
            seuil = 0
            If IsNumeric(LireValeur(lo, i, "SeuilAlerte")) Then
                seuil = CDbl(LireValeur(lo, i, "SeuilAlerte"))
            End If
            If EtatStock(dispo, seuil) <> "OK" Then CompterAlertes = CompterAlertes + 1
        End If
    Next i
End Function

Public Function CompterRuptures() As Long
    Dim lo As ListObject, i As Long

    Set lo = ObtenirTable("tProduits")
    If lo.DataBodyRange Is Nothing Then Exit Function

    For i = 1 To lo.DataBodyRange.Rows.Count
        If CBool(LireValeur(lo, i, "Actif")) Then
            If QuantiteDisponible(CStr(LireValeur(lo, i, "CodeProduit"))) <= 0 Then
                CompterRuptures = CompterRuptures + 1
            End If
        End If
    Next i
End Function

' Liste d'affichage : Code, Designation, Disponible, Seuil, Etat
' Renvoie Empty s'il n'y a aucun produit actif.
Public Function ListerStock() As Variant
    Dim lo As ListObject
    Dim i As Long, n As Long
    Dim code As String, dispo As Double, seuil As Double
    Dim donnees() As Variant

    Set lo = ObtenirTable("tProduits")
    n = 0

    If Not lo.DataBodyRange Is Nothing Then
        For i = 1 To lo.DataBodyRange.Rows.Count
            If CBool(LireValeur(lo, i, "Actif")) Then n = n + 1
        Next i
    End If

    If n = 0 Then
        ListerStock = Empty
        Exit Function
    End If

    ReDim donnees(1 To n, 1 To 5)
    n = 0
    For i = 1 To lo.DataBodyRange.Rows.Count
        If CBool(LireValeur(lo, i, "Actif")) Then
            code = CStr(LireValeur(lo, i, "CodeProduit"))
            dispo = QuantiteDisponible(code)
            seuil = 0
            If IsNumeric(LireValeur(lo, i, "SeuilAlerte")) Then
                seuil = CDbl(LireValeur(lo, i, "SeuilAlerte"))
            End If
            n = n + 1
            donnees(n, 1) = code
            donnees(n, 2) = CStr(LireValeur(lo, i, "Designation"))
            donnees(n, 3) = dispo
            donnees(n, 4) = seuil
            donnees(n, 5) = EtatStock(dispo, seuil)
        End If
    Next i

    ListerStock = donnees
End Function

' Derniers mouvements d'un produit, du plus recent au plus ancien.
' Colonnes : Date, Type, Quantite, Avant, Apres, Origine, Reference.
' Renvoie Empty si aucun mouvement.
Public Function ListerMouvementsProduit(ByVal codeProduit As String, _
    Optional ByVal maxLignes As Long = 15) As Variant

    Dim lo As ListObject
    Dim i As Long, n As Long, total As Long, k As Long
    Dim donnees() As Variant

    Set lo = ObtenirTable("tMouvementsStock")
    If lo.DataBodyRange Is Nothing Then
        ListerMouvementsProduit = Empty
        Exit Function
    End If

    total = lo.DataBodyRange.Rows.Count
    n = 0
    For i = 1 To total
        If StrComp(CStr(LireValeur(lo, i, "CodeProduit")), codeProduit, _
            vbTextCompare) = 0 Then n = n + 1
    Next i

    If n = 0 Then
        ListerMouvementsProduit = Empty
        Exit Function
    End If
    If n > maxLignes Then n = maxLignes

    ReDim donnees(1 To n, 1 To 7)
    k = 0
    For i = total To 1 Step -1
        If StrComp(CStr(LireValeur(lo, i, "CodeProduit")), codeProduit, _
            vbTextCompare) = 0 Then
            k = k + 1
            donnees(k, 1) = Format$(LireValeur(lo, i, "DateMouvement"), "dd/mm/yyyy hh:mm")
            donnees(k, 2) = CStr(LireValeur(lo, i, "TypeMouvement"))
            donnees(k, 3) = LireValeur(lo, i, "Quantite")
            donnees(k, 4) = LireValeur(lo, i, "StockAvant")
            donnees(k, 5) = LireValeur(lo, i, "StockApres")
            donnees(k, 6) = CStr(LireValeur(lo, i, "Origine"))
            donnees(k, 7) = CStr(LireValeur(lo, i, "Reference"))
            If k >= n Then Exit For
        End If
    Next i

    ListerMouvementsProduit = donnees
End Function

' =============================================================================
' ECRITURE INTERNE
' =============================================================================
Private Sub EcrireStock(ByVal codeProduit As String, ByVal nouvelleQuantite As Double)
    Dim lr As ListRow

    Set lr = LigneParValeur("tStocks", "CodeProduit", codeProduit)
    If lr Is Nothing Then
        AjouterEntree "tStocks", Array( _
            Array("CodeProduit", codeProduit), _
            Array("QuantiteDisponible", nouvelleQuantite), _
            Array("DerniereMAJ", Now))
    Else
        MettreAJourEntree lr, Array( _
            Array("QuantiteDisponible", nouvelleQuantite), _
            Array("DerniereMAJ", Now))
    End If
End Sub

Private Sub HistoriserMouvement(ByVal typeMouvement As String, _
    ByVal codeProduit As String, ByVal quantite As Double, _
    ByVal stockAvant As Double, ByVal stockApres As Double, _
    ByVal origine As String, ByVal reference As String, ByVal observations As String)

    AjouterEntree "tMouvementsStock", Array( _
        Array("DateMouvement", Now), _
        Array("TypeMouvement", typeMouvement), _
        Array("CodeProduit", codeProduit), _
        Array("Quantite", quantite), _
        Array("StockAvant", stockAvant), _
        Array("StockApres", stockApres), _
        Array("Origine", origine), _
        Array("Reference", reference), _
        Array("Observations", observations))
End Sub
