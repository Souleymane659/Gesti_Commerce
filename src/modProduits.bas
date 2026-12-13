Attribute VB_Name = "modProduits"
Option Explicit

' =============================================================================
' MODPRODUITS - Etape 3 : gestion du catalogue produits
' -----------------------------------------------------------------------------
' - Codes produits uniques generes (PRD0001...)
' - Controles anti-doublons sur la designation des produits actifs
' - Le stock initial est enregistre via modStocks (mouvement STOCK_INITIAL)
' - Desactivation (jamais de suppression) : refusee s'il reste du stock
' =============================================================================

Private mDernierMessage As String

Public Property Get DernierMessage() As String
    DernierMessage = mDernierMessage
End Property

' =============================================================================
' LECTURE
' =============================================================================
Public Function LigneProduit(ByVal codeProduit As String) As ListRow
    Set LigneProduit = LigneParValeur("tProduits", "CodeProduit", codeProduit)
End Function

Public Function ProduitExiste(ByVal codeProduit As String) As Boolean
    ProduitExiste = Not LigneProduit(codeProduit) Is Nothing
End Function

' =============================================================================
' VALIDATIONS
' =============================================================================
Private Function ValiderSaisie(ByVal designation As String, ByVal prixAchat As Double, _
    ByVal prixVente As Double, ByVal seuilAlerte As Double) As Boolean

    mDernierMessage = ""

    If Not TexteValide(designation) Then
        mDernierMessage = "La designation est obligatoire."
        Exit Function
    End If

    If Not MontantValide(prixAchat) Then
        mDernierMessage = "Le prix d'achat est invalide."
        Exit Function
    End If

    If Not MontantValide(prixVente) Then
        mDernierMessage = "Le prix de vente est invalide."
        Exit Function
    End If

    If prixVente <= 0 Then
        mDernierMessage = "Le prix de vente doit etre superieur a 0."
        Exit Function
    End If

    If prixVente < prixAchat Then
        mDernierMessage = "Le prix de vente ne peut pas etre inferieur au prix d'achat."
        Exit Function
    End If

    If seuilAlerte < 0 Then
        mDernierMessage = "Le seuil d'alerte ne peut pas etre negatif."
        Exit Function
    End If

    ValiderSaisie = True
End Function

Private Function DesignationEnDoublon(ByVal designation As String, _
    ByVal codeExclu As String) As Boolean

    Dim lo As ListObject, i As Long

    Set lo = ObtenirTable("tProduits")
    If lo.DataBodyRange Is Nothing Then Exit Function

    For i = 1 To lo.DataBodyRange.Rows.Count
        If CBool(LireValeur(lo, i, "Actif")) Then
            If StrComp(CStr(LireValeur(lo, i, "CodeProduit")), codeExclu, _
                vbTextCompare) <> 0 Then
                If StrComp(Trim$(CStr(LireValeur(lo, i, "Designation"))), _
                    Trim$(designation), vbTextCompare) = 0 Then
                    DesignationEnDoublon = True
                    Exit Function
                End If
            End If
        End If
    Next i
End Function

' =============================================================================
' CREATION / MODIFICATION / DESACTIVATION
' =============================================================================
' Renvoie le code produit genere via codeProduit (ByRef).
Public Function AjouterProduit(ByVal designation As String, ByVal categorie As String, _
    ByVal unite As String, ByVal prixAchat As Double, ByVal prixVente As Double, _
    ByVal seuilAlerte As Double, ByVal stockInitial As Double, _
    ByRef codeProduit As String) As Boolean

    mDernierMessage = ""

    If Not ValiderSaisie(designation, prixAchat, prixVente, seuilAlerte) Then Exit Function

    If DesignationEnDoublon(designation, "") Then
        mDernierMessage = "Un produit actif porte deja cette designation."
        Exit Function
    End If

    codeProduit = GenererCode("PRD", "tProduits", "CodeProduit")

    AjouterEntree "tProduits", Array( _
        Array("CodeProduit", codeProduit), _
        Array("Designation", Trim$(designation)), _
        Array("Categorie", Trim$(categorie)), _
        Array("Unite", Trim$(unite)), _
        Array("PrixAchat", prixAchat), _
        Array("PrixVente", prixVente), _
        Array("SeuilAlerte", seuilAlerte), _
        Array("Actif", True))

    If stockInitial > 0 Then
        If Not modStocks.EntrerStock(codeProduit, stockInitial, "STOCK_INITIAL", _
            codeProduit, "Stock initial a la creation du produit") Then
            mDernierMessage = "Produit cree, mais stock non enregistre : " & _
                modStocks.DernierMessage
            Journaliser "PRODUITS", "CREATION_PRODUIT", _
                codeProduit & " cree, stock initial en echec"
            AjouterProduit = True
            Exit Function
        End If
    End If

    Journaliser "PRODUITS", "CREATION_PRODUIT", _
        codeProduit & " - " & designation & " (stock initial : " & stockInitial & ")"
    AjouterProduit = True
End Function

' La modification du prix d'achat ne change pas le cout des ventes passees :
' celui-ci est fige dans tDetailsVentes.CoutAchatUnitaire (regle 9, Etape 6).
Public Function ModifierProduit(ByVal codeProduit As String, ByVal designation As String, _
    ByVal categorie As String, ByVal unite As String, ByVal prixAchat As Double, _
    ByVal prixVente As Double, ByVal seuilAlerte As Double) As Boolean

    Dim lr As ListRow

    mDernierMessage = ""

    Set lr = LigneProduit(codeProduit)
    If lr Is Nothing Then
        mDernierMessage = "Produit introuvable : " & codeProduit
        Exit Function
    End If

    If Not ValiderSaisie(designation, prixAchat, prixVente, seuilAlerte) Then Exit Function

    If DesignationEnDoublon(designation, codeProduit) Then
        mDernierMessage = "Un autre produit actif porte deja cette designation."
        Exit Function
    End If

    MettreAJourEntree lr, Array( _
        Array("Designation", Trim$(designation)), _
        Array("Categorie", Trim$(categorie)), _
        Array("Unite", Trim$(unite)), _
        Array("PrixAchat", prixAchat), _
        Array("PrixVente", prixVente), _
        Array("SeuilAlerte", seuilAlerte))

    Journaliser "PRODUITS", "MODIFICATION_PRODUIT", codeProduit & " - " & designation
    ModifierProduit = True
End Function

' Desactivation refusee s'il reste du stock (donnee commerciale a proteger).
Public Function DesactiverProduit(ByVal codeProduit As String) As Boolean
    Dim lr As ListRow

    mDernierMessage = ""

    Set lr = LigneProduit(codeProduit)
    If lr Is Nothing Then
        mDernierMessage = "Produit introuvable : " & codeProduit
        Exit Function
    End If

    If modStocks.QuantiteDisponible(codeProduit) > 0 Then
        mDernierMessage = "Impossible de desactiver " & codeProduit & _
            " : il reste " & modStocks.QuantiteDisponible(codeProduit) & _
            " en stock. Videz le stock d'abord."
        Exit Function
    End If

    DesactiverEntree lr
    Journaliser "PRODUITS", "DESACTIVATION_PRODUIT", codeProduit
    DesactiverProduit = True
End Function

Public Function ReactiverProduit(ByVal codeProduit As String) As Boolean
    Dim lr As ListRow

    mDernierMessage = ""

    Set lr = LigneProduit(codeProduit)
    If lr Is Nothing Then
        mDernierMessage = "Produit introuvable : " & codeProduit
        Exit Function
    End If

    MettreAJourEntree lr, Array(Array("Actif", True))
    Journaliser "PRODUITS", "REACTIVATION_PRODUIT", codeProduit
    ReactiverProduit = True
End Function
