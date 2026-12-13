Attribute VB_Name = "modFournisseurs"
Option Explicit

' =============================================================================
' MODFOURNISSEURS - Etape 4 : gestion des fournisseurs, historique des achats,
' montants dus
' -----------------------------------------------------------------------------
' - Codes fournisseurs uniques generes (FRS0001...)
' - Doublon refuse : meme nom + telephone parmi les fournisseurs actifs
' - Desactivation refusee si un montant reste du au fournisseur
' - La dette est la somme des MontantRestant des achats non annules
' - Les reglements fournisseurs seront installes a l'Etape 7 (modCaisse)
' =============================================================================

Private mDernierMessage As String

Public Property Get DernierMessage() As String
    DernierMessage = mDernierMessage
End Property

' =============================================================================
' LECTURE
' =============================================================================
Public Function LigneFournisseur(ByVal codeFournisseur As String) As ListRow
    Set LigneFournisseur = LigneParValeur("tFournisseurs", "CodeFournisseur", codeFournisseur)
End Function

Public Function FournisseurExiste(ByVal codeFournisseur As String) As Boolean
    FournisseurExiste = Not LigneFournisseur(codeFournisseur) Is Nothing
End Function

' =============================================================================
' VALIDATIONS
' =============================================================================
Private Function ValiderSaisie(ByVal nom As String, ByVal telephone As String, _
    ByVal email As String) As Boolean

    mDernierMessage = ""

    If Not TexteValide(nom) Then
        mDernierMessage = "Le nom du fournisseur est obligatoire."
        Exit Function
    End If

    If Not TexteValide(telephone) Then
        mDernierMessage = "Le telephone du fournisseur est obligatoire."
        Exit Function
    End If

    If TexteValide(email) Then
        If InStr(1, email, "@", vbBinaryCompare) = 0 Then
            mDernierMessage = "L'adresse email saisie est invalide."
            Exit Function
        End If
    End If

    ValiderSaisie = True
End Function

Private Function DoublonNomTelephone(ByVal nom As String, ByVal telephone As String, _
    ByVal codeExclu As String) As Boolean

    Dim lo As ListObject, i As Long

    Set lo = ObtenirTable("tFournisseurs")
    If lo.DataBodyRange Is Nothing Then Exit Function

    For i = 1 To lo.DataBodyRange.Rows.Count
        If CBool(LireValeur(lo, i, "Actif")) Then
            If StrComp(CStr(LireValeur(lo, i, "CodeFournisseur")), codeExclu, _
                vbTextCompare) <> 0 Then
                If StrComp(Trim$(CStr(LireValeur(lo, i, "Nom"))), Trim$(nom), _
                    vbTextCompare) = 0 And _
                    StrComp(Trim$(CStr(LireValeur(lo, i, "Telephone"))), _
                    Trim$(telephone), vbTextCompare) = 0 Then
                    DoublonNomTelephone = True
                    Exit Function
                End If
            End If
        End If
    Next i
End Function

' =============================================================================
' CREATION / MODIFICATION / DESACTIVATION
' =============================================================================
Public Function AjouterFournisseur(ByVal nom As String, ByVal telephone As String, _
    ByVal adresse As String, ByVal email As String, _
    ByRef codeFournisseur As String) As Boolean

    mDernierMessage = ""

    If Not ValiderSaisie(nom, telephone, email) Then Exit Function

    If DoublonNomTelephone(nom, telephone, "") Then
        mDernierMessage = "Un fournisseur actif porte deja ce nom et ce telephone."
        Exit Function
    End If

    codeFournisseur = GenererCode("FRS", "tFournisseurs", "CodeFournisseur")

    AjouterEntree "tFournisseurs", Array( _
        Array("CodeFournisseur", codeFournisseur), _
        Array("Nom", Trim$(nom)), _
        Array("Telephone", Trim$(telephone)), _
        Array("Adresse", Trim$(adresse)), _
        Array("Email", Trim$(email)), _
        Array("Actif", True))

    Journaliser "FOURNISSEURS", "CREATION_FOURNISSEUR", codeFournisseur & " - " & nom
    AjouterFournisseur = True
End Function

Public Function ModifierFournisseur(ByVal codeFournisseur As String, ByVal nom As String, _
    ByVal telephone As String, ByVal adresse As String, _
    ByVal email As String) As Boolean

    Dim lr As ListRow

    mDernierMessage = ""

    Set lr = LigneFournisseur(codeFournisseur)
    If lr Is Nothing Then
        mDernierMessage = "Fournisseur introuvable : " & codeFournisseur
        Exit Function
    End If

    If Not ValiderSaisie(nom, telephone, email) Then Exit Function

    If DoublonNomTelephone(nom, telephone, codeFournisseur) Then
        mDernierMessage = "Un autre fournisseur actif porte deja ce nom et ce telephone."
        Exit Function
    End If

    MettreAJourEntree lr, Array( _
        Array("Nom", Trim$(nom)), _
        Array("Telephone", Trim$(telephone)), _
        Array("Adresse", Trim$(adresse)), _
        Array("Email", Trim$(email)))

    Journaliser "FOURNISSEURS", "MODIFICATION_FOURNISSEUR", codeFournisseur & " - " & nom
    ModifierFournisseur = True
End Function

Public Function DesactiverFournisseur(ByVal codeFournisseur As String) As Boolean
    Dim lr As ListRow, dette As Double

    mDernierMessage = ""

    Set lr = LigneFournisseur(codeFournisseur)
    If lr Is Nothing Then
        mDernierMessage = "Fournisseur introuvable : " & codeFournisseur
        Exit Function
    End If

    dette = DetteFournisseur(codeFournisseur)
    If dette > 0 Then
        mDernierMessage = "Impossible de desactiver " & codeFournisseur & _
            " : montant du de " & FormaterMontant(dette) & _
            ". Effectuez les reglements d'abord."
        Exit Function
    End If

    DesactiverEntree lr
    Journaliser "FOURNISSEURS", "DESACTIVATION_FOURNISSEUR", codeFournisseur
    DesactiverFournisseur = True
End Function

Public Function ReactiverFournisseur(ByVal codeFournisseur As String) As Boolean
    Dim lr As ListRow

    mDernierMessage = ""

    Set lr = LigneFournisseur(codeFournisseur)
    If lr Is Nothing Then
        mDernierMessage = "Fournisseur introuvable : " & codeFournisseur
        Exit Function
    End If

    MettreAJourEntree lr, Array(Array("Actif", True))
    Journaliser "FOURNISSEURS", "REACTIVATION_FOURNISSEUR", codeFournisseur
    ReactiverFournisseur = True
End Function

' =============================================================================
' HISTORIQUE ET DETTES
' =============================================================================
' Somme des MontantRestant des achats non annules chez ce fournisseur.
Public Function DetteFournisseur(ByVal codeFournisseur As String) As Double
    Dim lo As ListObject, i As Long
    Dim statut As String, reste As Double

    Set lo = ObtenirTable("tAchats")
    If lo.DataBodyRange Is Nothing Then Exit Function

    For i = 1 To lo.DataBodyRange.Rows.Count
        If StrComp(CStr(LireValeur(lo, i, "CodeFournisseur")), codeFournisseur, _
            vbTextCompare) = 0 Then
            statut = UCase$(Trim$(CStr(LireValeur(lo, i, "Statut"))))
            If statut <> "ANNULEE" Then
                If IsNumeric(LireValeur(lo, i, "MontantRestant")) Then
                    reste = CDbl(LireValeur(lo, i, "MontantRestant"))
                    If reste > 0 Then DetteFournisseur = DetteFournisseur + reste
                End If
            End If
        End If
    Next i
End Function

' Historique des achats chez ce fournisseur, du plus recent au plus ancien.
' Colonnes : Numero, Date, Total, Paye, Restant, Statut. Empty si aucun achat.
Public Function HistoriqueAchatsFournisseur(ByVal codeFournisseur As String, _
    Optional ByVal maxLignes As Long = 30) As Variant

    Dim lo As ListObject
    Dim i As Long, n As Long, total As Long, k As Long
    Dim donnees() As Variant

    Set lo = ObtenirTable("tAchats")
    If lo.DataBodyRange Is Nothing Then
        HistoriqueAchatsFournisseur = Empty
        Exit Function
    End If

    total = lo.DataBodyRange.Rows.Count
    n = 0
    For i = 1 To total
        If StrComp(CStr(LireValeur(lo, i, "CodeFournisseur")), codeFournisseur, _
            vbTextCompare) = 0 Then n = n + 1
    Next i

    If n = 0 Then
        HistoriqueAchatsFournisseur = Empty
        Exit Function
    End If
    If n > maxLignes Then n = maxLignes

    ReDim donnees(1 To n, 1 To 6)
    k = 0
    For i = total To 1 Step -1
        If StrComp(CStr(LireValeur(lo, i, "CodeFournisseur")), codeFournisseur, _
            vbTextCompare) = 0 Then
            k = k + 1
            donnees(k, 1) = CStr(LireValeur(lo, i, "NumeroAchat"))
            donnees(k, 2) = Format$(LireValeur(lo, i, "DateAchat"), "dd/mm/yyyy hh:mm")
            donnees(k, 3) = LireValeur(lo, i, "MontantTotal")
            donnees(k, 4) = LireValeur(lo, i, "MontantPaye")
            donnees(k, 5) = LireValeur(lo, i, "MontantRestant")
            donnees(k, 6) = CStr(LireValeur(lo, i, "Statut"))
            If k >= n Then Exit For
        End If
    Next i

    HistoriqueAchatsFournisseur = donnees
End Function
