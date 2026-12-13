Attribute VB_Name = "modClients"
Option Explicit

' =============================================================================
' MODCLIENTS - Etape 4 : gestion des clients, historique des achats, dettes
' -----------------------------------------------------------------------------
' - Codes clients uniques generes (CLI0001...)
' - Doublon refuse : meme nom + telephone parmi les clients actifs
' - Desactivation refusee si le client a une dette (regle : proteger les
'   transactions validees)
' - La dette est la somme des MontantRestant des ventes non annulees
' - Les reglements (qui diminuent la dette) seront installes a l'Etape 7
' =============================================================================

Private mDernierMessage As String

Public Property Get DernierMessage() As String
    DernierMessage = mDernierMessage
End Property

' =============================================================================
' LECTURE
' =============================================================================
Public Function LigneClient(ByVal codeClient As String) As ListRow
    Set LigneClient = LigneParValeur("tClients", "CodeClient", codeClient)
End Function

Public Function ClientExiste(ByVal codeClient As String) As Boolean
    ClientExiste = Not LigneClient(codeClient) Is Nothing
End Function

' =============================================================================
' VALIDATIONS
' =============================================================================
Private Function ValiderSaisie(ByVal nom As String, ByVal telephone As String, _
    ByVal email As String) As Boolean

    mDernierMessage = ""

    If Not TexteValide(nom) Then
        mDernierMessage = "Le nom du client est obligatoire."
        Exit Function
    End If

    If Not TexteValide(telephone) Then
        mDernierMessage = "Le telephone du client est obligatoire."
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

    Set lo = ObtenirTable("tClients")
    If lo.DataBodyRange Is Nothing Then Exit Function

    For i = 1 To lo.DataBodyRange.Rows.Count
        If CBool(LireValeur(lo, i, "Actif")) Then
            If StrComp(CStr(LireValeur(lo, i, "CodeClient")), codeExclu, _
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
Public Function AjouterClient(ByVal nom As String, ByVal telephone As String, _
    ByVal adresse As String, ByVal email As String, _
    ByRef codeClient As String) As Boolean

    mDernierMessage = ""

    If Not ValiderSaisie(nom, telephone, email) Then Exit Function

    If DoublonNomTelephone(nom, telephone, "") Then
        mDernierMessage = "Un client actif porte deja ce nom et ce telephone."
        Exit Function
    End If

    codeClient = GenererCode("CLI", "tClients", "CodeClient")

    AjouterEntree "tClients", Array( _
        Array("CodeClient", codeClient), _
        Array("Nom", Trim$(nom)), _
        Array("Telephone", Trim$(telephone)), _
        Array("Adresse", Trim$(adresse)), _
        Array("Email", Trim$(email)), _
        Array("Actif", True))

    Journaliser "CLIENTS", "CREATION_CLIENT", codeClient & " - " & nom
    AjouterClient = True
End Function

Public Function ModifierClient(ByVal codeClient As String, ByVal nom As String, _
    ByVal telephone As String, ByVal adresse As String, _
    ByVal email As String) As Boolean

    Dim lr As ListRow

    mDernierMessage = ""

    Set lr = LigneClient(codeClient)
    If lr Is Nothing Then
        mDernierMessage = "Client introuvable : " & codeClient
        Exit Function
    End If

    If Not ValiderSaisie(nom, telephone, email) Then Exit Function

    If DoublonNomTelephone(nom, telephone, codeClient) Then
        mDernierMessage = "Un autre client actif porte deja ce nom et ce telephone."
        Exit Function
    End If

    MettreAJourEntree lr, Array( _
        Array("Nom", Trim$(nom)), _
        Array("Telephone", Trim$(telephone)), _
        Array("Adresse", Trim$(adresse)), _
        Array("Email", Trim$(email)))

    Journaliser "CLIENTS", "MODIFICATION_CLIENT", codeClient & " - " & nom
    ModifierClient = True
End Function

Public Function DesactiverClient(ByVal codeClient As String) As Boolean
    Dim lr As ListRow, dette As Double

    mDernierMessage = ""

    Set lr = LigneClient(codeClient)
    If lr Is Nothing Then
        mDernierMessage = "Client introuvable : " & codeClient
        Exit Function
    End If

    dette = DetteClient(codeClient)
    If dette > 0 Then
        mDernierMessage = "Impossible de desactiver " & codeClient & _
            " : dette en cours de " & FormaterMontant(dette) & _
            ". Encaissez les reglements d'abord."
        Exit Function
    End If

    DesactiverEntree lr
    Journaliser "CLIENTS", "DESACTIVATION_CLIENT", codeClient
    DesactiverClient = True
End Function

Public Function ReactiverClient(ByVal codeClient As String) As Boolean
    Dim lr As ListRow

    mDernierMessage = ""

    Set lr = LigneClient(codeClient)
    If lr Is Nothing Then
        mDernierMessage = "Client introuvable : " & codeClient
        Exit Function
    End If

    MettreAJourEntree lr, Array(Array("Actif", True))
    Journaliser "CLIENTS", "REACTIVATION_CLIENT", codeClient
    ReactiverClient = True
End Function

' =============================================================================
' HISTORIQUE ET DETTES
' =============================================================================
' Somme des MontantRestant des ventes non annulees du client (regle 4-5 :
' les reglements de l'Etape 7 reduiront MontantRestant, donc la dette).
Public Function DetteClient(ByVal codeClient As String) As Double
    Dim lo As ListObject, i As Long
    Dim statut As String, reste As Double

    Set lo = ObtenirTable("tVentes")
    If lo.DataBodyRange Is Nothing Then Exit Function

    For i = 1 To lo.DataBodyRange.Rows.Count
        If StrComp(CStr(LireValeur(lo, i, "CodeClient")), codeClient, _
            vbTextCompare) = 0 Then
            statut = UCase$(Trim$(CStr(LireValeur(lo, i, "Statut"))))
            If statut <> "ANNULEE" Then
                If IsNumeric(LireValeur(lo, i, "MontantRestant")) Then
                    reste = CDbl(LireValeur(lo, i, "MontantRestant"))
                    If reste > 0 Then DetteClient = DetteClient + reste
                End If
            End If
        End If
    Next i
End Function

' Historique des achats du client, du plus recent au plus ancien.
' Colonnes : Numero, Date, Total, Paye, Restant, Statut. Empty si aucune vente.
Public Function HistoriqueVentesClient(ByVal codeClient As String, _
    Optional ByVal maxLignes As Long = 30) As Variant

    Dim lo As ListObject
    Dim i As Long, n As Long, total As Long, k As Long
    Dim donnees() As Variant

    Set lo = ObtenirTable("tVentes")
    If lo.DataBodyRange Is Nothing Then
        HistoriqueVentesClient = Empty
        Exit Function
    End If

    total = lo.DataBodyRange.Rows.Count
    n = 0
    For i = 1 To total
        If StrComp(CStr(LireValeur(lo, i, "CodeClient")), codeClient, _
            vbTextCompare) = 0 Then n = n + 1
    Next i

    If n = 0 Then
        HistoriqueVentesClient = Empty
        Exit Function
    End If
    If n > maxLignes Then n = maxLignes

    ReDim donnees(1 To n, 1 To 6)
    k = 0
    For i = total To 1 Step -1
        If StrComp(CStr(LireValeur(lo, i, "CodeClient")), codeClient, _
            vbTextCompare) = 0 Then
            k = k + 1
            donnees(k, 1) = CStr(LireValeur(lo, i, "NumeroVente"))
            donnees(k, 2) = Format$(LireValeur(lo, i, "DateVente"), "dd/mm/yyyy hh:mm")
            donnees(k, 3) = LireValeur(lo, i, "MontantTotal")
            donnees(k, 4) = LireValeur(lo, i, "MontantPaye")
            donnees(k, 5) = LireValeur(lo, i, "MontantRestant")
            donnees(k, 6) = CStr(LireValeur(lo, i, "Statut"))
            If k >= n Then Exit For
        End If
    Next i

    HistoriqueVentesClient = donnees
End Function
