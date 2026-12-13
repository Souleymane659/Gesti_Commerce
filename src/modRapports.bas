Attribute VB_Name = "modRapports"
Option Explicit

' =============================================================================
' MODRAPPORTS - Etape 8 : tableau de bord, indicateurs et rapports
' -----------------------------------------------------------------------------
' - Indicateurs : CA jour/mois, achats, depenses, benefice au cout reel (regle
'   9), valeur du stock, compteurs, dettes, alertes
' - Rapports filtrables par periode (et par client / fournisseur) generes sur
'   des feuilles dediees : ventes, achats, benefices, depenses, stocks, dettes
'   clients, dettes fournisseurs, caisse, historique des transactions
' - DASHBOARD : indicateurs + 2 graphiques reconstruits a chaque actualisation
' =============================================================================

Private mDernierMessage As String

Public Property Get DernierMessage() As String
    DernierMessage = mDernierMessage
End Property

' =============================================================================
' INDICATEURS
' =============================================================================
Public Function CAPeriode(ByVal dateDebut As Date, ByVal dateFin As Date, _
    Optional ByVal codeClient As String = "") As Double

    Dim lo As ListObject, i As Long
    Dim statut As String

    Set lo = ObtenirTable("tVentes")
    If lo.DataBodyRange Is Nothing Then Exit Function

    For i = 1 To lo.DataBodyRange.Rows.Count
        If Int(LireValeur(lo, i, "DateVente")) >= Int(dateDebut) And _
            Int(LireValeur(lo, i, "DateVente")) <= Int(dateFin) Then
            statut = UCase$(Trim$(CStr(LireValeur(lo, i, "Statut"))))
            If statut <> "ANNULEE" Then
                If Len(Trim$(codeClient)) = 0 Or _
                    StrComp(CStr(LireValeur(lo, i, "CodeClient")), codeClient, _
                    vbTextCompare) = 0 Then
                    If IsNumeric(LireValeur(lo, i, "MontantTotal")) Then
                        CAPeriode = CAPeriode + CDbl(LireValeur(lo, i, "MontantTotal"))
                    End If
                End If
            End If
        End If
    Next i
End Function

Public Function CAJour(Optional ByVal jour As Date = 0) As Double
    If jour = 0 Then jour = Date
    CAJour = CAPeriode(jour, jour)
End Function

Public Function CAMois(Optional ByVal jourReference As Date = 0) As Double
    Dim d1 As Date, d2 As Date

    If jourReference = 0 Then jourReference = Date
    d1 = DateSerial(Year(jourReference), Month(jourReference), 1)
    d2 = DateSerial(Year(jourReference), Month(jourReference) + 1, 0)
    CAMois = CAPeriode(d1, d2)
End Function

Public Function AchatsPeriodeMontant(ByVal dateDebut As Date, ByVal dateFin As Date) As Double
    Dim lo As ListObject, i As Long

    Set lo = ObtenirTable("tAchats")
    If lo.DataBodyRange Is Nothing Then Exit Function

    For i = 1 To lo.DataBodyRange.Rows.Count
        If Int(LireValeur(lo, i, "DateAchat")) >= Int(dateDebut) And _
            Int(LireValeur(lo, i, "DateAchat")) <= Int(dateFin) Then
            If UCase$(Trim$(CStr(LireValeur(lo, i, "Statut")))) <> "ANNULEE" Then
                If IsNumeric(LireValeur(lo, i, "MontantTotal")) Then
                    AchatsPeriodeMontant = AchatsPeriodeMontant + _
                        CDbl(LireValeur(lo, i, "MontantTotal"))
                End If
            End If
        End If
    Next i
End Function

' Benefice au cout reel des ventes non annulees de la periode (regle 9).
Public Function BeneficePeriode(ByVal dateDebut As Date, ByVal dateFin As Date) As Double
    Dim loVentes As ListObject, loDetails As ListObject
    Dim i As Long, j As Long
    Dim numero As String

    Set loVentes = ObtenirTable("tVentes")
    Set loDetails = ObtenirTable("tDetailsVentes")

    If loVentes.DataBodyRange Is Nothing Then Exit Function
    If loDetails.DataBodyRange Is Nothing Then Exit Function

    For i = 1 To loVentes.DataBodyRange.Rows.Count
        If Int(LireValeur(loVentes, i, "DateVente")) >= Int(dateDebut) And _
            Int(LireValeur(loVentes, i, "DateVente")) <= Int(dateFin) Then
            If UCase$(Trim$(CStr(LireValeur(loVentes, i, "Statut")))) <> "ANNULEE" Then
                numero = CStr(LireValeur(loVentes, i, "NumeroVente"))
                For j = 1 To loDetails.DataBodyRange.Rows.Count
                    If StrComp(CStr(LireValeur(loDetails, j, "NumeroVente")), numero, _
                        vbTextCompare) = 0 Then
                        If IsNumeric(LireValeur(loDetails, j, "Benefice")) Then
                            BeneficePeriode = BeneficePeriode + _
                                CDbl(LireValeur(loDetails, j, "Benefice"))
                        End If
                    End If
                Next j
            End If
        End If
    Next i
End Function

' Valeur du stock : somme des quantites disponibles au prix d'achat.
Public Function ValeurStock() As Double
    Dim lo As ListObject, i As Long
    Dim code As String, prixAchat As Double

    Set lo = ObtenirTable("tProduits")
    If lo.DataBodyRange Is Nothing Then Exit Function

    For i = 1 To lo.DataBodyRange.Rows.Count
        If CBool(LireValeur(lo, i, "Actif")) Then
            code = CStr(LireValeur(lo, i, "CodeProduit"))
            prixAchat = 0
            If IsNumeric(LireValeur(lo, i, "PrixAchat")) Then
                prixAchat = CDbl(LireValeur(lo, i, "PrixAchat"))
            End If
            ValeurStock = ValeurStock + modStocks.QuantiteDisponible(code) * prixAchat
        End If
    Next i
End Function

' Nombre d'enregistrements actifs d'une table referentielle.
Public Function CompterActifs(ByVal nomTable As String) As Long
    Dim lo As ListObject, i As Long

    Set lo = ObtenirTable(nomTable)
    If lo.DataBodyRange Is Nothing Then Exit Function

    For i = 1 To lo.DataBodyRange.Rows.Count
        If ColonneExiste(lo, "Actif") Then
            If CBool(LireValeur(lo, i, "Actif")) Then CompterActifs = CompterActifs + 1
        Else
            CompterActifs = CompterActifs + 1
        End If
    Next i
End Function

Public Function TotalDettesClients() As Double
    Dim lo As ListObject, i As Long

    Set lo = ObtenirTable("tClients")
    If lo.DataBodyRange Is Nothing Then Exit Function

    For i = 1 To lo.DataBodyRange.Rows.Count
        If CBool(LireValeur(lo, i, "Actif")) Then
            TotalDettesClients = TotalDettesClients + _
                modClients.DetteClient(CStr(LireValeur(lo, i, "CodeClient")))
        End If
    Next i
End Function

Public Function TotalDettesFournisseurs() As Double
    Dim lo As ListObject, i As Long

    Set lo = ObtenirTable("tFournisseurs")
    If lo.DataBodyRange Is Nothing Then Exit Function

    For i = 1 To lo.DataBodyRange.Rows.Count
        If CBool(LireValeur(lo, i, "Actif")) Then
            TotalDettesFournisseurs = TotalDettesFournisseurs + _
                modFournisseurs.DetteFournisseur(CStr(LireValeur(lo, i, "CodeFournisseur")))
        End If
    Next i
End Function

Public Function NombreVentes(ByVal jour As Date) As Long
    Dim lo As ListObject, i As Long

    Set lo = ObtenirTable("tVentes")
    If lo.DataBodyRange Is Nothing Then Exit Function

    For i = 1 To lo.DataBodyRange.Rows.Count
        If Int(LireValeur(lo, i, "DateVente")) = Int(jour) Then
            If UCase$(Trim$(CStr(LireValeur(lo, i, "Statut")))) <> "ANNULEE" Then
                NombreVentes = NombreVentes + 1
            End If
        End If
    Next i
End Function

' =============================================================================
' DONNEES DE RAPPORTS
' =============================================================================
' Colonnes : Numero, Date, Client, Brut, Remise, Total, Paye, Restant, Statut.
Public Function VentesPeriode(ByVal dateDebut As Date, ByVal dateFin As Date, _
    Optional ByVal codeClient As String = "") As Variant

    Dim lo As ListObject, i As Long, n As Long, k As Long
    Dim donnees() As Variant

    Set lo = ObtenirTable("tVentes")
    If lo.DataBodyRange Is Nothing Then
        VentesPeriode = Empty
        Exit Function
    End If

    n = 0
    For i = 1 To lo.DataBodyRange.Rows.Count
        If VenteCorrespond(lo, i, dateDebut, dateFin, codeClient) Then n = n + 1
    Next i
    If n = 0 Then
        VentesPeriode = Empty
        Exit Function
    End If

    ReDim donnees(1 To n, 1 To 9)
    k = 0
    For i = 1 To lo.DataBodyRange.Rows.Count
        If VenteCorrespond(lo, i, dateDebut, dateFin, codeClient) Then
            k = k + 1
            donnees(k, 1) = CStr(LireValeur(lo, i, "NumeroVente"))
            donnees(k, 2) = Format$(LireValeur(lo, i, "DateVente"), "dd/mm/yyyy hh:mm")
            donnees(k, 3) = NomClientRapport(CStr(LireValeur(lo, i, "CodeClient")))
            donnees(k, 4) = LireValeur(lo, i, "MontantBrut")
            donnees(k, 5) = LireValeur(lo, i, "Remise")
            donnees(k, 6) = LireValeur(lo, i, "MontantTotal")
            donnees(k, 7) = LireValeur(lo, i, "MontantPaye")
            donnees(k, 8) = LireValeur(lo, i, "MontantRestant")
            donnees(k, 9) = CStr(LireValeur(lo, i, "Statut"))
        End If
    Next i

    VentesPeriode = donnees
End Function

Private Function VenteCorrespond(ByVal lo As ListObject, ByVal i As Long, _
    ByVal dateDebut As Date, ByVal dateFin As Date, ByVal codeClient As String) As Boolean

    If Int(LireValeur(lo, i, "DateVente")) < Int(dateDebut) Then Exit Function
    If Int(LireValeur(lo, i, "DateVente")) > Int(dateFin) Then Exit Function
    If Len(Trim$(codeClient)) > 0 Then
        If StrComp(CStr(LireValeur(lo, i, "CodeClient")), codeClient, _
            vbTextCompare) <> 0 Then Exit Function
    End If
    VenteCorrespond = True
End Function

' Colonnes : Numero, Date, Fournisseur, Total, Paye, Restant, Statut.
Public Function AchatsPeriode(ByVal dateDebut As Date, ByVal dateFin As Date, _
    Optional ByVal codeFournisseur As String = "") As Variant

    Dim lo As ListObject, i As Long, n As Long, k As Long
    Dim donnees() As Variant

    Set lo = ObtenirTable("tAchats")
    If lo.DataBodyRange Is Nothing Then
        AchatsPeriode = Empty
        Exit Function
    End If

    n = 0
    For i = 1 To lo.DataBodyRange.Rows.Count
        If Int(LireValeur(lo, i, "DateAchat")) >= Int(dateDebut) And _
            Int(LireValeur(lo, i, "DateAchat")) <= Int(dateFin) Then
            If Len(Trim$(codeFournisseur)) = 0 Or _
                StrComp(CStr(LireValeur(lo, i, "CodeFournisseur")), codeFournisseur, _
                vbTextCompare) = 0 Then
                n = n + 1
            End If
        End If
    Next i
    If n = 0 Then
        AchatsPeriode = Empty
        Exit Function
    End If

    ReDim donnees(1 To n, 1 To 7)
    k = 0
    For i = 1 To lo.DataBodyRange.Rows.Count
        If Int(LireValeur(lo, i, "DateAchat")) >= Int(dateDebut) And _
            Int(LireValeur(lo, i, "DateAchat")) <= Int(dateFin) Then
            If Len(Trim$(codeFournisseur)) = 0 Or _
                StrComp(CStr(LireValeur(lo, i, "CodeFournisseur")), codeFournisseur, _
                vbTextCompare) = 0 Then
                k = k + 1
                donnees(k, 1) = CStr(LireValeur(lo, i, "NumeroAchat"))
                donnees(k, 2) = Format$(LireValeur(lo, i, "DateAchat"), "dd/mm/yyyy hh:mm")
                donnees(k, 3) = NomFournisseurRapport(CStr(LireValeur(lo, i, "CodeFournisseur")))
                donnees(k, 4) = LireValeur(lo, i, "MontantTotal")
                donnees(k, 5) = LireValeur(lo, i, "MontantPaye")
                donnees(k, 6) = LireValeur(lo, i, "MontantRestant")
                donnees(k, 7) = CStr(LireValeur(lo, i, "Statut"))
            End If
        End If
    Next i

    AchatsPeriode = donnees
End Function

' Benefices par vente + ligne TOTAL. Colonnes : Numero, Date, Total, Benefice.
Public Function BeneficesVentes(ByVal dateDebut As Date, ByVal dateFin As Date) As Variant
    Dim lo As ListObject, i As Long, n As Long, k As Long
    Dim benefice As Double, total As Double
    Dim donnees() As Variant

    Set lo = ObtenirTable("tVentes")
    If lo.DataBodyRange Is Nothing Then
        BeneficesVentes = Empty
        Exit Function
    End If

    n = 0
    For i = 1 To lo.DataBodyRange.Rows.Count
        If Int(LireValeur(lo, i, "DateVente")) >= Int(dateDebut) And _
            Int(LireValeur(lo, i, "DateVente")) <= Int(dateFin) Then
            If UCase$(Trim$(CStr(LireValeur(lo, i, "Statut")))) <> "ANNULEE" Then
                n = n + 1
            End If
        End If
    Next i
    If n = 0 Then
        BeneficesVentes = Empty
        Exit Function
    End If

    ReDim donnees(1 To n + 1, 1 To 4)
    k = 0
    For i = 1 To lo.DataBodyRange.Rows.Count
        If Int(LireValeur(lo, i, "DateVente")) >= Int(dateDebut) And _
            Int(LireValeur(lo, i, "DateVente")) <= Int(dateFin) Then
            If UCase$(Trim$(CStr(LireValeur(lo, i, "Statut")))) <> "ANNULEE" Then
                k = k + 1
                benefice = BeneficeVenteNumero(CStr(LireValeur(lo, i, "NumeroVente")))
                donnees(k, 1) = CStr(LireValeur(lo, i, "NumeroVente"))
                donnees(k, 2) = Format$(LireValeur(lo, i, "DateVente"), "dd/mm/yyyy hh:mm")
                donnees(k, 3) = LireValeur(lo, i, "MontantTotal")
                donnees(k, 4) = benefice
                total = total + benefice
            End If
        End If
    Next i

    donnees(n + 1, 1) = "TOTAL"
    donnees(n + 1, 2) = ""
    donnees(n + 1, 3) = ""
    donnees(n + 1, 4) = total

    BeneficesVentes = donnees
End Function

Private Function BeneficeVenteNumero(ByVal numeroVente As String) As Double
    Dim lo As ListObject, i As Long

    Set lo = ObtenirTable("tDetailsVentes")
    If lo.DataBodyRange Is Nothing Then Exit Function

    For i = 1 To lo.DataBodyRange.Rows.Count
        If StrComp(CStr(LireValeur(lo, i, "NumeroVente")), numeroVente, _
            vbTextCompare) = 0 Then
            If IsNumeric(LireValeur(lo, i, "Benefice")) Then
                BeneficeVenteNumero = BeneficeVenteNumero + CDbl(LireValeur(lo, i, "Benefice"))
            End If
        End If
    Next i
End Function

' Clients actifs avec une dette. Colonnes : Code, Nom, Telephone, Dette.
Public Function DettesClientsRapport() As Variant
    Dim lo As ListObject, i As Long, n As Long, k As Long
    Dim dette As Double
    Dim donnees() As Variant

    Set lo = ObtenirTable("tClients")
    If lo.DataBodyRange Is Nothing Then
        DettesClientsRapport = Empty
        Exit Function
    End If

    n = 0
    For i = 1 To lo.DataBodyRange.Rows.Count
        If CBool(LireValeur(lo, i, "Actif")) Then
            If modClients.DetteClient(CStr(LireValeur(lo, i, "CodeClient"))) > 0 Then n = n + 1
        End If
    Next i
    If n = 0 Then
        DettesClientsRapport = Empty
        Exit Function
    End If

    ReDim donnees(1 To n, 1 To 4)
    k = 0
    For i = 1 To lo.DataBodyRange.Rows.Count
        If CBool(LireValeur(lo, i, "Actif")) Then
            dette = modClients.DetteClient(CStr(LireValeur(lo, i, "CodeClient")))
            If dette > 0 Then
                k = k + 1
                donnees(k, 1) = CStr(LireValeur(lo, i, "CodeClient"))
                donnees(k, 2) = CStr(LireValeur(lo, i, "Nom"))
                donnees(k, 3) = CStr(LireValeur(lo, i, "Telephone"))
                donnees(k, 4) = dette
            End If
        End If
    Next i

    DettesClientsRapport = donnees
End Function

' Fournisseurs actifs avec un montant du. Colonnes : Code, Nom, Telephone, Du.
Public Function DettesFournisseursRapport() As Variant
    Dim lo As ListObject, i As Long, n As Long, k As Long
    Dim dette As Double
    Dim donnees() As Variant

    Set lo = ObtenirTable("tFournisseurs")
    If lo.DataBodyRange Is Nothing Then
        DettesFournisseursRapport = Empty
        Exit Function
    End If

    n = 0
    For i = 1 To lo.DataBodyRange.Rows.Count
        If CBool(LireValeur(lo, i, "Actif")) Then
            If modFournisseurs.DetteFournisseur(CStr(LireValeur(lo, i, "CodeFournisseur"))) > 0 Then n = n + 1
        End If
    Next i
    If n = 0 Then
        DettesFournisseursRapport = Empty
        Exit Function
    End If

    ReDim donnees(1 To n, 1 To 4)
    k = 0
    For i = 1 To lo.DataBodyRange.Rows.Count
        If CBool(LireValeur(lo, i, "Actif")) Then
            dette = modFournisseurs.DetteFournisseur(CStr(LireValeur(lo, i, "CodeFournisseur")))
            If dette > 0 Then
                k = k + 1
                donnees(k, 1) = CStr(LireValeur(lo, i, "CodeFournisseur"))
                donnees(k, 2) = CStr(LireValeur(lo, i, "Nom"))
                donnees(k, 3) = CStr(LireValeur(lo, i, "Telephone"))
                donnees(k, 4) = dette
            End If
        End If
    Next i

    DettesFournisseursRapport = donnees
End Function

' Historique des transactions : ventes + achats fusionnes et tries par date.
' Colonnes : Date, Type, Numero, Tiers, Montant, Paye, Restant, Statut.
Public Function TransactionsPeriode(ByVal dateDebut As Date, ByVal dateFin As Date) As Variant
    Dim lo As ListObject, i As Long, n As Long, k As Long
    Dim ii As Long, jj As Long, kk As Long
    Dim tmp As Variant
    Dim donnees() As Variant

    n = 0

    Set lo = ObtenirTable("tVentes")
    If Not lo.DataBodyRange Is Nothing Then
        For i = 1 To lo.DataBodyRange.Rows.Count
            If Int(LireValeur(lo, i, "DateVente")) >= Int(dateDebut) And _
                Int(LireValeur(lo, i, "DateVente")) <= Int(dateFin) Then
                n = n + 1
            End If
        Next i
    End If

    Set lo = ObtenirTable("tAchats")
    If Not lo.DataBodyRange Is Nothing Then
        For i = 1 To lo.DataBodyRange.Rows.Count
            If Int(LireValeur(lo, i, "DateAchat")) >= Int(dateDebut) And _
                Int(LireValeur(lo, i, "DateAchat")) <= Int(dateFin) Then
                n = n + 1
            End If
        Next i
    End If

    If n = 0 Then
        TransactionsPeriode = Empty
        Exit Function
    End If

    ReDim donnees(1 To n, 1 To 8)
    k = 0

    Set lo = ObtenirTable("tVentes")
    If Not lo.DataBodyRange Is Nothing Then
        For i = 1 To lo.DataBodyRange.Rows.Count
            If Int(LireValeur(lo, i, "DateVente")) >= Int(dateDebut) And _
                Int(LireValeur(lo, i, "DateVente")) <= Int(dateFin) Then
                k = k + 1
                donnees(k, 1) = LireValeur(lo, i, "DateVente")
                donnees(k, 2) = "VENTE"
                donnees(k, 3) = CStr(LireValeur(lo, i, "NumeroVente"))
                donnees(k, 4) = NomClientRapport(CStr(LireValeur(lo, i, "CodeClient")))
                donnees(k, 5) = LireValeur(lo, i, "MontantTotal")
                donnees(k, 6) = LireValeur(lo, i, "MontantPaye")
                donnees(k, 7) = LireValeur(lo, i, "MontantRestant")
                donnees(k, 8) = CStr(LireValeur(lo, i, "Statut"))
            End If
        Next i
    End If

    Set lo = ObtenirTable("tAchats")
    If Not lo.DataBodyRange Is Nothing Then
        For i = 1 To lo.DataBodyRange.Rows.Count
            If Int(LireValeur(lo, i, "DateAchat")) >= Int(dateDebut) And _
                Int(LireValeur(lo, i, "DateAchat")) <= Int(dateFin) Then
                k = k + 1
                donnees(k, 1) = LireValeur(lo, i, "DateAchat")
                donnees(k, 2) = "ACHAT"
                donnees(k, 3) = CStr(LireValeur(lo, i, "NumeroAchat"))
                donnees(k, 4) = NomFournisseurRapport(CStr(LireValeur(lo, i, "CodeFournisseur")))
                donnees(k, 5) = LireValeur(lo, i, "MontantTotal")
                donnees(k, 6) = LireValeur(lo, i, "MontantPaye")
                donnees(k, 7) = LireValeur(lo, i, "MontantRestant")
                donnees(k, 8) = CStr(LireValeur(lo, i, "Statut"))
            End If
        Next i
    End If

    ' Tri chronologique (tri par selection simple)
    For ii = 1 To n - 1
        For jj = ii + 1 To n
            If CDate(donnees(jj, 1)) < CDate(donnees(ii, 1)) Then
                For kk = 1 To 8
                    tmp = donnees(ii, kk)
                    donnees(ii, kk) = donnees(jj, kk)
                    donnees(jj, kk) = tmp
                Next kk
            End If
        Next jj
    Next ii

    TransactionsPeriode = donnees
End Function

Private Function NomClientRapport(ByVal codeClient As String) As String
    Dim lr As ListRow

    If Len(Trim$(codeClient)) = 0 Then
        NomClientRapport = "Comptant"
        Exit Function
    End If
    Set lr = modClients.LigneClient(codeClient)
    If Not lr Is Nothing Then
        NomClientRapport = CStr(LireValeur(lr.Range.ListObject, lr.Index, "Nom"))
    End If
End Function

Private Function NomFournisseurRapport(ByVal codeFournisseur As String) As String
    Dim lr As ListRow

    Set lr = modFournisseurs.LigneFournisseur(codeFournisseur)
    If Not lr Is Nothing Then
        NomFournisseurRapport = CStr(LireValeur(lr.Range.ListObject, lr.Index, "Nom"))
    End If
End Function

' =============================================================================
' GENERATION D'UNE FEUILLE DE RAPPORT
' =============================================================================
Public Function GenererFeuilleRapport(ByVal titre As String, ByVal sousTitre As String, _
    ByVal entetes As Variant, ByVal donnees As Variant) As Boolean

    Dim f As Worksheet
    Dim i As Long, j As Long, nCols As Long

    mDernierMessage = ""

    If Not IsArray(donnees) Then
        mDernierMessage = "Aucune donnee pour cette periode / ce filtre."
        Exit Function
    End If

    Set f = ThisWorkbook.Worksheets.Add( _
        After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    On Error Resume Next
    f.Name = "RAPPORT_" & Format$(Now, "yyyymmdd-hhmmss")
    On Error GoTo 0

    nCols = UBound(entetes) - LBound(entetes) + 1

    With f.Range(f.Cells(1, 1), f.Cells(1, nCols))
        .Merge
        .Value = titre
        .Font.Bold = True
        .Font.Size = 16
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 120)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With

    f.Cells(2, 1).Value = sousTitre
    f.Cells(2, 1).Font.Italic = True

    For j = LBound(entetes) To UBound(entetes)
        f.Cells(4, j - LBound(entetes) + 1).Value = CStr(entetes(j))
    Next j
    With f.Range(f.Cells(4, 1), f.Cells(4, nCols))
        .Font.Bold = True
        .Interior.Color = RGB(221, 235, 247)
    End With

    For i = LBound(donnees, 1) To UBound(donnees, 1)
        For j = LBound(donnees, 2) To UBound(donnees, 2)
            f.Cells(5 + i - LBound(donnees, 1), _
                j - LBound(donnees, 2) + 1).Value = donnees(i, j)
        Next j
    Next i

    f.Columns.AutoFit
    f.Activate
    f.Range("A1").Select

    Journaliser "RAPPORTS", "GENERATION_RAPPORT", titre & " - " & sousTitre
    GenererFeuilleRapport = True
End Function

' =============================================================================
' TABLEAU DE BORD
' =============================================================================
Public Sub ActualiserDashboard()
    Dim ws As Worksheet
    Dim i As Long, d As Long
    Dim d1Mois As Date, d2Mois As Date

    d1Mois = DateSerial(Year(Date), Month(Date), 1)
    d2Mois = DateSerial(Year(Date), Month(Date) + 1, 0)

    Set ws = ObtenirFeuille("DASHBOARD")
    DeprotegerFeuille ws
    ws.Cells.Clear

    For i = ws.ChartObjects.Count To 1 Step -1
        ws.ChartObjects(i).Delete
    Next i

    With ws.Range("A1:H2")
        .Merge
        .Value = "TABLEAU DE BORD - " & ValeurParam("NomEntreprise", "MON ENTREPRISE")
        .Font.Bold = True
        .Font.Size = 18
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 120)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    ws.Range("A3").Value = "Mis a jour le " & Format$(Now, "dd/mm/yyyy hh:mm")
    ws.Range("A3").Font.Italic = True

    EcrireIndicateur ws, 5, "Chiffre d'affaires du jour", FormaterMontant(CAJour())
    EcrireIndicateur ws, 6, "Chiffre d'affaires du mois", FormaterMontant(CAMois())
    EcrireIndicateur ws, 7, "Achats du mois", FormaterMontant(AchatsPeriodeMontant(d1Mois, d2Mois))
    EcrireIndicateur ws, 8, "Depenses du mois", FormaterMontant(modDepenses.TotalDepenses(d1Mois, d2Mois))
    EcrireIndicateur ws, 9, "Benefice du mois (cout reel)", FormaterMontant(BeneficePeriode(d1Mois, d2Mois))
    EcrireIndicateur ws, 10, "Valeur du stock disponible", FormaterMontant(ValeurStock())
    EcrireIndicateur ws, 11, "Total des dettes clients", FormaterMontant(TotalDettesClients())
    EcrireIndicateur ws, 12, "Total du aux fournisseurs", FormaterMontant(TotalDettesFournisseurs())

    EcrireIndicateur ws, 5, "Produits actifs", CStr(CompterActifs("tProduits")), "F"
    EcrireIndicateur ws, 6, "Clients actifs", CStr(CompterActifs("tClients")), "F"
    EcrireIndicateur ws, 7, "Fournisseurs actifs", CStr(CompterActifs("tFournisseurs")), "F"
    EcrireIndicateur ws, 8, "Alertes de stock (seuil + rupture)", CStr(modStocks.CompterAlertes()), "F"
    EcrireIndicateur ws, 9, "Ventes du jour (nombre)", CStr(NombreVentes(Date)), "F"
    EcrireIndicateur ws, 10, "Solde de la caisse", FormaterMontant(modCaisse.SoldeCaisse()), "F"

    ' Donnees des graphiques (colonnes techniques AA:AE, masquees ensuite)
    ws.Range("AA1").Value = "Jour"
    ws.Range("AB1").Value = "CA"
    For i = 1 To 7
        d = Date - (7 - i)
        ws.Cells(1 + i, 27).Value = Format$(d, "dd/mm")
        ws.Cells(1 + i, 28).Value = CAJour(d)
    Next i

    EcrireDepensesParCategorie ws, d1Mois, d2Mois

    ' Graphique 1 : CA des 7 derniers jours
    CreerGraphique ws, ws.Range("AA1:AB8"), "Ventes des 7 derniers jours", _
        xlColumnClustered, ws.Range("B15")

    ' Graphique 2 : repartition des depenses du mois
    If Not IsEmpty(ws.Range("AD2").Value) Then
        CreerGraphique ws, ws.Range("AD1").CurrentRegion, _
            "Depenses du mois par categorie", xlPie, ws.Range("F15")
    End If

    ws.Range("AA:AE").EntireColumn.Hidden = True
    ws.Columns("A:H").ColumnWidth = 16
    ws.Activate
    ws.Range("A1").Select
    ProtegerFeuille ws
End Sub

Private Sub EcrireIndicateur(ByVal ws As Worksheet, ByVal ligne As Long, _
    ByVal libelle As String, ByVal valeur As String, Optional ByVal colLibelle As String = "B")

    Dim colValeur As String

    If colLibelle = "F" Then colValeur = "H" Else colValeur = "D"

    ws.Range(colLibelle & ligne).Value = libelle
    ws.Range(colLibelle & ligne).Font.Bold = True
    ws.Range(colValeur & ligne).Value = valeur
    ws.Range(colValeur & ligne).Font.Bold = True
    ws.Range(colValeur & ligne).Font.Color = RGB(31, 78, 120)
    ws.Range(colValeur & ligne).HorizontalAlignment = xlRight
End Sub

Private Sub EcrireDepensesParCategorie(ByVal ws As Worksheet, _
    ByVal dateDebut As Date, ByVal dateFin As Date)

    Dim lo As ListObject, i As Long, idx As Long
    Dim cNoms As Collection, cIndex As Collection, cMontants As Collection
    Dim categorie As String, montant As Double

    Set cNoms = New Collection
    Set cIndex = New Collection
    Set cMontants = New Collection

    Set lo = ObtenirTable("tDepenses")
    If Not lo.DataBodyRange Is Nothing Then
        For i = 1 To lo.DataBodyRange.Rows.Count
            If Int(LireValeur(lo, i, "DateDepense")) >= Int(dateDebut) And _
                Int(LireValeur(lo, i, "DateDepense")) <= Int(dateFin) Then

                categorie = CStr(LireValeur(lo, i, "Categorie"))
                montant = 0
                If IsNumeric(LireValeur(lo, i, "Montant")) Then
                    montant = CDbl(LireValeur(lo, i, "Montant"))
                End If

                idx = 0
                On Error Resume Next
                idx = CLng(cIndex(categorie))
                On Error GoTo 0

                If idx = 0 Then
                    cNoms.Add categorie
                    cIndex.Add CStr(cNoms.Count), categorie
                    cMontants.Add montant
                Else
                    cMontants(idx) = CDbl(cMontants(idx)) + montant
                End If
            End If
        Next i
    End If

    ws.Range("AD1").Value = "Categorie"
    ws.Range("AE1").Value = "Montant"
    idx = 0
    For i = 1 To cNoms.Count
        If CDbl(cMontants(i)) > 0 Then
            idx = idx + 1
            ws.Cells(1 + idx, 30).Value = CStr(cNoms(i))
            ws.Cells(1 + idx, 31).Value = CDbl(cMontants(i))
        End If
    Next i
End Sub

Private Sub CreerGraphique(ByVal ws As Worksheet, ByVal plage As Range, _
    ByVal titre As String, ByVal typeGraphique As XlChartType, ByVal cellule As Range)

    Dim co As ChartObject

    Set co = ws.ChartObjects.Add(cellule.Left, cellule.Top, 320, 180)
    With co.Chart
        .ChartType = typeGraphique
        .SetSourceData plage
        .HasTitle = True
        .ChartTitle.Text = titre
        .HasLegend = (typeGraphique = xlPie)
        .PlotVisibleOnly = False
    End With
End Sub
