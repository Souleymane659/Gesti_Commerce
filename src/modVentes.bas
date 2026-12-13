Attribute VB_Name = "modVentes"
Option Explicit

' =============================================================================
' MODVENTES - Etape 6 : ventes de marchandises
' -----------------------------------------------------------------------------
' - Numero unique VTE-2025-0001 ; client identifie ou vente comptant
' - Vente multi-produits : tVentes (en-tete) + tDetailsVentes (lignes)
' - Stock diminue automatiquement via modStocks.SortirStock (regle 1) ;
'   les quantites sont verifiees AVANT toute ecriture (regle 10)
' - Remises par ligne ; MontantTotal = MontantBrut - Remise
' - Benefice au cout reel : CoutAchatUnitaire fige au moment de la vente
'   (regle 9) ; Benefice = MontantTotal - Quantite x CoutAchatUnitaire
' - Paiement total/partiel et credits clients (regle 4) ; tout paiement ecrit
'   tPaiements + tCaisse en ENCAISSEMENT (regles 5 et 8)
' - Annulation par contrepassation : stock retabli (regle 3), statut ANNULEE
' - Facture imprimable generee sur une feuille dediee
' =============================================================================

Private mDernierMessage As String

Public Property Get DernierMessage() As String
    DernierMessage = mDernierMessage
End Property

' =============================================================================
' ENREGISTREMENT D'UNE VENTE
' =============================================================================
' lignes : Collection de Array(codeProduit, designation, quantite,
'          prixUnitaire, remise). Client vide = vente comptant.
' numeroVente est renvoye par reference.
Public Function EnregistrerVente(ByVal codeClient As String, _
    ByVal lignes As Collection, ByVal montantPaye As Double, _
    ByVal modePaiement As String, ByRef numeroVente As String) As Boolean

    Dim item As Variant, i As Long, j As Long
    Dim montantBrut As Double, remiseTotal As Double, montantTotal As Double
    Dim codeProduit As String, statut As String
    Dim dispo As Double, coutUnitaire As Double

    mDernierMessage = ""

    ' --- Client (facultatif : vente comptant)
    codeClient = Trim$(codeClient)
    If Len(codeClient) > 0 Then
        If modClients.LigneClient(codeClient) Is Nothing Then
            mDernierMessage = "Client introuvable : " & codeClient
            Exit Function
        End If
    End If

    ' --- Lignes
    If lignes Is Nothing Then
        mDernierMessage = "Aucune ligne de vente saisie."
        Exit Function
    End If
    If lignes.Count = 0 Then
        mDernierMessage = "Aucune ligne de vente saisie."
        Exit Function
    End If

    For Each item In lignes
        codeProduit = CStr(item(0))
        If Not modProduits.ProduitExiste(codeProduit) Then
            mDernierMessage = "Produit introuvable : " & codeProduit
            Exit Function
        End If
        If Not QuantiteValide(item(2)) Then
            mDernierMessage = "Quantite invalide pour " & codeProduit & "."
            Exit Function
        End If
        If Not MontantValide(item(3)) Or CDbl(item(3)) <= 0 Then
            mDernierMessage = "Prix unitaire invalide pour " & codeProduit & "."
            Exit Function
        End If
        If Not MontantValide(item(4)) Then
            mDernierMessage = "Remise invalide pour " & codeProduit & "."
            Exit Function
        End If
        If CDbl(item(4)) > CDbl(item(2)) * CDbl(item(3)) Then
            mDernierMessage = "La remise sur " & codeProduit & _
                " depasse le montant de la ligne."
            Exit Function
        End If
    Next item

    ' Un produit ne doit apparaitre qu'une seule fois (regle 10)
    For i = 1 To lignes.Count
        For j = i + 1 To lignes.Count
            If StrComp(CStr(lignes(i)(0)), CStr(lignes(j)(0)), vbTextCompare) = 0 Then
                mDernierMessage = "Le produit " & CStr(lignes(i)(0)) & _
                    " figure plusieurs fois dans la vente."
                Exit Function
            End If
        Next j
    Next i

    ' --- Verifier le stock AVANT toute ecriture (regles 1 et 10)
    For Each item In lignes
        dispo = modStocks.QuantiteDisponible(CStr(item(0)))
        If CDbl(item(2)) > dispo Then
            mDernierMessage = "Stock insuffisant pour " & CStr(item(0)) & _
                " (" & CStr(item(1)) & ") : disponible = " & dispo & _
                ", demande = " & CDbl(item(2)) & "."
            Journaliser "VENTES", "VENTE_REFUSEE", mDernierMessage
            Exit Function
        End If
    Next item

    ' --- Montants et paiement
    If Not ModePaiementValide(modePaiement) Then
        mDernierMessage = "Mode de paiement invalide."
        Exit Function
    End If

    montantBrut = 0
    remiseTotal = 0
    For Each item In lignes
        montantBrut = montantBrut + CDbl(item(2)) * CDbl(item(3))
        remiseTotal = remiseTotal + CDbl(item(4))
    Next item
    montantTotal = montantBrut - remiseTotal

    If montantTotal <= 0 Then
        mDernierMessage = "Le montant total doit etre superieur a 0."
        Exit Function
    End If

    If montantPaye < 0 Or montantPaye > montantTotal Then
        mDernierMessage = "Le montant paye doit etre compris entre 0 et " & _
            FormaterMontant(montantTotal) & "."
        Exit Function
    End If

    If montantPaye >= montantTotal Then
        statut = "PAYEE"
    ElseIf montantPaye > 0 Then
        statut = "PARTIELLE"
    Else
        statut = "VALIDEE"
    End If

    ' --- Numero unique et anti double enregistrement (regle 10)
    numeroVente = GenererNumeroDocument("VTE", "tVentes", "NumeroVente")
    If Not LigneParValeur("tVentes", "NumeroVente", numeroVente) Is Nothing Then
        mDernierMessage = "Le numero " & numeroVente & _
            " existe deja. Relancez l'enregistrement."
        Exit Function
    End If

    ' --- En-tete
    AjouterEntree "tVentes", Array( _
        Array("NumeroVente", numeroVente), _
        Array("DateVente", Now), _
        Array("CodeClient", codeClient), _
        Array("MontantBrut", montantBrut), _
        Array("Remise", remiseTotal), _
        Array("MontantTotal", montantTotal), _
        Array("MontantPaye", montantPaye), _
        Array("MontantRestant", montantTotal - montantPaye), _
        Array("ModePaiement", UCase$(Trim$(modePaiement))), _
        Array("Statut", statut), _
        Array("CodeUtilisateur", UtilisateurConnecte))

    ' --- Lignes + sortie de stock (regle 1) + benefice au cout reel (regle 9)
    For Each item In lignes
        coutUnitaire = CoutAchatProduit(CStr(item(0)))

        AjouterEntree "tDetailsVentes", Array( _
            Array("NumeroVente", numeroVente), _
            Array("CodeProduit", CStr(item(0))), _
            Array("Designation", CStr(item(1))), _
            Array("Quantite", CDbl(item(2))), _
            Array("PrixUnitaire", CDbl(item(3))), _
            Array("Remise", CDbl(item(4))), _
            Array("MontantTotal", CDbl(item(2)) * CDbl(item(3)) - CDbl(item(4))), _
            Array("CoutAchatUnitaire", coutUnitaire), _
            Array("Benefice", CDbl(item(2)) * CDbl(item(3)) - CDbl(item(4)) _
                - CDbl(item(2)) * coutUnitaire))

        If Not modStocks.SortirStock(CStr(item(0)), CDbl(item(2)), "VENTE", _
            numeroVente, "Vente " & IIf(Len(codeClient) = 0, "comptant", codeClient)) Then
            mDernierMessage = "Vente " & numeroVente & " enregistree, mais stock non " & _
                "mis a jour pour " & CStr(item(0)) & " : " & modStocks.DernierMessage
            Journaliser "VENTES", "STOCK_VENTE_ECHEC", mDernierMessage
            EnregistrerVente = True
            Exit Function
        End If
    Next item

    ' --- Paiement
    If montantPaye > 0 Then
        EcrirePaiementClient codeClient, numeroVente, montantPaye, modePaiement
    End If

    Journaliser "VENTES", "CREATION_VENTE", numeroVente & _
        IIf(Len(codeClient) = 0, " - comptant", " - " & codeClient) & _
        " - total " & montantTotal & " - paye " & montantPaye & " - " & statut
    EnregistrerVente = True
End Function

' =============================================================================
' REGLEMENT D'UNE VENTE (credit client - reutilise par modCaisse a l'Etape 7)
' =============================================================================
Public Function ReglerVente(ByVal numeroVente As String, ByVal montant As Double, _
    ByVal modePaiement As String) As Boolean

    Dim lr As ListRow, lo As ListObject
    Dim restant As Double, paye As Double, nouveauRestant As Double
    Dim statut As String

    mDernierMessage = ""

    Set lr = LigneParValeur("tVentes", "NumeroVente", numeroVente)
    If lr Is Nothing Then
        mDernierMessage = "Vente introuvable : " & numeroVente
        Exit Function
    End If
    Set lo = lr.Range.ListObject

    If UCase$(Trim$(CStr(LireValeur(lo, lr.Index, "Statut")))) = "ANNULEE" Then
        mDernierMessage = "Vente annulee : reglement impossible."
        Exit Function
    End If

    If Not QuantiteValide(montant) Then
        mDernierMessage = "Montant de reglement invalide."
        Exit Function
    End If

    If Not ModePaiementValide(modePaiement) Then
        mDernierMessage = "Mode de paiement invalide."
        Exit Function
    End If

    restant = CDbl(LireValeur(lo, lr.Index, "MontantRestant"))
    If montant > restant Then
        mDernierMessage = "Le reglement (" & FormaterMontant(montant) & _
            ") depasse le restant a payer (" & FormaterMontant(restant) & ")."
        Exit Function
    End If

    paye = CDbl(LireValeur(lo, lr.Index, "MontantPaye"))
    nouveauRestant = restant - montant

    If nouveauRestant <= 0 Then
        statut = "PAYEE"
    Else
        statut = "PARTIELLE"
    End If

    MettreAJourEntree lr, Array( _
        Array("MontantPaye", paye + montant), _
        Array("MontantRestant", nouveauRestant), _
        Array("Statut", statut))

    EcrirePaiementClient CStr(LireValeur(lo, lr.Index, "CodeClient")), _
        numeroVente, montant, modePaiement

    Journaliser "VENTES", "REGLEMENT_VENTE", numeroVente & " - " & montant & _
        " - " & modePaiement & " - restant " & nouveauRestant
    ReglerVente = True
End Function

' =============================================================================
' ANNULATION (contrepassation - regle 3)
' =============================================================================
' Refusee si des paiements ont ete enregistres (remboursement a traiter en
' caisse, Etape 7). Le stock est retabli ligne par ligne.
Public Function AnnulerVente(ByVal numeroVente As String) As Boolean
    Dim lr As ListRow, lo As ListObject, loDetails As ListObject
    Dim i As Long

    mDernierMessage = ""

    Set lr = LigneParValeur("tVentes", "NumeroVente", numeroVente)
    If lr Is Nothing Then
        mDernierMessage = "Vente introuvable : " & numeroVente
        Exit Function
    End If
    Set lo = lr.Range.ListObject

    If UCase$(Trim$(CStr(LireValeur(lo, lr.Index, "Statut")))) = "ANNULEE" Then
        mDernierMessage = "Cette vente est deja annulee."
        Exit Function
    End If

    If CDbl(LireValeur(lo, lr.Index, "MontantPaye")) > 0 Then
        mDernierMessage = "Impossible d'annuler " & numeroVente & _
            " : des paiements ont ete enregistres (" & _
            FormaterMontant(CDbl(LireValeur(lo, lr.Index, "MontantPaye"))) & _
            "). Traitez le remboursement en caisse d'abord."
        Exit Function
    End If

    Set loDetails = ObtenirTable("tDetailsVentes")
    If loDetails.DataBodyRange Is Nothing Then
        mDernierMessage = "Aucune ligne de vente trouvee pour " & numeroVente
        Exit Function
    End If

    For i = 1 To loDetails.DataBodyRange.Rows.Count
        If StrComp(CStr(LireValeur(loDetails, i, "NumeroVente")), numeroVente, _
            vbTextCompare) = 0 Then
            If Not modStocks.EntrerStock(CStr(LireValeur(loDetails, i, "CodeProduit")), _
                CDbl(LireValeur(loDetails, i, "Quantite")), "ANNULATION_VENTE", _
                numeroVente, "Annulation de la vente - stock retabli") Then
                mDernierMessage = "Stock non retabli pour " & _
                    CStr(LireValeur(loDetails, i, "CodeProduit")) & _
                    " : " & modStocks.DernierMessage
                Journaliser "VENTES", "STOCK_ANNULATION_ECHEC", mDernierMessage
                Exit Function
            End If
        End If
    Next i

    MettreAJourEntree lr, Array(Array("Statut", "ANNULEE"))
    Journaliser "VENTES", "ANNULATION_VENTE", numeroVente & _
        " - stock retabli (contrepassation)"
    AnnulerVente = True
End Function

' =============================================================================
' FACTURE IMPRIMABLE
' =============================================================================
Public Function Facture(ByVal numeroVente As String) As Boolean
    Dim lrVente As ListRow, loVente As ListObject, loDetails As ListObject
    Dim lrClient As ListRow
    Dim i As Long, ligne As Long
    Dim nomFeuille As String, f As Worksheet
    Dim nomClient As String, codeClient As String

    mDernierMessage = ""

    Set lrVente = LigneParValeur("tVentes", "NumeroVente", numeroVente)
    If lrVente Is Nothing Then
        mDernierMessage = "Vente introuvable : " & numeroVente
        Exit Function
    End If
    Set loVente = lrVente.Range.ListObject

    codeClient = CStr(LireValeur(loVente, lrVente.Index, "CodeClient"))
    nomClient = "Client comptant"
    If Len(codeClient) > 0 Then
        Set lrClient = modClients.LigneClient(codeClient)
        If Not lrClient Is Nothing Then
            nomClient = CStr(LireValeur(lrClient.Range.ListObject, lrClient.Index, "Nom")) & _
                " (" & codeClient & ")"
        End If
    End If

    nomFeuille = "FACT_" & numeroVente
    Application.DisplayAlerts = False
    On Error Resume Next
    ThisWorkbook.Worksheets(nomFeuille).Delete
    On Error GoTo 0
    Application.DisplayAlerts = True

    Set f = ThisWorkbook.Worksheets.Add( _
        After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    f.Name = nomFeuille

    With f.Range("A1:F2")
        .Merge
        .Value = "FACTURE"
        .Font.Bold = True
        .Font.Size = 18
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 120)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With

    f.Range("A4").Value = "Entreprise : " & ValeurParam("NomEntreprise", "MON ENTREPRISE")
    f.Range("A5").Value = "Adresse : " & ValeurParam("AdresseEntreprise", "-")
    f.Range("A6").Value = "Telephone : " & ValeurParam("TelephoneEntreprise", "-")
    f.Range("D4").Value = "Facture N : " & numeroVente
    f.Range("D5").Value = "Date : " & _
        Format$(LireValeur(loVente, lrVente.Index, "DateVente"), "dd/mm/yyyy hh:mm")
    f.Range("D6").Value = "Statut : " & CStr(LireValeur(loVente, lrVente.Index, "Statut"))
    f.Range("A8").Value = "Client : " & nomClient

    f.Range("A10:F10").Value = Array("Code", "Designation", "Quantite", _
        "Prix unitaire", "Remise", "Montant")
    With f.Range("A10:F10")
        .Font.Bold = True
        .Interior.Color = RGB(221, 235, 247)
    End With

    Set loDetails = ObtenirTable("tDetailsVentes")
    ligne = 11
    If Not loDetails.DataBodyRange Is Nothing Then
        For i = 1 To loDetails.DataBodyRange.Rows.Count
            If StrComp(CStr(LireValeur(loDetails, i, "NumeroVente")), numeroVente, _
                vbTextCompare) = 0 Then
                f.Cells(ligne, 1).Value = CStr(LireValeur(loDetails, i, "CodeProduit"))
                f.Cells(ligne, 2).Value = CStr(LireValeur(loDetails, i, "Designation"))
                f.Cells(ligne, 3).Value = LireValeur(loDetails, i, "Quantite")
                f.Cells(ligne, 4).Value = LireValeur(loDetails, i, "PrixUnitaire")
                f.Cells(ligne, 5).Value = LireValeur(loDetails, i, "Remise")
                f.Cells(ligne, 6).Value = LireValeur(loDetails, i, "MontantTotal")
                ligne = ligne + 1
            End If
        Next i
    End If

    f.Cells(ligne + 1, 5).Value = "Montant brut :"
    f.Cells(ligne + 1, 6).Value = LireValeur(loVente, lrVente.Index, "MontantBrut")
    f.Cells(ligne + 2, 5).Value = "Remise :"
    f.Cells(ligne + 2, 6).Value = LireValeur(loVente, lrVente.Index, "Remise")
    f.Cells(ligne + 3, 5).Value = "Net a payer :"
    f.Cells(ligne + 3, 6).Value = LireValeur(loVente, lrVente.Index, "MontantTotal")
    f.Cells(ligne + 4, 5).Value = "Paye :"
    f.Cells(ligne + 4, 6).Value = LireValeur(loVente, lrVente.Index, "MontantPaye")
    f.Cells(ligne + 5, 5).Value = "Reste a payer :"
    f.Cells(ligne + 5, 6).Value = LireValeur(loVente, lrVente.Index, "MontantRestant")
    f.Range(f.Cells(ligne + 1, 5), f.Cells(ligne + 5, 6)).Font.Bold = True

    f.Cells(ligne + 7, 1).Value = ValeurParam("InfosFactures", "")
    f.Cells(ligne + 8, 1).Value = ValeurParam("PiedFacture", "Merci de votre confiance")

    f.Columns("A:F").AutoFit
    f.Activate
    f.Range("A1").Select

    Journaliser "VENTES", "FACTURE", "Facture generee pour " & numeroVente
    Facture = True
End Function

' =============================================================================
' LECTURE (reutilisee par les rapports de l'Etape 8)
' =============================================================================
' Benefice reel d'une vente : somme des Benefice des lignes (0 si introuvable).
' Les ventes annulees sont exclues.
Public Function BeneficeVente(ByVal numeroVente As String) As Double
    Dim lo As ListObject, lrVente As ListRow
    Dim i As Long

    Set lrVente = LigneParValeur("tVentes", "NumeroVente", numeroVente)
    If lrVente Is Nothing Then Exit Function
    If UCase$(Trim$(CStr(LireValeur(lrVente.Range.ListObject, lrVente.Index, _
        "Statut")))) = "ANNULEE" Then Exit Function

    Set lo = ObtenirTable("tDetailsVentes")
    If lo.DataBodyRange Is Nothing Then Exit Function

    For i = 1 To lo.DataBodyRange.Rows.Count
        If StrComp(CStr(LireValeur(lo, i, "NumeroVente")), numeroVente, _
            vbTextCompare) = 0 Then
            If IsNumeric(LireValeur(lo, i, "Benefice")) Then
                BeneficeVente = BeneficeVente + CDbl(LireValeur(lo, i, "Benefice"))
            End If
        End If
    Next i
End Function

' =============================================================================
' ECRITURE INTERNE DES PAIEMENTS
' =============================================================================
Private Sub EcrirePaiementClient(ByVal codeClient As String, ByVal numeroVente As String, _
    ByVal montant As Double, ByVal modePaiement As String)

    AjouterEntree "tPaiements", Array( _
        Array("DatePaiement", Now), _
        Array("TypePaiement", "CLIENT"), _
        Array("CodeTiers", codeClient), _
        Array("Reference", numeroVente), _
        Array("Montant", montant), _
        Array("ModePaiement", UCase$(Trim$(modePaiement))), _
        Array("Observations", IIf(Len(codeClient) = 0, _
            "Encaissement vente comptant", "Encaissement vente")))

    ' Regle 8 : toute operation financiere est tracee dans la caisse
    AjouterEntree "tCaisse", Array( _
        Array("DateOperation", Now), _
        Array("TypeOperation", "ENCAISSEMENT"), _
        Array("Categorie", "VENTE"), _
        Array("ModePaiement", UCase$(Trim$(modePaiement))), _
        Array("Reference", numeroVente), _
        Array("Montant", montant), _
        Array("Description", "Encaissement vente " & numeroVente))
End Sub

Private Function CoutAchatProduit(ByVal codeProduit As String) As Double
    Dim lr As ListRow

    Set lr = modProduits.LigneProduit(codeProduit)
    If lr Is Nothing Then Exit Function
    If IsNumeric(LireValeur(lr.Range.ListObject, lr.Index, "PrixAchat")) Then
        CoutAchatProduit = CDbl(LireValeur(lr.Range.ListObject, lr.Index, "PrixAchat"))
    End If
End Function
