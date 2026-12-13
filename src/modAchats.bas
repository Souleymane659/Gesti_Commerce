Attribute VB_Name = "modAchats"
Option Explicit

' =============================================================================
' MODACHATS - Etape 5 : achats de marchandises
' -----------------------------------------------------------------------------
' - Numero unique ACH-2025-0001 (GenererNumeroDocument)
' - Achat multi-produits : tAchats (en-tete) + tDetailsAchats (lignes)
' - Stock augmente automatiquement via modStocks.EntrerStock (regle 2)
' - Paiement total ou partiel : MontantRestant, statut PAYEE / PARTIELLE /
'   VALIDEE (regle 4) ; tout paiement ecrit tPaiements + tCaisse (regle 8)
' - Annulation par contrepassation : stock retire, statut ANNULEE, jamais de
'   suppression (regle 3 et protection des transactions validees)
' - Bon de reception imprimable genere sur une feuille dediee
' =============================================================================

Private mDernierMessage As String

Public Property Get DernierMessage() As String
    DernierMessage = mDernierMessage
End Property

' =============================================================================
' ENREGISTREMENT D'UN ACHAT
' =============================================================================
' lignes : Collection de Array(codeProduit, designation, quantite, prixUnitaire).
' numeroAchat est renvoye par reference.
Public Function EnregistrerAchat(ByVal codeFournisseur As String, _
    ByVal lignes As Collection, ByVal montantPaye As Double, _
    ByVal modePaiement As String, ByRef numeroAchat As String) As Boolean

    Dim lrFourn As ListRow
    Dim item As Variant, i As Long, j As Long
    Dim montantTotal As Double
    Dim codeProduit As String, statut As String

    mDernierMessage = ""

    ' --- Fournisseur
    If Not TexteValide(codeFournisseur) Then
        mDernierMessage = "Veuillez selectionner un fournisseur."
        Exit Function
    End If

    Set lrFourn = modFournisseurs.LigneFournisseur(codeFournisseur)
    If lrFourn Is Nothing Then
        mDernierMessage = "Fournisseur introuvable : " & codeFournisseur
        Exit Function
    End If
    If Not CBool(LireValeur(lrFourn.Range.ListObject, lrFourn.Index, "Actif")) Then
        mDernierMessage = "Fournisseur desactive : " & codeFournisseur
        Exit Function
    End If

    ' --- Lignes
    If lignes Is Nothing Then
        mDernierMessage = "Aucune ligne d'achat saisie."
        Exit Function
    End If
    If lignes.Count = 0 Then
        mDernierMessage = "Aucune ligne d'achat saisie."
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
        If Not MontantValide(item(3)) Then
            mDernierMessage = "Prix unitaire invalide pour " & codeProduit & "."
            Exit Function
        End If
    Next item

    ' Un produit ne doit apparaitre qu'une seule fois (regle 10 : pas de cumul
    ' ambigu). Le formulaire cumule deja les quantites a la saisie.
    For i = 1 To lignes.Count
        For j = i + 1 To lignes.Count
            If StrComp(CStr(lignes(i)(0)), CStr(lignes(j)(0)), vbTextCompare) = 0 Then
                mDernierMessage = "Le produit " & CStr(lignes(i)(0)) & _
                    " figure plusieurs fois dans l'achat."
                Exit Function
            End If
        Next j
    Next i

    ' --- Montants et paiement
    If Not ModePaiementValide(modePaiement) Then
        mDernierMessage = "Mode de paiement invalide."
        Exit Function
    End If

    montantTotal = 0
    For Each item In lignes
        montantTotal = montantTotal + CDbl(item(2)) * CDbl(item(3))
    Next item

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
    numeroAchat = GenererNumeroDocument("ACH", "tAchats", "NumeroAchat")
    If Not LigneParValeur("tAchats", "NumeroAchat", numeroAchat) Is Nothing Then
        mDernierMessage = "Le numero " & numeroAchat & _
            " existe deja. Relancez l'enregistrement."
        Exit Function
    End If

    ' --- En-tete
    AjouterEntree "tAchats", Array( _
        Array("NumeroAchat", numeroAchat), _
        Array("DateAchat", Now), _
        Array("CodeFournisseur", codeFournisseur), _
        Array("MontantTotal", montantTotal), _
        Array("MontantPaye", montantPaye), _
        Array("MontantRestant", montantTotal - montantPaye), _
        Array("Statut", statut), _
        Array("Observations", ""), _
        Array("CodeUtilisateur", UtilisateurConnecte))

    ' --- Lignes + entree en stock (regle 2)
    For Each item In lignes
        AjouterEntree "tDetailsAchats", Array( _
            Array("NumeroAchat", numeroAchat), _
            Array("CodeProduit", CStr(item(0))), _
            Array("Designation", CStr(item(1))), _
            Array("Quantite", CDbl(item(2))), _
            Array("PrixUnitaire", CDbl(item(3))), _
            Array("MontantTotal", CDbl(item(2)) * CDbl(item(3))))

        If Not modStocks.EntrerStock(CStr(item(0)), CDbl(item(2)), "ACHAT", _
            numeroAchat, "Reception achat fournisseur " & codeFournisseur) Then
            mDernierMessage = "Achat " & numeroAchat & " enregistre, mais stock non " & _
                "mis a jour pour " & CStr(item(0)) & " : " & modStocks.DernierMessage
            Journaliser "ACHATS", "STOCK_ACHAT_ECHEC", mDernierMessage
            EnregistrerAchat = True
            Exit Function
        End If
    Next item

    ' --- Paiement
    If montantPaye > 0 Then
        EcrirePaiement codeFournisseur, numeroAchat, montantPaye, modePaiement
    End If

    Journaliser "ACHATS", "CREATION_ACHAT", numeroAchat & " - " & codeFournisseur & _
        " - total " & montantTotal & " - paye " & montantPaye & " - " & statut
    EnregistrerAchat = True
End Function

' =============================================================================
' REGLEMENT D'UN ACHAT (reutilise par modCaisse a l'Etape 7)
' =============================================================================
Public Function ReglerAchat(ByVal numeroAchat As String, ByVal montant As Double, _
    ByVal modePaiement As String) As Boolean

    Dim lr As ListRow, lo As ListObject
    Dim restant As Double, paye As Double, nouveauRestant As Double
    Dim statut As String

    mDernierMessage = ""

    Set lr = LigneParValeur("tAchats", "NumeroAchat", numeroAchat)
    If lr Is Nothing Then
        mDernierMessage = "Achat introuvable : " & numeroAchat
        Exit Function
    End If
    Set lo = lr.Range.ListObject

    If UCase$(Trim$(CStr(LireValeur(lo, lr.Index, "Statut")))) = "ANNULEE" Then
        mDernierMessage = "Achat annule : reglement impossible."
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

    EcrirePaiement CStr(LireValeur(lo, lr.Index, "CodeFournisseur")), _
        numeroAchat, montant, modePaiement

    Journaliser "ACHATS", "REGLEMENT_ACHAT", numeroAchat & " - " & montant & _
        " - " & modePaiement & " - restant " & nouveauRestant
    ReglerAchat = True
End Function

' =============================================================================
' ANNULATION (contrepassation, jamais de suppression)
' =============================================================================
' Refusee si des paiements ont ete enregistres (remboursement a traiter en
' caisse, Etape 7) ou si les marchandises ne sont plus en stock (deja vendues).
Public Function AnnulerAchat(ByVal numeroAchat As String) As Boolean
    Dim lr As ListRow, lo As ListObject, loDetails As ListObject
    Dim i As Long
    Dim codeProduit As String, qte As Double, dispo As Double

    mDernierMessage = ""

    Set lr = LigneParValeur("tAchats", "NumeroAchat", numeroAchat)
    If lr Is Nothing Then
        mDernierMessage = "Achat introuvable : " & numeroAchat
        Exit Function
    End If
    Set lo = lr.Range.ListObject

    If UCase$(Trim$(CStr(LireValeur(lo, lr.Index, "Statut")))) = "ANNULEE" Then
        mDernierMessage = "Cet achat est deja annule."
        Exit Function
    End If

    If CDbl(LireValeur(lo, lr.Index, "MontantPaye")) > 0 Then
        mDernierMessage = "Impossible d'annuler " & numeroAchat & _
            " : des paiements ont ete enregistres (" & _
            FormaterMontant(CDbl(LireValeur(lo, lr.Index, "MontantPaye"))) & _
            "). Traitez le remboursement en caisse d'abord."
        Exit Function
    End If

    ' Verification du stock avant toute sortie
    Set loDetails = ObtenirTable("tDetailsAchats")
    If loDetails.DataBodyRange Is Nothing Then
        mDernierMessage = "Aucune ligne d'achat trouvee pour " & numeroAchat
        Exit Function
    End If

    For i = 1 To loDetails.DataBodyRange.Rows.Count
        If StrComp(CStr(LireValeur(loDetails, i, "NumeroAchat")), numeroAchat, _
            vbTextCompare) = 0 Then
            codeProduit = CStr(LireValeur(loDetails, i, "CodeProduit"))
            qte = CDbl(LireValeur(loDetails, i, "Quantite"))
            dispo = modStocks.QuantiteDisponible(codeProduit)
            If qte > dispo Then
                mDernierMessage = "Annulation impossible : " & codeProduit & _
                    " ne dispose que de " & dispo & " en stock (il faut " & _
                    qte & " pour annuler la reception)."
                Exit Function
            End If
        End If
    Next i

    ' Sortie de stock (inverse de la reception - regle 3)
    For i = 1 To loDetails.DataBodyRange.Rows.Count
        If StrComp(CStr(LireValeur(loDetails, i, "NumeroAchat")), numeroAchat, _
            vbTextCompare) = 0 Then
            modStocks.SortirStock CStr(LireValeur(loDetails, i, "CodeProduit")), _
                CDbl(LireValeur(loDetails, i, "Quantite")), "ANNULATION_ACHAT", _
                numeroAchat, "Annulation de l'achat " & numeroAchat
        End If
    Next i

    MettreAJourEntree lr, Array(Array("Statut", "ANNULEE"))
    Journaliser "ACHATS", "ANNULATION_ACHAT", numeroAchat & _
        " - stock remis en sortie (contrepassation)"
    AnnulerAchat = True
End Function

' =============================================================================
' BON DE RECEPTION IMPRIMABLE
' =============================================================================
Public Function BonReception(ByVal numeroAchat As String) As Boolean
    Dim lrAchat As ListRow, loAchat As ListObject, loDetails As ListObject
    Dim lrFourn As ListRow
    Dim i As Long, ligne As Long
    Dim nomFeuille As String, f As Worksheet
    Dim nomFournisseur As String, telFournisseur As String

    mDernierMessage = ""

    Set lrAchat = LigneParValeur("tAchats", "NumeroAchat", numeroAchat)
    If lrAchat Is Nothing Then
        mDernierMessage = "Achat introuvable : " & numeroAchat
        Exit Function
    End If
    Set loAchat = lrAchat.Range.ListObject

    nomFournisseur = ""
    telFournisseur = ""
    Set lrFourn = modFournisseurs.LigneFournisseur( _
        CStr(LireValeur(loAchat, lrAchat.Index, "CodeFournisseur")))
    If Not lrFourn Is Nothing Then
        nomFournisseur = CStr(LireValeur(lrFourn.Range.ListObject, lrFourn.Index, "Nom"))
        telFournisseur = CStr(LireValeur(lrFourn.Range.ListObject, lrFourn.Index, "Telephone"))
    End If

    ' Feuille dediee, regeneree a chaque appel
    nomFeuille = "BON_" & numeroAchat
    Application.DisplayAlerts = False
    On Error Resume Next
    ThisWorkbook.Worksheets(nomFeuille).Delete
    On Error GoTo 0
    Application.DisplayAlerts = True

    Set f = ThisWorkbook.Worksheets.Add( _
        After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    f.Name = nomFeuille

    With f.Range("A1:E2")
        .Merge
        .Value = "BON DE RECEPTION"
        .Font.Bold = True
        .Font.Size = 18
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 120)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With

    f.Range("A4").Value = "Entreprise : " & ValeurParam("NomEntreprise", "MON ENTREPRISE")
    f.Range("A5").Value = "Telephone : " & ValeurParam("TelephoneEntreprise", "-")
    f.Range("D4").Value = "Bon N : " & numeroAchat
    f.Range("D5").Value = "Date : " & _
        Format$(LireValeur(loAchat, lrAchat.Index, "DateAchat"), "dd/mm/yyyy hh:mm")
    f.Range("A7").Value = "Fournisseur : " & nomFournisseur & " (" & _
        CStr(LireValeur(loAchat, lrAchat.Index, "CodeFournisseur")) & ")"
    f.Range("A8").Value = "Telephone : " & telFournisseur

    f.Range("A10:E10").Value = Array("Code", "Designation", "Quantite", _
        "Prix unitaire", "Montant")
    With f.Range("A10:E10")
        .Font.Bold = True
        .Interior.Color = RGB(221, 235, 247)
    End With

    Set loDetails = ObtenirTable("tDetailsAchats")
    ligne = 11
    If Not loDetails.DataBodyRange Is Nothing Then
        For i = 1 To loDetails.DataBodyRange.Rows.Count
            If StrComp(CStr(LireValeur(loDetails, i, "NumeroAchat")), numeroAchat, _
                vbTextCompare) = 0 Then
                f.Cells(ligne, 1).Value = CStr(LireValeur(loDetails, i, "CodeProduit"))
                f.Cells(ligne, 2).Value = CStr(LireValeur(loDetails, i, "Designation"))
                f.Cells(ligne, 3).Value = LireValeur(loDetails, i, "Quantite")
                f.Cells(ligne, 4).Value = LireValeur(loDetails, i, "PrixUnitaire")
                f.Cells(ligne, 5).Value = LireValeur(loDetails, i, "MontantTotal")
                ligne = ligne + 1
            End If
        Next i
    End If

    f.Cells(ligne + 1, 4).Value = "Total :"
    f.Cells(ligne + 1, 5).Value = LireValeur(loAchat, lrAchat.Index, "MontantTotal")
    f.Cells(ligne + 2, 4).Value = "Paye :"
    f.Cells(ligne + 2, 5).Value = LireValeur(loAchat, lrAchat.Index, "MontantPaye")
    f.Cells(ligne + 3, 4).Value = "Reste a payer :"
    f.Cells(ligne + 3, 5).Value = LireValeur(loAchat, lrAchat.Index, "MontantRestant")
    f.Range(f.Cells(ligne + 1, 4), f.Cells(ligne + 3, 5)).Font.Bold = True

    f.Cells(ligne + 5, 1).Value = ValeurParam("PiedFacture", "Merci de votre confiance")

    f.Columns("A:E").AutoFit
    f.Activate
    f.Range("A1").Select

    Journaliser "ACHATS", "BON_RECEPTION", "Bon de reception genere pour " & numeroAchat
    BonReception = True
End Function

' =============================================================================
' ECRITURE INTERNE DES PAIEMENTS
' =============================================================================
Private Sub EcrirePaiement(ByVal codeFournisseur As String, ByVal numeroAchat As String, _
    ByVal montant As Double, ByVal modePaiement As String)

    AjouterEntree "tPaiements", Array( _
        Array("DatePaiement", Now), _
        Array("TypePaiement", "FOURNISSEUR"), _
        Array("CodeTiers", codeFournisseur), _
        Array("Reference", numeroAchat), _
        Array("Montant", montant), _
        Array("ModePaiement", UCase$(Trim$(modePaiement))), _
        Array("Observations", "Reglement achat"))

    ' Regle 8 : toute operation financiere est tracee dans la caisse
    AjouterEntree "tCaisse", Array( _
        Array("DateOperation", Now), _
        Array("TypeOperation", "DECAISSEMENT"), _
        Array("Categorie", "ACHAT"), _
        Array("ModePaiement", UCase$(Trim$(modePaiement))), _
        Array("Reference", numeroAchat), _
        Array("Montant", montant), _
        Array("Description", "Paiement achat " & numeroAchat & _
            " (" & codeFournisseur & ")"))
End Sub
