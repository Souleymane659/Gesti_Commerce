# Guide d'installation et de tests — Étape 5 (Achats)

Prérequis : Étapes 1 à 4 installées et testées (produits, stocks, fournisseurs).

Cette étape installe :

- `src/modAchats.bas` — achats multi-produits, paiement total/partiel,
  règlements, annulation par contrepassation, bon de réception imprimable ;
- `src/modUtilitaires.bas` (maj) — ajout de `ModePaiementValide` (commun aux
  achats, ventes, caisse et dépenses) ;
- **frmAchats** — nouvelle commande avec panier + historique des achats ;
- mise à jour de `modConnexion` : le bouton **Achats** du menu ouvre le formulaire.

---

## 1. Importer / mettre à jour les modules

Dans l'éditeur VBA (Alt+F11) :

1. **Fichier → Importer un fichier…** : `src/modAchats.bas`.
2. **Remplacer `modUtilitaires`** : clic droit → *Remove modUtilitaires…*
   (**Non** à l'export), puis importer le nouveau `src/modUtilitaires.bas`.
3. **Remplacer `modConnexion`** : clic droit → *Remove modConnexion…* (**Non**),
   puis importer le nouveau `src/modConnexion.bas`.

## 2. Créer le formulaire frmAchats

1. **Insertion → UserForm** :
   - `(Name)` : `frmAchats` — `Caption` : `Achats`
   - `StartUpPosition` : `1 - CenterOwner`
   - Taille conseillée : environ **600 x 520** points.
2. Contrôles (noms exacts) :

| Contrôle | Nom | Propriétés principales |
|---|---|---|
| Label | `lblTitre` | Caption `GESTION DES ACHATS` (gras, 14) |
| Frame | `fraNouvelAchat` | Caption `Nouvel achat` |
| Label | `lblFournisseur` | Caption `Fournisseur :` (dans fraNouvelAchat) |
| ComboBox | `cboFournisseur` | Liste « FRS0001 - Nom » |
| Label | `lblProduit` | Caption `Produit :` |
| ComboBox | `cboProduit` | Liste « PRD0001 - Désignation » |
| Label | `lblQuantite` | Caption `Quantité :` |
| TextBox | `txtQuantite` | |
| Label | `lblPrixUnitaire` | Caption `Prix unitaire :` |
| TextBox | `txtPrixUnitaire` | Prérempli avec le prix d'achat du produit |
| CommandButton | `cmdAjouterLigne` | Caption `Ajouter au panier` |
| ListBox | `lstPanier` | `ColumnCount` : `5` ; `ColumnWidths` : `60 pt;170 pt;55 pt;70 pt;80 pt` |
| CommandButton | `cmdRetirerLigne` | Caption `Retirer la ligne` |
| CommandButton | `cmdViderPanier` | Caption `Vider le panier` |
| Label | `lblTotalAchat` | Caption `Total : 0 FCFA` (gras) |
| Label | `lblMontantPaye` | Caption `Montant payé :` |
| TextBox | `txtMontantPaye` | |
| Label | `lblModePaiement` | Caption `Mode de paiement :` |
| ComboBox | `cboModePaiement` | Liste : ESPECES, ORANGE_MONEY, MOOV_MONEY, WAVE, VIREMENT, CARTE |
| CommandButton | `cmdEnregistrerAchat` | Caption `Enregistrer l'achat` (gras) |
| Frame | `fraHistorique` | Caption `Achats enregistrés` |
| ListBox | `lstAchats` | `ColumnCount` : `7` ; `ColumnWidths` : `85 pt;95 pt;120 pt;70 pt;70 pt;70 pt;60 pt` |
| CommandButton | `cmdRegler` | Caption `Régler` |
| CommandButton | `cmdBonReception` | Caption `Bon de réception` |
| CommandButton | `cmdAnnulerAchat` | Caption `Annuler l'achat` |
| CommandButton | `cmdRafraichir` | Caption `Rafraîchir` |
| CommandButton | `cmdFermer` | Caption `Fermer` |
| Label | `lblMessage` | Caption vide ; ForeColor : RGB(192,0,0) |

3. Coller ce code dans le module du formulaire :

```vba
Option Explicit

Private mPanier As Collection

Private Sub UserForm_Initialize()
    Me.Caption = "Achats - " & ValeurParam("NomEntreprise", "Mon Entreprise")
    Set mPanier = New Collection
    ChargerFournisseurs
    ChargerProduits
    ChargerModesPaiement
    ChargerAchats
End Sub

Private Sub ChargerFournisseurs()
    Dim lo As ListObject, i As Long

    Set lo = ObtenirTable("tFournisseurs")
    cboFournisseur.Clear
    If Not lo.DataBodyRange Is Nothing Then
        For i = 1 To lo.DataBodyRange.Rows.Count
            If CBool(LireValeur(lo, i, "Actif")) Then
                cboFournisseur.AddItem CStr(LireValeur(lo, i, "CodeFournisseur")) & _
                    " - " & CStr(LireValeur(lo, i, "Nom"))
            End If
        Next i
    End If
End Sub

Private Sub ChargerProduits()
    Dim lo As ListObject, i As Long

    Set lo = ObtenirTable("tProduits")
    cboProduit.Clear
    If Not lo.DataBodyRange Is Nothing Then
        For i = 1 To lo.DataBodyRange.Rows.Count
            If CBool(LireValeur(lo, i, "Actif")) Then
                cboProduit.AddItem CStr(LireValeur(lo, i, "CodeProduit")) & _
                    " - " & CStr(LireValeur(lo, i, "Designation"))
            End If
        Next i
    End If
End Sub

Private Sub ChargerModesPaiement()
    cboModePaiement.Clear
    cboModePaiement.AddItem "ESPECES"
    cboModePaiement.AddItem "ORANGE_MONEY"
    cboModePaiement.AddItem "MOOV_MONEY"
    cboModePaiement.AddItem "WAVE"
    cboModePaiement.AddItem "VIREMENT"
    cboModePaiement.AddItem "CARTE"
End Sub

Private Function CodeDeCombo(ByVal texte As String) As String
    Dim p As Long

    p = InStr(1, texte, " - ", vbBinaryCompare)
    If p > 1 Then CodeDeCombo = Left$(texte, p - 1)
End Function

Private Function DesignationProduit(ByVal codeProduit As String) As String
    Dim lr As ListRow

    Set lr = modProduits.LigneProduit(codeProduit)
    If Not lr Is Nothing Then
        DesignationProduit = CStr(LireValeur(lr.Range.ListObject, lr.Index, "Designation"))
    End If
End Function

Private Function NomFournisseur(ByVal codeFournisseur As String) As String
    Dim lr As ListRow

    Set lr = modFournisseurs.LigneFournisseur(codeFournisseur)
    If Not lr Is Nothing Then
        NomFournisseur = CStr(LireValeur(lr.Range.ListObject, lr.Index, "Nom"))
    End If
End Function

Private Sub cboProduit_Change()
    Dim code As String, lr As ListRow

    code = CodeDeCombo(cboProduit.Text)
    If Len(code) = 0 Then Exit Sub
    Set lr = modProduits.LigneProduit(code)
    If Not lr Is Nothing Then
        txtPrixUnitaire.Text = CStr(LireValeur(lr.Range.ListObject, lr.Index, "PrixAchat"))
    End If
End Sub

Private Sub cmdAjouterLigne_Click()
    Dim code As String, designation As String
    Dim qte As Double, pu As Double
    Dim i As Long, item As Variant

    lblMessage.Caption = ""
    code = CodeDeCombo(cboProduit.Text)
    If Len(code) = 0 Then
        lblMessage.Caption = "Veuillez selectionner un produit."
        Exit Sub
    End If
    If Not TexteValide(txtQuantite.Text) Or Not IsNumeric(txtQuantite.Text) Then
        lblMessage.Caption = "Quantite invalide."
        Exit Sub
    End If
    qte = CDbl(txtQuantite.Text)
    If qte <= 0 Then
        lblMessage.Caption = "La quantite doit etre superieure a 0."
        Exit Sub
    End If
    If Not TexteValide(txtPrixUnitaire.Text) Or Not IsNumeric(txtPrixUnitaire.Text) Then
        lblMessage.Caption = "Prix unitaire invalide."
        Exit Sub
    End If
    pu = CDbl(txtPrixUnitaire.Text)
    If pu < 0 Then
        lblMessage.Caption = "Le prix unitaire ne peut pas etre negatif."
        Exit Sub
    End If

    designation = DesignationProduit(code)

    For i = 1 To mPanier.Count
        item = mPanier(i)
        If StrComp(CStr(item(0)), code, vbTextCompare) = 0 Then
            mPanier.Remove i
            mPanier.Add Array(code, designation, CDbl(item(2)) + qte, pu)
            RafraichirPanier
            txtQuantite.Text = ""
            Exit Sub
        End If
    Next i

    mPanier.Add Array(code, designation, qte, pu)
    RafraichirPanier
    txtQuantite.Text = ""
End Sub

Private Sub RafraichirPanier()
    Dim item As Variant, i As Long, total As Double

    lstPanier.Clear
    For Each item In mPanier
        lstPanier.AddItem CStr(item(0))
        i = lstPanier.ListCount - 1
        lstPanier.List(i, 1) = CStr(item(1))
        lstPanier.List(i, 2) = CDbl(item(2))
        lstPanier.List(i, 3) = CDbl(item(3))
        lstPanier.List(i, 4) = CDbl(item(2)) * CDbl(item(3))
        total = total + CDbl(item(2)) * CDbl(item(3))
    Next item
    lblTotalAchat.Caption = "Total : " & FormaterMontant(total)
End Sub

Private Sub cmdRetirerLigne_Click()
    If lstPanier.ListIndex < 0 Then
        lblMessage.Caption = "Selectionnez une ligne du panier."
        Exit Sub
    End If
    mPanier.Remove lstPanier.ListIndex + 1
    RafraichirPanier
End Sub

Private Sub cmdViderPanier_Click()
    Set mPanier = New Collection
    RafraichirPanier
End Sub

Private Sub cmdEnregistrerAchat_Click()
    Dim codeFournisseur As String, numero As String
    Dim lignes As Collection, item As Variant
    Dim montantPaye As Double

    lblMessage.Caption = ""
    codeFournisseur = CodeDeCombo(cboFournisseur.Text)
    If Len(codeFournisseur) = 0 Then
        lblMessage.Caption = "Veuillez selectionner un fournisseur."
        Exit Sub
    End If
    If mPanier.Count = 0 Then
        lblMessage.Caption = "Le panier est vide."
        Exit Sub
    End If

    montantPaye = 0
    If TexteValide(txtMontantPaye.Text) Then
        If Not IsNumeric(txtMontantPaye.Text) Then
            lblMessage.Caption = "Montant paye invalide."
            Exit Sub
        End If
        montantPaye = CDbl(txtMontantPaye.Text)
    End If

    If Not ModePaiementValide(cboModePaiement.Text) Then
        lblMessage.Caption = "Veuillez selectionner le mode de paiement."
        Exit Sub
    End If

    Set lignes = New Collection
    For Each item In mPanier
        lignes.Add Array(CStr(item(0)), CStr(item(1)), CDbl(item(2)), CDbl(item(3)))
    Next item

    If modAchats.EnregistrerAchat(codeFournisseur, lignes, montantPaye, _
        cboModePaiement.Text, numero) Then
        MsgBox "Achat " & numero & " enregistre. Stock mis a jour.", _
            vbInformation, "Achats"
        If MsgBox("Generer le bon de reception ?", vbYesNo + vbQuestion, _
            "Achats") = vbYes Then
            modAchats.BonReception numero
        End If
        Set mPanier = New Collection
        RafraichirPanier
        txtMontantPaye.Text = ""
        ChargerAchats
    Else
        lblMessage.Caption = modAchats.DernierMessage
    End If
End Sub

Private Sub ChargerAchats()
    Dim lo As ListObject, i As Long, n As Long
    Dim donnees() As Variant

    Set lo = ObtenirTable("tAchats")

    n = 0
    If Not lo.DataBodyRange Is Nothing Then
        n = lo.DataBodyRange.Rows.Count
    End If

    lstAchats.Clear
    If n = 0 Then Exit Sub

    ReDim donnees(1 To n, 1 To 7)
    For i = 1 To n
        donnees(i, 1) = CStr(LireValeur(lo, i, "NumeroAchat"))
        donnees(i, 2) = Format$(LireValeur(lo, i, "DateAchat"), "dd/mm/yyyy hh:mm")
        donnees(i, 3) = NomFournisseur(CStr(LireValeur(lo, i, "CodeFournisseur")))
        donnees(i, 4) = LireValeur(lo, i, "MontantTotal")
        donnees(i, 5) = LireValeur(lo, i, "MontantPaye")
        donnees(i, 6) = LireValeur(lo, i, "MontantRestant")
        donnees(i, 7) = CStr(LireValeur(lo, i, "Statut"))
    Next i

    lstAchats.List = donnees
End Sub

Private Sub AchatSelectionne(ByRef numero As String)
    If lstAchats.ListIndex < 0 Then
        MsgBox "Veuillez d'abord selectionner un achat dans l'historique.", _
            vbExclamation, "Achats"
        numero = ""
        Exit Sub
    End If
    numero = CStr(lstAchats.List(lstAchats.ListIndex, 0))
End Sub

Private Sub cmdRegler_Click()
    Dim numero As String, s As String, mode As String
    Dim montant As Double

    AchatSelectionne numero
    If Len(numero) = 0 Then Exit Sub

    s = InputBox("Montant du reglement pour " & numero & " :", "Reglement achat")
    If Not TexteValide(s) Then Exit Sub
    If Not IsNumeric(s) Then
        MsgBox "Montant invalide.", vbExclamation, "Achats"
        Exit Sub
    End If
    montant = CDbl(s)

    mode = InputBox("Mode de paiement (ESPECES, ORANGE_MONEY, MOOV_MONEY, " & _
        "WAVE, VIREMENT, CARTE) :", "Reglement achat")
    If Not TexteValide(mode) Then Exit Sub

    If modAchats.ReglerAchat(numero, montant, mode) Then
        MsgBox "Reglement enregistre.", vbInformation, "Achats"
        ChargerAchats
    Else
        MsgBox modAchats.DernierMessage, vbExclamation, "Achats"
    End If
End Sub

Private Sub cmdBonReception_Click()
    Dim numero As String

    AchatSelectionne numero
    If Len(numero) = 0 Then Exit Sub

    If Not modAchats.BonReception(numero) Then
        MsgBox modAchats.DernierMessage, vbExclamation, "Achats"
    End If
End Sub

Private Sub cmdAnnulerAchat_Click()
    Dim numero As String

    AchatSelectionne numero
    If Len(numero) = 0 Then Exit Sub

    If MsgBox("Confirmer l'annulation de l'achat " & numero & " ?" & vbCrLf & _
        "Les quantites recues seront retirees du stock.", _
        vbYesNo + vbWarning, "Annulation") = vbNo Then Exit Sub

    If modAchats.AnnulerAchat(numero) Then
        MsgBox "Achat annule. Stock mis a jour.", vbInformation, "Achats"
        ChargerAchats
    Else
        MsgBox modAchats.DernierMessage, vbExclamation, "Achats"
    End If
End Sub

Private Sub cmdRafraichir_Click()
    ChargerFournisseurs
    ChargerProduits
    ChargerAchats
End Sub

Private Sub cmdFermer_Click()
    Unload Me
End Sub
```

---

## 3. Tests de l'Étape 5

Connecté en tant qu'**admin** (prérequis : au moins un produit actif créé à
l'Étape 3 et un fournisseur FRS0001 créé à l'Étape 4).

| # | Test | Résultat attendu |
|---|---|---|
| T1 | Achats → panier : produit `PRD0001`, quantité 20, PU prérempli, payer la totalité en `ESPECES` → `Enregistrer l'achat` | « Achat ACH-2025-0001 enregistre » ; feuille `STOCKS` : +20 ; `tAchats` : statut `PAYEE`, restant 0 ; `tDetailsAchats` : 1 ligne ; `tPaiements` : 1 ligne FOURNISSEUR ; `tCaisse` : 1 ligne `DECAISSEMENT` / `ACHAT` 15 000 |
| T2 | Répondre « Oui » au bon de réception | Feuille `BON_ACH-2025-0001` créée : en-tête entreprise, fournisseur, lignes, total, payé, reste à payer |
| T3 | Nouvel achat : quantité 10, PU 750 (total 7 500), payé seulement 3 000 en `ORANGE_MONEY` | Statut `PARTIELLE`, restant 4 500 ; stock +10 |
| T4 | Fournisseurs → sélectionner FRS0001 | « Montant du : 4 500 FCFA » ; historique des achats visible |
| T5 | Achats → sélectionner l'achat partiel → `Régler` : 4 500, mode `WAVE` | Statut passe à `PAYEE`, restant 0 ; nouvelle ligne `tPaiements` + `tCaisse` ; FRS0001 : montant dû 0 |
| T6 | Nouvel achat sans payer (payé = 0) → sélectionner cet achat → `Annuler l'achat` | Confirmé ; stock **diminue** des quantités reçues ; statut `ANNULEE` ; mouvements `ANNULATION_ACHAT` visibles dans `MOUVEMENTS_STOCK` |
| T7 | Tenter d'annuler un achat déjà payé | Refusé : « des paiements ont ete enregistres... » |
| T8 | Tenter de payer plus que le restant (Régler : 999 999) | Refusé : « depasse le restant a payer » |
| T9 | Panier vide → `Enregistrer l'achat` / fournisseur non choisi | Refusé avec message rouge |
| T10 | Vérifications Exécution : `? modFournisseurs.DetteFournisseur("FRS0001")` puis `? modStocks.QuantiteDisponible("PRD0001")` | Cohérents avec les opérations effectuées |
| T11 | Feuille `JOURNAL_ACTIVITES` | Lignes CREATION_ACHAT, REGLEMENT_ACHAT, ANNULATION_ACHAT, BON_RECEPTION |
| T12 | Se connecter avec `caisse1` | Bouton **Achats** grisé (admin uniquement) |

- [ ] Tous les tests passent
- [ ] Aucune double écriture : chaque achat a exactement un numéro unique

## 4. Notes

- `ReglerAchat` est public : l'Étape 7 (caisse) y branchera l'interface de
  règlement fournisseurs sans modifier `modAchats`.
- `ModePaiementValide` (modUtilitaires) est désormais la référence unique des
  6 modes de paiement — la caisse, les ventes et les dépenses l'utiliseront.
- Étape suivante (Étape 6) : `modVentes` + `frmVentes` — vente rapide,
  remises, crédits clients, facture imprimable, déduction automatique du stock
  et bénéfice au coût réel (règle 9).
