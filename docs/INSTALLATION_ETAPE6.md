# Guide d'installation et de tests — Étape 6 (Ventes)

Prérequis : Étapes 1 à 5 installées et testées (produits en stock, clients).

Cette étape installe :

- `src/modVentes.bas` — ventes multi-produits, remises, crédits clients,
  déduction du stock, bénéfice au coût réel, facture imprimable, annulation ;
- **frmVentes** — interface de vente rapide avec panier ;
- mise à jour de `modConnexion` : le bouton **Ventes** du menu ouvre le
  formulaire (admin **et** caissier).

---

## 1. Importer / mettre à jour les modules

Dans l'éditeur VBA (Alt+F11) :

1. **Fichier → Importer un fichier…** : `src/modVentes.bas`.
2. **Remplacer `modConnexion`** : clic droit → *Remove modConnexion…* (**Non**),
   puis importer le nouveau `src/modConnexion.bas`.

## 2. Créer le formulaire frmVentes

1. **Insertion → UserForm** :
   - `(Name)` : `frmVentes` — `Caption` : `Ventes`
   - `StartUpPosition` : `1 - CenterOwner`
   - Taille conseillée : environ **620 x 540** points.
2. Contrôles (noms exacts) :

| Contrôle | Nom | Propriétés principales |
|---|---|---|
| Label | `lblTitre` | Caption `INTERFACE DE VENTE` (gras, 14) |
| Frame | `fraNouvelleVente` | Caption `Nouvelle vente` |
| Label | `lblClient` | Caption `Client :` (vide = vente comptant) |
| ComboBox | `cboClient` | Liste « CLI0001 - Nom » + ligne `(Vente comptant)` |
| Label | `lblProduit` | Caption `Produit :` |
| ComboBox | `cboProduit` | Liste « PRD0001 - Désignation » |
| Label | `lblQuantite` | Caption `Quantité :` |
| TextBox | `txtQuantite` | |
| Label | `lblPrixUnitaire` | Caption `Prix unitaire :` |
| TextBox | `txtPrixUnitaire` | Prérempli avec le prix de vente |
| Label | `lblRemise` | Caption `Remise (FCFA) :` |
| TextBox | `txtRemise` | 0 par défaut |
| CommandButton | `cmdAjouterLigne` | Caption `Ajouter au panier` |
| ListBox | `lstPanier` | `ColumnCount` : `6` ; `ColumnWidths` : `60 pt;150 pt;50 pt;65 pt;55 pt;75 pt` |
| CommandButton | `cmdRetirerLigne` | Caption `Retirer la ligne` |
| CommandButton | `cmdViderPanier` | Caption `Vider le panier` |
| Label | `lblTotalVente` | Caption `Total : 0 FCFA` (gras) |
| Label | `lblMontantPaye` | Caption `Montant payé :` |
| TextBox | `txtMontantPaye` | |
| Label | `lblModePaiement` | Caption `Mode de paiement :` |
| ComboBox | `cboModePaiement` | Les 6 modes |
| CommandButton | `cmdEnregistrerVente` | Caption `Enregistrer la vente` (gras) |
| Frame | `fraHistorique` | Caption `Ventes enregistrées` |
| ListBox | `lstVentes` | `ColumnCount` : `7` ; `ColumnWidths` : `85 pt;95 pt;120 pt;70 pt;70 pt;70 pt;60 pt` |
| CommandButton | `cmdRegler` | Caption `Régler` (règlement de crédit client) |
| CommandButton | `cmdFacture` | Caption `Facture` |
| CommandButton | `cmdAnnulerVente` | Caption `Annuler la vente` |
| CommandButton | `cmdRafraichir` | Caption `Rafraîchir` |
| CommandButton | `cmdFermer` | Caption `Fermer` |
| Label | `lblMessage` | Caption vide ; ForeColor : RGB(192,0,0) |

3. Coller ce code dans le module du formulaire :

```vba
Option Explicit

Private mPanier As Collection

Private Sub UserForm_Initialize()
    Me.Caption = "Ventes - " & ValeurParam("NomEntreprise", "Mon Entreprise")
    Set mPanier = New Collection
    ChargerClients
    ChargerProduits
    ChargerModesPaiement
    ChargerVentes
End Sub

Private Sub ChargerClients()
    Dim lo As ListObject, i As Long

    Set lo = ObtenirTable("tClients")
    cboClient.Clear
    cboClient.AddItem "(Vente comptant)"
    If Not lo.DataBodyRange Is Nothing Then
        For i = 1 To lo.DataBodyRange.Rows.Count
            If CBool(LireValeur(lo, i, "Actif")) Then
                cboClient.AddItem CStr(LireValeur(lo, i, "CodeClient")) & _
                    " - " & CStr(LireValeur(lo, i, "Nom"))
            End If
        Next i
    End If
    cboClient.ListIndex = 0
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

Private Function NomClient(ByVal codeClient As String) As String
    Dim lr As ListRow

    If Len(codeClient) = 0 Then
        NomClient = "Comptant"
        Exit Function
    End If
    Set lr = modClients.LigneClient(codeClient)
    If Not lr Is Nothing Then
        NomClient = CStr(LireValeur(lr.Range.ListObject, lr.Index, "Nom"))
    End If
End Function

Private Sub cboProduit_Change()
    Dim code As String, lr As ListRow

    code = CodeDeCombo(cboProduit.Text)
    If Len(code) = 0 Then Exit Sub
    Set lr = modProduits.LigneProduit(code)
    If Not lr Is Nothing Then
        txtPrixUnitaire.Text = CStr(LireValeur(lr.Range.ListObject, lr.Index, "PrixVente"))
        txtRemise.Text = "0"
    End If
End Sub

Private Sub cmdAjouterLigne_Click()
    Dim code As String, designation As String
    Dim qte As Double, pu As Double, remise As Double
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
    If pu <= 0 Then
        lblMessage.Caption = "Le prix unitaire doit etre superieur a 0."
        Exit Sub
    End If
    remise = 0
    If TexteValide(txtRemise.Text) Then
        If Not IsNumeric(txtRemise.Text) Then
            lblMessage.Caption = "Remise invalide."
            Exit Sub
        End If
        remise = CDbl(txtRemise.Text)
    End If
    If remise < 0 Or remise > qte * pu Then
        lblMessage.Caption = "La remise doit etre comprise entre 0 et " & _
            FormaterMontant(qte * pu) & "."
        Exit Sub
    End If

    designation = DesignationProduit(code)

    For i = 1 To mPanier.Count
        item = mPanier(i)
        If StrComp(CStr(item(0)), code, vbTextCompare) = 0 Then
            mPanier.Remove i
            mPanier.Add Array(code, designation, CDbl(item(2)) + qte, pu, _
                CDbl(item(4)) + remise)
            RafraichirPanier
            txtQuantite.Text = ""
            txtRemise.Text = "0"
            Exit Sub
        End If
    Next i

    mPanier.Add Array(code, designation, qte, pu, remise)
    RafraichirPanier
    txtQuantite.Text = ""
    txtRemise.Text = "0"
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
        lstPanier.List(i, 4) = CDbl(item(4))
        lstPanier.List(i, 5) = CDbl(item(2)) * CDbl(item(3)) - CDbl(item(4))
        total = total + CDbl(item(2)) * CDbl(item(3)) - CDbl(item(4))
    Next item
    lblTotalVente.Caption = "Total : " & FormaterMontant(total)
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

Private Sub cmdEnregistrerVente_Click()
    Dim codeClient As String, numero As String
    Dim lignes As Collection, item As Variant
    Dim montantPaye As Double

    lblMessage.Caption = ""
    codeClient = CodeDeCombo(cboClient.Text)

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
        lignes.Add Array(CStr(item(0)), CStr(item(1)), CDbl(item(2)), _
            CDbl(item(3)), CDbl(item(4)))
    Next item

    If modVentes.EnregistrerVente(codeClient, lignes, montantPaye, _
        cboModePaiement.Text, numero) Then
        MsgBox "Vente " & numero & " enregistree. Stock mis a jour.", _
            vbInformation, "Ventes"
        If MsgBox("Generer la facture ?", vbYesNo + vbQuestion, "Ventes") = vbYes Then
            modVentes.Facture numero
        End If
        Set mPanier = New Collection
        RafraichirPanier
        txtMontantPaye.Text = ""
        ChargerVentes
    Else
        lblMessage.Caption = modVentes.DernierMessage
    End If
End Sub

Private Sub ChargerVentes()
    Dim lo As ListObject, i As Long, n As Long
    Dim donnees() As Variant

    Set lo = ObtenirTable("tVentes")

    n = 0
    If Not lo.DataBodyRange Is Nothing Then
        n = lo.DataBodyRange.Rows.Count
    End If

    lstVentes.Clear
    If n = 0 Then Exit Sub

    ReDim donnees(1 To n, 1 To 7)
    For i = 1 To n
        donnees(i, 1) = CStr(LireValeur(lo, i, "NumeroVente"))
        donnees(i, 2) = Format$(LireValeur(lo, i, "DateVente"), "dd/mm/yyyy hh:mm")
        donnees(i, 3) = NomClient(CStr(LireValeur(lo, i, "CodeClient")))
        donnees(i, 4) = LireValeur(lo, i, "MontantTotal")
        donnees(i, 5) = LireValeur(lo, i, "MontantPaye")
        donnees(i, 6) = LireValeur(lo, i, "MontantRestant")
        donnees(i, 7) = CStr(LireValeur(lo, i, "Statut"))
    Next i

    lstVentes.List = donnees
End Sub

Private Sub VenteSelectionnee(ByRef numero As String)
    If lstVentes.ListIndex < 0 Then
        MsgBox "Veuillez d'abord selectionner une vente dans l'historique.", _
            vbExclamation, "Ventes"
        numero = ""
        Exit Sub
    End If
    numero = CStr(lstVentes.List(lstVentes.ListIndex, 0))
End Sub

Private Sub cmdRegler_Click()
    Dim numero As String, s As String, mode As String
    Dim montant As Double

    VenteSelectionnee numero
    If Len(numero) = 0 Then Exit Sub

    s = InputBox("Montant du reglement pour " & numero & " :", "Reglement client")
    If Not TexteValide(s) Then Exit Sub
    If Not IsNumeric(s) Then
        MsgBox "Montant invalide.", vbExclamation, "Ventes"
        Exit Sub
    End If
    montant = CDbl(s)

    mode = InputBox("Mode de paiement (ESPECES, ORANGE_MONEY, MOOV_MONEY, " & _
        "WAVE, VIREMENT, CARTE) :", "Reglement client")
    If Not TexteValide(mode) Then Exit Sub

    If modVentes.ReglerVente(numero, montant, mode) Then
        MsgBox "Reglement enregistre.", vbInformation, "Ventes"
        ChargerVentes
    Else
        MsgBox modVentes.DernierMessage, vbExclamation, "Ventes"
    End If
End Sub

Private Sub cmdFacture_Click()
    Dim numero As String

    VenteSelectionnee numero
    If Len(numero) = 0 Then Exit Sub

    If Not modVentes.Facture(numero) Then
        MsgBox modVentes.DernierMessage, vbExclamation, "Ventes"
    End If
End Sub

Private Sub cmdAnnulerVente_Click()
    Dim numero As String

    VenteSelectionnee numero
    If Len(numero) = 0 Then Exit Sub

    If MsgBox("Confirmer l'annulation de la vente " & numero & " ?" & vbCrLf & _
        "Les quantites vendues seront retablies dans le stock.", _
        vbYesNo + vbWarning, "Annulation") = vbNo Then Exit Sub

    If modVentes.AnnulerVente(numero) Then
        MsgBox "Vente annulee. Stock retabli.", vbInformation, "Ventes"
        ChargerVentes
    Else
        MsgBox modVentes.DernierMessage, vbExclamation, "Ventes"
    End If
End Sub

Private Sub cmdRafraichir_Click()
    ChargerClients
    ChargerProduits
    ChargerVentes
End Sub

Private Sub cmdFermer_Click()
    Unload Me
End Sub
```

---

## 3. Tests de l'Étape 6

Connecté en tant qu'**admin** (prérequis : produit PRD0001 en stock, client
CLI0001).

| # | Test | Résultat attendu |
|---|---|---|
| T1 | Vente comptant (client `(Vente comptant)`) : PRD0001 × 5 au prix de vente, payé intégralement en `ESPECES` → `Enregistrer la vente` | « Vente VTE-2025-0001 enregistre » ; feuille `STOCKS` : −5 ; `tVentes` : statut `PAYEE` ; `tCaisse` : `ENCAISSEMENT`/`VENTE` ; `tPaiements` : ligne CLIENT |
| T2 | Répondre « Oui » à la facture | Feuille `FACT_VTE-2025-0001` : en-tête entreprise, client, lignes, brut / remise / net / payé / reste |
| T3 | Vente client CLI0001 : remise 500 sur une ligne, payer une partie seulement | `MontantBrut − Remise = MontantTotal` ; statut `PARTIELLE`, restant exact |
| T4 | Clients → CLI0001 | Dette = restant de la vente partielle ; historique visible |
| T5 | Ventes → sélectionner la vente partielle → `Régler` le restant | Statut `PAYEE` ; dette client remise à 0 ; nouvelle ligne caisse |
| T6 | Vente d'une quantité **supérieure** au stock disponible | Refusée avant toute écriture : « Stock insuffisant... » (règle 10) |
| T7 | Vente multi-produits (2 lignes) puis vérification Exécution (bloc ci-dessous) | `BeneficeVente` = somme des lignes : (Qté × PU − remise) − (Qté × prix d'achat) — coût réel, règle 9 |
| T8 | Annuler une vente **non payée** | Stock **rétabli** (règle 3) ; statut `ANNULEE` ; mouvements `ANNULATION_VENTE` |
| T9 | Tenter d'annuler une vente payée | Refusé : « des paiements ont ete enregistres... » |
| T10 | Feuille `JOURNAL_ACTIVITES` | CREATION_VENTE, REGLEMENT_VENTE, VENTE_REFUSEE, ANNULATION_VENTE, FACTURE |
| T11 | Se connecter avec `caisse1` | Bouton **Ventes** actif (le caissier vend) ; opération complète possible |

**Bloc Exécution pour T7** :

```vba
' Benefice reel de la derniere vente (regle 9)
? modVentes.BeneficeVente("VTE-2025-000x")
' Attendu : somme des (Quantite x PrixUnitaire - Remise - Quantite x PrixAchat)
' avec PrixAchat = prix d'achat du produit AU MOMENT de la vente
```

- [ ] Tous les tests passent
- [ ] Le stock ne peut jamais passer en négatif par une vente

## 4. Notes

- `ReglerVente` est public : l'Étape 7 (caisse) y branchera l'encaissement des
  crédits clients sans modifier `modVentes`.
- `CoutAchatUnitaire` est **figé** dans `tDetailsVentes` au moment de la vente :
  modifier le prix d'achat d'un produit plus tard ne fausse jamais les bénéfices
  passés (règle 9).
- Étape suivante (Étape 7) : `modCaisse` + `modDepenses` — ouverture/clôture de
  caisse, solde par mode de paiement, dépenses catégorisées, encaissements et
  règlements centralisés.
