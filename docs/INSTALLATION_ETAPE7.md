# Guide d'installation et de tests — Étape 7 (Caisse & Dépenses)

Prérequis : Étapes 1 à 6 installées et testées.

Cette étape installe :

- `src/modCaisse.bas` — ouverture/clôture journalière, soldes global et par
  mode de paiement, encaissements/décaissements contrôlés, règlements
  centralisés client et fournisseur, historique par période ;
- `src/modDepenses.bas` — dépenses catégorisées écrites simultanément dans
  `tDepenses` et `tCaisse` (règle 8) ;
- **frmCaisse** et **frmDepenses** ;
- mise à jour de `modConnexion` : les boutons **Caisse** et **Dépenses** du
  menu ouvrent les formulaires (admin et caissier).

---

## 1. Importer / mettre à jour les modules

Dans l'éditeur VBA (Alt+F11) :

1. **Fichier → Importer un fichier…** : `src/modCaisse.bas`, puis
   `src/modDepenses.bas`.
2. **Remplacer `modConnexion`** : clic droit → *Remove modConnexion…* (**Non**),
   puis importer le nouveau `src/modConnexion.bas`.

## 2. Créer le formulaire frmCaisse

1. **Insertion → UserForm** :
   - `(Name)` : `frmCaisse` — `Caption` : `Caisse`
   - `StartUpPosition` : `1 - CenterOwner`
   - Taille conseillée : environ **620 x 460** points.
2. Contrôles (noms exacts) :

| Contrôle | Nom | Propriétés principales |
|---|---|---|
| Label | `lblTitre` | Caption `GESTION DE LA CAISSE` (gras, 14) |
| Label | `lblEtatCaisse` | Caption vide (CAISSE OUVERTE / FERMEE, gras) |
| Label | `lblSoldeGlobal` | Caption `Solde global : 0 FCFA` (gras, 12) |
| Label | `lblSoldeJour` | Caption `Solde du jour : 0 FCFA` (gras) |
| CommandButton | `cmdOuvrir` | Caption `Ouverture de caisse` |
| CommandButton | `cmdCloturer` | Caption `Clôture journalière` |
| CommandButton | `cmdEncaisser` | Caption `Encaissement` |
| CommandButton | `cmdDecaisser` | Caption `Décaissement` |
| CommandButton | `cmdReglerClient` | Caption `Régler un client` |
| CommandButton | `cmdReglerFournisseur` | Caption `Régler un fournisseur` |
| CommandButton | `cmdDepenses` | Caption `Dépenses` |
| Label | `lblOperations` | Caption `Opérations du jour :` |
| ListBox | `lstOperations` | `ColumnCount` : `7` ; `ColumnWidths` : `95 pt;70 pt;80 pt;70 pt;80 pt;70 pt;150 pt` |
| CommandButton | `cmdRafraichir` | Caption `Rafraîchir` |
| CommandButton | `cmdFermer` | Caption `Fermer` |
| Label | `lblMessage` | Caption vide ; ForeColor : RGB(192,0,0) |

3. Coller ce code dans le module du formulaire :

```vba
Option Explicit

Private Sub UserForm_Initialize()
    Me.Caption = "Caisse - " & ValeurParam("NomEntreprise", "Mon Entreprise")
    Rafraichir
End Sub

Private Sub Rafraichir()
    lblSoldeGlobal.Caption = "Solde global : " & FormaterMontant(modCaisse.SoldeCaisse())
    lblSoldeJour.Caption = "Solde du jour : " & FormaterMontant(modCaisse.SoldeJour(Date))

    If modCaisse.EstCaisseOuverte(Date) Then
        lblEtatCaisse.Caption = "CAISSE OUVERTE"
        lblEtatCaisse.ForeColor = RGB(0, 128, 0)
        cmdOuvrir.Enabled = False
        cmdCloturer.Enabled = True
    Else
        lblEtatCaisse.Caption = "CAISSE FERMEE"
        lblEtatCaisse.ForeColor = RGB(192, 0, 0)
        cmdOuvrir.Enabled = True
        cmdCloturer.Enabled = False
    End If

    ChargerOperations
End Sub

Private Sub ChargerOperations()
    Dim donnees As Variant

    donnees = modCaisse.HistoriqueOperations(Date, Date, "")
    lstOperations.Clear
    If IsArray(donnees) Then lstOperations.List = donnees
End Sub

Private Sub cmdOuvrir_Click()
    Dim s As String, fond As Double

    s = InputBox("Fond de caisse initial (ESPECES) :", "Ouverture de caisse", "0")
    If Not TexteValide(s) Then Exit Sub
    If Not IsNumeric(s) Then
        MsgBox "Montant invalide.", vbExclamation, "Caisse"
        Exit Sub
    End If
    fond = CDbl(s)

    If modCaisse.OuvrirCaisse(fond) Then
        MsgBox "Caisse ouverte.", vbInformation, "Caisse"
        Rafraichir
    Else
        MsgBox modCaisse.DernierMessage, vbExclamation, "Caisse"
    End If
End Sub

Private Sub cmdCloturer_Click()
    Dim resumeJournee As String

    If MsgBox("Cloturer la journee ?", vbYesNo + vbQuestion, "Cloture") = vbNo Then Exit Sub

    If modCaisse.CloturerJournee(resumeJournee) Then
        MsgBox resumeJournee, vbInformation, "Cloture journaliere"
        Rafraichir
    Else
        MsgBox modCaisse.DernierMessage, vbExclamation, "Caisse"
    End If
End Sub

Private Sub cmdEncaisser_Click()
    MouvementDirect "ENCAISSEMENT"
End Sub

Private Sub cmdDecaisser_Click()
    MouvementDirect "DECAISSEMENT"
End Sub

Private Sub MouvementDirect(ByVal typeOperation As String)
    Dim s As String, mode As String, descr As String
    Dim montant As Double

    s = InputBox("Montant :", typeOperation)
    If Not TexteValide(s) Then Exit Sub
    If Not IsNumeric(s) Then
        MsgBox "Montant invalide.", vbExclamation, "Caisse"
        Exit Sub
    End If
    montant = CDbl(s)

    mode = InputBox("Mode de paiement (ESPECES, ORANGE_MONEY, MOOV_MONEY, " & _
        "WAVE, VIREMENT, CARTE) :", typeOperation)
    If Not TexteValide(mode) Then Exit Sub

    descr = InputBox("Description :", typeOperation)
    If Not TexteValide(descr) Then
        MsgBox "Une description est obligatoire.", vbExclamation, "Caisse"
        Exit Sub
    End If

    If modCaisse.EnregistrerMouvement(typeOperation, "DIVERS", montant, mode, _
        "", descr) Then
        Rafraichir
    Else
        MsgBox modCaisse.DernierMessage, vbExclamation, "Caisse"
    End If
End Sub

Private Sub cmdReglerClient_Click()
    Dim numero As String, s As String, mode As String
    Dim montant As Double

    numero = InputBox("Numero de la vente a regler :", "Reglement client")
    If Not TexteValide(numero) Then Exit Sub

    s = InputBox("Montant :", "Reglement client")
    If Not TexteValide(s) Then Exit Sub
    If Not IsNumeric(s) Then
        MsgBox "Montant invalide.", vbExclamation, "Caisse"
        Exit Sub
    End If
    montant = CDbl(s)

    mode = InputBox("Mode de paiement (ESPECES, ORANGE_MONEY, MOOV_MONEY, " & _
        "WAVE, VIREMENT, CARTE) :", "Reglement client")
    If Not TexteValide(mode) Then Exit Sub

    If modCaisse.ReglerClient(numero, montant, mode) Then
        MsgBox "Reglement client enregistre.", vbInformation, "Caisse"
        Rafraichir
    Else
        MsgBox modCaisse.DernierMessage, vbExclamation, "Caisse"
    End If
End Sub

Private Sub cmdReglerFournisseur_Click()
    Dim numero As String, s As String, mode As String
    Dim montant As Double

    numero = InputBox("Numero de l'achat a regler :", "Reglement fournisseur")
    If Not TexteValide(numero) Then Exit Sub

    s = InputBox("Montant :", "Reglement fournisseur")
    If Not TexteValide(s) Then Exit Sub
    If Not IsNumeric(s) Then
        MsgBox "Montant invalide.", vbExclamation, "Caisse"
        Exit Sub
    End If
    montant = CDbl(s)

    mode = InputBox("Mode de paiement (ESPECES, ORANGE_MONEY, MOOV_MONEY, " & _
        "WAVE, VIREMENT, CARTE) :", "Reglement fournisseur")
    If Not TexteValide(mode) Then Exit Sub

    If modCaisse.ReglerFournisseur(numero, montant, mode) Then
        MsgBox "Reglement fournisseur enregistre.", vbInformation, "Caisse"
        Rafraichir
    Else
        MsgBox modCaisse.DernierMessage, vbExclamation, "Caisse"
    End If
End Sub

Private Sub cmdDepenses_Click()
    frmDepenses.Show
End Sub

Private Sub cmdRafraichir_Click()
    Rafraichir
End Sub

Private Sub cmdFermer_Click()
    Unload Me
End Sub
```

## 3. Créer le formulaire frmDepenses

1. **Insertion → UserForm** :
   - `(Name)` : `frmDepenses` — `Caption` : `Dépenses`
   - `StartUpPosition` : `1 - CenterOwner`
   - Taille conseillée : environ **560 x 440** points.
2. Contrôles :

| Contrôle | Nom | Propriétés principales |
|---|---|---|
| Label | `lblTitre` | Caption `GESTION DES DEPENSES` (gras, 14) |
| Frame | `fraNouvelleDepense` | Caption `Nouvelle dépense` |
| Label | `lblCategorie` | Caption `Catégorie :` |
| ComboBox | `cboCategorie` | Saisie libre + liste (chargée par le code) |
| Label | `lblDescription` | Caption `Description :` |
| TextBox | `txtDescription` | |
| Label | `lblMontant` | Caption `Montant :` |
| TextBox | `txtMontant` | |
| Label | `lblModePaiement` | Caption `Mode de paiement :` |
| ComboBox | `cboModePaiement` | Les 6 modes |
| CommandButton | `cmdEnregistrer` | Caption `Enregistrer` (gras) |
| Frame | `fraHistorique` | Caption `Dépenses par période` |
| Label | `lblDateDu` | Caption `Du :` |
| TextBox | `txtDateDu` | Format jj/mm/aaaa |
| Label | `lblDateAu` | Caption `Au :` |
| TextBox | `txtDateAu` | Format jj/mm/aaaa |
| CommandButton | `cmdFiltrer` | Caption `Filtrer` |
| ListBox | `lstDepenses` | `ColumnCount` : `5` ; `ColumnWidths` : `95 pt;90 pt;200 pt;70 pt;80 pt` |
| Label | `lblTotalPeriode` | Caption `Total période : 0 FCFA` (gras) |
| CommandButton | `cmdFermer` | Caption `Fermer` |
| Label | `lblMessage` | Caption vide ; ForeColor : RGB(192,0,0) |

3. Coller ce code dans le module du formulaire :

```vba
Option Explicit

Private Sub UserForm_Initialize()
    Me.Caption = "Depenses - " & ValeurParam("NomEntreprise", "Mon Entreprise")
    ChargerCategories
    ChargerModesPaiement
    txtDateDu.Text = Format$(DateSerial(Year(Date), Month(Date), 1), "dd/mm/yyyy")
    txtDateAu.Text = Format$(Date, "dd/mm/yyyy")
    ChargerDepenses
End Sub

Private Sub ChargerCategories()
    Dim lo As ListObject, i As Long, v As Variant
    Dim c As Collection

    cboCategorie.Clear
    cboCategorie.AddItem "LOYER"
    cboCategorie.AddItem "SALAIRES"
    cboCategorie.AddItem "ELECTRICITE"
    cboCategorie.AddItem "EAU"
    cboCategorie.AddItem "TRANSPORT"
    cboCategorie.AddItem "CARBURANT"
    cboCategorie.AddItem "FOURNITURES"
    cboCategorie.AddItem "IMPOTS"
    cboCategorie.AddItem "MAINTENANCE"
    cboCategorie.AddItem "COMMUNICATION"
    cboCategorie.AddItem "AUTRES"

    Set c = New Collection
    Set lo = ObtenirTable("tDepenses")
    If Not lo.DataBodyRange Is Nothing Then
        On Error Resume Next
        For i = 1 To lo.DataBodyRange.Rows.Count
            c.Add CStr(LireValeur(lo, i, "Categorie")), CStr(LireValeur(lo, i, "Categorie"))
        Next i
        On Error GoTo 0
    End If
    For Each v In c
        cboCategorie.AddItem v
    Next v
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

Private Function DatesValides(ByRef d1 As Date, ByRef d2 As Date) As Boolean
    If Not IsDate(txtDateDu.Text) Or Not IsDate(txtDateAu.Text) Then
        lblMessage.Caption = "Dates invalides (format jj/mm/aaaa)."
        Exit Function
    End If
    d1 = DateValue(txtDateDu.Text)
    d2 = DateValue(txtDateAu.Text)
    If d2 < d1 Then
        lblMessage.Caption = "La date de fin precede la date de debut."
        Exit Function
    End If
    DatesValides = True
End Function

Private Sub ChargerDepenses()
    Dim d1 As Date, d2 As Date, donnees As Variant

    If Not DatesValides(d1, d2) Then Exit Sub

    donnees = modDepenses.ListerDepenses(d1, d2)
    lstDepenses.Clear
    If IsArray(donnees) Then lstDepenses.List = donnees

    lblTotalPeriode.Caption = "Total periode : " & _
        FormaterMontant(modDepenses.TotalDepenses(d1, d2))
End Sub

Private Sub cmdEnregistrer_Click()
    Dim montant As Double

    lblMessage.Caption = ""

    If Not TexteValide(cboCategorie.Text) Then
        lblMessage.Caption = "La categorie est obligatoire."
        Exit Sub
    End If
    If Not TexteValide(txtMontant.Text) Or Not IsNumeric(txtMontant.Text) Then
        lblMessage.Caption = "Montant invalide."
        Exit Sub
    End If
    montant = CDbl(txtMontant.Text)
    If montant <= 0 Then
        lblMessage.Caption = "Le montant doit etre superieur a 0."
        Exit Sub
    End If
    If Not ModePaiementValide(cboModePaiement.Text) Then
        lblMessage.Caption = "Veuillez selectionner le mode de paiement."
        Exit Sub
    End If

    If modDepenses.EnregistrerDepense(cboCategorie.Text, txtDescription.Text, _
        montant, cboModePaiement.Text) Then
        MsgBox "Depense enregistree.", vbInformation, "Depenses"
        cboCategorie.Text = ""
        txtDescription.Text = ""
        txtMontant.Text = ""
        ChargerDepenses
    Else
        lblMessage.Caption = modDepenses.DernierMessage
    End If
End Sub

Private Sub cmdFiltrer_Click()
    lblMessage.Caption = ""
    ChargerDepenses
End Sub

Private Sub cmdFermer_Click()
    Unload Me
End Sub
```

---

## 4. Tests de l'Étape 7

Connecté en tant qu'**admin**.

| # | Test | Résultat attendu |
|---|---|---|
| T1 | Caisse → `Ouverture de caisse` : fond 50 000 | Ligne `OUVERTURE` dans `tCaisse` ; solde global et du jour = 50 000 ; bouton Ouverture désactivé, Clôture activée |
| T2 | Vendre un produit en `ESPECES` (Étape 6), revenir sur la caisse → `Rafraîchir` | Solde du jour augmenté du montant encaissé ; opération visible dans la liste du jour |
| T3 | Dépenses → dépense `TRANSPORT` 5 000 en `ESPECES`, description « Livraison » | `tDepenses` : 1 ligne avec référence `DEP-…` ; `tCaisse` : 1 ligne `DECAISSEMENT`/`DEPENSE` même référence ; total période = 5 000 |
| T4 | Caisse → `Décaissement` : 1 000 000 en `ESPECES` | Refusé : « Solde insuffisant en ESPECES » |
| T5 | Dépense de 1 000 000 en `WAVE` (mode sans mouvement) | Refusée : solde WAVE insuffisant |
| T6 | Créer une vente **crédit** (Étape 6) puis Caisse → `Régler un client` : numéro, montant partiel | Solde augmenté ; dette client (Étape 4) diminuée ; statut `PARTIELLE` |
| T7 | Créer un achat **non soldé** (Étape 5) puis Caisse → `Régler un fournisseur` | Solde diminué ; dette fournisseur diminuée ; statut mis à jour |
| T8 | Caisse → `Clôture journalière` | Résumé affiché (encaissements, décaissements, solde du jour, solde global) ; ligne `CLOTURE` avec Montant = 0 ; nouvelle clôture refusée |
| T9 | `? modCaisse.SoldeCaisse("ORANGE_MONEY")` après opérations OM | Cohérent avec les mouvements OM uniquement |
| T10 | Feuille `JOURNAL_ACTIVITES` | OUVERTURE_CAISSE, ENCAISSEMENT/DECAISSEMENT, REGLEMENT_CLIENT, REGLEMENT_FOURNISSEUR, CREATION_DEPENSE, CLOTURE_JOURNEE |
| T11 | Se connecter avec `caisse1` | Boutons **Caisse** et **Dépenses** actifs et opérationnels |

- [ ] Tous les tests passent
- [ ] Aucun décaissement n'a pu dépasser le solde de son mode de paiement

## 5. Notes

- Les règlements des étapes 5-6 (payés à la saisie) ont déjà écrit leurs lignes
  caisse : `modCaisse` centralise les opérations manuelles, les dépenses et les
  règlements ultérieurs — le solde reflète donc tout l'historique financier.
- La ligne `CLOTURE` porte `Montant = 0` volontairement : le résumé est dans la
  description, le solde n'est jamais faussé.
- Étape suivante (Étape 8) : **Tableau de bord & Rapports** — indicateurs
  (CA jour/mois, achats, valeur du stock, bénéfice réel, dépenses, dettes),
  graphiques dynamiques et rapports filtrables par période.
