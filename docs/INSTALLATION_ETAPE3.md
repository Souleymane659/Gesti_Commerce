# Guide d'installation et de tests — Étape 3 (Produits & Stocks)

Prérequis : Étapes 1 et 2 installées et testées (`frmConnexion` et
`frmMenuPrincipal` fonctionnels, connexion admin opérationnelle).

Cette étape installe :

- `src/modProduits.bas` — catalogue produits : création, modification,
  désactivation/réactivation, anti-doublons, stock initial ;
- `src/modStocks.bas` — mouvements de stock : entrées, sorties, ajustements,
  retours clients, historisation systématique, alertes de seuil ;
- **frmProduits** — gestion des produits (admin uniquement) ;
- **frmStocks** — consultation et mouvements de stock (admin et caissier) ;
- mise à jour de `modConnexion` : les boutons **Produits** et **Stocks** du menu
  ouvrent désormais les formulaires.

---

## 1. Importer / mettre à jour les modules

Dans l'éditeur VBA (Alt+F11) :

1. **Fichier → Importer un fichier…** : `src/modProduits.bas`,
   puis `src/modStocks.bas`.
2. **Remplacer l'ancien `modConnexion`** : clic droit sur `modConnexion` →
   *Remove modConnexion…* (répondre **Non** à l'export), puis importer le nouveau
   `src/modConnexion.bas`.

## 2. Créer le formulaire frmProduits

1. **Insertion → UserForm** :
   - `(Name)` : `frmProduits`
   - `Caption` : `Produits`
   - `StartUpPosition` : `1 - CenterOwner`
   - Taille conseillée : environ **520 x 430** points.
2. Contrôles (noms exacts) :

| Contrôle | Nom | Propriétés principales |
|---|---|---|
| Label | `lblTitre` | Caption `GESTION DES PRODUITS` (gras, 14) |
| TextBox | `txtRecherche` | Recherche par code, désignation ou catégorie |
| CommandButton | `cmdRechercher` | Caption `Rechercher` |
| ListBox | `lstProduits` | `ColumnCount` : `8` ; `ColumnWidths` : `60 pt;170 pt;90 pt;70 pt;70 pt;55 pt;55 pt;45 pt` |
| Frame | `fraDetails` | Caption `Détails du produit` |
| Label | `lblCode` | Caption `Code :` (dans fraDetails) |
| TextBox | `txtCode` | `Locked` : `True` (généré automatiquement) |
| Label | `lblDesignation` | Caption `Désignation :` |
| TextBox | `txtDesignation` | |
| Label | `lblCategorie` | Caption `Catégorie :` |
| ComboBox | `cboCategorie` | Style par défaut (saisie libre + liste) |
| Label | `lblUnite` | Caption `Unité :` |
| TextBox | `txtUnite` | |
| Label | `lblPrixAchat` | Caption `Prix d'achat :` |
| TextBox | `txtPrixAchat` | |
| Label | `lblPrixVente` | Caption `Prix de vente :` |
| TextBox | `txtPrixVente` | |
| Label | `lblSeuil` | Caption `Seuil d'alerte :` |
| TextBox | `txtSeuilAlerte` | |
| Label | `lblStockInitial` | Caption `Stock initial :` |
| TextBox | `txtStockInitial` | Visible uniquement en mode « Nouveau » |
| Label | `lblStockActuel` | Caption vide (affiche le stock disponible) |
| CommandButton | `cmdNouveau` | Caption `Nouveau` |
| CommandButton | `cmdEnregistrer` | Caption `Enregistrer` |
| CommandButton | `cmdDesactiver` | Caption `Désactiver` |
| CommandButton | `cmdFermer` | Caption `Fermer` |
| Label | `lblMessage` | Caption vide ; ForeColor : RGB(192,0,0) |

   Placer tous les champs de saisie **dans** le cadre `fraDetails`.

3. Coller ce code dans le module du formulaire :

```vba
Option Explicit

Private mMode As String        ' "", "AJOUT", "MODIFICATION"
Private mCodeCourant As String

Private Sub UserForm_Initialize()
    Me.Caption = "Produits - " & ValeurParam("NomEntreprise", "Mon Entreprise")
    ChargerCategories
    ModeConsultation
    ChargerListe ""
End Sub

Private Sub ChargerCategories()
    Dim lo As ListObject, i As Long, v As Variant
    Dim c As Collection

    Set c = New Collection
    Set lo = ObtenirTable("tProduits")

    If Not lo.DataBodyRange Is Nothing Then
        On Error Resume Next
        For i = 1 To lo.DataBodyRange.Rows.Count
            If CBool(LireValeur(lo, i, "Actif")) Then
                c.Add CStr(LireValeur(lo, i, "Categorie")), _
                    CStr(LireValeur(lo, i, "Categorie"))
            End If
        Next i
        On Error GoTo 0
    End If

    cboCategorie.Clear
    For Each v In c
        If Len(v) > 0 Then cboCategorie.AddItem v
    Next v
End Sub

Private Sub ChargerListe(ByVal motCle As String)
    Dim lo As ListObject, i As Long, n As Long
    Dim donnees() As Variant

    motCle = LCase$(Trim$(motCle))
    Set lo = ObtenirTable("tProduits")

    n = 0
    If Not lo.DataBodyRange Is Nothing Then
        For i = 1 To lo.DataBodyRange.Rows.Count
            If LigneCorrespond(lo, i, motCle) Then n = n + 1
        Next i
    End If

    lstProduits.Clear
    If n = 0 Then
        lblMessage.Caption = "Aucun produit trouve."
        Exit Sub
    End If

    ReDim donnees(1 To n, 1 To 8)
    n = 0
    For i = 1 To lo.DataBodyRange.Rows.Count
        If LigneCorrespond(lo, i, motCle) Then
            n = n + 1
            donnees(n, 1) = CStr(LireValeur(lo, i, "CodeProduit"))
            donnees(n, 2) = CStr(LireValeur(lo, i, "Designation"))
            donnees(n, 3) = CStr(LireValeur(lo, i, "Categorie"))
            donnees(n, 4) = LireValeur(lo, i, "PrixAchat")
            donnees(n, 5) = LireValeur(lo, i, "PrixVente")
            donnees(n, 6) = modStocks.QuantiteDisponible(CStr(donnees(n, 1)))
            donnees(n, 7) = LireValeur(lo, i, "SeuilAlerte")
            If CBool(LireValeur(lo, i, "Actif")) Then
                donnees(n, 8) = "OUI"
            Else
                donnees(n, 8) = "NON"
            End If
        End If
    Next i

    lstProduits.List = donnees
    lblMessage.Caption = n & " produit(s)."
End Sub

Private Function LigneCorrespond(ByVal lo As ListObject, ByVal i As Long, _
    ByVal motCle As String) As Boolean

    Dim texte As String

    texte = LCase$(CStr(LireValeur(lo, i, "CodeProduit")) & " " & _
        CStr(LireValeur(lo, i, "Designation")) & " " & _
        CStr(LireValeur(lo, i, "Categorie")))

    If Len(motCle) = 0 Then
        LigneCorrespond = True
    Else
        LigneCorrespond = (InStr(1, texte, motCle, vbTextCompare) > 0)
    End If
End Function

Private Sub lstProduits_Click()
    Dim i As Long

    If lstProduits.ListIndex < 0 Then Exit Sub
    mCodeCourant = CStr(lstProduits.List(lstProduits.ListIndex, 0))

    i = IndiceLigne("tProduits", "CodeProduit", mCodeCourant)
    If i = 0 Then Exit Sub

    ChargerDetails i
    ModeSaisie "MODIFICATION"
End Sub

Private Sub ChargerDetails(ByVal i As Long)
    Dim lo As ListObject

    Set lo = ObtenirTable("tProduits")
    txtCode.Text = CStr(LireValeur(lo, i, "CodeProduit"))
    txtDesignation.Text = CStr(LireValeur(lo, i, "Designation"))
    cboCategorie.Text = CStr(LireValeur(lo, i, "Categorie"))
    txtUnite.Text = CStr(LireValeur(lo, i, "Unite"))
    txtPrixAchat.Text = CStr(LireValeur(lo, i, "PrixAchat"))
    txtPrixVente.Text = CStr(LireValeur(lo, i, "PrixVente"))
    txtSeuilAlerte.Text = CStr(LireValeur(lo, i, "SeuilAlerte"))
    lblStockActuel.Caption = "Stock disponible : " & _
        modStocks.QuantiteDisponible(txtCode.Text)

    If CBool(LireValeur(lo, i, "Actif")) Then
        cmdDesactiver.Caption = "Desactiver"
    Else
        cmdDesactiver.Caption = "Reactiver"
    End If
End Sub

Private Sub ModeConsultation()
    mMode = ""
    mCodeCourant = ""
    fraDetails.Enabled = False
    cmdEnregistrer.Enabled = False
    cmdDesactiver.Enabled = False
    lblMessage.Caption = ""
End Sub

Private Sub ModeSaisie(ByVal modeSaisie As String)
    mMode = modeSaisie
    fraDetails.Enabled = True
    cmdEnregistrer.Enabled = True
    cmdDesactiver.Enabled = (modeSaisie = "MODIFICATION")
    lblStockInitial.Visible = (modeSaisie = "AJOUT")
    txtStockInitial.Visible = (modeSaisie = "AJOUT")
End Sub

Private Sub cmdNouveau_Click()
    mCodeCourant = ""
    txtCode.Text = GenererCode("PRD", "tProduits", "CodeProduit")
    txtDesignation.Text = ""
    txtUnite.Text = ""
    txtPrixAchat.Text = "0"
    txtPrixVente.Text = "0"
    txtSeuilAlerte.Text = "0"
    txtStockInitial.Text = "0"
    lblStockActuel.Caption = "Nouveau produit"
    ModeSaisie "AJOUT"
    txtDesignation.SetFocus
End Sub

Private Sub cmdRechercher_Click()
    ChargerListe txtRecherche.Text
End Sub

Private Function NombreDe(ByVal txt As MSForms.TextBox, _
    ByRef valeur As Double) As Boolean

    If Not TexteValide(txt.Text) Then Exit Function
    If Not IsNumeric(txt.Text) Then Exit Function
    valeur = CDbl(txt.Text)
    NombreDe = True
End Function

Private Sub cmdEnregistrer_Click()
    Dim prixAchat As Double, prixVente As Double, seuil As Double
    Dim stockInit As Double, code As String

    If Not NombreDe(txtPrixAchat, prixAchat) Then
        lblMessage.Caption = "Prix d'achat invalide."
        Exit Sub
    End If
    If Not NombreDe(txtPrixVente, prixVente) Then
        lblMessage.Caption = "Prix de vente invalide."
        Exit Sub
    End If
    If Not NombreDe(txtSeuilAlerte, seuil) Then
        lblMessage.Caption = "Seuil d'alerte invalide."
        Exit Sub
    End If

    If mMode = "AJOUT" Then
        If Not NombreDe(txtStockInitial, stockInit) Then
            lblMessage.Caption = "Stock initial invalide."
            Exit Sub
        End If
        If modProduits.AjouterProduit(txtDesignation.Text, cboCategorie.Text, _
            txtUnite.Text, prixAchat, prixVente, seuil, stockInit, code) Then
            MsgBox "Produit " & code & " enregistre avec succes.", _
                vbInformation, "Produits"
            ChargerListe txtRecherche.Text
            ModeConsultation
        Else
            lblMessage.Caption = modProduits.DernierMessage
        End If

    ElseIf mMode = "MODIFICATION" Then
        If modProduits.ModifierProduit(mCodeCourant, txtDesignation.Text, _
            cboCategorie.Text, txtUnite.Text, prixAchat, prixVente, seuil) Then
            MsgBox "Produit " & mCodeCourant & " modifie.", vbInformation, "Produits"
            ChargerListe txtRecherche.Text
            ModeConsultation
        Else
            lblMessage.Caption = modProduits.DernierMessage
        End If
    End If
End Sub

Private Sub cmdDesactiver_Click()
    If Len(mCodeCourant) = 0 Then Exit Sub
    If MsgBox("Confirmer l'operation sur le produit " & mCodeCourant & " ?", _
        vbYesNo + vbQuestion, "Confirmation") = vbNo Then Exit Sub

    If cmdDesactiver.Caption = "Desactiver" Then
        If Not modProduits.DesactiverProduit(mCodeCourant) Then
            MsgBox modProduits.DernierMessage, vbExclamation, "Produits"
            Exit Sub
        End If
        MsgBox "Produit desactive.", vbInformation, "Produits"
    Else
        If Not modProduits.ReactiverProduit(mCodeCourant) Then
            MsgBox modProduits.DernierMessage, vbExclamation, "Produits"
            Exit Sub
        End If
        MsgBox "Produit reactive.", vbInformation, "Produits"
    End If

    ChargerListe txtRecherche.Text
    ModeConsultation
End Sub

Private Sub cmdFermer_Click()
    Unload Me
End Sub
```

## 3. Créer le formulaire frmStocks

1. **Insertion → UserForm** :
   - `(Name)` : `frmStocks`
   - `Caption` : `Stocks`
   - `StartUpPosition` : `1 - CenterOwner`
   - Taille conseillée : environ **520 x 470** points.
2. Contrôles :

| Contrôle | Nom | Propriétés principales |
|---|---|---|
| Label | `lblTitre` | Caption `GESTION DES STOCKS` (gras, 14) |
| Label | `lblAlertes` | Caption vide (alertes de seuil / ruptures) |
| ListBox | `lstStocks` | `ColumnCount` : `5` ; `ColumnWidths` : `60 pt;170 pt;70 pt;50 pt;70 pt` |
| Label | `lblMouvements` | Caption `Derniers mouvements du produit selectionne :` |
| ListBox | `lstMouvements` | `ColumnCount` : `7` ; `ColumnWidths` : `95 pt;70 pt;50 pt;50 pt;50 pt;80 pt;70 pt` |
| CommandButton | `cmdEntree` | Caption `Entrée` |
| CommandButton | `cmdSortie` | Caption `Sortie` |
| CommandButton | `cmdAjustement` | Caption `Ajustement` |
| CommandButton | `cmdRetourClient` | Caption `Retour client` |
| CommandButton | `cmdRafraichir` | Caption `Rafraîchir` |
| CommandButton | `cmdFermer` | Caption `Fermer` |

3. Coller ce code dans le module du formulaire :

```vba
Option Explicit

Private mCodeCourant As String

Private Sub UserForm_Initialize()
    Me.Caption = "Stocks - " & ValeurParam("NomEntreprise", "Mon Entreprise")
    RafraichirStocks
End Sub

Private Sub RafraichirStocks()
    Dim donnees As Variant

    donnees = modStocks.ListerStock()
    lstStocks.Clear
    lstMouvements.Clear
    If IsArray(donnees) Then lstStocks.List = donnees

    lblAlertes.Caption = "Alertes : " & modStocks.CompterAlertes & _
        "   |   Ruptures : " & modStocks.CompterRuptures
    mCodeCourant = ""
End Sub

Private Sub lstStocks_Click()
    Dim donnees As Variant

    If lstStocks.ListIndex < 0 Then Exit Sub
    mCodeCourant = CStr(lstStocks.List(lstStocks.ListIndex, 0))

    donnees = modStocks.ListerMouvementsProduit(mCodeCourant)
    lstMouvements.Clear
    If IsArray(donnees) Then lstMouvements.List = donnees
End Sub

Private Function CodeSelectionne() As String
    If lstStocks.ListIndex < 0 Then
        MsgBox "Veuillez d'abord selectionner un produit dans la liste.", _
            vbExclamation, "Stocks"
        Exit Function
    End If
    CodeSelectionne = CStr(lstStocks.List(lstStocks.ListIndex, 0))
End Function

Private Function DemanderQuantite(ByVal titre As String) As Double
    Dim s As String

    DemanderQuantite = -1
    s = InputBox(titre, "Stocks")
    If Not TexteValide(s) Then Exit Function
    If Not IsNumeric(s) Then
        MsgBox "Quantite invalide.", vbExclamation, "Stocks"
        Exit Function
    End If
    DemanderQuantite = CDbl(s)
End Function

Private Sub cmdEntree_Click()
    Dim code As String, q As Double

    code = CodeSelectionne()
    If Len(code) = 0 Then Exit Sub
    q = DemanderQuantite("Quantite a entrer en stock pour " & code & " :")
    If q < 0 Then Exit Sub

    If modStocks.EntrerStock(code, q, "ENTREE_MANUELLE", "", _
        "Entree manuelle de stock") Then
        Journaliser "STOCKS", "ENTREE_MANUELLE", code & " +" & q
        RafraichirStocks
    Else
        MsgBox modStocks.DernierMessage, vbExclamation, "Stocks"
    End If
End Sub

Private Sub cmdSortie_Click()
    Dim code As String, q As Double

    code = CodeSelectionne()
    If Len(code) = 0 Then Exit Sub
    q = DemanderQuantite("Quantite a sortir du stock pour " & code & " :")
    If q < 0 Then Exit Sub

    If modStocks.SortirStock(code, q, "SORTIE_MANUELLE", "", _
        "Sortie manuelle de stock") Then
        Journaliser "STOCKS", "SORTIE_MANUELLE", code & " -" & q
        RafraichirStocks
    Else
        MsgBox modStocks.DernierMessage, vbExclamation, "Stocks"
    End If
End Sub

Private Sub cmdAjustement_Click()
    Dim code As String, q As Double, motif As String

    code = CodeSelectionne()
    If Len(code) = 0 Then Exit Sub
    q = DemanderQuantite("Quantite reelle comptee pour " & code & " :")
    If q < 0 Then Exit Sub
    motif = InputBox("Motif de l'ajustement (obligatoire) :", "Ajustement de stock")

    If modStocks.AjusterStock(code, q, motif) Then
        Journaliser "STOCKS", "AJUSTEMENT", code & " -> " & q
        RafraichirStocks
    Else
        MsgBox modStocks.DernierMessage, vbExclamation, "Stocks"
    End If
End Sub

Private Sub cmdRetourClient_Click()
    Dim code As String, q As Double, reference As String

    code = CodeSelectionne()
    If Len(code) = 0 Then Exit Sub
    q = DemanderQuantite("Quantite retournee par le client pour " & code & " :")
    If q < 0 Then Exit Sub
    reference = InputBox("Numero de vente d'origine (facultatif) :", "Retour client")

    If modStocks.RetourClientStock(code, q, reference, _
        "Retour client enregistre manuellement") Then
        Journaliser "STOCKS", "RETOUR_CLIENT", code & " +" & q
        RafraichirStocks
    Else
        MsgBox modStocks.DernierMessage, vbExclamation, "Stocks"
    End If
End Sub

Private Sub cmdRafraichir_Click()
    RafraichirStocks
End Sub

Private Sub cmdFermer_Click()
    Unload Me
End Sub
```

---

## 4. Tests de l'Étape 3

Se connecter en tant qu'**admin** puis ouvrir le menu principal.

| # | Test | Résultat attendu |
|---|---|---|
| T1 | Menu → Produits → `Nouveau` : désignation `Sucre en poudre 1kg`, catégorie `Alimentation`, unité `Paquet`, achat 750, vente 900, seuil 10, stock initial 50 → `Enregistrer` | Message « Produit PRD000x enregistre » ; feuille `PRODUITS` : nouvelle ligne active ; feuille `STOCKS` : 50 ; feuille `MOUVEMENTS_STOCK` : mouvement `ENTREE` / origine `STOCK_INITIAL` |
| T2 | `Nouveau` avec la même désignation → `Enregistrer` | Refusé : « Un produit actif porte deja cette designation. » |
| T3 | `Nouveau` avec prix de vente 500 et prix d'achat 750 | Refusé : « Le prix de vente ne peut pas etre inferieur au prix d'achat. » |
| T4 | Cliquer le produit créé, changer prix de vente en 950 → `Enregistrer` | Modification acceptée, liste rafraîchie |
| T5 | Menu → Stocks : sélectionner le produit | Liste : code, désignation, disponible, seuil, état `OK` ; la liste des mouvements affiche l'entrée initiale |
| T6 | Stocks → `Entrée` : 20 | Disponible passe à 70 ; mouvement historisé |
| T7 | Stocks → `Sortie` : 100 | Refusé : « Stock insuffisant... » (règle 10) ; stock inchangé |
| T8 | Stocks → `Sortie` : 30 puis `Ajustement` : 35 avec motif `Inventaire` | 40 puis ajustement à 35 (écart -5 historisé) |
| T9 | Stocks → `Retour client` : 5, référence vide | Disponible 40 ; mouvement `RETOUR_CLIENT` |
| T10 | Dans Produits, modifier le seuil à 45, puis ouvrir Stocks | `lblAlertes` affiche 1 alerte ; état du produit `SEUIL` |
| T11 | Dans Produits, `Désactiver` le produit (stock > 0) | Refusé : « il reste ... en stock » ; ramener le stock à 0 (sortie) puis désactiver → accepté, colonne Actif = NON ; bouton devient `Reactiver` |
| T12 | Se déconnecter, se connecter avec `caisse1` (créé à l'Étape 2) | Bouton **Produits** grisé ; bouton **Stocks** actif et opérationnel |
| T13 | Feuille `JOURNAL_ACTIVITES` | Lignes CREATION_PRODUIT, MODIFICATION_PRODUIT, ENTREE_MANUELLE, SORTIE_MANUELLE, AJUSTEMENT, RETOUR_CLIENT, DESACTIVATION_PRODUIT |

- [ ] Tous les tests passent
- [ ] Aucune quantité négative ni sortie supérieure au stock possible

## 5. Notes

- Toute variation de stock passe par `modStocks` : les étapes suivantes (achats,
  ventes) réutiliseront `EntrerStock` / `SortirStock` — la cohérence du stock et
  de son historique est donc garantie dès maintenant.
- Les boutons **Achats** (Étape 5) et **Ventes** (Étape 6) affichent encore un
  message d'attente ; c'est normal.
- Étape suivante (Étape 4) : `modClients` et `modFournisseurs` + formulaires
  (fiches, historiques, dettes).
