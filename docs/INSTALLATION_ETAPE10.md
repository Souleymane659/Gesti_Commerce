# ÉTAPE 10 — Inventaire physique du stock

## Objectif

Ajouter la gestion de l'**inventaire physique** : comparaison du stock théorique
(tStocks) au stock réellement compté, calcul des écarts valorisés au prix d'achat,
régularisation automatique du stock à la validation, historique complet.

Fonctionnement en 3 temps :

1. **Démarrer** : l'inventaire fige le stock théorique de tous les produits actifs
   (un seul inventaire EN_COURS à la fois).
2. **Compter** : saisie de la quantité réellement présente, produit par produit
   (les lignes non comptées sont ignorées à la validation).
3. **Valider** : chaque écart régularise le stock via `modStocks.AjusterStock`
   (donc historisé dans `tMouvementsStock` — règle 7), les écarts sont valorisés
   au prix d'achat et l'inventaire est clos.

Un inventaire **VALIDÉ ne peut pas être annulé** (le stock a déjà été régularisé) :
une correction se fait par un nouvel inventaire ou un ajustement manuel.

**Réservé à l'ADMINISTRATEUR** : le module `INVENTAIRES` n'est pas dans la liste
des permissions du CAISSIER (refus automatique).

---

## 1. Importer / remplacer les modules

Dans l'éditeur VBA (`Alt + F11`) :

1. **Importez** `src/modInventaire.bas` (Fichier > Importer un fichier…).
2. **Remplacez** les modules mis à jour (clic droit sur le module > *Supprimer…*
   > répondre **Non** à l'export, puis réimporter la nouvelle version) :
   - `modInstallation.bas` — ajoute les feuilles INVENTAIRES / DETAILS_INVENTAIRES
     et les tables `tInventaires` / `tInventaireLignes`. **Correction importante** :
     `InstallerApplication` appelle désormais réellement `MasquerFeuillesTechniques`
     et `ProtegerFeuillesDonnees` (dans l'Étape 9, ces procédures existaient mais
     n'étaient jamais appelées : le mode production ne masquait pas les feuilles).
   - `modConnexion.bas` — le menu ouvre désormais `frmInventaire` pour INVENTAIRES.
3. Relancez `Alt + F8` > `InstallerApplication` > Exécuter : les 2 nouvelles
   feuilles et tables sont créées, sans toucher aux données existantes.

---

## 2. Créer le UserForm `frmInventaire`

Dans l'éditeur VBA : **Insertion > UserForm**, puis dans la fenêtre Propriétés
(F4) : **(Name) = `frmInventaire`**, **Caption = `Inventaire physique`**,
**Width = 620**, **Height = 560**.

Ajoutez les contrôles suivants (les noms doivent être **exactement** ceux-là) :

### Zone « Inventaire en cours »

| Contrôle | Nom | Propriétés |
|----------|-----|------------|
| Frame | fraEnCours | Caption = `Inventaire en cours` ; Left 12, Top 8, Width 590, Height 70 |
| Label (dans fraEnCours) | lblNumero | Caption = `Aucun inventaire en cours` ; Left 12, Top 22, Width 300 |
| Label (dans fraEnCours) | lblDate | Caption = `` ; Left 320, Top 22, Width 140 |
| Label (dans fraEnCours) | lblProgression | Caption = `` ; Left 12, Top 46, Width 440 |
| CommandButton (dans fraEnCours) | cmdAnnuler | Caption = `Annuler l'inventaire` ; Left 470, Top 40, Width 110, Height 24 |

### Zone « Comptage »

| Contrôle | Nom | Propriétés |
|----------|-----|------------|
| Label | lblProduit | Caption = `Produit :` ; Left 12, Top 88, Width 60 |
| ComboBox | cboProduit | Left 80, Top 84, Width 300 ; Style = 2 (fmStyleDropDownList) |
| Label | lblTheorique | Caption = `Théorique :` ; Left 395, Top 88, Width 70 |
| TextBox | txtTheorique | Left 470, Top 84, Width 70 ; Enabled = False |
| Label | lblCompte | Caption = `Compté :` ; Left 12, Top 118, Width 60 |
| TextBox | txtCompte | Left 80, Top 114, Width 90 |
| CommandButton | cmdCompter | Caption = `Enregistrer le comptage` ; Left 185, Top 112, Width 175, Height 24 |

### Zones « Lignes » et « Historique » (avec PageControl ou deux cadres)

Pour rester simple : un **TabStrip n'est pas nécessaire**. Utilisez deux cadres
superposés et un bouton à bascule :

| Contrôle | Nom | Propriétés |
|----------|-----|------------|
| Frame | fraLignes | Caption = `Lignes de l'inventaire sélectionné` ; Left 12, Top 148, Width 590, Height 240 |
| ListBox (dans fraLignes) | lstLignes | Left 10, Top 16, Width 565, Height 205 ; ColumnCount = 6 ; ColumnWidths = `70;200;55;55;50;80` |
| CommandButton | cmdAfficherHistorique | Caption = `Voir l'historique` ; Left 12, Top 396, Width 130, Height 24 |
| CommandButton | cmdAfficherLignes | Caption = `Voir les lignes` ; Left 150, Top 396, Width 120, Height 24 |
| Frame | fraValidation | Caption = `Validation` ; Left 280, Top 390, Width 322, Height 90 |
| Label (dans fraValidation) | lblObservations | Caption = `Observations :` ; Left 10, Top 20, Width 90 |
| TextBox (dans fraValidation) | txtObservations | Left 105, Top 16, Width 200, Height 40 ; MultiLine = True ; EnterKeyBehavior = True |
| CommandButton (dans fraValidation) | cmdValider | Caption = `VALIDER L'INVENTAIRE` ; Left 105, Top 60, Width 200, Height 24 |

### Zone « Historique »

| Contrôle | Nom | Propriétés |
|----------|-----|------------|
| Frame | fraHistorique | Caption = `Historique des inventaires` ; Left 12, Top 148, Width 590, Height 240 ; Visible = False |
| ListBox (dans fraHistorique) | lstHistorique | Left 10, Top 16, Width 565, Height 205 ; ColumnCount = 8 ; ColumnWidths = `80;70;60;45;45;45;80;70` |

### Boutons du bas

| Contrôle | Nom | Propriétés |
|----------|-----|------------|
| CommandButton | cmdDemarrer | Caption = `Démarrer un inventaire` ; Left 12, Top 492, Width 170, Height 26 |
| CommandButton | cmdFermer | Caption = `Fermer` ; Left 520, Top 492, Width 82, Height 26 |

### Code complet du formulaire

Clic droit sur `frmInventaire` > **Afficher le code**, et collez **tout** ceci :

```vba
Option Explicit

Private mNumero As String

Private Sub UserForm_Initialize()
    Me.cmdAfficherLignes.Visible = False
    Me.fraHistorique.Visible = False
    Me.fraLignes.Visible = True
    ChargerEtat
    ChargerProduits
    ChargerHistorique
End Sub

Private Sub ChargerEtat()
    mNumero = modInventaire.InventaireEnCours()

    Me.lstLignes.Clear
    Me.txtTheorique.Value = ""
    Me.txtCompte.Value = ""

    If Len(mNumero) > 0 Then
        Me.lblNumero.Caption = "Inventaire " & mNumero
        Me.lblDate.Caption = Format$(Now, "dd/mm/yyyy hh:mm")
        ActualiserProgression
        Me.cmdDemarrer.Enabled = False
        Me.cmdAnnuler.Enabled = True
        Me.cmdValider.Enabled = True
        ChargerLignes mNumero
    Else
        Me.lblNumero.Caption = "Aucun inventaire en cours"
        Me.lblDate.Caption = ""
        Me.lblProgression.Caption = ""
        Me.cmdDemarrer.Enabled = True
        Me.cmdAnnuler.Enabled = False
        Me.cmdValider.Enabled = False
    End If
End Sub

Private Sub ActualiserProgression()
    Dim comptes As Long, total As Long
    modInventaire.ProgressionInventaire mNumero, comptes, total
    Me.lblProgression.Caption = "Progression : " & comptes & " / " & total & _
        " produit(s) compté(s)"
End Sub

Private Sub ChargerProduits()
    Dim donnees As Variant
    Dim i As Long

    Me.cboProduit.Clear
    donnees = modStocks.ListerStock()
    If IsEmpty(donnees) Then Exit Sub

    For i = 1 To UBound(donnees, 1)
        Me.cboProduit.AddItem donnees(i, 1) & " - " & donnees(i, 2)
    Next i
End Sub

Private Sub cboProduit_Change()
    Dim donnees As Variant
    Dim i As Long, code As String

    Me.txtTheorique.Value = ""
    If Me.cboProduit.ListIndex < 0 Then Exit Sub

    code = Left$(Me.cboProduit.Value, InStr(Me.cboProduit.Value, " - ") - 1)
    donnees = modStocks.ListerStock()
    If IsEmpty(donnees) Then Exit Sub

    For i = 1 To UBound(donnees, 1)
        If donnees(i, 1) = code Then
            Me.txtTheorique.Value = Format$(donnees(i, 3), "#,##0")
            Exit Sub
        End If
    Next i
End Sub

Private Sub cmdDemarrer_Click()
    Dim numero As String

    numero = modInventaire.DemarrerInventaire(Me.txtObservations.Value)
    If Len(numero) = 0 Then
        MsgBox modInventaire.DernierMessage, vbExclamation, "Inventaire"
        Exit Sub
    End If

    Me.txtObservations.Value = ""
    ChargerEtat
    MsgBox "Inventaire " & numero & " démarré : comptez chaque produit " & _
        "puis enregistrez les quantités.", vbInformation, "Inventaire"
End Sub

Private Sub cmdCompter_Click()
    Dim code As String, quantite As Double

    If Len(mNumero) = 0 Then
        MsgBox "Démarrez d'abord un inventaire.", vbExclamation, "Inventaire"
        Exit Sub
    End If
    If Me.cboProduit.ListIndex < 0 Then
        MsgBox "Sélectionnez un produit.", vbExclamation, "Inventaire"
        Exit Sub
    End If
    If Not IsNumeric(Me.txtCompte.Value) Then
        MsgBox "Saisissez la quantité comptée (nombre positif).", vbExclamation, "Inventaire"
        Exit Sub
    End If
    quantite = CDbl(Me.txtCompte.Value)
    If quantite < 0 Then
        MsgBox "La quantité comptée ne peut pas être négative.", vbExclamation, "Inventaire"
        Exit Sub
    End If

    code = Left$(Me.cboProduit.Value, InStr(Me.cboProduit.Value, " - ") - 1)
    If Not modInventaire.CompterProduit(mNumero, code, quantite) Then
        MsgBox modInventaire.DernierMessage, vbExclamation, "Inventaire"
        Exit Sub
    End If

    Me.txtCompte.Value = ""
    ActualiserProgression
    ChargerLignes mNumero
End Sub

Private Sub cmdValider_Click()
    Dim reponse As VbMsgBoxResult

    If Len(mNumero) = 0 Then Exit Sub

    reponse = MsgBox("Valider l'inventaire " & mNumero & " ?" & vbCrLf & vbCrLf & _
        "Le stock sera ajusté à la quantité comptée pour chaque produit compté " & _
        "(les écarts seront historisés). Cette action est irréversible.", _
        vbYesNo + vbQuestion, "Validation de l'inventaire")
    If reponse = vbNo Then Exit Sub

    If Not modInventaire.ValiderInventaire(mNumero) Then
        MsgBox modInventaire.DernierMessage, vbExclamation, "Inventaire"
        Exit Sub
    End If

    MsgBox modInventaire.DernierMessage, vbInformation, "Inventaire"
    ChargerEtat
    ChargerHistorique
End Sub

Private Sub cmdAnnuler_Click()
    Dim reponse As VbMsgBoxResult

    If Len(mNumero) = 0 Then Exit Sub
    reponse = MsgBox("Annuler l'inventaire " & mNumero & " ? Aucun stock ne sera modifié.", _
        vbYesNo + vbQuestion, "Annulation de l'inventaire")
    If reponse = vbNo Then Exit Sub

    If Not modInventaire.AnnulerInventaire(mNumero) Then
        MsgBox modInventaire.DernierMessage, vbExclamation, "Inventaire"
        Exit Sub
    End If

    ChargerEtat
    ChargerHistorique
End Sub

Private Sub cmdAfficherHistorique_Click()
    Me.fraHistorique.Visible = True
    Me.fraLignes.Visible = False
    Me.cmdAfficherHistorique.Visible = False
    Me.cmdAfficherLignes.Visible = True
    ChargerHistorique
End Sub

Private Sub cmdAfficherLignes_Click()
    Me.fraHistorique.Visible = False
    Me.fraLignes.Visible = True
    Me.cmdAfficherLignes.Visible = False
    Me.cmdAfficherHistorique.Visible = True
    If Len(mNumero) > 0 Then ChargerLignes mNumero
End Sub

Private Sub lstHistorique_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    If Me.lstHistorique.ListIndex < 0 Then Exit Sub
    Me.fraHistorique.Visible = False
    Me.fraLignes.Visible = True
    Me.cmdAfficherLignes.Visible = False
    Me.cmdAfficherHistorique.Visible = True
    ChargerLignes Me.lstHistorique.List(Me.lstHistorique.ListIndex, 0)
End Sub

Private Sub ChargerLignes(ByVal numero As String)
    Dim donnees As Variant
    Dim i As Long

    Me.lstLignes.Clear
    donnees = modInventaire.LignesInventaire(numero)
    If IsEmpty(donnees) Then Exit Sub

    For i = 1 To UBound(donnees, 1)
        With Me.lstLignes
            .AddItem donnees(i, 1)
            .List(.ListCount - 1, 1) = donnees(i, 2)
            .List(.ListCount - 1, 2) = Format$(donnees(i, 3), "#,##0")
            .List(.ListCount - 1, 3) = IIf(donnees(i, 4) = "", "—", Format$(donnees(i, 4), "#,##0"))
            .List(.ListCount - 1, 4) = Format$(donnees(i, 5), "#,##0")
            .List(.ListCount - 1, 5) = Format$(donnees(i, 6), "#,##0")
        End With
    Next i
End Sub

Private Sub ChargerHistorique()
    Dim donnees As Variant
    Dim i As Long

    Me.lstHistorique.Clear
    donnees = modInventaire.ListerInventaires()
    If IsEmpty(donnees) Then Exit Sub

    For i = 1 To UBound(donnees, 1)
        With Me.lstHistorique
            .AddItem donnees(i, 1)
            .List(.ListCount - 1, 1) = Format$(donnees(i, 2), "dd/mm/yyyy hh:mm")
            .List(.ListCount - 1, 2) = donnees(i, 3)
            .List(.ListCount - 1, 3) = donnees(i, 4)
            .List(.ListCount - 1, 4) = donnees(i, 5)
            .List(.ListCount - 1, 5) = donnees(i, 6)
            .List(.ListCount - 1, 6) = Format$(donnees(i, 7), "#,##0")
            .List(.ListCount - 1, 7) = donnees(i, 8)
        End With
    Next i
End Sub

Private Sub cmdFermer_Click()
    Unload Me
End Sub
```

---

## 3. Ajouter le bouton dans le menu principal

Sur `frmMenuPrincipal`, ajoutez un bouton **`cmdInventaires`** (Caption :
`Inventaires`, placé à côté de Stocks) avec ce code :

```vba
Private Sub cmdInventaires_Click()
    modConnexion.OuvrirModule "INVENTAIRES"
End Sub
```

(Rappel : après modification du formulaire, remplacez bien le nom du contrôle,
sinon le bouton ne réagit pas.)

---

## 4. Tests de l'étape 10

| # | Test | Procédure | Résultat attendu |
|---|------|-----------|------------------|
| T1 | Installation | Réexécuter `InstallerApplication` | Feuilles INVENTAIRES et DETAILS_INVENTAIRES créées avec leurs tables ; aucune donnée existante perdue ; aucune erreur |
| T2 | Démarrage | Menu > Inventaires > `Démarrer un inventaire` | Numéro `INV-<année>-0001` ; une ligne par produit actif avec le stock théorique ; statut EN_COURS dans INVENTAIRES |
| T3 | Un seul à la fois | Cliquer à nouveau sur `Démarrer un inventaire` (bouton désactivé) ou exécuter `modInventaire.DemarrerInventaire` depuis Alt+F8 | Message : « Un inventaire est déjà en cours… » |
| T4 | Comptage invalide | Saisir une quantité négative | Message : « ne peut pas être négative » ; rien n'est enregistré |
| T5 | Comptage avec écart | Pour un produit : compter 3 unités de moins que le théorique, enregistrer | Ligne mise à jour dans DETAILS_INVENTAIRES ; progression 1/N |
| T6 | Validation | `VALIDER L'INVENTAIRE` > confirmer | Dans STOCKS : quantité = quantité comptée ; dans MOUVEMENTS_STOCK : mouvement AJUSTEMENT avec référence « Inventaire INV-… » ; statut VALIDÉE ; écarts et valeur des écarts renseignés |
| T7 | Non compté = ignoré | Laisser 2 produits non comptés puis valider | Ces lignes restent sans écart et leur stock est inchangé |
| T8 | Annulation | Démarrer un 2ᵉ inventaire, l'annuler | Statut ANNULEE ; stock inchangé ; on peut redémarrer un inventaire |
| T9 | Validé non annulable | Exécuter `modInventaire.AnnulerInventaire "<numéro validé>"` | Message : « Seul un inventaire EN_COURS peut être annulé » |
| T10 | Permissions | Connexion CAISSIER > Inventaires | Accès refusé ; en ADMINISTRATEUR : accès OK |

Astuce de test pour T6 : vendez d'abord 3 unités d'un produit **sans** les recompter
dans l'inventaire pour voir un écart positif… ou simplement comptez moins que le
théorique (T5) : à la validation, `tMouvementsStock` doit montrer un AJUSTEMENT
négatif et le stock final = quantité comptée.

---

## 5. Points de conception

- **Le stock théorique est figé au démarrage** : si des ventes/achats ont lieu
  pendant le comptage, la validation compare à la quantité comptée et ajuste
  depuis le stock **actuel** — le stock final correspond toujours au comptage.
  Pour un inventaire fiable, faites-le hors heures d'ouverture ou figez les ventes.
- **Valorisation au prix d'achat** : `ValeurEcart = écart × PrixAchat` (même
  convention que le bénéfice au coût réel — règle 9). Un écart négatif est une
  perte, un écart positif un surplus.
- **Chaque régularisation passe par `modStocks.AjusterStock`** : historisation
  obligatoire (règle 7), aucun accès direct aux feuilles.
- **Tout est journalisé** : démarrage, comptages, validation, annulation
  (JOURNAL_ACTIVITES).
