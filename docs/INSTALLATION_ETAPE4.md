# Guide d'installation et de tests — Étape 4 (Clients & Fournisseurs)

Prérequis : Étapes 1, 2 et 3 installées et testées.

Cette étape installe :

- `src/modClients.bas` — CRUD clients, historique des achats, dettes ;
- `src/modFournisseurs.bas` — CRUD fournisseurs, historique des achats, montants dus ;
- **frmClients** et **frmFournisseurs** — fiches, recherche, historique, dette ;
- mise à jour de `modConnexion` : les boutons **Clients** et **Fournisseurs** du
  menu ouvrent désormais les formulaires (Clients : admin + caissier ;
  Fournisseurs : admin uniquement).

> Les **règlements** (encaissements clients, paiements fournisseurs) seront
> installés à l'Étape 7 avec la caisse : à ce stade, dettes et historiques sont
> consultables, les ventes/achats qui les alimentent arrivent aux étapes 5 et 6.

---

## 1. Importer / mettre à jour les modules

Dans l'éditeur VBA (Alt+F11) :

1. **Fichier → Importer un fichier…** : `src/modClients.bas`, puis
   `src/modFournisseurs.bas`.
2. **Remplacer l'ancien `modConnexion`** : clic droit sur `modConnexion` →
   *Remove modConnexion…* (répondre **Non** à l'export), puis importer le
   nouveau `src/modConnexion.bas`.

## 2. Créer le formulaire frmClients

1. **Insertion → UserForm** :
   - `(Name)` : `frmClients` — `Caption` : `Clients`
   - `StartUpPosition` : `1 - CenterOwner`
   - Taille conseillée : environ **560 x 480** points.
2. Contrôles (noms exacts) :

| Contrôle | Nom | Propriétés principales |
|---|---|---|
| Label | `lblTitre` | Caption `GESTION DES CLIENTS` (gras, 14) |
| TextBox | `txtRecherche` | Recherche par code, nom ou téléphone |
| CommandButton | `cmdRechercher` | Caption `Rechercher` |
| ListBox | `lstClients` | `ColumnCount` : `6` ; `ColumnWidths` : `55 pt;140 pt;85 pt;130 pt;120 pt;40 pt` |
| Frame | `fraDetails` | Caption `Fiche du client` |
| Label | `lblCode` | Caption `Code :` |
| TextBox | `txtCode` | `Locked` : `True` (généré automatiquement) |
| Label | `lblNom` | Caption `Nom :` |
| TextBox | `txtNom` | |
| Label | `lblTelephone` | Caption `Téléphone :` |
| TextBox | `txtTelephone` | |
| Label | `lblAdresse` | Caption `Adresse :` |
| TextBox | `txtAdresse` | |
| Label | `lblEmail` | Caption `Email :` |
| TextBox | `txtEmail` | |
| Label | `lblDette` | Caption vide (dette actuelle du client) |
| Label | `lblHistorique` | Caption `Historique des achats :` |
| ListBox | `lstHistorique` | `ColumnCount` : `6` ; `ColumnWidths` : `90 pt;95 pt;70 pt;70 pt;70 pt;70 pt` |
| CommandButton | `cmdNouveau` | Caption `Nouveau` |
| CommandButton | `cmdEnregistrer` | Caption `Enregistrer` |
| CommandButton | `cmdDesactiver` | Caption `Désactiver` |
| CommandButton | `cmdFermer` | Caption `Fermer` |
| Label | `lblMessage` | Caption vide ; ForeColor : RGB(192,0,0) |

3. Coller ce code dans le module du formulaire :

```vba
Option Explicit

Private mMode As String        ' "", "AJOUT", "MODIFICATION"
Private mCodeCourant As String

Private Sub UserForm_Initialize()
    Me.Caption = "Clients - " & ValeurParam("NomEntreprise", "Mon Entreprise")
    ModeConsultation
    ChargerListe ""
End Sub

Private Sub ChargerListe(ByVal motCle As String)
    Dim lo As ListObject, i As Long, n As Long
    Dim donnees() As Variant

    motCle = LCase$(Trim$(motCle))
    Set lo = ObtenirTable("tClients")

    n = 0
    If Not lo.DataBodyRange Is Nothing Then
        For i = 1 To lo.DataBodyRange.Rows.Count
            If LigneCorrespond(lo, i, motCle) Then n = n + 1
        Next i
    End If

    lstClients.Clear
    lstHistorique.Clear
    If n = 0 Then
        lblMessage.Caption = "Aucun client trouve."
        Exit Sub
    End If

    ReDim donnees(1 To n, 1 To 6)
    n = 0
    For i = 1 To lo.DataBodyRange.Rows.Count
        If LigneCorrespond(lo, i, motCle) Then
            n = n + 1
            donnees(n, 1) = CStr(LireValeur(lo, i, "CodeClient"))
            donnees(n, 2) = CStr(LireValeur(lo, i, "Nom"))
            donnees(n, 3) = CStr(LireValeur(lo, i, "Telephone"))
            donnees(n, 4) = CStr(LireValeur(lo, i, "Adresse"))
            donnees(n, 5) = CStr(LireValeur(lo, i, "Email"))
            If CBool(LireValeur(lo, i, "Actif")) Then
                donnees(n, 6) = "OUI"
            Else
                donnees(n, 6) = "NON"
            End If
        End If
    Next i

    lstClients.List = donnees
    lblMessage.Caption = n & " client(s)."
End Sub

Private Function LigneCorrespond(ByVal lo As ListObject, ByVal i As Long, _
    ByVal motCle As String) As Boolean

    Dim texte As String

    texte = LCase$(CStr(LireValeur(lo, i, "CodeClient")) & " " & _
        CStr(LireValeur(lo, i, "Nom")) & " " & _
        CStr(LireValeur(lo, i, "Telephone")))

    If Len(motCle) = 0 Then
        LigneCorrespond = True
    Else
        LigneCorrespond = (InStr(1, texte, motCle, vbTextCompare) > 0)
    End If
End Function

Private Sub lstClients_Click()
    Dim i As Long

    If lstClients.ListIndex < 0 Then Exit Sub
    mCodeCourant = CStr(lstClients.List(lstClients.ListIndex, 0))

    i = IndiceLigne("tClients", "CodeClient", mCodeCourant)
    If i = 0 Then Exit Sub

    ChargerDetails i
    ChargerHistorique
    ModeSaisie "MODIFICATION"
End Sub

Private Sub ChargerDetails(ByVal i As Long)
    Dim lo As ListObject

    Set lo = ObtenirTable("tClients")
    txtCode.Text = CStr(LireValeur(lo, i, "CodeClient"))
    txtNom.Text = CStr(LireValeur(lo, i, "Nom"))
    txtTelephone.Text = CStr(LireValeur(lo, i, "Telephone"))
    txtAdresse.Text = CStr(LireValeur(lo, i, "Adresse"))
    txtEmail.Text = CStr(LireValeur(lo, i, "Email"))
    lblDette.Caption = "Dette actuelle : " & _
        FormaterMontant(modClients.DetteClient(txtCode.Text))

    If CBool(LireValeur(lo, i, "Actif")) Then
        cmdDesactiver.Caption = "Desactiver"
    Else
        cmdDesactiver.Caption = "Reactiver"
    End If
End Sub

Private Sub ChargerHistorique()
    Dim donnees As Variant

    donnees = modClients.HistoriqueVentesClient(mCodeCourant)
    lstHistorique.Clear
    If IsArray(donnees) Then
        lstHistorique.List = donnees
        lblHistorique.Caption = "Historique des achats :"
    Else
        lblHistorique.Caption = "Aucune vente enregistree pour ce client."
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
End Sub

Private Sub cmdNouveau_Click()
    mCodeCourant = ""
    txtCode.Text = GenererCode("CLI", "tClients", "CodeClient")
    txtNom.Text = ""
    txtTelephone.Text = ""
    txtAdresse.Text = ""
    txtEmail.Text = ""
    lblDette.Caption = "Nouveau client"
    lstHistorique.Clear
    ModeSaisie "AJOUT"
    txtNom.SetFocus
End Sub

Private Sub cmdRechercher_Click()
    ChargerListe txtRecherche.Text
End Sub

Private Sub cmdEnregistrer_Click()
    If mMode = "AJOUT" Then
        Dim code As String
        If modClients.AjouterClient(txtNom.Text, txtTelephone.Text, _
            txtAdresse.Text, txtEmail.Text, code) Then
            MsgBox "Client " & code & " enregistre avec succes.", _
                vbInformation, "Clients"
            ChargerListe txtRecherche.Text
            ModeConsultation
        Else
            lblMessage.Caption = modClients.DernierMessage
        End If

    ElseIf mMode = "MODIFICATION" Then
        If modClients.ModifierClient(mCodeCourant, txtNom.Text, _
            txtTelephone.Text, txtAdresse.Text, txtEmail.Text) Then
            MsgBox "Client " & mCodeCourant & " modifie.", vbInformation, "Clients"
            ChargerListe txtRecherche.Text
            ModeConsultation
        Else
            lblMessage.Caption = modClients.DernierMessage
        End If
    End If
End Sub

Private Sub cmdDesactiver_Click()
    If Len(mCodeCourant) = 0 Then Exit Sub
    If MsgBox("Confirmer l'operation sur le client " & mCodeCourant & " ?", _
        vbYesNo + vbQuestion, "Confirmation") = vbNo Then Exit Sub

    If cmdDesactiver.Caption = "Desactiver" Then
        If Not modClients.DesactiverClient(mCodeCourant) Then
            MsgBox modClients.DernierMessage, vbExclamation, "Clients"
            Exit Sub
        End If
        MsgBox "Client desactive.", vbInformation, "Clients"
    Else
        If Not modClients.ReactiverClient(mCodeCourant) Then
            MsgBox modClients.DernierMessage, vbExclamation, "Clients"
            Exit Sub
        End If
        MsgBox "Client reactive.", vbInformation, "Clients"
    End If

    ChargerListe txtRecherche.Text
    ModeConsultation
End Sub

Private Sub cmdFermer_Click()
    Unload Me
End Sub
```

## 3. Créer le formulaire frmFournisseurs

1. **Insertion → UserForm** :
   - `(Name)` : `frmFournisseurs` — `Caption` : `Fournisseurs`
   - `StartUpPosition` : `1 - CenterOwner`
   - Taille conseillée : environ **560 x 480** points.
2. Contrôles — mêmes noms que frmClients, sauf la liste principale :

| Contrôle | Nom | Propriétés |
|---|---|---|
| Label | `lblTitre` | Caption `GESTION DES FOURNISSEURS` |
| TextBox | `txtRecherche` | |
| CommandButton | `cmdRechercher` | Caption `Rechercher` |
| ListBox | `lstFournisseurs` | `ColumnCount` : `6` ; `ColumnWidths` : `55 pt;140 pt;85 pt;130 pt;120 pt;40 pt` |
| Frame | `fraDetails` | Caption `Fiche du fournisseur` |
| TextBox | `txtCode` | `Locked` : `True` |
| TextBox | `txtNom`, `txtTelephone`, `txtAdresse`, `txtEmail` | avec leurs libellés |
| Label | `lblDette` | Caption vide (montant dû au fournisseur) |
| Label | `lblHistorique` | Caption `Historique des achats :` |
| ListBox | `lstHistorique` | `ColumnCount` : `6` ; mêmes largeurs |
| CommandButton | `cmdNouveau`, `cmdEnregistrer`, `cmdDesactiver`, `cmdFermer` | |
| Label | `lblMessage` | Rouge |

3. Coller ce code dans le module du formulaire :

```vba
Option Explicit

Private mMode As String        ' "", "AJOUT", "MODIFICATION"
Private mCodeCourant As String

Private Sub UserForm_Initialize()
    Me.Caption = "Fournisseurs - " & ValeurParam("NomEntreprise", "Mon Entreprise")
    ModeConsultation
    ChargerListe ""
End Sub

Private Sub ChargerListe(ByVal motCle As String)
    Dim lo As ListObject, i As Long, n As Long
    Dim donnees() As Variant

    motCle = LCase$(Trim$(motCle))
    Set lo = ObtenirTable("tFournisseurs")

    n = 0
    If Not lo.DataBodyRange Is Nothing Then
        For i = 1 To lo.DataBodyRange.Rows.Count
            If LigneCorrespond(lo, i, motCle) Then n = n + 1
        Next i
    End If

    lstFournisseurs.Clear
    lstHistorique.Clear
    If n = 0 Then
        lblMessage.Caption = "Aucun fournisseur trouve."
        Exit Sub
    End If

    ReDim donnees(1 To n, 1 To 6)
    n = 0
    For i = 1 To lo.DataBodyRange.Rows.Count
        If LigneCorrespond(lo, i, motCle) Then
            n = n + 1
            donnees(n, 1) = CStr(LireValeur(lo, i, "CodeFournisseur"))
            donnees(n, 2) = CStr(LireValeur(lo, i, "Nom"))
            donnees(n, 3) = CStr(LireValeur(lo, i, "Telephone"))
            donnees(n, 4) = CStr(LireValeur(lo, i, "Adresse"))
            donnees(n, 5) = CStr(LireValeur(lo, i, "Email"))
            If CBool(LireValeur(lo, i, "Actif")) Then
                donnees(n, 6) = "OUI"
            Else
                donnees(n, 6) = "NON"
            End If
        End If
    Next i

    lstFournisseurs.List = donnees
    lblMessage.Caption = n & " fournisseur(s)."
End Sub

Private Function LigneCorrespond(ByVal lo As ListObject, ByVal i As Long, _
    ByVal motCle As String) As Boolean

    Dim texte As String

    texte = LCase$(CStr(LireValeur(lo, i, "CodeFournisseur")) & " " & _
        CStr(LireValeur(lo, i, "Nom")) & " " & _
        CStr(LireValeur(lo, i, "Telephone")))

    If Len(motCle) = 0 Then
        LigneCorrespond = True
    Else
        LigneCorrespond = (InStr(1, texte, motCle, vbTextCompare) > 0)
    End If
End Function

Private Sub lstFournisseurs_Click()
    Dim i As Long

    If lstFournisseurs.ListIndex < 0 Then Exit Sub
    mCodeCourant = CStr(lstFournisseurs.List(lstFournisseurs.ListIndex, 0))

    i = IndiceLigne("tFournisseurs", "CodeFournisseur", mCodeCourant)
    If i = 0 Then Exit Sub

    ChargerDetails i
    ChargerHistorique
    ModeSaisie "MODIFICATION"
End Sub

Private Sub ChargerDetails(ByVal i As Long)
    Dim lo As ListObject

    Set lo = ObtenirTable("tFournisseurs")
    txtCode.Text = CStr(LireValeur(lo, i, "CodeFournisseur"))
    txtNom.Text = CStr(LireValeur(lo, i, "Nom"))
    txtTelephone.Text = CStr(LireValeur(lo, i, "Telephone"))
    txtAdresse.Text = CStr(LireValeur(lo, i, "Adresse"))
    txtEmail.Text = CStr(LireValeur(lo, i, "Email"))
    lblDette.Caption = "Montant du : " & _
        FormaterMontant(modFournisseurs.DetteFournisseur(txtCode.Text))

    If CBool(LireValeur(lo, i, "Actif")) Then
        cmdDesactiver.Caption = "Desactiver"
    Else
        cmdDesactiver.Caption = "Reactiver"
    End If
End Sub

Private Sub ChargerHistorique()
    Dim donnees As Variant

    donnees = modFournisseurs.HistoriqueAchatsFournisseur(mCodeCourant)
    lstHistorique.Clear
    If IsArray(donnees) Then
        lstHistorique.List = donnees
        lblHistorique.Caption = "Historique des achats :"
    Else
        lblHistorique.Caption = "Aucun achat enregistre chez ce fournisseur."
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
End Sub

Private Sub cmdNouveau_Click()
    mCodeCourant = ""
    txtCode.Text = GenererCode("FRS", "tFournisseurs", "CodeFournisseur")
    txtNom.Text = ""
    txtTelephone.Text = ""
    txtAdresse.Text = ""
    txtEmail.Text = ""
    lblDette.Caption = "Nouveau fournisseur"
    lstHistorique.Clear
    ModeSaisie "AJOUT"
    txtNom.SetFocus
End Sub

Private Sub cmdRechercher_Click()
    ChargerListe txtRecherche.Text
End Sub

Private Sub cmdEnregistrer_Click()
    If mMode = "AJOUT" Then
        Dim code As String
        If modFournisseurs.AjouterFournisseur(txtNom.Text, txtTelephone.Text, _
            txtAdresse.Text, txtEmail.Text, code) Then
            MsgBox "Fournisseur " & code & " enregistre avec succes.", _
                vbInformation, "Fournisseurs"
            ChargerListe txtRecherche.Text
            ModeConsultation
        Else
            lblMessage.Caption = modFournisseurs.DernierMessage
        End If

    ElseIf mMode = "MODIFICATION" Then
        If modFournisseurs.ModifierFournisseur(mCodeCourant, txtNom.Text, _
            txtTelephone.Text, txtAdresse.Text, txtEmail.Text) Then
            MsgBox "Fournisseur " & mCodeCourant & " modifie.", _
                vbInformation, "Fournisseurs"
            ChargerListe txtRecherche.Text
            ModeConsultation
        Else
            lblMessage.Caption = modFournisseurs.DernierMessage
        End If
    End If
End Sub

Private Sub cmdDesactiver_Click()
    If Len(mCodeCourant) = 0 Then Exit Sub
    If MsgBox("Confirmer l'operation sur le fournisseur " & mCodeCourant & " ?", _
        vbYesNo + vbQuestion, "Confirmation") = vbNo Then Exit Sub

    If cmdDesactiver.Caption = "Desactiver" Then
        If Not modFournisseurs.DesactiverFournisseur(mCodeCourant) Then
            MsgBox modFournisseurs.DernierMessage, vbExclamation, "Fournisseurs"
            Exit Sub
        End If
        MsgBox "Fournisseur desactive.", vbInformation, "Fournisseurs"
    Else
        If Not modFournisseurs.ReactiverFournisseur(mCodeCourant) Then
            MsgBox modFournisseurs.DernierMessage, vbExclamation, "Fournisseurs"
            Exit Sub
        End If
        MsgBox "Fournisseur reactive.", vbInformation, "Fournisseurs"
    End If

    ChargerListe txtRecherche.Text
    ModeConsultation
End Sub

Private Sub cmdFermer_Click()
    Unload Me
End Sub
```

---

## 4. Tests de l'Étape 4

Connecté en tant qu'**admin**, ouvrir le menu principal.

| # | Test | Résultat attendu |
|---|---|---|
| T1 | Clients → `Nouveau` : `Diallo Awa`, `622000011`, `Medina, Dakar`, `awa@mail.com` → `Enregistrer` | « Client CLI0001 enregistre » ; dette affichée à 0 FCFA ; « Aucune vente enregistree » |
| T2 | `Nouveau` : même nom + même téléphone | Refusé : « Un client actif porte deja ce nom et ce telephone. » |
| T3 | `Nouveau` : même nom, autre téléphone | Accepté (homonymes possibles) |
| T4 | Modifier le téléphone du client CLI0001 → `Enregistrer` | Modification acceptée, liste rafraîchie |
| T5 | `Nouveau` avec email sans `@` | Refusé : « L'adresse email saisie est invalide. » |
| T6 | Fenêtre Exécution (Ctrl+G) : créer une vente de test puis consulter la fiche CLI0001 (voir bloc ci-dessous) | Dette = 6 000 FCFA ; l'historique affiche la vente VTE-TEST-0001 (10 000 / payé 4 000 / restant 6 000) |
| T7 | Désactiver CLI0001 (dette en cours) | Refusé : « dette en cours de 6 000 FCFA » |
| T8 | Annuler la vente de test (bloc ci-dessous), rouvrir la fiche | Dette = 0 ; la vente annulée n'entre plus dans la dette |
| T9 | Désactiver CLI0001 puis le réactiver | Accepté puis rétabli (Actif OUI) |
| T10 | Supprimer la ligne de test VTE-TEST-0001 dans la feuille VENTES (clic droit → Supprimer → Lignes de tableau) | Tableau propre, plus de données de test |
| T11 | Fournisseurs → `Nouveau` : `Grossiste Riz SA`, `775550022` → `Enregistrer` | « Fournisseur FRS0001 enregistre » ; montant dû 0 FCFA |
| T12 | Fournisseurs : doublon nom + téléphone | Refusé |
| T13 | Se déconnecter, se connecter avec `caisse1` | Bouton **Clients** actif et opérationnel ; bouton **Fournisseurs** grisé (admin uniquement) |
| T14 | Feuille `JOURNAL_ACTIVITES` | Lignes CREATION_CLIENT, MODIFICATION_CLIENT, DESACTIVATION_CLIENT, CREATION_FOURNISSEUR… |

**Blocs Exécution pour T6 et T8** (vente de test, sans toucher au stock) :

```vba
' T6 - vente de test pour le client CLI0001
AjouterEntree "tVentes", Array( _
    Array("NumeroVente", "VTE-TEST-0001"), _
    Array("DateVente", Now), _
    Array("CodeClient", "CLI0001"), _
    Array("MontantBrut", 10000), _
    Array("Remise", 0), _
    Array("MontantTotal", 10000), _
    Array("MontantPaye", 4000), _
    Array("MontantRestant", 6000), _
    Array("ModePaiement", "ESPECES"), _
    Array("Statut", "VALIDEE"), _
    Array("CodeUtilisateur", modSecurite.UtilisateurCourant))

' Verification
? modClients.DetteClient("CLI0001")        ' -> 6000

' T8 - annulation de la vente de test (regle 3 : jamais supprimee d'abord)
MettreAJourEntree LigneParValeur("tVentes", "NumeroVente", "VTE-TEST-0001"), _
    Array(Array("Statut", "ANNULEE"))

? modClients.DetteClient("CLI0001")        ' -> 0
```

- [ ] Tous les tests passent
- [ ] Aucune suppression directe de données (désactivations uniquement)

## 5. Notes

- `DetteClient` / `DetteFournisseur` lisent `MontantRestant` des tables `tVentes`
  / `tAchats` : elles afficheront automatiquement les dettes réelles dès que les
  étapes 5 (achats) et 6 (ventes) alimenteront ces tables.
- Les règlements (Étape 7, `modCaisse` + `tPaiements`) réduiront `MontantRestant`
  ; dettes et désactivations suivront automatiquement.
- Étape suivante (Étape 5) : `modAchats` + `frmAchats` (achats multi-produits,
  bon de réception, paiement total ou partiel, augmentation automatique du stock).
