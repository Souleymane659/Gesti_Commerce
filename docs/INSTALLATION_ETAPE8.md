# Guide d'installation et de tests — Étape 8 (Tableau de bord & Rapports)

Prérequis : Étapes 1 à 7 installées et testées.

Cette étape installe :

- `src/modRapports.bas` — indicateurs, 9 types de rapports filtrables,
  générateur de feuilles de rapport, DASHBOARD avec graphiques ;
- **frmRapports** — génération des rapports avec filtres ;
- mise à jour de `modConnexion` : le bouton **Tableau de bord** reconstruit et
  affiche le DASHBOARD ; le bouton **Rapports** (admin et caissier) ouvre
  `frmRapports`.

---

## 1. Importer / mettre à jour les modules

Dans l'éditeur VBA (Alt+F11) :

1. **Fichier → Importer un fichier…** : `src/modRapports.bas`.
2. **Remplacer `modConnexion`** : clic droit → *Remove modConnexion…* (**Non**),
   puis importer le nouveau `src/modConnexion.bas`.

## 2. Créer le formulaire frmRapports

1. **Insertion → UserForm** :
   - `(Name)` : `frmRapports` — `Caption` : `Rapports`
   - `StartUpPosition` : `1 - CenterOwner`
   - Taille conseillée : environ **440 x 300** points.
2. Contrôles (noms exacts) :

| Contrôle | Nom | Propriétés principales |
|---|---|---|
| Label | `lblTitre` | Caption `RAPPORTS` (gras, 14) |
| Label | `lblRapport` | Caption `Type de rapport :` |
| ComboBox | `cboRapport` | Liste chargée par le code (9 types) |
| Label | `lblDateDu` | Caption `Du :` |
| TextBox | `txtDateDu` | Format jj/mm/aaaa |
| Label | `lblDateAu` | Caption `Au :` |
| TextBox | `txtDateAu` | Format jj/mm/aaaa |
| Label | `lblFiltre` | Caption vide (`Client :` ou `Fournisseur :` selon le rapport) |
| ComboBox | `cboFiltre` | Chargé dynamiquement ; masqué si non applicable |
| CommandButton | `cmdGenerer` | Caption `Générer` (gras) |
| CommandButton | `cmdFermer` | Caption `Fermer` |
| Label | `lblMessage` | Caption vide ; ForeColor : RGB(192,0,0) |

3. Coller ce code dans le module du formulaire :

```vba
Option Explicit

Private Sub UserForm_Initialize()
    Me.Caption = "Rapports - " & ValeurParam("NomEntreprise", "Mon Entreprise")
    ChargerTypesRapports
    txtDateDu.Text = Format$(DateSerial(Year(Date), Month(Date), 1), "dd/mm/yyyy")
    txtDateAu.Text = Format$(Date, "dd/mm/yyyy")
    cboRapport.ListIndex = 0
End Sub

Private Sub ChargerTypesRapports()
    cboRapport.Clear
    cboRapport.AddItem "VENTES"
    cboRapport.AddItem "ACHATS"
    cboRapport.AddItem "BENEFICES"
    cboRapport.AddItem "DEPENSES"
    cboRapport.AddItem "STOCKS"
    cboRapport.AddItem "DETTES_CLIENTS"
    cboRapport.AddItem "DETTES_FOURNISSEURS"
    cboRapport.AddItem "CAISSE"
    cboRapport.AddItem "TRANSACTIONS"
End Sub

Private Sub cboRapport_Change()
    Select Case cboRapport.Text
        Case "VENTES"
            lblFiltre.Caption = "Client :"
            ChargerFiltreClients
            AfficherFiltre True
        Case "ACHATS"
            lblFiltre.Caption = "Fournisseur :"
            ChargerFiltreFournisseurs
            AfficherFiltre True
        Case Else
            AfficherFiltre False
    End Select
End Sub

Private Sub AfficherFiltre(ByVal visible As Boolean)
    lblFiltre.Visible = visible
    cboFiltre.Visible = visible
End Sub

Private Sub ChargerFiltreClients()
    Dim lo As ListObject, i As Long

    cboFiltre.Clear
    cboFiltre.AddItem "(Tous)"
    Set lo = ObtenirTable("tClients")
    If Not lo.DataBodyRange Is Nothing Then
        For i = 1 To lo.DataBodyRange.Rows.Count
            If CBool(LireValeur(lo, i, "Actif")) Then
                cboFiltre.AddItem CStr(LireValeur(lo, i, "CodeClient")) & _
                    " - " & CStr(LireValeur(lo, i, "Nom"))
            End If
        Next i
    End If
    cboFiltre.ListIndex = 0
End Sub

Private Sub ChargerFiltreFournisseurs()
    Dim lo As ListObject, i As Long

    cboFiltre.Clear
    cboFiltre.AddItem "(Tous)"
    Set lo = ObtenirTable("tFournisseurs")
    If Not lo.DataBodyRange Is Nothing Then
        For i = 1 To lo.DataBodyRange.Rows.Count
            If CBool(LireValeur(lo, i, "Actif")) Then
                cboFiltre.AddItem CStr(LireValeur(lo, i, "CodeFournisseur")) & _
                    " - " & CStr(LireValeur(lo, i, "Nom"))
            End If
        Next i
    End If
    cboFiltre.ListIndex = 0
End Sub

Private Function CodeDeCombo(ByVal texte As String) As String
    Dim p As Long

    p = InStr(1, texte, " - ", vbBinaryCompare)
    If p > 1 Then CodeDeCombo = Left$(texte, p - 1)
End Function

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

Private Sub cmdGenerer_Click()
    Dim d1 As Date, d2 As Date
    Dim filtre As String, donnees As Variant
    Dim sousTitre As String
    Dim ok As Boolean

    lblMessage.Caption = ""
    filtre = CodeDeCombo(cboFiltre.Text)

    Select Case cboRapport.Text
        Case "VENTES", "ACHATS", "BENEFICES", "DEPENSES", "CAISSE", "TRANSACTIONS"
            If Not DatesValides(d1, d2) Then Exit Sub
            sousTitre = "Periode du " & Format$(d1, "dd/mm/yyyy") & _
                " au " & Format$(d2, "dd/mm/yyyy")
        Case Else
            sousTitre = "Etat au " & Format$(Date, "dd/mm/yyyy")
    End Select

    Select Case cboRapport.Text
        Case "VENTES"
            donnees = modRapports.VentesPeriode(d1, d2, filtre)
            ok = modRapports.GenererFeuilleRapport("RAPPORT DES VENTES", sousTitre, _
                Array("Numero", "Date", "Client", "Brut", "Remise", "Total", _
                "Paye", "Restant", "Statut"), donnees)

        Case "ACHATS"
            donnees = modRapports.AchatsPeriode(d1, d2, filtre)
            ok = modRapports.GenererFeuilleRapport("RAPPORT DES ACHATS", sousTitre, _
                Array("Numero", "Date", "Fournisseur", "Total", "Paye", _
                "Restant", "Statut"), donnees)

        Case "BENEFICES"
            donnees = modRapports.BeneficesVentes(d1, d2)
            ok = modRapports.GenererFeuilleRapport("RAPPORT DES BENEFICES (COUT REEL)", _
                sousTitre, Array("Numero", "Date", "Total", "Benefice"), donnees)

        Case "DEPENSES"
            donnees = modDepenses.ListerDepenses(d1, d2)
            ok = modRapports.GenererFeuilleRapport("RAPPORT DES DEPENSES", sousTitre, _
                Array("Date", "Categorie", "Description", "Montant", "Mode"), donnees)

        Case "STOCKS"
            donnees = modStocks.ListerStock()
            ok = modRapports.GenererFeuilleRapport("RAPPORT DES STOCKS", sousTitre, _
                Array("Code", "Designation", "Disponible", "Seuil", "Etat"), donnees)

        Case "DETTES_CLIENTS"
            donnees = modRapports.DettesClientsRapport()
            ok = modRapports.GenererFeuilleRapport("RAPPORT DES DETTES CLIENTS", _
                sousTitre, Array("Code", "Nom", "Telephone", "Dette"), donnees)

        Case "DETTES_FOURNISSEURS"
            donnees = modRapports.DettesFournisseursRapport()
            ok = modRapports.GenererFeuilleRapport("RAPPORT DES DETTES FOURNISSEURS", _
                sousTitre, Array("Code", "Nom", "Telephone", "Montant du"), donnees)

        Case "CAISSE"
            donnees = modCaisse.HistoriqueOperations(d1, d2, "")
            ok = modRapports.GenererFeuilleRapport("RAPPORT DE CAISSE", sousTitre, _
                Array("Date", "Type", "Categorie", "Mode", "Reference", _
                "Montant", "Description"), donnees)

        Case "TRANSACTIONS"
            donnees = modRapports.TransactionsPeriode(d1, d2)
            ok = modRapports.GenererFeuilleRapport("HISTORIQUE DES TRANSACTIONS", _
                sousTitre, Array("Date", "Type", "Numero", "Tiers", "Montant", _
                "Paye", "Restant", "Statut"), donnees)
    End Select

    If Not ok Then lblMessage.Caption = modRapports.DernierMessage
End Sub

Private Sub cmdFermer_Click()
    Unload Me
End Sub
```

> Les rapports STOCKS, DETTES_CLIENTS et DETTES_FOURNISSEURS sont des états à
> date : les dates saisies sont ignorées pour ces trois types.

---

## 3. Tests de l'Étape 8

Connecté en tant qu'**admin**, après avoir réalisé quelques ventes, achats,
dépenses et règlements lors des étapes précédentes.

| # | Test | Résultat attendu |
|---|---|---|
| T1 | Menu → `Tableau de bord` | Feuille DASHBOARD reconstruite : 14 indicateurs (CA jour/mois, achats, dépenses, bénéfice réel, valeur du stock, dettes, compteurs, solde caisse…) + graphique des ventes sur 7 jours + camembert des dépenses du mois |
| T2 | Re-cliquer `Tableau de bord` après une nouvelle vente | DASHBOARD recalculé, aucun graphique en double |
| T3 | Rapports → `VENTES`, période du mois | Feuille `RAPPORT_…` : ventes de la période avec totaux payés/restants ; ventes annulées exclues du CA du dashboard |
| T4 | Rapports → `VENTES` avec filtre client `CLI0001` | Seules les ventes de ce client |
| T5 | Rapports → `ACHATS` avec filtre fournisseur | Seuls les achats de ce fournisseur |
| T6 | Rapports → `BENEFICES` | Une ligne par vente + ligne `TOTAL` ; bénéfice = coût réel (règle 9), cohérent avec `BeneficePeriode` |
| T7 | Rapports → `DEPENSES`, `CAISSE`, `TRANSACTIONS` | Feuilles correctes ; TRANSACTIONS triées chronologiquement, ventes et achats fusionnés |
| T8 | Rapports → `STOCKS`, `DETTES_CLIENTS`, `DETTES_FOURNISSEURS` | États à date ; seuls les tiers endettés apparaissent |
| T9 | Période sans aucune donnée (ex. mois prochain) | Message rouge : « Aucune donnee pour cette periode / ce filtre. » — aucune feuille créée |
| T10 | `? modRapports.ValeurStock()` puis comparaison manuelle | Somme des (quantité × prix d'achat) des produits actifs |
| T11 | Se connecter avec `caisse1` | Bouton **Rapports** actif ; bouton **Tableau de bord** grisé (admin) |
| T12 | Feuille `JOURNAL_ACTIVITES` | Lignes GENERATION_RAPPORT avec type et période |

- [ ] Tous les tests passent
- [ ] Les feuilles de rapports sont des instantanés : elles ne modifient aucune donnée

## 4. Notes

- Chaque rapport est généré sur une **nouvelle feuille horodatée**
  (`RAPPORT_20251201-142530`) : imprimable ou exportable en PDF via
  Fichier → Exporter, sans jamais modifier les données.
- Les données des graphiques sont stockées dans les colonnes techniques
  masquées `AA:AE` du DASHBOARD ; `PlotVisibleOnly = False` garantit leur
  affichage malgré le masquage.
- Étape suivante (Étape 9 — finale) : `modSauvegarde` (sauvegarde automatique
  programmée), bascule en **mode production** (`MODE_DEVELOPPEMENT = False`),
  protection complète et checklist de mise en service.
