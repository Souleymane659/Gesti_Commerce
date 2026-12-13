# Architecture — Gestion Commerciale Excel/VBA

## 1. Feuilles et tableaux structurés

19 feuilles, 17 tableaux structurés (ListObjects). La première colonne de chaque
table est `ID` : clé primaire numérique unique (`ProchainID`).

| Feuille | Table | Colonnes | Rôle |
|---|---|---|---|
| ACCUEIL | — | — | Écran d'accueil (bouton connexion à l'étape 2) |
| DASHBOARD | — | — | Indicateurs et graphiques (étape 8) |
| PRODUITS | `tProduits` | ID, CodeProduit, Designation, Categorie, Unite, PrixAchat, PrixVente, SeuilAlerte, Actif, DateCreation, DateModification | Catalogue produits |
| CLIENTS | `tClients` | ID, CodeClient, Nom, Telephone, Adresse, Email, Actif, DateCreation, DateModification | Référentiel clients |
| FOURNISSEURS | `tFournisseurs` | ID, CodeFournisseur, Nom, Telephone, Adresse, Email, Actif, DateCreation, DateModification | Référentiel fournisseurs |
| ACHATS | `tAchats` | ID, NumeroAchat, DateAchat, CodeFournisseur, MontantTotal, MontantPaye, MontantRestant, Statut, Observations, CodeUtilisateur | En-têtes achats |
| DETAILS_ACHATS | `tDetailsAchats` | ID, NumeroAchat, CodeProduit, Designation, Quantite, PrixUnitaire, MontantTotal | Lignes d'achats |
| VENTES | `tVentes` | ID, NumeroVente, DateVente, CodeClient, MontantBrut, Remise, MontantTotal, MontantPaye, MontantRestant, ModePaiement, Statut, CodeUtilisateur | En-têtes ventes |
| DETAILS_VENTES | `tDetailsVentes` | ID, NumeroVente, CodeProduit, Designation, Quantite, PrixUnitaire, Remise, MontantTotal, CoutAchatUnitaire, Benefice | Lignes de ventes + bénéfice au coût réel (règle 9) |
| STOCKS | `tStocks` | ID, CodeProduit, QuantiteDisponible, DerniereMAJ | État du stock (source de vérité des quantités) |
| MOUVEMENTS_STOCK | `tMouvementsStock` | ID, DateMouvement, TypeMouvement, CodeProduit, Quantite, StockAvant, StockApres, Origine, Reference, Observations, CodeUtilisateur | Historique obligatoire de tout mouvement (règle 7) |
| INVENTAIRES | `tInventaires` | ID, NumeroInventaire, DateInventaire, Statut, NombreLignes, NombreComptes, NombreEcarts, ValeurEcarts, Observations, SaisiPar, ValidePar, DateValidation, DateCreation, DateModification | En-têtes d'inventaires physiques (étape 10) |
| DETAILS_INVENTAIRES | `tInventaireLignes` | ID, NumeroInventaire, CodeProduit, Designation, StockTheorique, StockCompte, Ecart, PrixAchat, ValeurEcart | Lignes de comptage et écarts valorisés |
| CAISSE | `tCaisse` | ID, DateOperation, TypeOperation, Categorie, ModePaiement, Reference, Montant, Description, CodeUtilisateur | Journal financier (règle 8) |
| DEPENSES | `tDepenses` | ID, DateDepense, Categorie, Description, Montant, ModePaiement, ReferenceCaisse, CodeUtilisateur | Dépenses |
| PAIEMENTS | `tPaiements` | ID, DatePaiement, TypePaiement, CodeTiers, Reference, Montant, ModePaiement, Observations, CodeUtilisateur | Règlements clients (TypePaiement=CLIENT) et fournisseurs (TypePaiement=FOURNISSEUR) |
| UTILISATEURS | `tUtilisateurs` | ID, NomUtilisateur, MotDePasse (haché), Role, Actif, DateCreation, DerniereConnexion | Comptes et rôles |
| PARAMETRES | `tParametres` | Cle, Valeur, Description | Configuration entreprise (clé/valeur) |
| JOURNAL_ACTIVITES | `tJournal` | ID, DateHeure, CodeUtilisateur, Module, Action, Details | Traçabilité des opérations sensibles |

### Relations logiques

- `tAchats.CodeFournisseur` → `tFournisseurs.CodeFournisseur`
- `tVentes.CodeClient` → `tClients.CodeClient`
- `tDetailsAchats.NumeroAchat` → `tAchats.NumeroAchat` ; `tDetailsAchats.CodeProduit` → `tProduits.CodeProduit`
- `tDetailsVentes.NumeroVente` → `tVentes.NumeroVente` ; `tDetailsVentes.CodeProduit` → `tProduits.CodeProduit`
- `tStocks.CodeProduit` → `tProduits.CodeProduit` (1 pour 1)
- `tMouvementsStock.Reference` → `tVentes.NumeroVente` / `tAchats.NumeroAchat` / ajustement / `tInventaires.NumeroInventaire`
- `tInventaireLignes.NumeroInventaire` → `tInventaires.NumeroInventaire` ; `tInventaireLignes.CodeProduit` → `tProduits.CodeProduit`
- `tCaisse.Reference` → document d'origine (vente, achat, dépense, règlement)
- `tPaiements.Reference` → `tVentes.NumeroVente` (client) ou `tAchats.NumeroAchat` (fournisseur)
- Toutes les tables de transactions portent `CodeUtilisateur` → `tUtilisateurs.NomUtilisateur`

### Valeurs normalisées

- `TypeMouvement` : `ENTREE`, `SORTIE`, `AJUSTEMENT`, `RETOUR_CLIENT`, `RETOUR_FOURNISSEUR`
- `Statut` (ventes/achats) : `VALIDEE`, `PAYEE`, `PARTIELLE`, `ANNULEE`
- `Statut` (inventaires) : `EN_COURS`, `VALIDEE`, `ANNULEE`
- `TypeOperation` (caisse) : `ENCAISSEMENT`, `DECAISSEMENT`, `OUVERTURE`, `CLOTURE`
- `ModePaiement` : `ESPECES`, `ORANGE_MONEY`, `MOOV_MONEY`, `WAVE`, `VIREMENT`, `CARTE`
- `Role` : `ADMINISTRATEUR`, `CAISSIER`

## 2. Modules VBA

| Module | Responsabilité |
|---|---|
| `modInstallation` | Création/réparation du classeur, feuilles, tables, données de base |
| `modUtilitaires` | Accès tables par noms de colonnes, ID/codes uniques, journal, paramètres, validations, protection |
| `modSecurite` (ét. 2) | Connexion, sessions, rôles, permissions, changement de mot de passe |
| `modProduits` (ét. 3) | CRUD produits, recherche, contrôle d'unicité du code |
| `modStocks` (ét. 3) | Quantités disponibles, entrées/sorties/ajustements, alertes de seuil, blocage vente > stock |
| `modClients` / `modFournisseurs` (ét. 4) | CRUD tiers, historiques, dettes et règlements |
| `modAchats` (ét. 5) | Achats multi-produits, paiement total/partiel, bon de réception, augmentation du stock |
| `modVentes` (ét. 6) | Ventes multi-produits, remises, paiements partiels/crédits, facture, déduction du stock |
| `modCaisse` / `modDepenses` (ét. 7) | Mouvements de caisse multi-modes de paiement, solde, clôture journalière, dépenses |
| `modRapports` (ét. 8) | Rapports ventes/achats/bénéfice réel/dépenses/stocks/dettes, filtres par période |
| `modSauvegarde` (ét. 9) | Sauvegarde automatique programmée du `.xlsm` |
| `modConnexion` (ét. 2) | Point d'entrée `Workbook_Open`, affichage connexion, déconnexion |

## 3. Conventions de nommage

### Modules et procédures
- Modules : `modXxx` — procédures : verbe + nom (`EnregistrerVente`, `CalculerSoldeCaisse`).
- Constantes : `MAJUSCULES_AVEC_SOULIGNES` ; variables : `camelCase`.

### UserForms et contrôles (utilisés à partir de l'étape 2)

| Élément | Préfixe | Exemple |
|---|---|---|
| Formulaire | `frm` | `frmProduits`, `frmConnexion`, `frmMenuPrincipal` |
| Bouton | `cmd` | `cmdAjouter`, `cmdModifier`, `cmdSupprimer`, `cmdRechercher`, `cmdEnregistrer`, `cmdAnnuler`, `cmdFermer` |
| Zone de texte | `txt` | `txtDesignation`, `txtPrixAchat`, `txtRecherche` |
| Zone de texte multiligne | `txt` + suffixe | `txtAdresse`, `txtObservations` |
| Liste déroulante | `cbo` | `cboCategorie`, `cboClient`, `cboModePaiement` |
| Liste / tableau | `lst` | `lstProduits`, `lstPanier` |
| Case à cocher | `chk` | `chkActif` |
| Bouton d'option | `opt` | `optEspèces`, `optOrangeMoney` |
| Étiquette | `lbl` | `lblTitre`, `lblTotal`, `lblMessage` |
| Cadre (Frame) | `fra` | `fraPaiement`, `fraFiltres` |
| Image | `img` | `imgLogo` |
| Multipage | `mpg` | `mpgRapports` |

Un formulaire génère ses codes via `GenererCode` et enregistre via `AjouterEntree`,
jamais par écriture directe dans les feuilles.

## 4. Règles de gestion → points d'implémentation

| Règle | Où / comment |
|---|---|
| 1. Vente validée → stock décrémenté | `modVentes.EnregistrerVente` appelle `modStocks.SortirStock` (écrit aussi `tMouvementsStock`) |
| 2. Achat validé → stock incrémenté | `modAchats.EnregistrerAchat` appelle `modStocks.EntrerStock` |
| 3. Vente annulée → stock rétabli | `AnnulerVente` → `modStocks.EntrerStock` avec `Origine=ANNULATION` ; statut `ANNULEE`, jamais de suppression |
| 4. Paiement partiel → reste à payer | `MontantRestant = MontantTotal - MontantPaye`, stocké dans `tVentes`/`tAchats`, recalculé à chaque règlement |
| 5/6. Règlement → dette diminuée | `modCaisse.EnregistrerReglement` + ligne `tPaiements` + mise à jour `MontantPaye/MontantRestant` |
| 7. Tout mouvement historisé | Uniquement via `modStocks` : `StockAvant`, `StockApres`, référence d'origine |
| 8. Opération financière → caisse | Toute vente/achat/dépense/règlement écrit une ligne `tCaisse` avec le `ModePaiement` |
| 9. Bénéfice au coût réel | `CoutAchatUnitaire` figé au prix d'achat du moment de la vente, stocké dans `tDetailsVentes` ; bénéfice = Σ(MontantTotal − Quantite×CoutAchatUnitaire) |
| 10. Pas de double enregistrement | Validation par bouton unique + contrôle anti-doublon du numéro de document (`IndiceLigne` avant insertion) + désactivation du bouton pendant le traitement |

## 5. Sécurité

- Mots de passe jamais stockés en clair (`HacherTexte`).
- Feuilles protégées (`MOT_DE_PASSE_FEUILLES`, `UserInterfaceOnly`) et techniques
  masquées en mode production (`MODE_DEVELOPPEMENT = False`).
- Aucune écriture directe dans les feuilles hors de `modUtilitaires`.
- Journalisation systématique des opérations sensibles via `Journaliser`.
- Sauvegarde automatique configurable dans `tParametres` (chemin + fréquence).
