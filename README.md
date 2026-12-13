# Logiciel de Gestion Commerciale — Excel / VBA

Application complète de gestion commerciale (achats, ventes, stocks, clients, fournisseurs,
caisse, dépenses, factures, rapports) développée **exclusivement en VBA**, hors ligne,
au format final `.xlsm`, avec devise **FCFA**.

Le projet est développé **étape par étape**. Chaque étape livre des modules complets,
cohérents entre eux et testables avant de passer à la suivante.

---

## Étapes du projet

| # | Étape | Contenu | Statut |
|---|-------|---------|--------|
| 1 | Structure du classeur | Feuilles, tableaux structurés, identifiants uniques, journal, paramètres | ✅ Livrée |
| 2 | Sécurité & connexion | `modSecurite`, `modConnexion`, `frmConnexion`, `frmMenuPrincipal`, rôles ADMINISTRATEUR / CAISSIER | ✅ Livrée |
| 3 | Produits & Stocks | `modProduits`, `modStocks`, `frmProduits`, `frmStocks`, alertes de seuil | ✅ Livrée |
| 4 | Clients & Fournisseurs | `modClients`, `modFournisseurs`, formulaires et historiques | ✅ Livrée |
| 5 | Achats | `modAchats`, `frmAchats`, bon de réception, dettes fournisseurs | ✅ Livrée |
| 6 | Ventes | `modVentes`, `frmVentes`, facture imprimable, crédits clients | ✅ Livrée |
| 7 | Caisse & Dépenses | `modCaisse`, `modDepenses`, encaissements / décaissements, clôture | ✅ Livrée |
| 8 | Tableau de bord & Rapports | `modRapports`, DASHBOARD, graphiques, filtres par période | ✅ Livrée |
| 9 | Finalisation | Sauvegarde automatique (`modSauvegarde`), protection, mode production | ✅ Livrée |
| 10 | Inventaire physique | `modInventaire`, `frmInventaire`, comptage, écarts valorisés, régularisation du stock | ✅ Livrée |

**Projet terminé : les 10 étapes sont livrées.** Suivre `docs/INSTALLATION_ETAPE9.md`
pour la mise en production (checklist complète) et la procédure de restauration.

---

## Contenu de l'Étape 1 (livrée)

- `src/modInstallation.bas` — crée les **17 feuilles**, les **15 tableaux structurés**
  (ListObjects) avec leurs en-têtes exacts, les paramètres par défaut et le compte
  administrateur par défaut. Réexécutable sans risque (idempotent).
- `src/modUtilitaires.bas` — socle commun de tous les futurs modules :
  - `ProchainID` : clé primaire numérique unique par table ;
  - `GenererCode` : codes lisibles uniques (`PRD0001`, `CLI0007`, `FRS0003`…) ;
  - `GenererNumeroDocument` : numéros de documents `VTE-2025-0001`, `ACH-2025-0001` ;
  - `AjouterEntree` / `MettreAJourEntree` / `LigneParValeur` : lecture/écriture par
    noms de colonnes (jamais par positions) ;
  - `Journaliser` : journalisation des opérations sensibles ;
  - `ValeurParam` / `DefinirParam` : paramètres de l'entreprise ;
  - hachage de mots de passe, validations, protection de feuilles.

## Contenu de l'Étape 2 (livrée)

- `src/modSecurite.bas` — sessions (`EstConnecte`, `UtilisateurCourant`,
  `RoleCourant`), connexion avec blocage après 3 échecs, permissions par rôle
  (`VerifierPermission` : l'ADMINISTRATEUR a accès à tout, le CAISSIER aux
  modules Ventes/Caisse/Dépenses/Clients/Stocks/Rapports), changement de mot de
  passe, gestion des comptes (créer, désactiver, réactiver, réinitialiser).
- `src/modConnexion.bas` — `DemarrerApplication` (point d'entrée unique),
  `OuvrirModule` avec contrôle de permission, `Deconnecter`, `QuitterApplication`,
  `InstallerBoutonAccueil` (bouton SE CONNECTER sur la feuille ACCUEIL).
- `docs/INSTALLATION_ETAPE2.md` — création guidée de `frmConnexion` et
  `frmMenuPrincipal` (contrôles nommés + code à coller), démarrage automatique
  via `Workbook_Open`, et 9 tests de validation.

## Contenu de l'Étape 3 (livrée)

- `src/modProduits.bas` — création (code `PRD0001` généré, désignation unique
  parmi les produits actifs, prix de vente ≥ prix d'achat), modification,
  désactivation (refusée s'il reste du stock) et réactivation.
- `src/modStocks.bas` — source de vérité du stock (`tStocks`) + historisation
  obligatoire (`tMouvementsStock`, avec stock avant/après) : `EntrerStock`,
  `SortirStock` (refuse toute sortie supérieure au disponible — règle 10),
  `AjusterStock` (motif obligatoire), `RetourClientStock`, alertes de seuil et
  de rupture (`CompterAlertes`, `CompterRuptures`, `ListerStock`).
- `src/modConnexion.bas` (maj) — les boutons Produits et Stocks du menu
  principal ouvrent désormais les formulaires.
- `docs/INSTALLATION_ETAPE3.md` — création guidée de `frmProduits` (recherche,
  liste 8 colonnes, fiche détaillée) et `frmStocks` (état du stock, mouvements
  du produit sélectionné, 4 types de mouvements), 13 tests de validation.

## Contenu de l'Étape 4 (livrée)

- `src/modClients.bas` — création (`CLI0001`…), modification, désactivation
  (refusée si dette en cours) et réactivation ; anti-doublon nom + téléphone ;
  `DetteClient` (somme des `MontantRestant` des ventes non annulées) ;
  `HistoriqueVentesClient` (numéro, date, total, payé, restant, statut).
- `src/modFournisseurs.bas` — miroir fournisseurs (`FRS0001`…) :
  `DetteFournisseur` (somme des `MontantRestant` des achats non annulés) et
  `HistoriqueAchatsFournisseur`.
- `src/modConnexion.bas` (maj) — les boutons Clients (admin + caissier) et
  Fournisseurs (admin) du menu ouvrent les formulaires.
- `docs/INSTALLATION_ETAPE4.md` — création guidée de `frmClients` et
  `frmFournisseurs` (fiche, recherche, historique, dette), 14 tests de
  validation dont la vérification des dettes avec une vente de test.

## Contenu de l'Étape 5 (livrée)

- `src/modAchats.bas` — achats multi-produits (`ACH-2025-0001`), stock
  augmenté automatiquement via `modStocks.EntrerStock` (règle 2), paiement
  total/partiel avec statut PAYEE/PARTIELLE/VALIDEE (règle 4), chaque paiement
  écrit `tPaiements` + `tCaisse` (règle 8), `ReglerAchat` réutilisable par la
  caisse (étape 7), `AnnulerAchat` par contrepassation (stock retiré, statut
  ANNULEE — refusée si payée ou si marchandise écoulée), `BonReception`
  imprimable sur feuille dédiée.
- `src/modUtilitaires.bas` (maj) — `ModePaiementValide` : les 6 modes
  normalisés (ESPECES, ORANGE_MONEY, MOOV_MONEY, WAVE, VIREMENT, CARTE).
- `src/modConnexion.bas` (maj) — le bouton Achats (admin) ouvre `frmAchats`.
- `docs/INSTALLATION_ETAPE5.md` — création guidée de `frmAchats` (panier avec
  cumul des quantités, PU prérempli, historique, règlement, annulation), 12 tests.

## Contenu de l'Étape 6 (livrée)

- `src/modVentes.bas` — ventes multi-produits (`VTE-2025-0001`), client
  identifié ou vente comptant, remises par ligne, stock vérifié **avant toute
  écriture** puis déduit via `modStocks.SortirStock` (règles 1 et 10),
  `CoutAchatUnitaire` figé au moment de la vente et `Benefice` par ligne
  (règle 9), paiements totaux/partiels et crédits clients (règle 4) écrits dans
  `tPaiements` + `tCaisse` en ENCAISSEMENT (règles 5 et 8), `ReglerVente`
  réutilisable par la caisse (étape 7), `AnnulerVente` par contrepassation
  (stock rétabli — règle 3), `Facture` imprimable, `BeneficeVente`.
- `src/modConnexion.bas` (maj) — le bouton Ventes (admin + caissier) ouvre
  `frmVentes`.
- `docs/INSTALLATION_ETAPE6.md` — création guidée de `frmVentes` (panier avec
  remise par ligne, prix de vente prérempli, historique, règlement, facture,
  annulation), 11 tests.

## Contenu de l'Étape 7 (livrée)

- `src/modCaisse.bas` — `SoldeCaisse` (global ou par mode de paiement),
  `SoldeJour`, `OuvrirCaisse` (fond de caisse), `CloturerJournee` (résumé en
  description, Montant 0 pour ne pas fausser le solde), `EnregistrerMouvement`
  (décaissement refusé au-delà du solde du mode), `ReglerClient` /
  `ReglerFournisseur` (délèguent à modVentes/modAchats), `HistoriqueOperations`
  par période et mode.
- `src/modDepenses.bas` — `EnregistrerDepense` (catégorie obligatoire,
  référence commune `DEP-…` dans `tDepenses` + `tCaisse`), `TotalDepenses` et
  `ListerDepenses` par période.
- `src/modConnexion.bas` (maj) — boutons Caisse et Dépenses (admin + caissier)
  branchés sur les formulaires.
- `docs/INSTALLATION_ETAPE7.md` — création guidée de `frmCaisse` et
  `frmDepenses`, 11 tests de validation.

## Contenu de l'Étape 8 (livrée)

- `src/modRapports.bas` — indicateurs (`CAJour`, `CAMois`,
  `AchatsPeriodeMontant`, `BeneficePeriode` au coût réel, `ValeurStock`,
  `CompterActifs`, dettes totales, `NombreVentes`) ; données de rapports
  (`VentesPeriode`, `AchatsPeriode`, `BeneficesVentes` avec ligne TOTAL,
  `DettesClientsRapport`, `DettesFournisseursRapport`,
  `TransactionsPeriode` fusionnée et triée) ; `GenererFeuilleRapport`
  (feuille horodatée prête à imprimer/exporter) ; `ActualiserDashboard`
  (14 indicateurs + graphique CA 7 jours + camembert dépenses par catégorie,
  données techniques masquées en `AA:AE`).
- `src/modConnexion.bas` (maj) — Tableau de bord (admin) reconstruit à
  l'ouverture ; Rapports (admin + caissier) ouvre `frmRapports`.
- `docs/INSTALLATION_ETAPE8.md` — création guidée de `frmRapports` (9 types,
  filtre client/fournisseur dynamique), 12 tests.

## Contenu de l'Étape 9 (livrée)

- `src/modSauvegarde.bas` — `EffectuerSauvegarde` : copie horodatée du classeur
  (`SaveCopyAs` vers `CheminSauvegarde`, dossier créé si absent, classeur ouvert
  inchangé, `DerniereSauvegarde` mise à jour, journalisation) ; sauvegarde
  **automatique** par `Application.OnTime` (`DemarrerSauvegardeAuto` /
  `ProchaineSauvegardeAuto` / `ArreterSauvegardeAuto`), fréquence paramétrable
  (`FrequenceSauvegardeMin`, 30 min par défaut), arrêt propre à la fermeture
  pour empêcher Excel de rouvrir le classeur.
- `docs/INSTALLATION_ETAPE9.md` — mise à jour de `ThisWorkbook`, paramètres de
  sauvegarde, **mode production** (nettoyage des données de test, comptes réels,
  `MODE_DEVELOPPEMENT = False`, verrouillage du projet VBA), 7 tests,
  checklist finale de mise en service et procédure de restauration.

## Contenu de l'Étape 10 (livrée)

- `src/modInventaire.bas` — inventaire physique en 3 temps : `DemarrerInventaire`
  (fige le stock théorique de tous les produits actifs, un seul EN_COURS à la
  fois), `CompterProduit` (quantité réellement présente, produit par produit),
  `ValiderInventaire` (régularise le stock à la quantité comptée via
  `modStocks.AjusterStock` — chaque écart historisé dans `tMouvementsStock`,
  règle 7 — et valorise les écarts au prix d'achat) ; `AnnulerInventaire`
  (avant validation uniquement) ; `InventaireEnCours`, `ListerInventaires`,
  `LignesInventaire`, `ProgressionInventaire`. Réservé à l'ADMINISTRATEUR.
- `src/modInstallation.bas` (maj) — feuilles INVENTAIRES / DETAILS_INVENTAIRES
  et tables `tInventaires` / `tInventaireLignes` (19 feuilles, 17 tables).
  **Correction** : `MasquerFeuillesTechniques` et `ProtegerFeuillesDonnees` sont
  désormais réellement appelées — le mode production de l'Étape 9 masquait
  et protégeait les feuilles seulement après cette correction.
- `src/modConnexion.bas` (maj) — le bouton Inventaires (admin) ouvre
  `frmInventaire`.
- `docs/INSTALLATION_ETAPE10.md` — création guidée de `frmInventaire`
  (démarrage, comptage, progression, historique, validation avec confirmation),
  10 tests.

## Architecture

Voir `docs/ARCHITECTURE.md` : schéma des 15 tables (colonnes, clés, relations),
conventions de nommage (feuilles, tables, modules, contrôles UserForm),
et règles de gestion.

---

## Installation de l'Étape 1 (5 minutes)

1. Ouvrir Microsoft Excel (Windows) → **Nouveau classeur vierge**.
2. **Alt + F11** pour ouvrir l'éditeur VBA.
3. Menu **Fichier → Importer un fichier…** : importer `src/modInstallation.bas`
   puis `src/modUtilitaires.bas`.
4. Dans `modInstallation`, placer le curseur dans `InstallerApplication` et appuyer
   sur **F5**. Confirmer le message.
5. Revenir dans Excel, **Fichier → Enregistrer sous → Classeur Excel (prenant en
   charge les macros) (*.xlsm)**, nommé par exemple `GestionCommerciale.xlsm`.

> Le classeur reste par défaut en **mode développement** (feuilles visibles et non
> protégées) pour faciliter les étapes suivantes. En fin de projet, passer
> `MODE_DEVELOPPEMENT = False` dans `modInstallation` : les feuilles techniques seront
> masquées et protégées avec le mot de passe `MOT_DE_PASSE_FEUILLES`.

## Tests de l'Étape 1

Exécuter dans la fenêtre Exécution (**Ctrl + G** dans l'éditeur VBA) :

```vba
' 1. Les 17 feuilles existent
Debug.Print FeuilleExiste("PRODUITS"), FeuilleExiste("JOURNAL_ACTIVITES")

' 2. Les tables sont accessibles
Debug.Print ObtenirTable("tProduits").Name, ObtenirTable("tParametres").Name

' 3. Identifiant unique
Debug.Print ProchainID("tUtilisateurs")        ' -> 2 (l'admin a l'ID 1)

' 4. Génération de code unique
Debug.Print GenererCode("PRD", "tProduits", "CodeProduit")   ' -> PRD0001

' 5. Ajout + journalisation + lecture
AjouterEntree "tProduits", Array( _
    Array("CodeProduit", GenererCode("PRD", "tProduits", "CodeProduit")), _
    Array("Designation", "Sac de riz 25kg"), _
    Array("Categorie", "Alimentation"), _
    Array("Unite", "Sac"), _
    Array("PrixAchat", 16000), _
    Array("PrixVente", 17500), _
    Array("SeuilAlerte", 10))
Debug.Print LigneParValeur("tProduits", "CodeProduit", "PRD0001").Index  ' -> 1
Debug.Print ValeurParam("Devise")              ' -> FCFA
Debug.Print FormaterMontant(17500)             ' -> 17 500 FCFA
```

Vérifier ensuite :

- [ ] Feuille `PRODUITS` : la ligne `PRD0001` apparaît dans le tableau `tProduits`
      avec ID=1, DateCreation/DateModification remplies, Actif=VRAI.
- [ ] Feuille `JOURNAL_ACTIVITES` : aucune ligne encore (le journal est alimenté
      par les futurs modules via `Journaliser`).
- [ ] Feuille `PARAMETRES` : les 9 paramètres par défaut, dont `Devise = FCFA`.
- [ ] Feuille `UTILISATEURS` : un seul utilisateur `admin`, rôle ADMINISTRATEUR,
      mot de passe haché (pas de texte en clair).
- [ ] Réexécuter `InstallerApplication` : aucun doublon ni erreur (procédure idempotente).

⚠️ Le test ci-dessus insère une ligne de démonstration : supprimez-la dans `PRODUITS`
avant la mise en production, ou conservez-la comme exemple.

---

## Règles appliquées dès maintenant

1. **Aucune formule complexe dans les feuilles** : tout calcul sera fait en VBA.
2. **Identifiants uniques** : `ID` numérique en première colonne de chaque table +
   codes lisibles (`GenererCode`).
3. **Jamais de suppression brutale** : référentiels (produits, clients, fournisseurs)
   désactivés via `Actif` ; corrections de transactions par contrepassation (étapes 5-6).
4. **Journalisation** : `Journaliser` est déjà branché sur `tJournal` et sera appelé
   par toutes les opérations sensibles.
5. **Accès aux données centralisé** : tout passe par `modUtilitaires` (noms de
   colonnes, jamais de positions fixes) — les feuilles peuvent être masquées/protégées
   sans casser le code.
