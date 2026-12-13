# ÉTAPE 9 — Finalisation : sauvegarde automatique et mise en production

## Objectif

- Sauvegarder automatiquement le classeur à intervalle régulier (paramétrable).
- Sauvegarde manuelle disponible à tout moment.
- Basculer l'application en **mode production** : feuilles masquées et protégées, projet VBA verrouillé.
- Fournir la **checklist de mise en service** complète.

Le module `modSauvegarde` ne modifie **aucune** logique des étapes 1 à 8 : il ajoute uniquement la couche de sauvegarde.

---

## 1. Importer le module

1. Ouvrez votre classeur (`Fichier > Options > Centre de gestion de la confidentialité` : VBA activé, comme aux étapes précédentes).
2. `Alt + F11` pour ouvrir l'éditeur VBA.
3. `Fichier > Importer un fichier…` et sélectionnez `src/modSauvegarde.bas`.
4. Le module apparaît dans l'explorateur de projets sous **Modules**.

---

## 2. Mettre à jour le code de `ThisWorkbook`

Dans l'éditeur VBA, double-cliquez sur **ThisWorkbook** (à gauche, section `Microsoft Excel Objets`) et **remplacez tout** son contenu par :

```vba
Option Explicit

Private Sub Workbook_Open()
    DemarrerApplication
    modSauvegarde.DemarrerSauvegardeAuto
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    modSauvegarde.ArreterSauvegardeAuto
    ThisWorkbook.Save
End Sub
```

**Pourquoi ces deux lignes supplémentaires sont indispensables :**

- `DemarrerSauvegardeAuto` à l'ouverture : planifie la première sauvegarde automatique.
- `ArreterSauvegardeAuto` à la fermeture : `Application.OnTime` avec une tâche planifiée **rouvrirait le classeur** pour l'exécuter si on ne l'annule pas.
- `ThisWorkbook.Save` : garantit qu'aucune donnée n'est perdue à la fermeture.

---

## 3. Paramètres utilisés (feuille PARAMETRES, table `tParametres`)

| Paramètre             | Valeur par défaut (sinon) | Rôle                                            |
|-----------------------|---------------------------|-------------------------------------------------|
| `CheminSauvegarde`    | Dossier du classeur       | Dossier où sont écrites les copies `.xlsm`      |
| `FrequenceSauvegardeMin` | `30` (30 minutes)      | Intervalle entre deux sauvegardes automatiques  |
| `DerniereSauvegarde`  | —                         | Date/heure de la dernière sauvegarde réussie    |

Vous pouvez modifier `CheminSauvegarde` et `FrequenceSauvegardeMin` à tout moment : déprotégez temporairement PARAMETRES ou demandez à l'administrateur de le faire avant de passer en production. Si le dossier indiqué n'existe pas, le module tente de le créer ; en cas d'échec, un message est journalisé et l'application continue de fonctionner.

**Optionnel — bouton de sauvegarde manuelle sur le menu :** sur `frmMenuPrincipal`, ajoutez un bouton `cmdSauvegarder` (Caption : « Sauvegarder ») et dans son code :

```vba
Private Sub cmdSauvegarder_Click()
    modSauvegarde.EffectuerSauvegarde False
End Sub
```

Sans bouton, la sauvegarde manuelle reste accessible par `Alt + F8` → `EffectuerSauvegarde` → Exécuter.

---

## 4. Ce que fait le module

- **`EffectuerSauvegarde([silencieux])`** : copie le classeur avec `SaveCopyAs` vers `<CheminSauvegarde>\<NomDuClasseur>_aaaammjj-hhmmss.xlsm`. Le classeur ouvert n'est ni modifié ni verrouillé. Refuse poliment si le classeur n'a jamais été enregistré. Met à jour `DerniereSauvegarde` et journalise (`SAUVEGARDE_EFFECTUEE` / `SAUVEGARDE_ECHEC`).
- **`DemarrerSauvegardeAuto`** : lit `FrequenceSauvegardeMin` et planifie `ProchaineSauvegardeAuto` via `Application.OnTime`.
- **`ProchaineSauvegardeAuto`** : effectue une sauvegarde silencieuse (aucun MsgBox) puis se replanifie — la boucle tourne tant que le classeur est ouvert.
- **`ArreterSauvegardeAuto`** : annule la tâche planifiée en cours.

Les sauvegardes s'accumulent volontairement (c'est un historique de secours). Pensez à nettoyer le dossier de sauvegarde périodiquement (garder par exemple les 10 dernières).

---

## 5. Passer en mode production

À faire **uniquement après avoir terminé tous les tests des étapes 1 à 9**.

### 5.1 Nettoyer les données de test

1. Déconnectez-vous puis reconnectez-vous en ADMINISTRATEUR.
2. Supprimez (boutons Supprimer des formulaires) :
   - les produits de test (`PRD-…` de démonstration),
   - les clients, fournisseurs, achats, ventes, dépenses de test.
   - Les transactions **validées** sont protégées contre la suppression (annulation/contrepassation) : utilisez « Annuler » si nécessaire, ou supprimez manuellement les lignes de test des feuilles concernées après les avoir déprotégées (voir 5.4).
3. Supprimez les feuilles de documents générés pendant les tests : `BON_…`, `FACT_…`, `RAPPORT_…` (clic droit sur l'onglet > Supprimer).

### 5.2 Renseigner les vrais paramètres (feuille PARAMETRES)

- Nom de l'entreprise, adresse, téléphone, email, mentions légales/numéro de téléphone/numéro NINEA-RC sur factures.
- Vérifiez `Devise` = `FCFA`, `CheminSauvegarde` (de préférence **hors** du dossier du classeur, ex. `D:\Sauvegardes_Gesti_Commerce`), `FrequenceSauvegardeMin`.

### 5.3 Sécuriser les comptes

- Changez le mot de passe administrateur (formulaire Paramètres > Utilisateurs, ou feuille UTILISATEURS : la colonne MotDePasse contient le hash — utilisez le formulaire, jamais la feuille).
- Supprimez les comptes de test inutiles (`caisse1`, etc.), gardez uniquement les comptes réels.
- Rôles : ADMINISTRATEUR pour vous, CAISSIER pour les vendeurs (rappel : un caissier n'a **pas** accès à Produits, Fournisseurs, Achats, Paramètres, Tableau de bord).

### 5.4 Basculer `MODE_DEVELOPPEMENT = False`

1. `Alt + F11` → module `modInstallation`.
2. Remplacez `Public Const MODE_DEVELOPPEMENT As Boolean = True` par `= False`.
3. Fermez l'éditeur, puis `Alt + F8` → `InstallerApplication` → Exécuter.

Résultat : toutes les feuilles techniques (PRODUITS, CLIENTS, VENTES, CAISSE, etc.) sont **masquées et protégées**. Seuls ACCUEIL et DASHBOARD restent visibles. L'application continue de fonctionner intégralement via les formulaires : la protection est posée en `UserInterfaceOnly`, le VBA écrit toujours dans les tables.

Pour intervenir ponctuellement sur les feuilles (maintenance) : déprotégez avec le mot de passe de `modUtilitaires` (`MOT_DE_PASSE_FEUILLES`), ou remettez temporairement `MODE_DEVELOPPEMENT = True` et relancez `InstallerApplication`.

### 5.5 Protéger le projet VBA

1. `Alt + F11` → clic droit sur `VBAProject` > **Propriétés de VBAProject**.
2. Onglet **Protection** : cochez « Verrouiller le projet pour l'affichage », saisissez un mot de passe **fort** et notez-le en lieu sûr (il n'est pas récupérable s'il est perdu).
3. Enregistrez et fermez le classeur.

---

## 6. Tests de l'étape 9

Avant les tests, vérifiez que `MODE_DEVELOPPEMENT` est encore à `True`.

| # | Test | Procédure | Résultat attendu |
|---|------|-----------|------------------|
| T1 | Sauvegarde manuelle | `Alt + F8` > `EffectuerSauvegarde` > Exécuter | MsgBox de confirmation ; un fichier `<nom>_aaaammjj-hhmmss.xlsm` existe dans le dossier ; `DerniereSauvegarde` mise à jour dans PARAMETRES ; ligne dans JOURNAL_ACTIVITES |
| T2 | Dossier inexistant | Mettre `CheminSauvegarde` = `C:\Temp\GestiSauv` (inexistant) puis T1 | Le dossier est créé et la sauvegarde y est écrite |
| T3 | Classeur jamais enregistré | (optionnel, sur une copie vierge) Exécuter `EffectuerSauvegarde` | Message : « enregistrez d'abord le classeur », aucune erreur VBA |
| T4 | Sauvegarde automatique | `FrequenceSauvegardeMin` = `1`, puis `Alt + F8` > `DemarrerSauvegardeAuto` > Exécuter ; attendre ~1 minute sans toucher au classeur | Un nouveau fichier de sauvegarde apparaît toutes les minutes, sans aucun MsgBox ni fenêtre parasite |
| T5 | Arrêt de la sauvegarde auto | `Alt + F8` > `ArreterSauvegardeAuto` > Exécuter ; attendre 1–2 minutes | Aucun nouveau fichier ; à la fermeture/rouverture du classeur, aucune tâche OnTime résiduelle (Excel ne rouvre pas le classeur) |
| T6 | Cycle complet en production | Appliquer la section 5 puis : ouvrir → connexion ADMINISTRATEUR → vendre un produit → encaisser → consulter DASHBOARD → fermer | Feuilles techniques invisibles, édition manuelle refusée si on les affiche, application 100 % fonctionnelle via formulaires, sauvegarde auto active, fichier sauvegardé à la fermeture |
| T7 | Rôle caissier en production | Connexion CAISSIER | Menus : Ventes, Caisse, Dépenses, Clients, Stocks, Rapports uniquement ; Produits/Fournisseurs/Achats/Paramètres refusés avec message |

---

## 7. Checklist finale de mise en service

- [ ] Étapes 1 à 8 testées et fonctionnelles (module par module)
- [ ] T1 à T5 de l'étape 9 passés
- [ ] Données de test supprimées, feuilles `BON_` / `FACT_` / `RAPPORT_` de test supprimées
- [ ] PARAMETRES complet (entreprise, devise FCFA, chemin de sauvegarde, fréquence)
- [ ] Comptes utilisateurs réels créés, mot de passe admin changé, comptes de test supprimés
- [ ] `MODE_DEVELOPPEMENT = False`, `InstallerApplication` relancé
- [ ] Sauvegarde manuelle effectuée avec succès
- [ ] Projet VBA verrouillé par mot de passe
- [ ] Classeur enregistré (`.xlsm`) dans un dossier dédié, dossier de sauvegarde distinct (idéalement autre disque/clé USB)
- [ ] T6 et T7 passés en conditions réelles
- [ ] Mot de passe VBA + mots de passe applicatifs notés en lieu sûr (papier, hors de l'ordinateur)

---

## 8. Procédure de restauration en cas de problème

1. Ne travaillez **jamais** directement dans un fichier de sauvegarde.
2. Ouvrez la sauvegarde la plus récente du dossier `CheminSauvegarde`.
3. Si Excel demande d'activer les macros : oui.
4. Connectez-vous, vérifiez DASHBOARD et JOURNAL_ACTIVITES pour identifier la dernière opération valide.
5. Si le classeur principal est corrompu : remplacez-le par la sauvegarde (renommez-la ou enregistrez-la à l'emplacement principal) et reprenez le travail.

---

**Fin de l'étape 9.** L'application est désormais complète : les 10 étapes du cahier des charges (modules A à K) sont couvertes.
