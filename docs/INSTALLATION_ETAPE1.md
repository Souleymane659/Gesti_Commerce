# Guide d'installation et de tests — Étape 1

Ce guide détaille la mise en place de la structure du classeur et la validation
des tests avant de passer à l'Étape 2 (sécurité et connexion).

## 1. Installation

1. Ouvrir Microsoft Excel (Windows) → **Classeur vierge**.
2. **Alt + F11** : ouvrir l'éditeur VBA.
3. **Fichier → Importer un fichier…** : importer `src/modInstallation.bas`,
   puis `src/modUtilitaires.bas`.
4. Dans `modInstallation`, cliquer dans `InstallerApplication` puis **F5**.
   Confirmer le message d'installation.
5. Revenir dans Excel → **Fichier → Enregistrer sous** → type
   **Classeur Excel (prenant en charge les macros) (*.xlsm)**, nom conseillé :
   `GestionCommerciale.xlsm`.

Résultat attendu : 17 feuilles créées dans l'ordre du projet, dont 15 contenant
un tableau structuré bleu avec en-têtes en majuscules type `ID`, `CodeProduit`…

## 2. Tests dans la fenêtre Exécution (Ctrl + G)

```vba
' T1 - Les 17 feuilles existent
Debug.Print FeuilleExiste("ACCUEIL"), FeuilleExiste("PRODUITS"), _
    FeuilleExiste("JOURNAL_ACTIVITES")      ' Vrai Vrai Vrai

' T2 - Les tables sont accessibles
Debug.Print ObtenirTable("tProduits").Name, _
    ObtenirTable("tParametres").Name        ' tProduits tParametres

' T3 - Clé primaire unique
Debug.Print ProchainID("tUtilisateurs")     ' 2 (l'admin occupe l'ID 1)

' T4 - Code lisible unique
Debug.Print GenererCode("PRD", "tProduits", "CodeProduit")   ' PRD0001

' T5 - Ajout d'un produit de démonstration
AjouterEntree "tProduits", Array( _
    Array("CodeProduit", GenererCode("PRD", "tProduits", "CodeProduit")), _
    Array("Designation", "Sac de riz 25kg"), _
    Array("Categorie", "Alimentation"), _
    Array("Unite", "Sac"), _
    Array("PrixAchat", 16000), _
    Array("PrixVente", 17500), _
    Array("SeuilAlerte", 10))

' T6 - Lecture par code + paramètres + format monétaire
Debug.Print LigneParValeur("tProduits", "CodeProduit", "PRD0001").Index  ' 1
Debug.Print ValeurParam("Devise")           ' FCFA
Debug.Print FormaterMontant(17500)          ' 17 500 FCFA

' T7 - Second code unique (pas de doublon après ajout)
Debug.Print GenererCode("PRD", "tProduits", "CodeProduit")   ' PRD0002
```

## 3. Checklist de validation

- [ ] Feuille `PRODUITS` : ligne `PRD0001` avec ID = 1, `DateCreation` et
      `DateModification` remplies, `Actif = VRAI`.
- [ ] Feuille `PARAMETRES` : 9 paramètres par défaut, dont `Devise = FCFA`.
- [ ] Feuille `UTILISATEURS` : un seul utilisateur `admin`, rôle
      `ADMINISTRATEUR`, mot de passe **haché** (aucun texte en clair).
- [ ] T2 réexécuté : réexécuter `InstallerApplication` ne crée aucun doublon
      ni erreur (procédure idempotente).
- [ ] T7 : après le produit de démonstration, le code suivant proposé est bien
      `PRD0002`.

> Le T5 insère une ligne de démonstration : la supprimer avant la mise en
> production, ou la conserver comme exemple.

## 4. Notes

- Le classeur reste en **mode développement** (`MODE_DEVELOPPEMENT = True` dans
  `modInstallation`) : feuilles visibles et non protégées pour faciliter les
  étapes suivantes. Passer la constante à `False` en fin de projet masque les
  feuilles techniques et les protège.
- Le mot de passe de protection des feuilles est la constante
  `MOT_DE_PASSE_FEUILLES` de `modInstallation` (à modifier avant production).
- Étape suivante : `modSecurite`, `modConnexion`, `frmConnexion` et
  `frmMenuPrincipal` (rôles ADMINISTRATEUR / CAISSIER).
