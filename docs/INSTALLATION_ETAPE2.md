# Guide d'installation et de tests — Étape 2 (Sécurité & connexion)

Prérequis : Étape 1 installée et testée (`docs/INSTALLATION_ETAPE1.md`).

Cette étape installe :

- `src/modSecurite.bas` — sessions, rôles, permissions, gestion des comptes ;
- `src/modConnexion.bas` — démarrage de l'application, menu principal, déconnexion ;
- **frmConnexion** — écran de connexion (à créer manuellement, 5 minutes) ;
- **frmMenuPrincipal** — menu principal (à créer manuellement, 10 minutes).

---

## 1. Importer les deux modules

Dans l'éditeur VBA (Alt+F11) du classeur `GestionCommerciale.xlsm` :

**Fichier → Importer un fichier…** : `src/modSecurite.bas`, puis `src/modConnexion.bas`.

## 2. Créer le formulaire frmConnexion

1. **Insertion → UserForm**. Dans la fenêtre Propriétés (F4) :
   - `(Name)` : `frmConnexion`
   - `Caption` : `Connexion - Gestion Commerciale`
   - `StartUpPosition` : `1 - CenterOwner`
   - Taille conseillée : environ **360 x 240** points.
2. Ajouter les contrôles de la Boîte à outils, avec ces noms **exacts** :

| Contrôle | Nom | Propriétés principales |
|---|---|---|
| Label | `lblTitre` | Caption `GESTION COMMERCIALE` ; Font : gras, taille 14 ; ForeColor : RGB(31,78,120) |
| Label | `lblNom` | Caption `Nom d'utilisateur :` |
| TextBox | `txtNom` | Largeur ~200 |
| Label | `lblMotDePasse` | Caption `Mot de passe :` |
| TextBox | `txtMotDePasse` | `PasswordChar` : `*` |
| CommandButton | `cmdConnexion` | Caption `Se connecter` ; `Default` : `True` |
| CommandButton | `cmdQuitter` | Caption `Quitter` |
| Label | `lblErreur` | Caption vide ; ForeColor : RGB(192,0,0) ; Font : gras |

3. Clic droit sur le formulaire → **Afficher le code**, coller :

```vba
Option Explicit

Private Sub UserForm_Initialize()
    modSecurite.ReinitialiserTentatives
    lblErreur.Caption = ""
    txtNom.Text = ""
    txtMotDePasse.Text = ""
End Sub

Private Sub cmdConnexion_Click()
    If modSecurite.ConnexionUtilisateur(txtNom.Text, txtMotDePasse.Text) Then
        Unload Me
        modConnexion.OuvrirMenuPrincipal
    Else
        If modSecurite.TentativesEchouees >= modSecurite.MAX_TENTATIVES Then
            Journaliser "SECURITE", "BLOCAGE_CONNEXION", _
                modSecurite.MAX_TENTATIVES & " tentatives echouees - fermeture"
            MsgBox "Trop de tentatives echouees." & vbCrLf & _
                "L'application va se fermer.", vbCritical, "Securite"
            ThisWorkbook.Save
            Application.Quit
        Else
            lblErreur.Caption = modSecurite.DernierMessage & vbCrLf & _
                "Tentative " & modSecurite.TentativesEchouees & _
                " sur " & modSecurite.MAX_TENTATIVES & "."
            txtMotDePasse.Text = ""
            txtMotDePasse.SetFocus
        End If
    End If
End Sub

Private Sub cmdQuitter_Click()
    If MsgBox("Fermer l'application ?", vbYesNo + vbQuestion, "Quitter") = vbYes Then
        ThisWorkbook.Save
        Application.Quit
    End If
End Sub
```

## 3. Créer le formulaire frmMenuPrincipal

1. **Insertion → UserForm** :
   - `(Name)` : `frmMenuPrincipal`
   - `Caption` : `Menu principal`
   - `StartUpPosition` : `1 - CenterOwner`
   - Taille conseillée : environ **430 x 480** points.
2. Contrôles :

| Contrôle | Nom | Caption |
|---|---|---|
| Label | `lblTitre` | `MENU PRINCIPAL` (gras, taille 16) |
| Label | `lblUtilisateur` | (vide, rempli par le code) |
| CommandButton | `cmdTableauBord` | `Tableau de bord` |
| CommandButton | `cmdProduits` | `Produits` |
| CommandButton | `cmdClients` | `Clients` |
| CommandButton | `cmdFournisseurs` | `Fournisseurs` |
| CommandButton | `cmdAchats` | `Achats` |
| CommandButton | `cmdVentes` | `Ventes` |
| CommandButton | `cmdStocks` | `Stocks` |
| CommandButton | `cmdCaisse` | `Caisse` |
| CommandButton | `cmdDepenses` | `Dépenses` |
| CommandButton | `cmdRapports` | `Rapports` |
| CommandButton | `cmdParametres` | `Paramètres` |
| CommandButton | `cmdDeconnexion` | `Déconnexion` |
| CommandButton | `cmdQuitter` | `Quitter Excel` |

   Disposition conseillée : boutons en 2 colonnes (150 x 34 points chacun),
   `cmdDeconnexion` et `cmdQuitter` en bas. Styles conseillés : BackColor
   RGB(31,78,120) et Caption blanc pour `lblTitre` ; `cmdDeconnexion` en
   RGB(192,0,0) / blanc. Icônes : acceptées, mais facultatives à ce stade.

3. Coller ce code dans le module du formulaire :

```vba
Option Explicit

Private Sub UserForm_Initialize()
    Me.Caption = "Gestion Commerciale - " & ValeurParam("NomEntreprise", "Mon Entreprise")
    lblUtilisateur.Caption = "Connecte : " & modSecurite.UtilisateurCourant & _
        "   |   Role : " & modSecurite.RoleCourant
    AppliquerPermissions
End Sub

Private Sub AppliquerPermissions()
    cmdTableauBord.Enabled = modSecurite.VerifierPermission("DASHBOARD")
    cmdProduits.Enabled = modSecurite.VerifierPermission("PRODUITS")
    cmdClients.Enabled = modSecurite.VerifierPermission("CLIENTS")
    cmdFournisseurs.Enabled = modSecurite.VerifierPermission("FOURNISSEURS")
    cmdAchats.Enabled = modSecurite.VerifierPermission("ACHATS")
    cmdVentes.Enabled = modSecurite.VerifierPermission("VENTES")
    cmdStocks.Enabled = modSecurite.VerifierPermission("STOCKS")
    cmdCaisse.Enabled = modSecurite.VerifierPermission("CAISSE")
    cmdDepenses.Enabled = modSecurite.VerifierPermission("DEPENSES")
    cmdRapports.Enabled = modSecurite.VerifierPermission("RAPPORTS")
    cmdParametres.Enabled = modSecurite.VerifierPermission("PARAMETRES")
End Sub

Private Sub cmdTableauBord_Click()
    modConnexion.OuvrirModule "DASHBOARD"
End Sub

Private Sub cmdProduits_Click()
    modConnexion.OuvrirModule "PRODUITS"
End Sub

Private Sub cmdClients_Click()
    modConnexion.OuvrirModule "CLIENTS"
End Sub

Private Sub cmdFournisseurs_Click()
    modConnexion.OuvrirModule "FOURNISSEURS"
End Sub

Private Sub cmdAchats_Click()
    modConnexion.OuvrirModule "ACHATS"
End Sub

Private Sub cmdVentes_Click()
    modConnexion.OuvrirModule "VENTES"
End Sub

Private Sub cmdStocks_Click()
    modConnexion.OuvrirModule "STOCKS"
End Sub

Private Sub cmdCaisse_Click()
    modConnexion.OuvrirModule "CAISSE"
End Sub

Private Sub cmdDepenses_Click()
    modConnexion.OuvrirModule "DEPENSES"
End Sub

Private Sub cmdRapports_Click()
    modConnexion.OuvrirModule "RAPPORTS"
End Sub

Private Sub cmdParametres_Click()
    modConnexion.OuvrirModule "PARAMETRES"
End Sub

Private Sub cmdDeconnexion_Click()
    modConnexion.Deconnecter
End Sub

Private Sub cmdQuitter_Click()
    modConnexion.QuitterApplication
End Sub
```

## 4. Démarrage automatique et bouton d'accueil

1. Dans l'éditeur VBA, double-cliquer sur **ThisWorkbook** et coller :

```vba
Private Sub Workbook_Open()
    DemarrerApplication
End Sub
```

2. Dans la fenêtre Exécution (Ctrl+G), exécuter `InstallerBoutonAccueil`
   (ou Alt+F8 → `InstallerBoutonAccueil`) : un bouton **SE CONNECTER** est ajouté
   sur la feuille ACCUEIL (une seule fois, même si la commande est relancée).

3. **Attention Excel 2007+** : si le classeur s'ouvre avec les macros désactivées,
   cliquer sur **Activer le contenu** dans la barre d'avertissement.

---

## 5. Tests de l'Étape 2

Exécuter Alt+F8 → `DemarrerApplication` (ou rouvrir le classeur) :

| # | Test | Résultat attendu |
|---|---|---|
| T1 | Saisir `admin` + mot de passe faux 2 fois | Message rouge : « Nom d'utilisateur ou mot de passe incorrect. Tentative 1 sur 3. » puis 2 sur 3 |
| T2 | 3ᵉ échec | Message « Trop de tentatives échouées », l'application se ferme (classeur sauvegardé) |
| T3 | Rouvrir, se connecter `admin` / `admin123` | frmConnexion se ferme, **frmMenuPrincipal** s'ouvre ; titre = nom d'entreprise ; libellé « Connecte : admin \| Role : ADMINISTRATEUR » |
| T4 | Feuille `UTILISATEURS` | `DerniereConnexion` mise à jour ; feuille `JOURNAL_ACTIVITES` : lignes ECHEC_CONNEXION puis CONNEXION |
| T5 | Créer un caissier (fenêtre Exécution, en tant qu'admin) : `? modSecurite.CreerUtilisateur("caisse1","caisse123","CAISSIER")` | `Vrai` ; nouvelle ligne dans `tUtilisateurs` |
| T6 | Se déconnecter (bouton Déconnexion), se reconnecter avec `caisse1` / `caisse123` | Menu ouvert, mais **Produits, Fournisseurs, Achats, Paramètres grisés** ; Ventes, Caisse, Dépenses, Clients, Stocks, Rapports actifs |
| T7 | En tant que caisse1, fenêtre Exécution : `? modSecurite.CreerUtilisateur("x","xxxxxx","CAISSIER")` | `Faux` + message « Opération réservée à l'administrateur » (contrôle interne, pas seulement l'interface) |
| T8 | `? modSecurite.ChangerMotDePasse("caisse123","caisse456","caisse456")` | `Vrai` ; l'ancien mot de passe ne fonctionne plus, le nouveau oui |
| T9 | Déconnexion → écran de connexion réaffiché ; fermer/rouvrir le classeur | La connexion démarre automatiquement (Workbook_Open) et le bouton SE CONNECTER existe sur ACCUEIL |

- [ ] Tous les tests passent
- [ ] `JOURNAL_ACTIVITES` trace connexions, échecs, création de compte, déconnexion

## 6. Notes de sécurité

- Les mots de passe ne sont jamais stockés en clair (`HacherTexte`).
- Après le T3, **changez immédiatement le mot de passe admin** :
  `? modSecurite.ChangerMotDePasse("admin123","votreNouveauMotDePasse","votreNouveauMotDePasse")`.
- Les permissions sont contrôlées **dans le code métier** (`VerifierPermission`),
  pas seulement par l'état des boutons : même un accès direct aux procédures
  reste bloqué pour le caissier.
- Étape suivante (Étape 3) : `modProduits` et `modStocks` + formulaires
  `frmProduits` et `frmStocks` (CRUD, recherche, alertes de seuil).
