Attribute VB_Name = "modSecurite"
Option Explicit

' =============================================================================
' MODSECURITE - Etape 2 : sessions, roles, permissions, comptes utilisateurs
' -----------------------------------------------------------------------------
' - Aucun mot de passe en clair : tout passe par HacherTexte (modUtilitaires).
' - Toute tentative de connexion, reussie ou non, est journalisee.
' - Les operations sur les comptes sont reservees a l'administrateur.
' =============================================================================

Public Const ROLE_ADMIN As String = "ADMINISTRATEUR"
Public Const ROLE_CAISSIER As String = "CAISSIER"
Public Const MAX_TENTATIVES As Long = 3
Public Const LONGUEUR_MIN_MDP As Long = 6

' Etat de session (prive : toujours passer par les Property Get)
Private mConnecte As Boolean
Private mNomUtilisateur As String
Private mRole As String
Private mTentatives As Long
Private mDernierMessage As String

Public Property Get EstConnecte() As Boolean
    EstConnecte = mConnecte
End Property

Public Property Get UtilisateurCourant() As String
    UtilisateurCourant = mNomUtilisateur
End Property

Public Property Get RoleCourant() As String
    RoleCourant = mRole
End Property

Public Property Get TentativesEchouees() As Long
    TentativesEchouees = mTentatives
End Property

Public Property Get DernierMessage() As String
    DernierMessage = mDernierMessage
End Property

' =============================================================================
' CONNEXION / DECONNEXION
' =============================================================================
' Renvoie True si la connexion est acceptee. En cas d'echec, consulter
' DernierMessage et TentativesEchouees.
Public Function ConnexionUtilisateur(ByVal nomUtilisateur As String, _
    ByVal motDePasse As String) As Boolean

    Dim lo As ListObject, lr As ListRow

    nomUtilisateur = Trim$(nomUtilisateur)
    mDernierMessage = "Nom d'utilisateur ou mot de passe incorrect."

    If Not TexteValide(nomUtilisateur) Or Not TexteValide(motDePasse) Then
        mDernierMessage = "Veuillez saisir le nom d'utilisateur et le mot de passe."
        Exit Function
    End If

    On Error GoTo GestionErreur

    Set lo = ObtenirTable("tUtilisateurs")
    Set lr = LigneParValeur("tUtilisateurs", "NomUtilisateur", nomUtilisateur)

    If lr Is Nothing Then
        mTentatives = mTentatives + 1
        Journaliser "SECURITE", "ECHEC_CONNEXION", _
            "Utilisateur inconnu : " & nomUtilisateur
        Exit Function
    End If

    If Not CBool(LireValeur(lo, lr.Index, "Actif")) Then
        mDernierMessage = "Ce compte est desactive. Contactez l'administrateur."
        mTentatives = mTentatives + 1
        Journaliser "SECURITE", "ECHEC_CONNEXION", _
            "Compte desactive : " & nomUtilisateur
        Exit Function
    End If

    If StrComp(HacherTexte(motDePasse), _
        CStr(LireValeur(lo, lr.Index, "MotDePasse")), vbBinaryCompare) <> 0 Then
        mTentatives = mTentatives + 1
        Journaliser "SECURITE", "ECHEC_CONNEXION", _
            "Mot de passe errone : " & nomUtilisateur
        Exit Function
    End If

    ' Connexion acceptee
    mConnecte = True
    mNomUtilisateur = nomUtilisateur
    mRole = CStr(LireValeur(lo, lr.Index, "Role"))
    mTentatives = 0
    UtilisateurConnecte = nomUtilisateur

    MettreAJourEntree lr, Array(Array("DerniereConnexion", Now))
    Journaliser "SECURITE", "CONNEXION", _
        "Connexion de " & nomUtilisateur & " (" & mRole & ")"

    ConnexionUtilisateur = True
    Exit Function

GestionErreur:
    mDernierMessage = "Erreur lors de la connexion : " & Err.Description
End Function

Public Sub ReinitialiserTentatives()
    mTentatives = 0
End Sub

Public Sub Deconnexion()
    If mConnecte Then
        Journaliser "SECURITE", "DECONNEXION", "Deconnexion de " & mNomUtilisateur
    End If
    mConnecte = False
    mNomUtilisateur = ""
    mRole = ""
    UtilisateurConnecte = ""
End Sub

' =============================================================================
' PERMISSIONS
' =============================================================================
' L'administrateur a acces a tout. Le caissier n'accede qu'aux modules
' commerciaux et de caisse. action = nom du module (PRODUITS, VENTES...).
Public Function VerifierPermission(ByVal action As String) As Boolean
    If Not mConnecte Then Exit Function
    If StrComp(mRole, ROLE_ADMIN, vbTextCompare) = 0 Then
        VerifierPermission = True
        Exit Function
    End If
    VerifierPermission = ActionAutoriseeCaissier(action)
End Function

Private Function ActionAutoriseeCaissier(ByVal action As String) As Boolean
    Select Case UCase$(Trim$(action))
        Case "VENTES", "CAISSE", "DEPENSES", "CLIENTS", "STOCKS", "RAPPORTS"
            ActionAutoriseeCaissier = True
        Case Else
            ActionAutoriseeCaissier = False
    End Select
End Function

' =============================================================================
' MOT DE PASSE (utilisateur connecte)
' =============================================================================
Public Function ChangerMotDePasse(ByVal ancienMotDePasse As String, _
    ByVal nouveauMotDePasse As String, ByVal confirmation As String) As Boolean

    Dim lo As ListObject, lr As ListRow

    mDernierMessage = ""

    If Not mConnecte Then
        mDernierMessage = "Aucune session ouverte."
        Exit Function
    End If

    Set lo = ObtenirTable("tUtilisateurs")
    Set lr = LigneParValeur("tUtilisateurs", "NomUtilisateur", mNomUtilisateur)
    If lr Is Nothing Then
        mDernierMessage = "Session invalide : utilisateur introuvable."
        Exit Function
    End If

    If StrComp(HacherTexte(ancienMotDePasse), _
        CStr(LireValeur(lo, lr.Index, "MotDePasse")), vbBinaryCompare) <> 0 Then
        mDernierMessage = "L'ancien mot de passe est incorrect."
        Exit Function
    End If

    If Len(nouveauMotDePasse) < LONGUEUR_MIN_MDP Then
        mDernierMessage = "Le nouveau mot de passe doit contenir au moins " & _
            LONGUEUR_MIN_MDP & " caracteres."
        Exit Function
    End If

    If StrComp(nouveauMotDePasse, confirmation, vbBinaryCompare) <> 0 Then
        mDernierMessage = "La confirmation ne correspond pas au nouveau mot de passe."
        Exit Function
    End If

    If StrComp(nouveauMotDePasse, ancienMotDePasse, vbBinaryCompare) = 0 Then
        mDernierMessage = "Le nouveau mot de passe doit etre different de l'ancien."
        Exit Function
    End If

    MettreAJourEntree lr, Array(Array("MotDePasse", HacherTexte(nouveauMotDePasse)))
    Journaliser "SECURITE", "CHANGEMENT_MDP", _
        "Changement de mot de passe de " & mNomUtilisateur
    ChangerMotDePasse = True
End Function

' =============================================================================
' GESTION DES COMPTES (reservee a l'administrateur)
' =============================================================================
Public Function CreerUtilisateur(ByVal nomUtilisateur As String, _
    ByVal motDePasse As String, ByVal role As String) As Boolean

    nomUtilisateur = Trim$(nomUtilisateur)
    role = UCase$(Trim$(role))
    mDernierMessage = ""

    If Not ExigerAdmin() Then Exit Function

    If Not TexteValide(nomUtilisateur) Then
        mDernierMessage = "Le nom d'utilisateur est obligatoire."
        Exit Function
    End If

    If Not LigneParValeur("tUtilisateurs", "NomUtilisateur", nomUtilisateur) Is Nothing Then
        mDernierMessage = "Ce nom d'utilisateur existe deja."
        Exit Function
    End If

    If Len(motDePasse) < LONGUEUR_MIN_MDP Then
        mDernierMessage = "Le mot de passe doit contenir au moins " & _
            LONGUEUR_MIN_MDP & " caracteres."
        Exit Function
    End If

    If StrComp(role, ROLE_ADMIN, vbTextCompare) <> 0 And _
        StrComp(role, ROLE_CAISSIER, vbTextCompare) <> 0 Then
        mDernierMessage = "Le role doit etre " & ROLE_ADMIN & " ou " & ROLE_CAISSIER & "."
        Exit Function
    End If

    AjouterEntree "tUtilisateurs", Array( _
        Array("NomUtilisateur", nomUtilisateur), _
        Array("MotDePasse", HacherTexte(motDePasse)), _
        Array("Role", role), _
        Array("Actif", True))

    Journaliser "SECURITE", "CREATION_COMPTE", _
        "Compte '" & nomUtilisateur & "' (" & role & ") cree par " & mNomUtilisateur
    CreerUtilisateur = True
End Function

Public Function DesactiverUtilisateur(ByVal nomUtilisateur As String) As Boolean
    Dim lr As ListRow

    nomUtilisateur = Trim$(nomUtilisateur)
    mDernierMessage = ""

    If Not ExigerAdmin() Then Exit Function

    If StrComp(nomUtilisateur, mNomUtilisateur, vbTextCompare) = 0 Then
        mDernierMessage = "Impossible de desactiver votre propre compte."
        Exit Function
    End If

    Set lr = LigneParValeur("tUtilisateurs", "NomUtilisateur", nomUtilisateur)
    If lr Is Nothing Then
        mDernierMessage = "Utilisateur introuvable : " & nomUtilisateur
        Exit Function
    End If

    DesactiverEntree lr
    Journaliser "SECURITE", "DESACTIVATION_COMPTE", _
        "Compte '" & nomUtilisateur & "' desactive par " & mNomUtilisateur
    DesactiverUtilisateur = True
End Function

Public Function ReactiverUtilisateur(ByVal nomUtilisateur As String) As Boolean
    Dim lr As ListRow

    nomUtilisateur = Trim$(nomUtilisateur)
    mDernierMessage = ""

    If Not ExigerAdmin() Then Exit Function

    Set lr = LigneParValeur("tUtilisateurs", "NomUtilisateur", nomUtilisateur)
    If lr Is Nothing Then
        mDernierMessage = "Utilisateur introuvable : " & nomUtilisateur
        Exit Function
    End If

    MettreAJourEntree lr, Array(Array("Actif", True))
    Journaliser "SECURITE", "REACTIVATION_COMPTE", _
        "Compte '" & nomUtilisateur & "' reactive par " & mNomUtilisateur
    ReactiverUtilisateur = True
End Function

' Reinitialisation du mot de passe d'un compte, par l'administrateur.
Public Function ReinitialiserMotDePasse(ByVal nomUtilisateur As String, _
    ByVal nouveauMotDePasse As String) As Boolean

    Dim lr As ListRow

    nomUtilisateur = Trim$(nomUtilisateur)
    mDernierMessage = ""

    If Not ExigerAdmin() Then Exit Function

    If Len(nouveauMotDePasse) < LONGUEUR_MIN_MDP Then
        mDernierMessage = "Le mot de passe doit contenir au moins " & _
            LONGUEUR_MIN_MDP & " caracteres."
        Exit Function
    End If

    Set lr = LigneParValeur("tUtilisateurs", "NomUtilisateur", nomUtilisateur)
    If lr Is Nothing Then
        mDernierMessage = "Utilisateur introuvable : " & nomUtilisateur
        Exit Function
    End If

    MettreAJourEntree lr, Array(Array("MotDePasse", HacherTexte(nouveauMotDePasse)))
    Journaliser "SECURITE", "REINITIALISATION_MDP", _
        "Mot de passe de '" & nomUtilisateur & "' reinitialise par " & mNomUtilisateur
    ReinitialiserMotDePasse = True
End Function

' =============================================================================
' CONTROLES INTERNES
' =============================================================================
Private Function ExigerAdmin() As Boolean
    If Not mConnecte Then
        mDernierMessage = "Aucune session ouverte."
        Exit Function
    End If
    If StrComp(mRole, ROLE_ADMIN, vbTextCompare) <> 0 Then
        mDernierMessage = "Operation reservee a l'administrateur."
        Journaliser "SECURITE", "ACCES_REFUSE", _
            mNomUtilisateur & " a tente une operation administrateur"
        Exit Function
    End If
    ExigerAdmin = True
End Function
