Attribute VB_Name = "modSauvegarde"
Option Explicit

' =====================================================================
' MODULE : modSauvegarde
' Rôle   : sauvegarde manuelle et automatique du classeur applicatif.
'          - EffectuerSauvegarde      : copie horodatée du classeur (SaveCopyAs).
'          - DemarrerSauvegardeAuto   : planification automatique (Application.OnTime).
'          - ArreterSauvegardeAuto    : arrêt propre (Workbook_BeforeClose).
' Prérequis : modUtilitaires (ValeurParam, DefinirParam, Journaliser).
' =====================================================================

Private mProchaineSauvegarde As Date
Private mSauvegardeAutoActive As Boolean
Private mDernierMessage As String

Public Property Get DernierMessage() As String
    DernierMessage = mDernierMessage
End Property

' ---------------------------------------------------------------------
' Nom du fichier de sauvegarde : nom du classeur sans extension + horodatage.
' Exemple : Gesti_Commerce_20250115-143025.xlsm
' ---------------------------------------------------------------------
Private Function NomSauvegarde() As String
    Dim base As String

    base = ThisWorkbook.Name
    If Len(base) > 5 And LCase$(Right$(base, 5)) = ".xlsm" Then
        base = Left$(base, Len(base) - 5)
    End If
    NomSauvegarde = base & "_" & Format$(Now, "yyyymmdd-hhmmss") & ".xlsm"
End Function

' ---------------------------------------------------------------------
' EffectuerSauvegarde : copie le classeur vers le dossier de sauvegarde.
'   silencieux = True  : pas de MsgBox (sauvegarde automatique).
'   silencieux = False : confirmation à l'écran (sauvegarde manuelle).
' Le classeur reste ouvert et inchangé : seule une COPIE est créée.
' ---------------------------------------------------------------------
Public Function EffectuerSauvegarde(Optional ByVal silencieux As Boolean = False) As Boolean
    Dim dossier As String
    Dim destination As String

    mDernierMessage = ""
    EffectuerSauvegarde = False

    If Len(ThisWorkbook.Path) = 0 Then
        mDernierMessage = "Le classeur n'a jamais été enregistré. Enregistrez-le d'abord (Fichier > Enregistrer sous)."
        Journaliser "SAUVEGARDE", "SAUVEGARDE_ECHEC", mDernierMessage
        If Not silencieux Then MsgBox mDernierMessage, vbExclamation, "Sauvegarde"
        Exit Function
    End If

    On Error GoTo GestionErreur

    dossier = ValeurParam("CheminSauvegarde", ThisWorkbook.Path)
    If Len(Trim$(dossier)) = 0 Then dossier = ThisWorkbook.Path

    ' Création du dossier s'il n'existe pas (un seul niveau géré simplement)
    If Len(Dir$(dossier, vbDirectory)) = 0 Then
        On Error Resume Next
        MkDir dossier
        On Error GoTo GestionErreur
        If Len(Dir$(dossier, vbDirectory)) = 0 Then
            mDernierMessage = "Impossible de créer le dossier de sauvegarde : " & dossier
            Journaliser "SAUVEGARDE", "SAUVEGARDE_ECHEC", mDernierMessage
            If Not silencieux Then MsgBox mDernierMessage, vbExclamation, "Sauvegarde"
            Exit Function
        End If
    End If

    If Right$(dossier, 1) <> "\" Then dossier = dossier & "\"
    destination = dossier & NomSauvegarde()

    ThisWorkbook.SaveCopyAs destination

    DefinirParam "DerniereSauvegarde", Format$(Now, "dd/mm/yyyy hh:mm:ss")
    Journaliser "SAUVEGARDE", "SAUVEGARDE_EFFECTUEE", destination

    EffectuerSauvegarde = True
    mDernierMessage = "Sauvegarde effectuée : " & destination
    If Not silencieux Then
        MsgBox mDernierMessage, vbInformation, "Sauvegarde"
    End If
    Exit Function

GestionErreur:
    mDernierMessage = "Échec de la sauvegarde : " & Err.Description
    Journaliser "SAUVEGARDE", "SAUVEGARDE_ECHEC", mDernierMessage
    If Not silencieux Then MsgBox mDernierMessage, vbExclamation, "Sauvegarde"
End Function

' ---------------------------------------------------------------------
' Sauvegarde automatique : planifiée par Application.OnTime.
' Fréquence lue dans PARAMETRES (FrequenceSauvegardeMin, minutes, mini 1).
' ---------------------------------------------------------------------
Public Sub DemarrerSauvegardeAuto()
    Dim minutes As Long

    On Error Resume Next
    ArreterSauvegardeAuto
    On Error GoTo 0

    minutes = CLng(Val(ValeurParam("FrequenceSauvegardeMin", "30")))
    If minutes < 1 Then
        Journaliser "SAUVEGARDE", "SAUVEGARDE_AUTO_INACTIVE", "FrequenceSauvegardeMin < 1"
        Exit Sub
    End If

    mProchaineSauvegarde = Now + TimeSerial(0, minutes, 0)
    Application.OnTime mProchaineSauvegarde, "ProchaineSauvegardeAuto"
    mSauvegardeAutoActive = True
    Journaliser "SAUVEGARDE", "SAUVEGARDE_AUTO_PLANIFIEE", "Prochaine : " & Format$(mProchaineSauvegarde, "hh:mm:ss")
End Sub

' Appelée par Application.OnTime : sauvegarde silencieuse puis replanification.
Public Sub ProchaineSauvegardeAuto()
    If Not mSauvegardeAutoActive Then Exit Sub
    EffectuerSauvegarde True
    DemarrerSauvegardeAuto
End Sub

' Annule la planification en cours (obligatoire dans Workbook_BeforeClose,
' sinon Excel rouvrirait le classeur pour exécuter la tâche planifiée).
Public Sub ArreterSauvegardeAuto()
    On Error Resume Next
    If mProchaineSauvegarde > 0 Then
        Application.OnTime mProchaineSauvegarde, "ProchaineSauvegardeAuto", , False
    End If
    mProchaineSauvegarde = 0
    mSauvegardeAutoActive = False
    On Error GoTo 0
End Sub
