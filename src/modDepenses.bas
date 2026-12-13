Attribute VB_Name = "modDepenses"
Option Explicit

' =============================================================================
' MODDEPENSES - Etape 7 : gestion des depenses
' -----------------------------------------------------------------------------
' - Chaque depense est ecrite dans tDepenses ET dans tCaisse en DECAISSEMENT
'   (regle 8), avec une reference commune DEP-aaaammjj-hhmmss
' - Le solde du mode de paiement est verifie via modCaisse : un decaissement
'   impossible est refuse
' - Consultation par periode avec total
' =============================================================================

Private mDernierMessage As String

Public Property Get DernierMessage() As String
    DernierMessage = mDernierMessage
End Property

' =============================================================================
' ENREGISTREMENT
' =============================================================================
Public Function EnregistrerDepense(ByVal categorie As String, _
    ByVal description As String, ByVal montant As Double, _
    ByVal modePaiement As String) As Boolean

    Dim reference As String

    mDernierMessage = ""

    If Not TexteValide(categorie) Then
        mDernierMessage = "La categorie est obligatoire."
        Exit Function
    End If

    If Not QuantiteValide(montant) Then
        mDernierMessage = "Le montant doit etre superieur a 0."
        Exit Function
    End If

    If Not ModePaiementValide(modePaiement) Then
        mDernierMessage = "Mode de paiement invalide."
        Exit Function
    End If

    reference = "DEP-" & Format$(Now, "yyyymmdd-hhmmss")

    ' Ecriture en caisse d'abord : le solde du mode est controle, et si le
    ' decaissement est refuse, rien n'est enregistre.
    If Not modCaisse.EnregistrerMouvement("DECAISSEMENT", "DEPENSE", montant, _
        modePaiement, reference, "Depense " & Trim$(categorie) & _
        IIf(Len(Trim$(description)) > 0, " - " & Trim$(description), "")) Then
        mDernierMessage = modCaisse.DernierMessage
        Exit Function
    End If

    AjouterEntree "tDepenses", Array( _
        Array("DateDepense", Now), _
        Array("Categorie", Trim$(categorie)), _
        Array("Description", Trim$(description)), _
        Array("Montant", montant), _
        Array("ModePaiement", UCase$(Trim$(modePaiement))), _
        Array("ReferenceCaisse", reference), _
        Array("CodeUtilisateur", UtilisateurConnecte))

    Journaliser "DEPENSES", "CREATION_DEPENSE", Trim$(categorie) & " - " & _
        montant & " - " & modePaiement
    EnregistrerDepense = True
End Function

' =============================================================================
' CONSULTATION PAR PERIODE
' =============================================================================
Public Function TotalDepenses(ByVal dateDebut As Date, ByVal dateFin As Date) As Double
    Dim lo As ListObject, i As Long

    Set lo = ObtenirTable("tDepenses")
    If lo.DataBodyRange Is Nothing Then Exit Function

    For i = 1 To lo.DataBodyRange.Rows.Count
        If Int(LireValeur(lo, i, "DateDepense")) >= Int(dateDebut) And _
            Int(LireValeur(lo, i, "DateDepense")) <= Int(dateFin) Then
            If IsNumeric(LireValeur(lo, i, "Montant")) Then
                TotalDepenses = TotalDepenses + CDbl(LireValeur(lo, i, "Montant"))
            End If
        End If
    Next i
End Function

' Colonnes : Date, Categorie, Description, Montant, Mode. Empty si aucune.
Public Function ListerDepenses(ByVal dateDebut As Date, ByVal dateFin As Date) As Variant
    Dim lo As ListObject, i As Long, n As Long, k As Long
    Dim donnees() As Variant

    Set lo = ObtenirTable("tDepenses")
    If lo.DataBodyRange Is Nothing Then
        ListerDepenses = Empty
        Exit Function
    End If

    n = 0
    For i = 1 To lo.DataBodyRange.Rows.Count
        If Int(LireValeur(lo, i, "DateDepense")) >= Int(dateDebut) And _
            Int(LireValeur(lo, i, "DateDepense")) <= Int(dateFin) Then
            n = n + 1
        End If
    Next i

    If n = 0 Then
        ListerDepenses = Empty
        Exit Function
    End If

    ReDim donnees(1 To n, 1 To 5)
    k = 0
    For i = 1 To lo.DataBodyRange.Rows.Count
        If Int(LireValeur(lo, i, "DateDepense")) >= Int(dateDebut) And _
            Int(LireValeur(lo, i, "DateDepense")) <= Int(dateFin) Then
            k = k + 1
            donnees(k, 1) = Format$(LireValeur(lo, i, "DateDepense"), "dd/mm/yyyy hh:mm")
            donnees(k, 2) = CStr(LireValeur(lo, i, "Categorie"))
            donnees(k, 3) = CStr(LireValeur(lo, i, "Description"))
            donnees(k, 4) = LireValeur(lo, i, "Montant")
            donnees(k, 5) = CStr(LireValeur(lo, i, "ModePaiement"))
        End If
    Next i

    ListerDepenses = donnees
End Function
