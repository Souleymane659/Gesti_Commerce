Attribute VB_Name = "modCaisse"
Option Explicit

' =============================================================================
' MODCAISSE - Etape 7 : gestion de la caisse
' -----------------------------------------------------------------------------
' - Solde global et par mode de paiement (ESPECES, ORANGE_MONEY, MOOV_MONEY,
'   WAVE, VIREMENT, CARTE)
' - Ouverture de caisse (fond de caisse) et cloture journaliere : la ligne
'   CLOTURE porte un resume dans Description et Montant = 0, pour ne jamais
'   fausser le solde
' - Encaissements / decaissements manuels : un decaissement est refuse s'il
'   depasse le solde du mode de paiement concerne
' - Reglements centralises : ReglerClient / ReglerFournisseur deleguent aux
'   modules modVentes / modAchats (qui ecrivent tPaiements + tCaisse - regles
'   5, 6 et 8)
' =============================================================================

Private mDernierMessage As String

Public Property Get DernierMessage() As String
    DernierMessage = mDernierMessage
End Property

' =============================================================================
' SOLDES
' =============================================================================
' Solde global, ou d'un seul mode de paiement si modePaiement est fourni.
' Les lignes OUVERTURE (fond de caisse) entrent dans le solde ; les lignes
' CLOTURE (Montant = 0) n'y figurent pas.
Public Function SoldeCaisse(Optional ByVal modePaiement As String = "") As Double
    Dim lo As ListObject, i As Long
    Dim typ As String, modeFiltre As String, montant As Double

    Set lo = ObtenirTable("tCaisse")
    If lo.DataBodyRange Is Nothing Then Exit Function

    modeFiltre = UCase$(Trim$(modePaiement))

    For i = 1 To lo.DataBodyRange.Rows.Count
        If Len(modeFiltre) = 0 Or _
            StrComp(CStr(LireValeur(lo, i, "ModePaiement")), modeFiltre, _
            vbTextCompare) = 0 Then

            typ = UCase$(Trim$(CStr(LireValeur(lo, i, "TypeOperation"))))
            If IsNumeric(LireValeur(lo, i, "Montant")) Then
                montant = CDbl(LireValeur(lo, i, "Montant"))
                If typ = "ENCAISSEMENT" Or typ = "OUVERTURE" Then
                    SoldeCaisse = SoldeCaisse + montant
                ElseIf typ = "DECAISSEMENT" Then
                    SoldeCaisse = SoldeCaisse - montant
                End If
            End If
        End If
    Next i
End Function

' Solde de la journee : fond de caisse + encaissements - decaissements du jour.
Public Function SoldeJour(ByVal jour As Date) As Double
    Dim lo As ListObject, i As Long
    Dim typ As String, montant As Double

    Set lo = ObtenirTable("tCaisse")
    If lo.DataBodyRange Is Nothing Then Exit Function

    For i = 1 To lo.DataBodyRange.Rows.Count
        If Int(LireValeur(lo, i, "DateOperation")) = Int(jour) Then
            typ = UCase$(Trim$(CStr(LireValeur(lo, i, "TypeOperation"))))
            If IsNumeric(LireValeur(lo, i, "Montant")) Then
                montant = CDbl(LireValeur(lo, i, "Montant"))
                If typ = "ENCAISSEMENT" Or typ = "OUVERTURE" Then
                    SoldeJour = SoldeJour + montant
                ElseIf typ = "DECAISSEMENT" Then
                    SoldeJour = SoldeJour - montant
                End If
            End If
        End If
    Next i
End Function

' =============================================================================
' OUVERTURE / CLOTURE
' =============================================================================
Public Function EstCaisseOuverte(ByVal jour As Date) As Boolean
    Dim lo As ListObject, i As Long

    Set lo = ObtenirTable("tCaisse")
    If lo.DataBodyRange Is Nothing Then Exit Function

    For i = 1 To lo.DataBodyRange.Rows.Count
        If Int(LireValeur(lo, i, "DateOperation")) = Int(jour) Then
            If UCase$(Trim$(CStr(LireValeur(lo, i, "TypeOperation")))) = "OUVERTURE" Then
                EstCaisseOuverte = True
                Exit Function
            End If
        End If
    Next i
End Function

Private Function ClotureFaite(ByVal jour As Date) As Boolean
    Dim lo As ListObject, i As Long

    Set lo = ObtenirTable("tCaisse")
    If lo.DataBodyRange Is Nothing Then Exit Function

    For i = 1 To lo.DataBodyRange.Rows.Count
        If Int(LireValeur(lo, i, "DateOperation")) = Int(jour) Then
            If UCase$(Trim$(CStr(LireValeur(lo, i, "TypeOperation")))) = "CLOTURE" Then
                ClotureFaite = True
                Exit Function
            End If
        End If
    Next i
End Function

' Fond de caisse enregistre en ESPECES.
Public Function OuvrirCaisse(ByVal fondDeCaisse As Double) As Boolean
    mDernierMessage = ""

    If Not MontantValide(fondDeCaisse) Then
        mDernierMessage = "Fond de caisse invalide."
        Exit Function
    End If

    If EstCaisseOuverte(Date) Then
        mDernierMessage = "La caisse est deja ouverte aujourd'hui."
        Exit Function
    End If

    AjouterEntree "tCaisse", Array( _
        Array("DateOperation", Now), _
        Array("TypeOperation", "OUVERTURE"), _
        Array("Categorie", "OUVERTURE"), _
        Array("ModePaiement", "ESPECES"), _
        Array("Reference", ""), _
        Array("Montant", fondDeCaisse), _
        Array("Description", "Ouverture de caisse - fond : " & fondDeCaisse), _
        Array("CodeUtilisateur", UtilisateurConnecte))

    Journaliser "CAISSE", "OUVERTURE_CAISSE", "Fond de caisse : " & fondDeCaisse
    OuvrirCaisse = True
End Function

' Cloture journaliere : ecrit un resume (Montant = 0 pour ne pas fausser le
' solde) et interdit toute nouvelle cloture le meme jour.
Public Function CloturerJournee(ByRef resumeJournee As String) As Boolean
    Dim encaissements As Double, decaissements As Double
    Dim lo As ListObject, i As Long
    Dim typ As String, montant As Double

    mDernierMessage = ""

    If ClotureFaite(Date) Then
        mDernierMessage = "La journee est deja cloturee."
        Exit Function
    End If

    If Not EstCaisseOuverte(Date) Then
        mDernierMessage = "Ouvrez d'abord la caisse (fond de caisse)."
        Exit Function
    End If

    Set lo = ObtenirTable("tCaisse")
    For i = 1 To lo.DataBodyRange.Rows.Count
        If Int(LireValeur(lo, i, "DateOperation")) = Int(Date) Then
            typ = UCase$(Trim$(CStr(LireValeur(lo, i, "TypeOperation"))))
            If IsNumeric(LireValeur(lo, i, "Montant")) Then
                montant = CDbl(LireValeur(lo, i, "Montant"))
                If typ = "ENCAISSEMENT" Then
                    encaissements = encaissements + montant
                ElseIf typ = "DECAISSEMENT" Then
                    decaissements = decaissements + montant
                End If
            End If
        End If
    Next i

    resumeJournee = "CLOTURE DU " & Format$(Date, "dd/mm/yyyy") & vbCrLf & vbCrLf & _
        "Fond de caisse et encaissements du jour : " & FormaterMontant( _
        SoldeJour(Date) + decaissements) & vbCrLf & _
        "Decaissements du jour : " & FormaterMontant(decaissements) & vbCrLf & _
        "Solde du jour : " & FormaterMontant(SoldeJour(Date)) & vbCrLf & _
        "Solde global de la caisse : " & FormaterMontant(SoldeCaisse())

    AjouterEntree "tCaisse", Array( _
        Array("DateOperation", Now), _
        Array("TypeOperation", "CLOTURE"), _
        Array("Categorie", "CLOTURE"), _
        Array("ModePaiement", "ESPECES"), _
        Array("Reference", ""), _
        Array("Montant", 0), _
        Array("Description", "Cloture du " & Format$(Date, "dd/mm/yyyy") & _
            " - solde du jour : " & SoldeJour(Date) & _
            " - solde global : " & SoldeCaisse()), _
        Array("CodeUtilisateur", UtilisateurConnecte))

    Journaliser "CAISSE", "CLOTURE_JOURNEE", "Solde du jour : " & SoldeJour(Date)
    CloturerJournee = True
End Function

' =============================================================================
' MOUVEMENTS MANUELS
' =============================================================================
' Encaissement ou decaissement direct. Un decaissement est refuse s'il depasse
' le solde du mode de paiement concerne.
Public Function EnregistrerMouvement(ByVal typeOperation As String, _
    ByVal categorie As String, ByVal montant As Double, _
    ByVal modePaiement As String, ByVal reference As String, _
    ByVal description As String) As Boolean

    typeOperation = UCase$(Trim$(typeOperation))
    mDernierMessage = ""

    If typeOperation <> "ENCAISSEMENT" And typeOperation <> "DECAISSEMENT" Then
        mDernierMessage = "Type d'operation invalide."
        Exit Function
    End If

    If Not QuantiteValide(montant) Then
        mDernierMessage = "Montant invalide."
        Exit Function
    End If

    If Not ModePaiementValide(modePaiement) Then
        mDernierMessage = "Mode de paiement invalide."
        Exit Function
    End If

    If typeOperation = "DECAISSEMENT" Then
        If montant > SoldeCaisse(modePaiement) Then
            mDernierMessage = "Solde insuffisant en " & UCase$(Trim$(modePaiement)) & _
                " : disponible = " & FormaterMontant(SoldeCaisse(modePaiement)) & _
                ", demande = " & FormaterMontant(montant) & "."
            Journaliser "CAISSE", "DECAISSEMENT_REFUSE", mDernierMessage
            Exit Function
        End If
    End If

    AjouterEntree "tCaisse", Array( _
        Array("DateOperation", Now), _
        Array("TypeOperation", typeOperation), _
        Array("Categorie", UCase$(Trim$(categorie))), _
        Array("ModePaiement", UCase$(Trim$(modePaiement))), _
        Array("Reference", reference), _
        Array("Montant", montant), _
        Array("Description", description), _
        Array("CodeUtilisateur", UtilisateurConnecte))

    Journaliser "CAISSE", typeOperation, categorie & " - " & montant & _
        " - " & modePaiement
    EnregistrerMouvement = True
End Function

' =============================================================================
' REGLEMENTS CENTRALISES (deleguent aux modules metier)
' =============================================================================
Public Function ReglerClient(ByVal numeroVente As String, ByVal montant As Double, _
    ByVal modePaiement As String) As Boolean

    mDernierMessage = ""

    If Not modVentes.ReglerVente(numeroVente, montant, modePaiement) Then
        mDernierMessage = modVentes.DernierMessage
        Exit Function
    End If

    Journaliser "CAISSE", "REGLEMENT_CLIENT", numeroVente & " - " & montant & _
        " - " & modePaiement
    ReglerClient = True
End Function

Public Function ReglerFournisseur(ByVal numeroAchat As String, ByVal montant As Double, _
    ByVal modePaiement As String) As Boolean

    mDernierMessage = ""

    If Not modAchats.ReglerAchat(numeroAchat, montant, modePaiement) Then
        mDernierMessage = modAchats.DernierMessage
        Exit Function
    End If

    Journaliser "CAISSE", "REGLEMENT_FOURNISSEUR", numeroAchat & " - " & montant & _
        " - " & modePaiement
    ReglerFournisseur = True
End Function

' =============================================================================
' HISTORIQUE
' =============================================================================
' Operations de la periode (et du mode si filtre). Colonnes : Date, Type,
' Categorie, Mode, Reference, Montant, Description. Empty si aucune.
Public Function HistoriqueOperations(ByVal dateDebut As Date, ByVal dateFin As Date, _
    Optional ByVal modePaiement As String = "") As Variant

    Dim lo As ListObject, i As Long, n As Long, k As Long
    Dim modeFiltre As String
    Dim donnees() As Variant

    Set lo = ObtenirTable("tCaisse")
    If lo.DataBodyRange Is Nothing Then
        HistoriqueOperations = Empty
        Exit Function
    End If

    modeFiltre = UCase$(Trim$(modePaiement))

    n = 0
    For i = 1 To lo.DataBodyRange.Rows.Count
        If Int(LireValeur(lo, i, "DateOperation")) >= Int(dateDebut) And _
            Int(LireValeur(lo, i, "DateOperation")) <= Int(dateFin) Then
            If Len(modeFiltre) = 0 Or _
                StrComp(CStr(LireValeur(lo, i, "ModePaiement")), modeFiltre, _
                vbTextCompare) = 0 Then
                n = n + 1
            End If
        End If
    Next i

    If n = 0 Then
        HistoriqueOperations = Empty
        Exit Function
    End If

    ReDim donnees(1 To n, 1 To 7)
    k = 0
    For i = 1 To lo.DataBodyRange.Rows.Count
        If Int(LireValeur(lo, i, "DateOperation")) >= Int(dateDebut) And _
            Int(LireValeur(lo, i, "DateOperation")) <= Int(dateFin) Then
            If Len(modeFiltre) = 0 Or _
                StrComp(CStr(LireValeur(lo, i, "ModePaiement")), modeFiltre, _
                vbTextCompare) = 0 Then
                k = k + 1
                donnees(k, 1) = Format$(LireValeur(lo, i, "DateOperation"), "dd/mm/yyyy hh:mm")
                donnees(k, 2) = CStr(LireValeur(lo, i, "TypeOperation"))
                donnees(k, 3) = CStr(LireValeur(lo, i, "Categorie"))
                donnees(k, 4) = CStr(LireValeur(lo, i, "ModePaiement"))
                donnees(k, 5) = CStr(LireValeur(lo, i, "Reference"))
                donnees(k, 6) = LireValeur(lo, i, "Montant")
                donnees(k, 7) = CStr(LireValeur(lo, i, "Description"))
            End If
        End If
    Next i

    HistoriqueOperations = donnees
End Function
