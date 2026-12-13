Attribute VB_Name = "modUtilitaires"
Option Explicit

' =============================================================================
' MODUTILITAIRES - Etape 1 : acces aux donnees, identifiants uniques, journal
' -----------------------------------------------------------------------------
' Toutes les autres modules passent par ces fonctions pour lire/ecrire dans
' les tableaux structures. Aucun acces direct aux feuilles ailleurs.
' =============================================================================

' Utilisateur connecte, alimente par modSecurite a l'Etape 2.
Public UtilisateurConnecte As String

' =============================================================================
' FEUILLES ET TABLEAUX
' =============================================================================
Public Function FeuilleExiste(ByVal nomFeuille As String) As Boolean
    Dim f As Worksheet
    On Error Resume Next
    Set f = ThisWorkbook.Worksheets(nomFeuille)
    On Error GoTo 0
    FeuilleExiste = Not f Is Nothing
End Function

Public Function ObtenirFeuille(ByVal nomFeuille As String) As Worksheet
    If Not FeuilleExiste(nomFeuille) Then
        Err.Raise vbObjectError + 1, "ObtenirFeuille", _
            "Feuille introuvable : " & nomFeuille
    End If
    Set ObtenirFeuille = ThisWorkbook.Worksheets(nomFeuille)
End Function

' Retrouve un tableau structure par son nom, quelle que soit sa feuille.
Public Function ObtenirTable(ByVal nomTable As String) As ListObject
    Dim f As Worksheet, lo As ListObject
    For Each f In ThisWorkbook.Worksheets
        For Each lo In f.ListObjects
            If StrComp(lo.Name, nomTable, vbTextCompare) = 0 Then
                Set ObtenirTable = lo
                Exit Function
            End If
        Next lo
    Next f
    Err.Raise vbObjectError + 2, "ObtenirTable", _
        "Tableau structure introuvable : " & nomTable
End Function

Public Function NumeroColonne(ByVal lo As ListObject, ByVal nomColonne As String) As Long
    Dim i As Long
    For i = 1 To lo.ListColumns.Count
        If StrComp(CStr(lo.HeaderRowRange.Cells(1, i).Value), nomColonne, _
            vbTextCompare) = 0 Then
            NumeroColonne = i
            Exit Function
        End If
    Next i
    Err.Raise vbObjectError + 3, "NumeroColonne", _
        "Colonne '" & nomColonne & "' introuvable dans " & lo.Name
End Function

Public Function ColonneExiste(ByVal lo As ListObject, ByVal nomColonne As String) As Boolean
    Dim i As Long
    For i = 1 To lo.ListColumns.Count
        If StrComp(CStr(lo.HeaderRowRange.Cells(1, i).Value), nomColonne, _
            vbTextCompare) = 0 Then
            ColonneExiste = True
            Exit Function
        End If
    Next i
End Function

' =============================================================================
' IDENTIFIANTS UNIQUES
' =============================================================================
' Cle primaire numerique : plus grand ID de la table + 1.
' Les tableaux ont toujours "ID" en premiere colonne.
Public Function ProchainID(ByVal nomTable As String) As Long
    Dim lo As ListObject, dernier As Variant

    Set lo = ObtenirTable(nomTable)
    If lo.DataBodyRange Is Nothing Then
        ProchainID = 1
        Exit Function
    End If

    dernier = Application.WorksheetFunction.Max(lo.ListColumns(1).DataBodyRange)
    If IsError(dernier) Then dernier = 0
    ProchainID = CLng(dernier) + 1
End Function

' Code lisible unique : prefixe + numero sur 4 chiffres (PRD0001, CLI0007...).
' Se base sur le plus grand numero existant, donc sans doublon meme apres
' suppression d'une ligne.
Public Function GenererCode(ByVal prefixe As String, ByVal nomTable As String, _
    ByVal nomColonne As String) As String

    Dim lo As ListObject, iCol As Long
    Dim i As Long, num As Long, maxNum As Long
    Dim v As Variant, s As String

    Set lo = ObtenirTable(nomTable)
    iCol = NumeroColonne(lo, nomColonne)
    maxNum = 0
    prefixe = UCase$(Trim$(prefixe))

    If Not lo.DataBodyRange Is Nothing Then
        For i = 1 To lo.DataBodyRange.Rows.Count
            v = lo.DataBodyRange.Cells(i, iCol).Value
            s = CStr(v)
            If Len(s) > Len(prefixe) Then
                If StrComp(Left$(s, Len(prefixe)), prefixe, vbTextCompare) = 0 Then
                    If IsNumeric(Mid$(s, Len(prefixe) + 1)) Then
                        num = CLng(Mid$(s, Len(prefixe) + 1))
                        If num > maxNum Then maxNum = num
                    End If
                End If
            End If
        Next i
    End If

    GenererCode = prefixe & Format$(maxNum + 1, "0000")
End Function

' Numero de document unique : VTE-2024-0001 ou ACH-2024-0001 (Etape achats/ventes).
Public Function GenererNumeroDocument(ByVal prefixe As String, ByVal nomTable As String, _
    ByVal nomColonne As String) As String

    Dim annee As String
    annee = Format$(Date, "yyyy")
    GenererNumeroDocument = UCase$(prefixe) & "-" & annee & "-" & _
        Format$(CompterCodesPrefixe(nomTable, nomColonne, _
        UCase$(prefixe) & "-" & annee & "-") + 1, "0000")
End Function

Private Function CompterCodesPrefixe(ByVal nomTable As String, ByVal nomColonne As String, _
    ByVal prefixe As String) As Long

    Dim lo As ListObject, iCol As Long, i As Long, s As String
    Dim compteur As Long

    Set lo = ObtenirTable(nomTable)
    iCol = NumeroColonne(lo, nomColonne)
    compteur = 0

    If Not lo.DataBodyRange Is Nothing Then
        For i = 1 To lo.DataBodyRange.Rows.Count
            s = CStr(lo.DataBodyRange.Cells(i, iCol).Value)
            If Len(s) >= Len(prefixe) Then
                If StrComp(Left$(s, Len(prefixe)), prefixe, vbTextCompare) = 0 Then
                    compteur = compteur + 1
                End If
            End If
        Next i
    End If

    CompterCodesPrefixe = compteur
End Function

' =============================================================================
' LECTURE / ECRITURE DANS LES TABLES
' =============================================================================
' Indice (1-based) de la ligne du tableau dont la colonne vaut "valeur".
' Renvoie 0 si non trouve.
Public Function IndiceLigne(ByVal nomTable As String, ByVal nomColonne As String, _
    ByVal valeur As Variant) As Long

    Dim lo As ListObject, iCol As Long, i As Long

    Set lo = ObtenirTable(nomTable)
    If lo.DataBodyRange Is Nothing Then Exit Function

    iCol = NumeroColonne(lo, nomColonne)
    For i = 1 To lo.DataBodyRange.Rows.Count
        If StrComp(CStr(lo.DataBodyRange.Cells(i, iCol).Value), _
            CStr(valeur), vbTextCompare) = 0 Then
            IndiceLigne = i
            Exit Function
        End If
    Next i
End Function

' Renvoie la ligne (ListRow) correspondante, ou Nothing si non trouvee.
Public Function LigneParValeur(ByVal nomTable As String, ByVal nomColonne As String, _
    ByVal valeur As Variant) As ListRow

    Dim i As Long
    i = IndiceLigne(nomTable, nomColonne, valeur)
    If i = 0 Then Exit Function
    Set LigneParValeur = ObtenirTable(nomTable).ListRows(i)
End Function

' Valeur d'une cellule de la table pour une ligne donnee.
Public Function LireValeur(ByVal lo As ListObject, ByVal numeroLigne As Long, _
    ByVal nomColonne As String) As Variant

    LireValeur = lo.DataBodyRange.Cells(numeroLigne, _
        NumeroColonne(lo, nomColonne)).Value
End Function

' Ajoute une ligne et renseigne les colonnes indiquees.
' valeurs : Array(Array("CodeClient", "CLI0001"), Array("Nom", "Diallo Awa"), ...)
' Renseigne automatiquement ID, DateCreation, DateModification et Actif
' lorsque ces colonnes existent et ne sont pas fournies.
Public Function AjouterEntree(ByVal nomTable As String, ByVal valeurs As Variant) As ListRow
    Dim lo As ListObject, lr As ListRow
    Dim paire As Variant

    Set lo = ObtenirTable(nomTable)
    Set lr = lo.ListRows.Add

    For Each paire In valeurs
        lr.Range(1, NumeroColonne(lo, CStr(paire(0)))).Value = paire(1)
    Next paire

    If ColonneExiste(lo, "ID") Then
        If IsEmpty(lr.Range(1, NumeroColonne(lo, "ID")).Value) Then
            lr.Range(1, NumeroColonne(lo, "ID")).Value = ProchainID(nomTable)
        End If
    End If
    If ColonneExiste(lo, "DateCreation") Then
        lr.Range(1, NumeroColonne(lo, "DateCreation")).Value = Now
    End If
    If ColonneExiste(lo, "DateModification") Then
        lr.Range(1, NumeroColonne(lo, "DateModification")).Value = Now
    End If
    If ColonneExiste(lo, "Actif") Then
        lr.Range(1, NumeroColonne(lo, "Actif")).Value = True
    End If

    Set AjouterEntree = lr
End Function

' Met a jour une ligne existante avec les colonnes fournies (meme format).
Public Sub MettreAJourEntree(ByVal lr As ListRow, ByVal valeurs As Variant)
    Dim lo As ListObject, paire As Variant

    Set lo = lr.Range.ListObject

    For Each paire In valeurs
        lr.Range(1, NumeroColonne(lo, CStr(paire(0)))).Value = paire(1)
    Next paire

    If ColonneExiste(lo, "DateModification") Then
        lr.Range(1, NumeroColonne(lo, "DateModification")).Value = Now
    End If
End Sub

' Desactive une ligne (jamais de suppression brutale des donnees referentielles).
Public Sub DesactiverEntree(ByVal lr As ListRow)
    Dim lo As ListObject

    Set lo = lr.Range.ListObject
    If Not ColonneExiste(lo, "Actif") Then Exit Sub
    MettreAJourEntree lr, Array(Array("Actif", False))
End Sub

' =============================================================================
' JOURNAL DES ACTIVITES
' =============================================================================
Public Sub Journaliser(ByVal nomModule As String, ByVal action As String, _
    ByVal details As String)

    Dim qui As String

    On Error Resume Next

    qui = UtilisateurConnecte
    If Len(qui) = 0 Then qui = Environ$("USERNAME")

    AjouterEntree "tJournal", Array( _
        Array("CodeUtilisateur", qui), _
        Array("Module", nomModule), _
        Array("Action", action), _
        Array("Details", details))
End Sub

' =============================================================================
' PARAMETRES
' =============================================================================
' Indice de la ligne du parametre dans tParametres (0 si absent).
Public Function IndiceParam(ByVal cle As String) As Long
    Dim lo As ListObject, iCol As Long, i As Long

    On Error Resume Next
    Set lo = ObtenirTable("tParametres")
    On Error GoTo 0
    If lo Is Nothing Then Exit Function
    If lo.DataBodyRange Is Nothing Then Exit Function

    iCol = NumeroColonne(lo, "Cle")
    For i = 1 To lo.DataBodyRange.Rows.Count
        If StrComp(CStr(lo.DataBodyRange.Cells(i, iCol).Value), cle, _
            vbTextCompare) = 0 Then
            IndiceParam = i
            Exit Function
        End If
    Next i
End Function

Public Function ValeurParam(ByVal cle As String, _
    Optional ByVal defaut As String = "") As String

    Dim lo As ListObject, i As Long

    i = IndiceParam(cle)
    If i = 0 Then
        ValeurParam = defaut
        Exit Function
    End If

    Set lo = ObtenirTable("tParametres")
    ValeurParam = CStr(lo.DataBodyRange.Cells(i, NumeroColonne(lo, "Valeur")).Value)
End Function

Public Sub DefinirParam(ByVal cle As String, ByVal valeur As String)
    Dim lo As ListObject, i As Long

    Set lo = ObtenirTable("tParametres")
    i = IndiceParam(cle)

    If i = 0 Then
        AjouterEntree "tParametres", Array( _
            Array("Cle", cle), _
            Array("Valeur", valeur), _
            Array("Description", ""))
    Else
        lo.DataBodyRange.Cells(i, NumeroColonne(lo, "Valeur")).Value = valeur
    End If
End Sub

' =============================================================================
' SECURITE DES FEUILLES
' =============================================================================
Public Sub ProtegerFeuille(ByVal f As Worksheet)
    On Error Resume Next
    If Not f.ProtectContents Then
        f.Protect Password:=MOT_DE_PASSE_FEUILLES, UserInterfaceOnly:=True, _
            AllowFiltering:=True
    End If
End Sub

Public Sub DeprotegerFeuille(ByVal f As Worksheet)
    On Error Resume Next
    If f.ProtectContents Then
        f.Unprotect Password:=MOT_DE_PASSE_FEUILLES
    End If
End Sub

' =============================================================================
' HACHAGE ET VALIDATIONS
' =============================================================================
' Hachage deterministe, non cryptographique : evite de stocker les mots de
' passe en clair. Sera remplace par un mecanisme plus robuste a l'Etape securite.
Public Function HacherTexte(ByVal texte As String) As String
    Dim h1 As Double, h2 As Double
    Dim i As Long, c As Double

    Const PREMIER1 As Double = 5381
    Const PREMIER2 As Double = 52711
    Const MODULO As Double = 4294967296#

    h1 = PREMIER1
    h2 = PREMIER2

    For i = 1 To Len(texte)
        c = AscW(Mid$(texte, i, 1)) And &HFFFF&
        h1 = ((h1 * 33#) + c)
        If h1 >= MODULO Then h1 = h1 - MODULO * Int(h1 / MODULO)
        h2 = ((h2 * 31#) + c)
        If h2 >= MODULO Then h2 = h2 - MODULO * Int(h2 / MODULO)
    Next i

    HacherTexte = Format$(h1, "0000000000") & Format$(h2, "0000000000")
End Function

' Champ obligatoire non vide
Public Function TexteValide(ByVal valeur As Variant) As Boolean
    TexteValide = (Len(Trim$(CStr(valeur))) > 0)
End Function

' Montant positif ou nul
Public Function MontantValide(ByVal valeur As Variant) As Boolean
    If Not IsNumeric(valeur) Then Exit Function
    If Not TexteValide(CStr(valeur)) Then Exit Function
    MontantValide = (CDbl(valeur) >= 0)
End Function

' Quantite strictement positive
Public Function QuantiteValide(ByVal valeur As Variant) As Boolean
    If Not IsNumeric(valeur) Then Exit Function
    If Not TexteValide(CStr(valeur)) Then Exit Function
    QuantiteValide = (CDbl(valeur) > 0)
End Function

' Mode de paiement normalise (utilise par achats, ventes, caisse, depenses)
Public Function ModePaiementValide(ByVal modePaiement As String) As Boolean
    Select Case UCase$(Trim$(modePaiement))
        Case "ESPECES", "ORANGE_MONEY", "MOOV_MONEY", "WAVE", "VIREMENT", "CARTE"
            ModePaiementValide = True
    End Select
End Function

' =============================================================================
' PRESENTATION
' =============================================================================
Public Function FormaterMontant(ByVal montant As Variant) As String
    FormaterMontant = Format$(montant, "#,##0") & " " & ValeurParam("Devise", "FCFA")
End Function

Public Function DeviseCourante() As String
    DeviseCourante = ValeurParam("Devise", "FCFA")
End Function
