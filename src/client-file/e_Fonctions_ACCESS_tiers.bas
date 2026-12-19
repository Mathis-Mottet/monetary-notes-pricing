Attribute VB_Name = "e_Fonctions_ACCESS_tiers"
Option Explicit

Function Check_ISIN(pathDB As Variant) As String

    Dim rec As ADODB.Recordset
    Dim request As String

    'On initialise
    Check_ISIN = ""

    'On construit la requête pour vérifier si au moins un ISIN existe dans la base de données _
    TOP 1 suffit pour cette vérification
    request = "SELECT TOP 1 I_S_D_ISIN FROM ISSUANCE_STATIC_DATA"

    'On exécute
    On Error Resume Next
    Set rec = RunSqlRequest(request, pathDB) 'Chemin défini dans Usf_print en variable publique

    'On gère si une erreur arrive
    If Err.Number = 0 Then

        'On vérifie si aucun field n'existe, donc si aucun ISIN dans la base de données
        If rec.EOF = True Then
            Check_ISIN = "Aucun ISIN trouvé dans ISSUANCE_STATIC_DATA"
        End If

    'Gestion d'erreur (champ invalide dans la requête, par exemple)
    Else
        Check_ISIN = "Problème pour récupérer les ISIN dans ISSUANCE_STATIC_DATA : " & Err.Description
    End If
    On Error GoTo 0

End Function

'Génère les dates ouvrées entre dtMin et dtMax
Function GetDates(dtMin As Date, dtMax As Date) As Variant

    Dim vDates() As Variant
    Dim i As Long

    'Vérification des inputs
    If dtMin > dtMax Then
        Exit Function
    End If

    ReDim vDates(dtMax - dtMin + 1)

    'Génération des dates
    i = 1
    vDates(i) = dtMin
    Do While vDates(i) < dtMax
        vDates(i + 1) = WorksheetFunction.WorkDay(vDates(i), 1)
        i = i + 1
    Loop

    'On redimensionne dans le cas où end_date est un weekend (dans le cas où end_date = maturity_date) _
    car on a déjà défini end_date dans l'userform pour que ce soit un jour de la semaine mais on ne sait pas _
    si la date de maturité l'est. Si elle ne l'est pas on prend le jour d'avant
    If vDates(i) > dtMax Then
        ReDim Preserve vDates(i - 1)
    Else
        ReDim Preserve vDates(i)
    End If

    'Résultat
    GetDates = vDates
End Function

'On prend cnn en argument car beaucoup plus rapide en termes d'exécution
Function Fonction_prix(isin As String, current_date As Date, end_date As Date, issue_price As Double, ccy As String, rate As String, spread As Double, reratings As Range, cnn As ADODB.Connection) As Double

    Dim ws As Worksheet
    Dim date_prec As Date
    Dim prix_prec As Double

    Dim rate_nbre As Double
    Dim n_in_between As Long
    Dim n As Long

    Dim request As String
    Dim rec As ADODB.Recordset

    Dim i As Long

    'On initialise
    Set ws = ThisWorkbook.Worksheets("Note")

    'On crée une requête pour prendre le dernier prix mis dans notre table dynamique
    request = "SELECT TOP 1 I_D_D_DATE, I_D_D_PRICE "
    request = request & "FROM ISSUANCE_DYNAMIC_DATA "
    request = request & "WHERE I_D_D_ISIN = '" & ws.Range("ISIN").Value & "' "
    request = request & "ORDER BY I_D_D_DATE DESC" 'Obligatoire sinon on stagne à la date de pricing définie au début

    'Exécution de la requête
    On Error Resume Next
    Set rec = cnn.Execute(request)

    'Gestion d'erreur
    If Err.Number = 0 Then

        'On récupère le prix et date si existe avant
        If rec.EOF = False Then
            date_prec = rec.Fields("I_D_D_DATE").Value
            prix_prec = rec.Fields("I_D_D_PRICE").Value
        Else
            'Sinon on prend les paramètres courants
            date_prec = current_date
            prix_prec = issue_price
        End If

    'Gestion d'erreur (champ invalide dans la requête, par exemple)
    Else
        'Renvoie une valeur absurde qui sera gérée dans Calcul_ACCESS
        Fonction_prix = 999999999
        Exit Function
    End If
    On Error GoTo 0

    'On va modifier la valeur de rate et du spread en argument de la fonction si reratings il y a eu : _
    Si reratings contient plus d'une ligne, alors il y a eu un rerating
    If reratings.Rows.Count > 1 Then
        For i = 1 To reratings.Rows.Count Step 3
            If reratings(i, 1).Value <= date_prec Then 'On vérifie la date
                rate = reratings(i + 1).Value
                spread = reratings(i + 2).Value / 100 / 100
            End If
        Next i
    End If

    'On va chercher le taux numérique associé à rate si besoin
    If rate <> "" Then
        rate_nbre = Fonction_rate(rate, date_prec, cnn)
    Else
        rate_nbre = 0
    End If

    'On gère si une erreur s'est produite (par sécurité)
    If rate_nbre = 999999999 Then
        'Renvoie une valeur absurde qui sera gérée dans Calcul_ACCESS
        Fonction_prix = 999999999
        Exit Function
    End If

    'On calcule le nombre de jours entre la date actuelle ouverte et celle d'avant
    n_in_between = current_date - date_prec

    'On calcule le nombre de jours pour la division qui dépend du ccy
    If ccy = "GBP" Then
        n = 365
    Else
        n = 360
    End If

    'On calcule le nouveau prix
    Fonction_prix = prix_prec * (1 + ((rate_nbre + spread) * n_in_between) / n)

End Function

'On prend cnn en argument car beaucoup plus rapide en termes d'exécution
Function Fonction_rate(rate As String, current_date As Date, cnn As ADODB.Connection) As Double
    Dim request As String
    Dim rec As ADODB.Recordset

    'On récupère le dernier taux dans la table MONETARY_INDEX
    request = "SELECT TOP 1 M_I_" & rate & " "
    request = request & "FROM MONETARY_INDEX "

    'On précise le format date américain car sinon la requête SQL va inverser les mois et jours de dd/mm/yyyy et fausser le résultat _
    On met yyyy-mm-dd car au moins c'est plus lisible que le format américain et SQL comprend
    request = request & "WHERE M_I_DATE <= #" & Format(current_date, "yyyy-mm-dd") & "# "

    'On met une condition pour prendre la dernière valeur non nulle
    request = request & "AND M_I_" & rate & " IS NOT NULL "
    request = request & "ORDER BY M_I_DATE DESC" 'Tri du plus récent au plus ancien

    'On exécute
    On Error Resume Next
    Set rec = cnn.Execute(request)

    'Gestion d'erreur
    If Err.Number = 0 Then

        'On prend le taux et le divise par 100 car c'est un taux
        If rec.EOF = False Then
            Fonction_rate = rec.Fields("M_I_" & rate).Value / 100
        Else
            'Si aucune valeur trouvée on gère l'erreur après dans Fonction_prix
            Fonction_rate = 999999999
        End If

    'Gestion d'erreur (champ invalide dans la requête, par exemple)
    Else
        'Renvoie une valeur absurde qui sera gérée dans Calcul_ACCESS
        Fonction_rate = 999999999
        Exit Function
    End If
    On Error GoTo 0

End Function
