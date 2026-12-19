Attribute VB_Name = "d_Fonctions_ACCESS"
Option Explicit

'On récupère les données dans ISSUANCE_STATIC_DATA pour l'ISIN spécifié
Function Recuperation_ISSUANCE_STATIC_DATA(pathDB As Variant) As String

    Dim isin As String
    Dim ws As Worksheet
    Dim request As String
    Dim rec As New ADODB.Recordset

    'Si tout s'exécute bien, alors doit rester vide (voir userform)
    Recuperation_ISSUANCE_STATIC_DATA = ""

    'On initialise
    Set ws = ThisWorkbook.Worksheets("Note")

    'On récupère le nom
    isin = ws.Range("ISIN").Value

    'On crée la requête en prenant seulement les champs qu'on veut
    request = "SELECT I_S_D_ISSUE_DATE, I_S_D_MATURITY_DATE, I_S_D_ISSUE_PRICE, I_S_D_CCY, I_S_D_RATE, I_S_D_SPREAD "

    'On spécifie la table
    request = request & "FROM ISSUANCE_STATIC_DATA "

    'On spécifie la recherche par l'ISIN
    request = request & "WHERE I_S_D_ISIN = '" & isin & "'"

    'On exécute
    On Error Resume Next
    Set rec = RunSqlRequest(request, pathDB)

    'Boucle pour afficher les données
    If Err.Number = 0 Then
        If rec.EOF = False Then 'On prend les données
            ws.Range("Issue_Date").Value = rec.Fields("I_S_D_ISSUE_DATE").Value
            ws.Range("Maturity_Date").Value = rec.Fields("I_S_D_MATURITY_DATE").Value
            ws.Range("Issue_Price").Value = rec.Fields("I_S_D_ISSUE_PRICE").Value
            ws.Range("Ccy").Value = rec.Fields("I_S_D_CCY").Value
            ws.Range("Rate").Value = rec.Fields("I_S_D_RATE").Value
            ws.Range("Spread").Value = rec.Fields("I_S_D_SPREAD").Value

        'Gestion de si pas de correspondance
        Else
            Recuperation_ISSUANCE_STATIC_DATA = "Aucune donnée trouvée pour l'ISIN : " & isin & " dans la table ISSUANCE_STATIC_DATA"
            Recuperation_ISSUANCE_STATIC_DATA = Recuperation_ISSUANCE_STATIC_DATA & vbCrLf & "Arrêt de la procédure"
        End If
    Else
        Recuperation_ISSUANCE_STATIC_DATA = "Il y a eu un problème dans la récupération des données de la table ISSUANCE_STATIC_DATA : " & Err.Description
        Exit Function
    End If
    On Error GoTo 0

End Function

'On récupère les données dans ISSUANCE_RATE_DATA pour l'ISIN spécifié
Function Recuperation_ISSUANCE_RATE_DATA(pathDB As Variant, format_dates As String) As String

    Dim isin As String
    Dim ws As Worksheet
    Dim rg As Range, cellule As Range
    Dim i As Long, j As Long
    Dim request As String
    Dim rec As New ADODB.Recordset

    'Si tout s'exécute bien, alors doit rester vide (voir userform)
    Recuperation_ISSUANCE_RATE_DATA = ""

    'On initialise
    Set ws = ThisWorkbook.Worksheets("Note")

    'On récupère le nom
    isin = ws.Range("ISIN").Value

    'On crée la requête en prenant seulement les champs qu'on veut
    request = "SELECT I_R_D_DATE, I_R_D_RATE, I_R_D_SPREAD "

    'On spécifie la table
    request = request & "FROM ISSUANCE_RATE_DATA "

    'On spécifie la recherche par l'ISIN
    request = request & "WHERE I_R_D_ISIN = '" & isin & "' "

    'On spécifie l'ordre
    request = request & "ORDER BY I_R_D_DATE"

    'On exécute
    On Error Resume Next
    Set rec = RunSqlRequest(request, pathDB)

    'Si aucune valeur (pas d'isin dans la table)
    'Vu qu'on exécute d'abord la fonction Recuperation_ISSUANCE_STATIC_DATA, _
    si elle ne renvoie pas d'erreur l'ISIN est bon mais il _
    n'est pas dans ISSUANCE_RATE_DATA donc on sort. Ce n'est pas une erreur _
    comme pour la note XS1652780625 qui n'a juste pas de reratings
    If rec.EOF = True Then
        Exit Function
    End If

    'On boucle pour afficher les données
    i = 0
    If Err.Number = 0 Then
        Do While rec.EOF = False 'On prend les données

            'On rentre les données
            ws.Range("Reratings").Offset(i, 0).Value = rec.Fields("I_R_D_DATE").Value
            ws.Range("Reratings").Offset(i + 1, 0).Value = rec.Fields("I_R_D_RATE").Value
            ws.Range("Reratings").Offset(i + 2, 0).Value = rec.Fields("I_R_D_SPREAD").Value

            'On crée le tableau avec (i+3)/3 pour avoir le bon numéro
            ws.Range("Reratings").Offset(i, -1).Value = "Rerating Date " & (i + 3) / 3
            ws.Range("Reratings").Offset(i + 1, -1).Value = "Rerating Rate " & (i + 3) / 3
            ws.Range("Reratings").Offset(i + 2, -1).Value = "Rerating Spread " & (i + 3) / 3

            i = i + 3
            rec.MoveNext
        Loop
    Else
        Recuperation_ISSUANCE_RATE_DATA = "Il y a eu un problème dans la récupération des données de la table ISSUANCE_RATE_DATA : " & Err.Description
        Exit Function
    End If
    On Error GoTo 0

    'On renomme la plage "Reratings"
    ws.Range("Reratings").Resize(i, 1).Name = "Reratings"

    'Permet de créer et mettre en forme le tableau de rerating
    Set rg = ws.Range("Reratings")

    'On met en gras comme dans le modèle
    rg.Offset(0, -1).Font.Bold = True

    'On applique le format des dates
    For Each cellule In rg
        If IsDate(cellule.Value) = True Then
            cellule.NumberFormat = format_dates
        End If
    Next cellule

End Function

'On calcule et envoie le prix dans ISSUANCE_DYNAMIC_DATA pour l'ISIN spécifié
Function Calcul_ACCESS(pathDB As Variant, ByVal end_date As Date) As String 'On met ByVal pour ne pas modifier end_date (si date de maturité il y a) _
Si on exécute plusieurs fois d'affilée Usf_print, end_date se trouve changé si on choisit un ISIN avec une date de maturité. ByVal évite de modifier end_date

    Dim ws As Worksheet
    Dim isin As String
    Dim issue_date As Date
    Dim maturity_date As Date
    Dim issue_price As Double
    Dim ccy As String
    Dim rate As String
    Dim spread As Double
    Dim reratings As Range

    Dim current_date As Date
    Dim valeur_dates() As Variant
    Dim nbre_dates As Long

    Dim prix As Double

    Dim request As String
    Dim rec As New ADODB.Recordset
    Dim cnn As New ADODB.Connection

    Dim i As Long

    'Si tout s'exécute bien, alors doit rester vide (voir userform)
    Calcul_ACCESS = ""

    'On initialise les variables
    Set ws = ThisWorkbook.Worksheets("Note")
    isin = ws.Range("ISIN").Value
    issue_date = ws.Range("Issue_Date").Value
    maturity_date = ws.Range("Maturity_date").Value
    issue_price = ws.Range("Issue_Price").Value
    ccy = ws.Range("Ccy").Value
    rate = ws.Range("Rate").Value
    spread = ws.Range("Spread").Value / 100 / 100
    Set reratings = ws.Range("Reratings")

    'On définit la date de fin si la maturité existe, sinon on garde celle en argument de la fonction qui est en ByVal
    If maturity_date <> 0 Then
        end_date = maturity_date
    End If

    'On récupère les jours de travail depuis la date d'émission (fonction GetDates) : _
    la valeur à la date de pricing doit inclure les intérêts accumulés depuis l'émission
    valeur_dates = GetDates(issue_date, end_date)

    'On récupère le nombre de jours de travail
    nbre_dates = UBound(valeur_dates)

    'On initialise la date de début
    current_date = issue_date

    'Ouvrir la connexion à la base de données pour éviter d'ouvrir et fermer à chaque requête (très long) _
    Sur d'immenses bases de données, fermer et ouvrir fait perdre beaucoup de temps
    cnn.Open "Provider=Microsoft.ACE.OLEDB.16.0; Data Source=" & pathDB

    'On boucle sur le nombre de dates ouvertes
    For i = 1 To nbre_dates

        'On détermine la date ouverte en position i dans valeur_dates()
        current_date = valeur_dates(i)

        'On appelle la fonction qui calcule le prix de l'obligation pour la date courante
        prix = Fonction_prix(isin, current_date, end_date, issue_price, ccy, rate, spread, reratings, cnn)

        'On gère les erreurs de prix (pourrait arriver si un mauvais champ est spécifié dans la requête exécutée dans Fonction_prix)
        If prix = 999999999 Then
            Calcul_ACCESS = "Une erreur s'est produite dans le calcul du prix à la date " & current_date & " : " & Err.Description
            Exit For
        End If

        'On insère dans ISSUANCE_DYNAMIC_DATA
        request = "INSERT INTO ISSUANCE_DYNAMIC_DATA (I_D_D_DATE, I_D_D_ISIN, I_D_D_PRICE) "
        request = request & "VALUES ('" & current_date & "', '" & isin & "', '" & prix & "')"

        'On exécute
        On Error Resume Next
        Set rec = cnn.Execute(request)

        'On gère si une erreur arrive et on sort de la boucle pour quand même fermer la connexion
        If Err.Number <> 0 Then
            Calcul_ACCESS = "Problème pour insérer les données dans la table ISSUANCE_DYNAMIC_DATA à la date " & current_date & " : " & Err.Description
            Exit For
        End If
        On Error GoTo 0

    Next i

    'On ferme la connexion
    Set cnn = Nothing

End Function

'On récupère les données de ISSUANCE_DYNAMIC_DATA et on les envoie sur Excel
Function Recuperation_EXCEL(pathDB As Variant, format_dates As String, format_nombres As String) As String

    Dim ws As Worksheet
    Dim isin As String
    Dim pricing_date As Date
    Dim rg As Range
    Dim request As String
    Dim rec As ADODB.Recordset
    Dim i As Long

    Dim cnn As New ADODB.Connection

    'Si tout s'exécute bien, alors doit rester vide (voir userform)
    Recuperation_EXCEL = ""

    'On initialise
    Set ws = ThisWorkbook.Worksheets("Note")

    'On récupère le nom
    isin = ws.Range("ISIN").Value
    pricing_date = ws.Range("Pricing_Date").Value

    'Construire la requête SQL
    request = "SELECT I_D_D_DATE, I_D_D_PRICE "
    request = request & "FROM ISSUANCE_DYNAMIC_DATA "
    request = request & "WHERE I_D_D_DATE >= #" & Format(pricing_date, "yyyy-mm-dd") & "# " 'On n'affiche que les prix à partir de la date de pricing
    request = request & "ORDER BY I_D_D_DATE"

    'On exécute
    On Error Resume Next
    Set rec = RunSqlRequest(request, pathDB)

    'On gère si une erreur arrive et on sort
    i = 0
    If Err.Number = 0 Then

        'On récupère chaque field qu'on place par rapport aux cellules "Dates" et "Prices"
        Do While rec.EOF = False
            ws.Range("Dates").Offset(i, 0).Value = rec.Fields("I_D_D_DATE").Value ' On met les dates
            ws.Range("Prices").Offset(i, 0).Value = rec.Fields("I_D_D_PRICE").Value ' On met les prix
            i = i + 1
            rec.MoveNext
        Loop

    'Gestion d'erreur (champ invalide dans la requête, par exemple)
    Else
        Recuperation_EXCEL = "Problème pour insérer les données provenant de ISSUANCE_DYNAMIC_DATA dans l'Excel : " & Err.Description
        Exit Function
    End If
    On Error GoTo 0

    'On renomme la plage "Dates" et on applique le format de date de l'utilisateur
    ws.Range("Dates").Resize(i, 1).Name = "Dates"
    ws.Range("Dates").NumberFormat = format_dates

    'On renomme la plage "Prices" et on applique le format de nombre de l'utilisateur
    ws.Range("Prices").Resize(i, 1).Name = "Prices"
    ws.Range("Prices").NumberFormat = format_nombres

End Function
