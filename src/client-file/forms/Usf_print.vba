Option Explicit

'On vient définir end_date en public pour ne pas avoir à la redéfinir à chaque fois (une fois dans Initialize)
Public end_date As Date

'Pour ne pas perdre le format Date dd/mm/yyyy quand l'utilisateur le modifie dans l'usf. Sinon cela peut mélanger jour et mois à cause du format américain _
Donc on garde les vraies dates en mémoire proprement (voir cmb_isin_Change())
Private dates_array() As Date

Private Sub cb_abandon_Click()

    Unload Me

End Sub


Private Sub cb_validation_Click()

    Dim ws As Worksheet
    Dim format_dates As String
    Dim format_nombres As String
    Dim table_name As String
    Dim message As String
    Dim var As Long
    'pathDB est une variable globale définie dans la procédure de lancement
    'end_date est une variable globale définie dans Initialize


    'On masque l'userform
    Me.Hide

    'On initialise le message d'erreur potentiel
    message = ""

    'On initialise le format des dates (variable publique) choisi par l'utilisateur pour plus de lisibilité dans le code
    format_dates = cmb_format_dates.Value

    'On initialise le format des nombres choisi par l'utilisateur pour plus de lisibilité dans le code
    format_nombres = cmb_format_nombres.Value

    'Affectation de ws
    Set ws = ThisWorkbook.Worksheets("Note")

    'On vient modifier les valeurs des cellules jaunes pour y mettre les paramètres choisis, seulement s'ils ne sont pas vides
    If cmb_isin.Value = "" Or IsNull(lb_pricing_date.Value) Then

        'On sort si rien n'a été choisi
        MsgBox "Veuillez choisir un ISIN et une date de pricing avant de valider."
        Exit Sub
    Else
        ws.Range("ISIN").Value = cmb_isin.Value
        ws.Range("Pricing_Date").Value = dates_array(lb_pricing_date.ListIndex) 'On utilise dates_array car il contient les dates propres
    End If

    'On appelle la procédure qui s'occupe de clear excel
    Call Clear_Excel

    'On définit le nom de la table (toujours ISSUANCE_DYNAMIC_DATA)
    table_name = "ISSUANCE_DYNAMIC_DATA"

    'On appelle la fonction qui clear la table + renvoie éventuellement un message d'erreur et stop
    message = Nettoyage_table(table_name, pathDB)
    If message <> "" Then
        MsgBox message
        Exit Sub
    End If

    'Gel de l'écran
    Application.ScreenUpdating = False

    'On met en forme dès le début pour que même si une erreur arrive, les données soient "présentables"
    ws.Cells.HorizontalAlignment = xlCenter
    ws.Cells.VerticalAlignment = xlCenter
    ws.Activate
    ActiveWindow.DisplayGridlines = False

    'Le format des dates de l'utilisateur initialisé au début
    ws.Range("Pricing_Date").NumberFormat = format_dates
    ws.Range("Issue_Date").NumberFormat = format_dates
    ws.Range("Maturity_Date").NumberFormat = format_dates

    'On exécute les fonctions qui récupèrent les données d'ACCESS et on vérifie si elles renvoient un message
    'Si elles renvoient un message c'est synonyme d'une erreur
    message = Recuperation_ISSUANCE_STATIC_DATA(pathDB)
    If message <> "" Then
        MsgBox message
        Exit Sub
    End If

    message = Recuperation_ISSUANCE_RATE_DATA(pathDB, format_dates)
    If message <> "" Then
        MsgBox message
        Exit Sub
    End If

    'On calcule les prix et on les envoie sur ACCESS
    message = Calcul_ACCESS(pathDB, end_date)
    If message <> "" Then
        MsgBox message
        Exit Sub
    End If

    'On récupère sur excel
    message = Recuperation_EXCEL(pathDB, format_dates, format_nombres)
    If message <> "" Then
        MsgBox message
        Exit Sub
    End If

    'On crée le graphique
    Call Graph(format_dates)

    'On envoie potentiellement au client
    If ckb_mail.Value = True Then
        Call Envoie_Email
    End If

    'Et on remet l'écran
    Application.ScreenUpdating = True

End Sub

Private Sub cmb_format_dates_Change()

    Dim format_dates As String
    Dim i As Long

    'Si encore aucun ISIN choisi on sort car aucune date
    If cmb_isin.Value = "" Then Exit Sub

    'On clear
    lb_pricing_date.Clear

    'On applique le format couramment sélectionné aux dates de pricing proposées
    format_dates = cmb_format_dates.Value

    'On boucle sur dates_array car c'est lui qui contient les dates propres, car une listbox renvoie des string _
    donc peut les mélanger si on passe de dd/mm/yyyy à mm/dd/yyyy par exemple. Donc c'est plus propre
    For i = LBound(dates_array) To UBound(dates_array)
        lb_pricing_date.AddItem Format(dates_array(i), format_dates)
    Next i


End Sub

Private Sub cmb_isin_Change()

    Dim isin As String
    Dim format_dates As String
    Dim issue_date As Date
    Dim maturity_date As Date
    Dim current_date As Date
    Dim end_date_isin As Date
    Dim request As String
    Dim index_date As Long

    Dim rec As ADODB.Recordset
    'pathDB est une variable globale définie dans la procédure de lancement
    'end_date est une variable globale définie dans Initialize

    'On prend l'ISIN sélectionné couramment ainsi que le format date et on clear les dates proposées
    isin = cmb_isin.Value
    format_dates = cmb_format_dates.Value
    lb_pricing_date.Clear

    'On crée une requête pour prendre la colonne des ISIN dans ISSUANCE_STATIC_DATA
    request = "SELECT I_S_D_ISSUE_DATE, I_S_D_MATURITY_DATE "
    request = request & "FROM ISSUANCE_STATIC_DATA "
    request = request & "WHERE I_S_D_ISIN = '" & isin & "'"

    'On exécute
    On Error Resume Next
    Set rec = RunSqlRequest(request, pathDB)

    'On gère si une erreur arrive et on sort. Erreur peu probable, mais _
    par sécurité on garde cette gestion d'erreur
    If Err.Number <> 0 Then
        MsgBox "Problème pour récupérer les dates d'émission et de maturité de " & isin & " dans ISSUANCE_STATIC_DATA : " & Err.Description
        Unload Me
        Exit Sub
    End If
    On Error GoTo 0

    'On associe la date de début (issue_date) et on check si pas vide (NULL) par sécurité
    If IsNull(rec.Fields("I_S_D_ISSUE_DATE").Value) = False Then
        issue_date = rec.Fields("I_S_D_ISSUE_DATE").Value
    Else
        MsgBox "Aucune date d'émission pour " & isin & " dans ISSUANCE_STATIC_DATA"
        Unload Me
        Exit Sub
    End If

    'On associe la date de fin (end_date_isin et non end_date car variable globale) en gérant le cas où aucune maturité NULL
    If IsNull(rec.Fields("I_S_D_MATURITY_DATE").Value) = False Then
        end_date_isin = rec.Fields("I_S_D_MATURITY_DATE").Value
    Else
        end_date_isin = end_date
    End If

    'Boucle des dates à ajouter en mettant que les jours ouverts _
    On aurait pu mettre tous les jours mais vu qu'à la fin le rendu _
    saute les week-ends, autant les enlever directement pour l'utilisateur
    current_date = issue_date
    index_date = 0
    Do While current_date <= end_date_isin
        If Weekday(current_date, vbMonday) <= 5 Then
            lb_pricing_date.AddItem Format(current_date, format_dates)

            'Sert à garder en mémoire le bon format de date car l'utilisateur pourrait "mélanger" jour et mois _
            dans l'usf s'il change le format de date plusieurs fois en passant de mm/dd/yyyy à dd/mm/yyyy par exemple
            ReDim Preserve dates_array(index_date)
            dates_array(index_date) = current_date
            index_date = index_date + 1
        End If
        current_date = current_date + 1
    Loop

End Sub


'On initialise les ISIN qui se trouvent dans ISSUANCE_STATIC_DATA
Private Sub UserForm_Initialize()

    '%%%%%%%%%%%%%%%%%%%%%%%
    '%%%% Pour les ISIN %%%%
    '%%%%%%%%%%%%%%%%%%%%%%%

    Dim request As String
    Dim rec As ADODB.Recordset

    'On crée une requête pour prendre la colonne des ISIN dans ISSUANCE_STATIC_DATA
    request = "SELECT I_S_D_ISIN FROM ISSUANCE_STATIC_DATA"

    'On exécute
    On Error Resume Next
    Set rec = RunSqlRequest(request, pathDB) 'Chemin défini dans Usf_print en variable publique

    'On gère si une erreur arrive et on sort
    If Err.Number <> 0 Then
        MsgBox "Problème pour récupérer les ISIN dans ISSUANCE_STATIC_DATA : " & Err.Description
        Unload Me
        Exit Sub
    End If
    On Error GoTo 0

    'On remplit la combobox et on renvoie un message d'erreur si la table est vide
    If rec.EOF = False Then
        Do While rec.EOF = False
            cmb_isin.AddItem rec.Fields(0).Value
            rec.MoveNext
        Loop
    Else
        MsgBox "Aucun ISIN trouvé dans ISSUANCE_STATIC_DATA"
        Unload Me
        Exit Sub
    End If

    'On met les ISIN en rouge
    cmb_isin.ForeColor = vbRed

    '%%%%%%%%%%%%%%%%%%%%%%%
    '%%%% Pour end_date %%%%
    '%%%%%%%%%%%%%%%%%%%%%%%

    'On vient définir la date de fin des calculs (variable publique). Si on veut on peut l'augmenter
    end_date = DateSerial(2024, 12, 31)

    'On vient s'assurer que c'est un jour de la semaine
    Do While Weekday(end_date, vbMonday) > 5
        end_date = DateAdd("d", -1, end_date)
    Loop

    '%%%%%%%%%%%%%%%%%%%%%%%%%%
    '%%%% Pour les formats %%%%
    '%%%%%%%%%%%%%%%%%%%%%%%%%%

    'On permet à l'utilisateur de choisir son format de date
     With cmb_format_dates
        .AddItem "dd/mm/yyyy"
        .AddItem "dd-mm-yyyy"
        .AddItem "mm/dd/yyyy"
        .AddItem "yyyy-mm-dd"
        .AddItem "dd mmmm yyyy"

        'On met le format par défaut
        .Value = "dd/mm/yyyy"
    End With

    'On permet à l'utilisateur de choisir son format de nombre
    With cmb_format_nombres
        .AddItem "General"
        .AddItem "0.0000"
        .AddItem "0.000"
        .AddItem "0.00"
        .AddItem "0.0"

        'On met le format par défaut
        .Value = "General"
    End With

End Sub
