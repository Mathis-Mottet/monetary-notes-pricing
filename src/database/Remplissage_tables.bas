Attribute VB_Name = "Remplissage_tables"
Option Explicit

Sub init_Usf_Remplissage_tables()

    'Appelle l'userform, il s'occupera de tout
    Usf_Remplissage_tables.Show

End Sub


Function Remplissage_table(table_name As String, pathDB As Variant) As String

    Dim pathEXCEL As Variant
    Dim wbData As Workbook
    Dim wsData As Worksheet
    Dim rgData As Range
    Dim nbre_colonne
    Dim nbre_ligne
    Dim request As String
    Dim rec As ADODB.Recordset
    Dim i As Long, j As Long

    Dim cnn As New ADODB.Connection

    'Si tout s'exécute bien, alors doit rester vide (voir userform)
    Remplissage_table = ""

    'On nettoie la table aussi pour éviter les doublons dans ACCESS
    Nettoyage_table table_name, pathDB

    'Gel de l'écran
    Application.ScreenUpdating = False

    'On demande à l'utilisateur de choisir le fichier excel
    pathEXCEL = Application.GetOpenFilename("Fichiers Excel (*.xlsx;*.xls;*.xlsm), *.xlsx;*.xls;*.xlsm", Title:="Sélectionnez le fichier Excel pour " & table_name)
    If pathEXCEL = False Then
        MsgBox "Aucun fichier sélectionné pour " & table_name & ". Annulation."
        Exit Function
    End If

    'On définit le worksheet souhaité
    Set wbData = Workbooks.Open(pathEXCEL)
    Set wsData = wbData.Worksheets(1)

    'On définit le nombre de colonnes et de lignes de la plage
    nbre_colonne = wsData.Cells(1, wsData.Columns.Count).End(xlToLeft).Column
    nbre_ligne = wsData.Cells(wsData.Rows.Count, 1).End(xlUp).Row - 1 'Car il y a le nom des champs ligne 1

    'On sélectionne la plage
    Set rgData = wsData.Cells(2, 1).Resize(nbre_ligne, nbre_colonne) ' On commence ligne 2 car il y a le nom des champs


    'Ouvrir la connexion à la base de données pour éviter d'ouvrir et fermer à chaque requête (très long)
    'Sur d'immenses bases de données, fermer et ouvrir fait perdre beaucoup de temps
    cnn.Open "Provider=Microsoft.ACE.OLEDB.16.0; Data Source=" & pathDB

    'Boucle pour remplir la table
    For i = 1 To rgData.Rows.Count

        'Construction de la requête
        request = "INSERT INTO " & table_name & " VALUES ("
        For j = 1 To rgData.Columns.Count
            If rgData(i, j).Value = "" Then
                request = request & "NULL, "
            Else
                request = request & "'" & rgData(i, j).Value & "', "
            End If
        Next j
        request = Left(request, Len(request) - 2) & ")" 'On remplace les deux derniers caractères de la requête

        'Vu qu'on a ouvert la connexion on exécute simplement la requête
        On Error Resume Next
        Set rec = cnn.Execute(request)

        'Stop si erreur + Renvoie un message d'erreur (voir l'userform)
        If Err.Number <> 0 Then
            Remplissage_table = "Problème pour remplir la table " & table_name & " : " & Err.Description
            On Error GoTo 0
            Exit For 'On sort de la boucle car une erreur a eu lieu
        End If
        On Error GoTo 0

    Next i

    'On ferme la connexion
    Set cnn = Nothing

    'On close sans save
    wbData.Close savechanges:=False

    'On refresh
    Application.ScreenUpdating = True

End Function
