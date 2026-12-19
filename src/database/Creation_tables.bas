Attribute VB_Name = "Creation_tables"
Option Explicit

Sub init_Usf_Creation_tables()

    'Appelle l'userform, il s'occupera de tout
    Usf_Creation_tables.Show

End Sub

Function Creation_table(table_name As String, pathDB As Variant) As String

    Dim ws As Worksheet
    Dim rgFields As Range
    Dim request As String
    Dim i As Long
    Dim rec As ADODB.Recordset

    'Si tout s'exécute bien, alors doit rester vide (voir userform)
    Creation_table = ""

    'Affectation de ws
    Set ws = ThisWorkbook.Worksheets("Param")

    'On définit le range avec les champs
    'La cellule portant le nom de la table est nommée par le nom de cette dite table
    Set rgFields = ws.Range(table_name).Offset(2, -1) 'On récupère les champs
    Set rgFields = ws.Range(rgFields, rgFields.End(xlDown).End(xlToRight))


    'On construit la requête
    request = "CREATE TABLE " & table_name & " ("
    For i = 1 To rgFields.Rows.Count
        If i = 1 Then
            request = request & rgFields(i, 1).Value & " " & rgFields(i, 2).Value & " NOT NULL, " 'i-ème champ avec type + NOT NULL (optionnel)
        Else
            request = request & rgFields(i, 1).Value & " " & rgFields(i, 2).Value & ", " 'i-ème champ avec type mais NULL toléré
        End If
    Next i

    request = Left(request, Len(request) - 2) & ")" ' On supprime le dernier ", " pour le remplacer par ")"

    'On l'exécute
    On Error Resume Next
    Set rec = RunSqlRequest(request, pathDB)

    'Renvoie un message d'erreur (voir l'userform)
    If Err.Number <> 0 Then
        Creation_table = "Problème pour créer la table " & table_name & " : " & Err.Description
    End If
    On Error GoTo 0

End Function
