Attribute VB_Name = "Suppression_tables"
Option Explicit

Sub init_Usf_Suppression_tables()

    'Appelle l'userform, il s'occupera de tout
    Usf_Suppression_tables.Show

End Sub

Function Suppression_table(table_name As String, pathDB As Variant) As String

    Dim request As String
    Dim rec As New ADODB.Recordset

    'Si tout s'exécute bien, alors doit rester vide (voir userform)
    Suppression_table = ""

    'On construit la requête
    request = "DROP TABLE " & table_name

    'On l'exécute
    On Error Resume Next
    Set rec = RunSqlRequest(request, pathDB)

    'Renvoie un message d'erreur (voir l'userform)
    If Err.Number <> 0 Then
        Suppression_table = "Problème pour supprimer la table " & table_name & " : " & Err.Description
    End If
    On Error GoTo 0

End Function
