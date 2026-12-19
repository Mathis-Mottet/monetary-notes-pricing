Attribute VB_Name = "Nettoyage_tables"
Option Explicit

Sub init_Usf_Nettoyage_tables()

    'Appelle l'userform, il s'occupera de tout
    Usf_Nettoyage_tables.Show

End Sub

Function Nettoyage_table(table_name As String, pathDB As Variant) As String

    Dim request As String
    Dim rec As ADODB.Recordset

    'Si tout s'exécute bien, alors doit rester vide (voir userform)
    Nettoyage_table = ""

    'On construit la requête
    request = "DELETE * FROM " & table_name

    'On l'exécute
    On Error Resume Next
    Set rec = RunSqlRequest(request, pathDB)

    'Renvoie un message d'erreur (voir l'userform)
    If Err.Number <> 0 Then
        Nettoyage_table = "Problème pour nettoyer la table " & table_name & " : " & Err.Description
    End If
    On Error GoTo 0

End Function
