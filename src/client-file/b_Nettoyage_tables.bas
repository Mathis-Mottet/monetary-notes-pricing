Attribute VB_Name = "b_Nettoyage_tables"
Option Explicit

Function Nettoyage_table(table_name As String, pathDB As Variant) As Variant
    Dim request As String
    Dim rec As New ADODB.Recordset

    'Construction de la requête
    request = "DELETE * FROM " & table_name

    'Exécution de la requête
    On Error Resume Next
    Set rec = RunSqlRequest(request, pathDB)

    'Gestion d'une potentielle erreur
    If Err.Number <> 0 Then
        Nettoyage_table = "Problème pour nettoyer la table " & table_name & " : " & Err.Description
        Nettoyage_table = Nettoyage_table & vbCrLf & "Il faut impérativement pouvoir nettoyer la table avant de procéder."
    End If
    On Error GoTo 0

End Function
