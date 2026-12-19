Attribute VB_Name = "z_Tools_RunSqlRequest"
Option Explicit

'Exécute une requête SQL sur la base Access et renvoie le résultat
Public Function RunSqlRequest(sRequest As String, sPathDB As Variant) As ADODB.Recordset

    Dim cnn As New ADODB.Connection 'On met New pour ne pas avoir à rajouter une ligne Set cnn = New ADODB.Connection (avant cnn.Open)
    Dim rec As ADODB.Recordset

    'Ouverture de la connexion
    cnn.Open "Provider=Microsoft.ACE.OLEDB.16.0; Data Source=" & sPathDB

    'Exécution de la requête
    Set rec = cnn.Execute(sRequest)

    'Résultat
    Set RunSqlRequest = rec

    'Destruction de la connexion
    Set cnn = Nothing

End Function
