Attribute VB_Name = "a_Usf_print"
Option Explicit

'On vient définir le chemin d'accès en variable publique pour le Usf_print
Public pathDB As Variant

Sub init_Usf_print()

    Dim message As String

    pathDB = ThisWorkbook.Path & "\Database_Money_Notes.accdb" 'Chemin de notre base

    'On vérifie la présence d'au moins un ISIN dans la base de données
    message = Check_ISIN(pathDB)
    If message <> "" Then
        MsgBox message
        Exit Sub
    End If

    'Appelle l'userform et il s'occupera de tout
    Usf_print.Show

End Sub
