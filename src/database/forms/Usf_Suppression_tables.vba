Option Explicit
Private Sub cb_abandon_Click()

Unload Me 'On annule

End Sub

Private Sub cb_validation_Click()

Dim ws As Worksheet
Dim pathDB As Variant
Dim erreur As Boolean 'Pour gérer l'arrêt dès la première erreur
Dim table_name As String
Dim message As String
Dim message_final As String
Dim i As Long

'On masque l'userform
Me.Hide

'On initialise l'erreur
message_final = ""
If Me.chk_erreur = True Then
    erreur = True
Else
    erreur = False
End If

'Affectation de ws
Set ws = ThisWorkbook.Worksheets("Param")

'Chemin de la base de données, dans le même dossier que le classeur
pathDB = ThisWorkbook.Path & "\Database_Money_Notes.accdb"

'On boucle sur les tables sélectionnées
For i = 0 To Me.lb_tables.ListCount - 1

    If Me.lb_tables.Selected(i) = True Then

        'On récupère le nom de la table qui est aussi le nom de sa cellule
        table_name = Me.lb_tables.List(i)

        'On initialise le message final si pas déjà fait (1 fois dans toute la procédure)
        If message_final = "" Then
            message_final = "Récapitulatif de la suppression de table :"
        End If

        'On appelle la fonction qui supprime la table et qui renvoie un message s'il y a eu une erreur et rien si tout est ok
        message = Suppression_table(table_name, pathDB)

        'On vérifie si message contient une erreur (non vide), sinon on ajoute un message comme quoi tout est ok
        If message <> "" Then
            message_final = message_final & vbCrLf & vbCrLf & message

            'Si l'utilisateur a coché l'arrêt dès la première erreur, on s'arrête
            If erreur = True Then
                MsgBox message_final
                Exit Sub
            End If
        Else
            message_final = message_final & vbCrLf & vbCrLf & "La table " & table_name & " a bien été supprimée"
        End If
    End If
Next i

'On met le message de fin si et seulement si on a quelque chose dedans (donc qu'une table a été sélectionnée)
If message_final <> "" Then
    MsgBox message_final
End If

End Sub


Private Sub UserForm_Initialize()

Dim ws As Worksheet
Dim nColonne As Long
Dim i As Long

'Affectation de ws
Set ws = ThisWorkbook.Worksheets("Param")

'Dénombrement des colonnes de la ligne 2 (là où se trouve le nom des tables)
nColonne = ws.Cells(2, ws.Columns.Count).End(xlToLeft).Column

'Remplissage de la ListBox
For i = 2 To nColonne Step 3 'Step 3 car toutes les 3 colonnes = une nouvelle table
    lb_tables.AddItem ws.Cells(2, i).Value
Next i

End Sub

Private Sub cb_deselection_Click() 'Permet de désélectionner tout

Dim i As Long

    For i = 0 To Me.lb_tables.ListCount - 1 'i=0 car codé en Base 0
        Me.lb_tables.Selected(i) = False
    Next i

End Sub

Private Sub cb_selection_Click() 'Permet de sélectionner tout

Dim i As Long

    For i = 0 To Me.lb_tables.ListCount - 1 'i=0 car codé en Base 0
        Me.lb_tables.Selected(i) = True
    Next i

End Sub
