Attribute VB_Name = "y_Email"
Option Explicit

Sub Envoie_Email()

    Dim OutApp As Outlook.Application
    Dim OutMail As Outlook.MailItem

    Dim wbNew As Workbook
    Dim wb As Workbook
    Dim wsNew As Worksheet
    Dim ws As Worksheet
    Dim ch As Chart
    Dim chNew As Chart
    Dim sNew As Series
    Dim formule_chart As String
    Dim shp As Shape
    Dim obj As Object

    Dim isin As String
    Dim pricing_date As Date
    Dim mail As String

    Dim chemin_fichier As String
    Dim nom_fichier As String
    Dim wdDoc As Object
    Dim wdRange As Object

    'Initialisation
    Application.ScreenUpdating = True
    Set ws = ThisWorkbook.Worksheets("Note")

    On Error Resume Next
    Set ch = ThisWorkbook.Charts("Graphique")
    If Err.Number <> 0 Then
        MsgBox "Lancez PRINT (sans CLEAR ensuite) avant d'envoyer le mail. Il faut au moins 2 dates de pricing pour avoir un graphique."
        Exit Sub
    End If
    On Error GoTo 0

    isin = ws.Range("ISIN").Value
    pricing_date = ws.Range("Pricing_Date").Value
    mail = ws.Range("Mail").Value

    'On nomme le fichier qui va être envoyé et on définit son chemin
    nom_fichier = isin & ".xlsx"
    chemin_fichier = ThisWorkbook.Path & "\Fichiers client\" & nom_fichier

    'On crée une copie mais sans le ThisWorkbook.SaveCopyAs car cela garderait les macros
    'On crée donc le workbook
    Set wbNew = Workbooks.Add

    'On copie les feuilles et les graphiques = les objets en général
    For Each obj In ThisWorkbook.Sheets
        obj.Copy After:=wbNew.Sheets(wbNew.Sheets.Count)
    Next obj

    'On supprime la feuille par défaut du début quand on crée un workbook avec Workbooks.Add
    Application.DisplayAlerts = False
    wbNew.Sheets(1).Delete
    Application.DisplayAlerts = True

    'On associe chNew à la feuille graphique du nouveau workbook
    Set chNew = wbNew.Charts("Graphique")

    'On vient modifier la formule du graphique de wbNew car sinon il garde le lien à NOTE_TEMPLATE et donc ne correspond _
    plus à la série de prix de l'ISIN du fichier client, mais du dernier ISIN exécuté sur NOTE_TEMPLATE. _
    On passe par exemple en formule du graphique de : _
    =SERIES("Prix",[NOTE_TEMPLATE.xlsm]Note!$D$2:$D$1298,[NOTE_TEMPLATE.xlsm]Note!$E$2:$E$1298,1) _
    (lien inutile avec NOTE_TEMPLATE) à : _
    =SERIES("Prix",Note!$D$2:$D$1298,Note!$E$2:$E$1298,1)
    For Each sNew In chNew.SeriesCollection
        formule_chart = sNew.Formula
        formule_chart = Replace(formule_chart, "[" & ThisWorkbook.Name & "]", "")
        sNew.Formula = formule_chart
    Next sNew

    'On boucle sur les worksheets du nouveau workbook pour enlever les macros boutons
    For Each wsNew In wbNew.Worksheets
        For Each shp In wsNew.Shapes

            'Si la shape est un bouton ou a une macro assignée on la delete. _
            pour retirer les boutons du fichier client
            If shp.OnAction <> "" Then
                shp.Delete
            End If

        Next shp
    Next wsNew

    'On sauvegarde en .xlsx (sans macros) et on ferme avant au cas où
    On Error Resume Next
    Workbooks(nom_fichier).Close SaveChanges:=False
    On Error GoTo 0
    Application.DisplayAlerts = False
    wbNew.SaveAs Filename:=chemin_fichier, FileFormat:=xlOpenXMLWorkbook
    wbNew.Close SaveChanges:=True
    Application.DisplayAlerts = True

    'On remet l'écran
    Application.ScreenUpdating = True

    'On crée le mail
    Set OutApp = CreateObject("Outlook.Application")
    Set OutMail = OutApp.CreateItem(0)

    With OutMail
        .To = mail 'Le mail optionnel dans la cellule mail
        .CC = ""
        .BCC = ""
        .Subject = "Note : " & isin & " - Pricing Date : " & pricing_date
        .HTMLBody = "<p>Bonjour,</p>" & _
                    "<p>Veuillez trouver ci-dessous l'évolution du prix du produit :</p><br>"

        .Display  'On affiche le mail (l'envoi reste manuel)

        'On Copie-colle le graphique dans le mail
        ch.CopyPicture Appearance:=xlScreen, Format:=xlPicture
        Set wdDoc = .GetInspector.WordEditor
        Set wdRange = wdDoc.Content
        wdRange.Collapse Direction:=0
        wdRange.Paste

        'On joint le fichier Excel
        .Attachments.Add chemin_fichier
    End With

    'On nettoie
    Set OutMail = Nothing
    Set OutApp = Nothing


End Sub
