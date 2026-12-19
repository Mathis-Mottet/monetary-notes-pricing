Attribute VB_Name = "c_Clear_Excel"
Option Explicit

Sub Clear_Excel()

    Dim ws As Worksheet
    Dim ws_all As Worksheet
    Dim ch_all As Chart
    Dim rg As Range
    Dim valB1, valB3, valB5

    Application.ScreenUpdating = False
    Set ws = ThisWorkbook.Worksheets("Note")

    'On réinitialise les cellules nommées qui varient par le code plus tard
    ws.Cells(14, 2).Name = "Reratings"
    ws.Cells(2, 4).Name = "Dates"
    ws.Cells(2, 5).Name = "Prices"

    'On clear tout sauf les cellules B1 B3 et B5
    ws.Columns(1).Cells.Clear
    ws.Columns(3).Resize(ws.Rows.Count, ws.Columns.Count - 2).Cells.Clear
    ws.Rows(2).Clear
    ws.Rows(4).Clear
    ws.Rows(6).Resize(ws.Rows.Count - 5, ws.Columns.Count).Cells.Clear

    'On supprime toutes les feuilles différentes de "Note" et toutes les feuilles graphiques
    Application.DisplayAlerts = False
    For Each ws_all In Application.Worksheets
        If ws_all.Name <> ws.Name Then
            ws_all.Delete
        End If
    Next ws_all

    For Each ch_all In Application.Charts
        ch_all.Delete
    Next ch_all
    Application.DisplayAlerts = True

    'On réécrit les noms des intitulés même si l'utilisateur n'est pas censé les modifier
    With ws.Range("Pricing_Date").Offset(0, -1)
        .Value = "Pricing Date"
        .Font.Bold = True
    End With

    With ws.Range("ISIN").Offset(0, -1)
        .Value = "ISIN"
        .Font.Bold = True
    End With

    With ws.Range("Mail").Offset(0, -1)
        .Value = "Client E-Mail (optional)"
        .Font.Bold = True
    End With

    With ws.Range("Issue_Date").Offset(0, -1)
        .Value = "Issue Date"
        .Font.Bold = True
    End With

    With ws.Range("Maturity_Date").Offset(0, -1)
        .Value = "Maturity Date"
        .Font.Bold = True
    End With

    With ws.Range("Issue_Price").Offset(0, -1)
        .Value = "Issue Price"
        .Font.Bold = True
    End With

    With ws.Range("Ccy").Offset(0, -1)
        .Value = "Ccy"
        .Font.Bold = True
    End With

    With ws.Range("Rate").Offset(0, -1)
        .Value = "Rate"
        .Font.Bold = True
    End With

    With ws.Range("Spread").Offset(0, -1)
        .Value = "Spread"
        .Font.Bold = True
    End With

    With ws.Range("Dates").Offset(-1, 0)
        .Value = "Dates"
        .Font.Bold = True
    End With

    With ws.Range("Prices").Offset(-1, 0)
        .Value = "Prices"
        .Font.Bold = True
    End With

    'On met en forme les cellules colorées
    ws.Range("Pricing_Date").Interior.Color = vbYellow
    ws.Range("ISIN").Interior.Color = vbYellow
    ws.Range("Mail").Interior.Color = RGB(202, 237, 251)

    'On centre
    ws.Columns.HorizontalAlignment = xlCenter
    ws.Columns.VerticalAlignment = xlCenter

    Application.ScreenUpdating = True
End Sub
