Attribute VB_Name = "x_Graphique"
Option Explicit

Sub test()
    Graph "dd/mm/yyyy"
End Sub

Sub Graph(format_dates As String)

    Dim ws As Worksheet
    Dim rg As Range
    Dim isin As String
    Dim nombre_dates As Long
    Dim rgPts As Range

    Dim ch As Chart

    Dim reratings As Range
    Dim date_rerating As Date
    Dim num_rerating() As Long
    Dim countPts As Long
    Dim reratings_abscisses() As Double
    Dim reratings_ordonnees() As Double

    Dim lignePrix As Variant
    Dim prix_rerating As Double
    Dim s As Series
    Dim i As Long

    'On efface tout graphique nommé "Graphique". La procédure Clear() le fait déjà et même mieux car delete _
    toutes les feuilles graphiques.
    On Error Resume Next 'Empêche les erreurs si le graph n'existe pas
    Application.DisplayAlerts = False 'Empêche le pop up "voulez-vous supprimer"
    ThisWorkbook.Charts("Graphique").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    'Affectation de ws et isin
    Set ws = ThisWorkbook.Worksheets("Note")
    isin = ws.Range("ISIN").Value

    'On gère s'il n'y a aucune date ou qu'une date
    Set rg = ws.Range("Dates")
    If rg.Cells(1, 1).Value = "" Or rg.Cells(2, 1).Value = "" Then
        Exit Sub
    End If

    'On compte combien de dates
    nombre_dates = rg.Rows.Count

    'On affecte à rgPts la plage Dates + Prices
    Set rgPts = ws.Range("Dates").Resize(nombre_dates, 2)

    'On crée l'objet graphique
    Set ch = ThisWorkbook.Charts.Add

    'On définit les principales propriétés du graph
    With ch
        .ChartType = xlXYScatterSmoothNoMarkers
        .SetSourceData Source:=rgPts, PlotBy:=xlColumns
        .Location WHERE:=xlLocationAsNewSheet, Name:="Graphique"
        .HasTitle = True
        .ChartTitle.Text = "Évolution du prix de la note " & isin
        .HasLegend = True
    End With


    'On définit les principales propriétés des abscisses
    With ch.Axes(xlCategory)
        .HasTitle = True
        .AxisTitle.Text = "Date"
        .MinimumScale = rgPts(1, 1).Value
        .MaximumScale = rgPts(nombre_dates, 1).Value
        .TickLabels.NumberFormat = format_dates
        .TickLabels.Orientation = 45
    End With
    ch.SeriesCollection(1).Name = "Prix" 'On nomme la série

    'On définit les principales propriétés des ordonnées
    With ch.Axes(xlValue)
        .HasTitle = True
        .AxisTitle.Text = "Prix (% du nominal)"
    End With

    'On associe les reratings à la plage de cellule nommée comme tel
    Set reratings = ws.Range("Reratings")

    'Permet de compter combien de points la série rerating du graphique a (combien de rerating en soi)
    countPts = 0

    'Si rerating il y a, on agrandit le range. Sinon la fonction s'arrête
    If reratings(1, 1).Value <> "" Then

        'On dimensionne les vecteurs qui stockeront les valeurs abscisses/ordonnées/num_rerating
        'On divise chacun par 3 car chaque rerating crée 3 lignes (date, rate et spread)
        ReDim reratings_abscisses(1 To reratings.Rows.Count / 3)
        ReDim reratings_ordonnees(1 To reratings.Rows.Count / 3)
        ReDim num_rerating(1 To reratings.Rows.Count / 3)

        'On boucle sur les reratings
        For i = 1 To reratings.Rows.Count Step 3

            'On récupère la date et le numéro de rerating
            date_rerating = reratings.Cells(i, 1).Value

            'On exécute si la date de rerating est supérieure à la date de pricing
            If date_rerating >= ws.Range("Pricing_Date").Value Then

                'On recherche la ligne du prix correspondant de la date relativement à rgPts avec .Match
                lignePrix = Application.Match(CLng(date_rerating), rgPts.Columns(1), 0) 'CLng car Match est très restrictif dans sa manière de faire

                'On récupère le prix associé à la bonne ligne
                prix_rerating = rgPts.Cells(lignePrix, 2).Value

                countPts = countPts + 1 'On ajoute un point à la série
                reratings_abscisses(countPts) = date_rerating 'On associe l'abscisse date
                reratings_ordonnees(countPts) = prix_rerating 'On associe l'ordonnée prix
                num_rerating(countPts) = (i + 2) / 3 'Pour compter le numéro du rerating en commençant au bon numéro
            End If
        Next i

        'Si on a trouvé au moins un point de rerating (sinon on passe à End Sub)
        If countPts > 0 Then

            'On redim preserve pour enlever les éventuels 0 dans les vecteurs si on avait des date_rerating inférieures à Pricing_Date
            ReDim Preserve reratings_abscisses(1 To countPts)
            ReDim Preserve reratings_ordonnees(1 To countPts)
            ReDim Preserve num_rerating(1 To countPts)

            'On crée une nouvelle série avec les valeurs calculées et on définit quelques propriétés
            Set s = ch.SeriesCollection.NewSeries
            With s
                .Name = "Reratings"
                .XValues = reratings_abscisses
                .Values = reratings_ordonnees
                .ChartType = xlXYScatter 'Pour avoir des points
                .MarkerStyle = xlMarkerStyleCircle 'Pour que les points soient des ronds
                .MarkerSize = 8
                .Format.Fill.ForeColor.RGB = vbRed
                .AxisGroup = xlPrimary 'axe principal
            End With

            'On nomme graphiquement ces points, avec num_rerating
            For i = 1 To countPts
                With s.Points(i)
                    .HasDataLabel = True
                    .DataLabel.Text = "Rerating " & num_rerating(i)
                    .DataLabel.Font.Bold = True
                    .DataLabel.Position = xlLabelPositionAbove 'Au-dessus du point, pour ne pas recouvrir la courbe
                End With
            Next i
        End If
    End If

    'On met le graphique à la fin
    ch.Move After:=ws
End Sub
