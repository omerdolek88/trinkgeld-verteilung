Sub TrinkgeldVerteilen()
    Dim ws As Worksheet
    Set ws = ActiveSheet

    ' Letzte Zeile mit Daten in Spalte A finden
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    ' Gesamttrinkgeld aus Zelle F2 lesen
    Dim total As Double
    total = ws.Range("F2").Value

    ' Summe der gewichteten Stunden (Stunden * Faktor)
    Dim sumWeighted As Double
    Dim i As Long
    For i = 2 To lastRow
        sumWeighted = sumWeighted + ws.Cells(i, "B").Value * ws.Cells(i, "C").Value
    Next i

    If sumWeighted = 0 Then
        MsgBox "Keine gültigen Stunden/Faktoren gefunden."
        Exit Sub
    End If

    ' Anteil je Person berechnen und in Spalte D schreiben
    For i = 2 To lastRow
        ws.Cells(i, "D").Value = Round(total * ws.Cells(i, "B").Value * ws.Cells(i, "C").Value / sumWeighted, 2)
    Next i

    MsgBox "Trinkgeld wurde verteilt!"
End Sub
