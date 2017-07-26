Private Sub Worksheet_Change(ByVal Target As Range) 
    If Target = Range("A2") Then Range("A2").Font.Bold = True
End Sub

