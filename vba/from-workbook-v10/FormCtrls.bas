Attribute VB_Name = "FormCtrls"
Public Sub DataTable(uf As UserForm, lft As Double, top As Double, rows As Integer, cols As Integer, colLabs() As String, _
                        rowHeight As Double, colWidth As Double)
    
    Dim iCol As Long
    
    Const cc = 4
    Const r = 13
    
    Dim Grid(1 To r, 1 To cc) As Object  ' declare as object so it can take any control you like
    'Dim ColHeads(1 To cols) As String
        
   ' ColHeads(1) = "Date"
   ' ColHeads(2) = "Qty"
   ' ColHeads(3) = "Order Value"
   ' ColHeads(4) = "Cost"

    For iCol = LBound(Grid, 2) To UBound(Grid, 2)  ' loop through all columns 1 to 5

        Dim iRow As Long
        For iRow = LBound(Grid, 1) To UBound(Grid, 1)  ' loop through all rows 1 to 10

            Select Case iCol
                Case LBound(Grid, 2)  ' first column
                    Set Grid(iRow, iCol) = uf.Controls.Add("Forms.Label.1")
                    With Grid(iRow, iCol)
                        .Width = colWidth
                        .Height = rowHeight
                        .Left = lft + ((iCol - 1) * .Width)
                        .top = top + (iRow * .Height)
                        
                        If (iRow = 1) Then
                            .caption = colLabs(iCol)
                        Else
                            .caption = MonthName(iRow - 1, True)
                        End If
                        
                        .SpecialEffect = fmSpecialEffectFlat
                        .BorderStyle = fmBorderStyleSingle
                    End With
                    
                Case 999 'UBound(Grid, 2)  ' last column
                    If (iRow = 1) Then
                        Set Grid(iRow, iCol) = uf.Controls.Add("Forms.Label.1")
                    Else
                        Set Grid(iRow, iCol) = uf.Controls.Add("Forms.Combobox.1")
                    End If
                        
                    With Grid(iRow, iCol)
                        .Width = colWidth
                        .Height = rowHeight
                        .Left = lft + ((iCol - 1) * .Width)
                        .top = top + (iRow * .Height)
                        If (iRow = 1) Then .caption = colLabs(iCol)
                        .SpecialEffect = fmSpecialEffectFlat
                        .BorderStyle = fmBorderStyleSingle
                    End With
                    
                Case Else  ' all other columns
                    
                    If (iRow = 1) Then
                        Set Grid(iRow, iCol) = uf.Controls.Add("Forms.Label.1")
                    Else
                        Set Grid(iRow, iCol) = uf.Controls.Add("Forms.Textbox.1")
                    End If
                    
                    With Grid(iRow, iCol)
                        .Width = colWidth
                        .Height = rowHeight
                        .Left = lft + ((iCol - 1) * .Width)
                        .top = top + (iRow * .Height)
                        If (iRow = 1) Then
                            .caption = colLabs(iCol)
                        End If
                        .SpecialEffect = fmSpecialEffectSunken
                        .BorderStyle = fmBorderStyleSingle
                    End With
                    
            End Select
        Next iRow
    Next iCol
End Sub
