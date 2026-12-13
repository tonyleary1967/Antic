Attribute VB_Name = "frmSelectOutputSheets"
Attribute VB_Base = "0{22BE0F7B-BE76-4D2F-B933-AEF60B9E99ED}{98A47699-F89C-4DB5-A061-3D608256DCB6}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False

Private handlers As Collection   ' must be module-level so handlers stay alive

Private Sub UserForm_Initialize()
    Dim i As Long
    Dim cb As MSForms.CheckBox
    Dim h As clsCheckBoxEvents

    Set handlers = New Collection


    'Get sheets with Dashboard in name
    
    Dim sCount As Integer
    Dim osName() As String
    Dim j As Integer
    Dim listNames As String
    Dim items As New Collection
    Dim sheetName As String
    
    sCount = ThisWorkbook.Sheets.Count
    listNames = ""
    ReDim osName(1)
    j = 0
    
    Exit Sub
    
    For i = 1 To sCount
        sheetName = ThisWorkbook.Sheets(i).Name
        'On Error Resume Next
        If InStr(sheetName, "Dashboard") Then
            items.Add (sheetName)
            'Call addLabel(Me.Frame1, sheetName, 10, 30 + (j * 25))
            
     '       Call addCheckBox(Me.Frame1, sheetName, 10, 30 + (j * 25))
            j = j + 1
            'j = UBound(osName) + 1
            ReDim Preserve osName(j)
            osName(j) = ThisWorkbook.Sheets(i).Name
           listNames = listNames + CStr(items(3).value) & vbCr & vbLf
           
        End If
    Next i

    For i = 1 To 5
        Set cb = Me.Controls.Add("Forms.CheckBox.1", "chkItem" & i, True)
        cb.caption = "Option " & i
        cb.Left = 12
        cb.top = 12 + (i - 1) * 24
        cb.Width = 150

        Set h = New clsCheckBoxEvents
        Set h.Chk = cb
        handlers.Add h
    Next i
    
End Sub


Private Sub DrawOrderTable()
    Dim iCol As Long
    
    Dim Grid(1 To 12, 1 To 4) As Object  ' declare as object so it can take any control you like
    Dim ColHeads(1 To 4) As String
    
    ColHeads(1) = "Date"
    ColHeads(2) = "Qty"
    ColHeads(3) = "Order Value"
    ColHeads(4) = "Cost"

    For iCol = LBound(Grid, 2) To UBound(Grid, 2)  ' loop through all columns 1 to 5

        Dim iRow As Long
        For iRow = LBound(Grid, 1) To UBound(Grid, 1)  ' loop through all rows 1 to 10

            Select Case iCol
                Case LBound(Grid, 2)  ' first column
                    Set Grid(iRow, iCol) = Me.Controls.Add("Forms.Label.1")
                    With Grid(iRow, iCol)
                        .Width = 50
                        .Height = 20
                        .Left = iCol * .Width
                        .top = iRow * .Height
                        
                        If (iRow = 1) Then
                            .caption = ColHeads(iCol)
                            '.BackColor = vbPink
                        Else
                            .caption = MonthName(iRow, True)
                        End If
                        
                        .SpecialEffect = fmSpecialEffectFlat
                        .BorderStyle = fmBorderStyleSingle
                    End With
                    
                Case UBound(Grid, 2)  ' last column
                    If (iRow = 1) Then
                        Set Grid(iRow, iCol) = Me.Controls.Add("Forms.Label.1")
                    Else
                        Set Grid(iRow, iCol) = Me.Controls.Add("Forms.Combobox.1")
                    End If
                        
                    With Grid(iRow, iCol)
                        .Width = 50
                        .Height = 20
                        .Left = iCol * .Width
                        .top = iRow * .Height
                        If (iRow = 1) Then .caption = ColHeads(iCol)
                        .SpecialEffect = fmSpecialEffectFlat
                        .BorderStyle = fmBorderStyleSingle
                    End With
                    
                Case Else  ' all other columns
                    
                    If (iRow = 1) Then
                        Set Grid(iRow, iCol) = Me.Controls.Add("Forms.Label.1")
                    Else
                        Set Grid(iRow, iCol) = Me.Controls.Add("Forms.Textbox.1")
                    End If
                    
                    With Grid(iRow, iCol)
                        .Width = 50
                        .Height = 20
                        .Left = iCol * .Width
                        .top = iRow * .Height
                        If (iRow = 1) Then
                            .caption = ColHeads(iCol)
                        End If
                        '.BackColor = vbWhite
                        .SpecialEffect = fmSpecialEffectFlat
                        .BorderStyle = fmBorderStyleSingle
                    End With
                    
            End Select
        Next iRow
    Next iCol
End Sub

Private Sub CommandButton1_Click()
    Hide
End Sub


Private Sub UserForm_Activate()

    
  '  lbSheets.caption = listNames
    
    'Debug.Print items.Count
    
End Sub
