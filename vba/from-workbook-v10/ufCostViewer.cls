Attribute VB_Name = "ufCostViewer"
Attribute VB_Base = "0{1985C08F-CA2A-4ED0-AA90-663513F22A02}{8D26DC4C-9996-40F6-A01F-F9416890AC45}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Private Sub btnClose_Click()
    Hide
End Sub

Private Sub cbxNC_Change()
    n = FillListBoxFiltered(Me.lbTx, "OOC", "NC", _
                        Me.cbxNC.value, "contains", _
                        Array("Date", "Vendor", "Total"))
                        
             Dim i As Integer
             i = 2
     Dim total As Double, nn As Long, v As Variant

        With Me.lbTx
            
            For r = 0 To .ListCount - 1
                v = .List(r, 2)
                If IsNumeric(v) Then
                    total = total + CDbl(v)
                    nn = nn + 1
                End If
            Next r
            
        End With
        
        If nn > 0 Then
         '   MsgBox "Total: " & Format(total, "#,##0.00") & vbCrLf & _
          '         "Average: " & Format(total / nn, "#,##0.00")
                   
            lbTotalCost = Format(total, "#,##0.00")
            
        End If
                        
End Sub

Private Sub cbxVendor_Change()
    n = FillListBoxFiltered(Me.lbTx, "OOC", "NC", _
                        Me.cbxNC.value, "contains", _
                        Array("Date", "Vendor", "Total"))
End Sub

Private Sub UserForm_Initialize()

Dim lo As ListObject

     Set lo = ThisWorkbook.Worksheets("CoA").ListObjects("CoA")
     If Not lo.DataBodyRange Is Nothing Then
         cbxNC.List = lo.ListColumns("Cost Item").DataBodyRange.value
     End If
     
     Set lo = ThisWorkbook.Worksheets("Vendors").ListObjects("Vendors")
     If Not lo.DataBodyRange Is Nothing Then
         cbxVendor.List = lo.ListColumns("Name").DataBodyRange.value
     End If
     
End Sub
