Attribute VB_Name = "ufAddElementSource"
Attribute VB_Base = "0{78BF50DF-38F7-45C1-A5A5-A3C9D3E42E5C}{B6F7E0E6-3C83-4AF2-833F-A6C2AA584ACB}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Dim NewElementSource As ElementSource

Sub UpdateRecord()
    
    With NewElementSource
        If cbxElement.value <> "" Then .Element = cbxElement.value
        If cbxSupplier.value <> "" Then .Supplier = cbxSupplier.value
        
        'Q1
        If IsNumeric(tbQ1) Then .Q1 = CLng(tbQ1.value)
        
        'CQ1
        If IsNumeric(tbCostQ1) Then .CQ1 = CDbl(tbCostQ1.value)
        
        'Q2
        If IsNumeric(tbQ2) Then .Q2 = CLng(tbQ2.value)
        
        'CQ2
        If IsNumeric(tbCostQ2) Then .CQ2 = CDbl(tbCostQ2.value)
        
        'Q3
        If IsNumeric(tbQ3) Then .Q3 = CLng(tbQ3.value)
        
        'CQ3
        If IsNumeric(tbCOstQ3) Then .CQ3 = CDbl(tbCOstQ3.value)

        If IsNumeric(tbLeadTime) Then .LeadTime = CInt(tbLeadTime.value)
    End With

End Sub

Private Sub btnAddElement_Click()

    Call UpdateRecord
    'Add record to El/Supp Junction
    
    With NewElementSource
        'If combo exists, dont add
                             
        Dim retVal As Variant
    
        retVal = TableLookup2("Element_Supplier_Junction", "Supplier", .Supplier, "Element", .Element, "Id")
    
        If retVal = "" Then
            
            AddRowByName Sheets("Product").ListObjects("Element_Supplier_Junction"), _
                                        "Element", .Element, "Supplier", .Supplier, "LeadTime", .LeadTime, _
                                        "Q1", .Q1, "CostQ1", .CQ1, _
                                        "Q2", .Q2, "CostQ2", .CQ2, _
                                        "Q3", .Q3, "CostQ3", .CQ3, _
                                        "Status", "Active"
            Exit Sub
        
        End If
        
        MsgBox ("Element from this supplier already exists")
    
    End With
    
    Hide
    
End Sub

Private Sub cbxElement_Change()
    Call UpdateRecord
End Sub

Private Sub cbxSupplier_Change()
    Call UpdateRecord
End Sub

Private Sub CommandButton1_Click()
    Hide
End Sub

Private Sub tbCost_Change()
    Call UpdateRecord
End Sub

Private Sub tbCostQ1_Change()
   Call UpdateRecord
End Sub

Private Sub tbCostQ2_Change()
   Call UpdateRecord
End Sub

Private Sub tbCOstQ3_Change()
   Call UpdateRecord
End Sub

Private Sub tbLeadTime_Change()
    Call UpdateRecord
End Sub

Private Sub tbQ1_Change()
   Call UpdateRecord
End Sub

Private Sub tbQ2_Change()
   Call UpdateRecord
End Sub

Private Sub tbQ3_Change()
   Call UpdateRecord
End Sub

Private Sub UserForm_Activate()
     Dim lo As ListObject
     Set lo = ThisWorkbook.Worksheets("Product").ListObjects("Elements")
     If Not lo.DataBodyRange Is Nothing Then
         cbxElement.List = lo.ListColumns("Name").DataBodyRange.value
     End If
     
     Set lo = ThisWorkbook.Worksheets("Supplier").ListObjects("Suppliers")
     If Not lo.DataBodyRange Is Nothing Then
         cbxSupplier.List = lo.ListColumns("Name").DataBodyRange.value
         cbxSupplier.ListIndex = 0
     End If
     
     Set lo = ThisWorkbook.Worksheets("FX").ListObjects("FX")
     If Not lo.DataBodyRange Is Nothing Then
         cbxCurrency.List = lo.ListColumns("Currency").DataBodyRange.value
         cbxCurrency.ListIndex = 0
     End If
End Sub
