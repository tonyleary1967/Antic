Attribute VB_Name = "ufCfgNewProduct"
Attribute VB_Base = "0{23140A28-4FB4-4EB7-BCDA-7441A5DC6D15}{7A20BAD3-1494-41D5-AF3A-0C9F404AC422}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Dim NewProduct As product, WorkingProduct As product, BlankProduct As product

Private Sub btCancel_Click()
    Hide
End Sub

Private Sub btnAddElement_Click()
    
    If cbxElement <> "" Then
    
        'AddRowByName Sheets("Product").ListObjects("Product_Element_Junction"), _
         '                               "Product", cbxProduct.value, "Element", cbxElement.value
                                        
          AddRowByName Sheets("Product").ListObjects("ProductAssy"), _
                                        "Product", cbxProduct.value, "Element", cbxElement.value
                                      
                                        
                                        
 '       Call AddRecordToTable("ProductAssy", Array())
        
            n = FillListBoxFiltered(Me.lbProductElements, "ProductAssy", "Product", _
                        Me.cbxProduct.value, "contains", _
                        Array("ProductId", "Element", "Supplier", "LeadTime"))
    End If
        
End Sub
Sub UpdateProduct()

    'Update Working Product


End Sub
Sub UpdateProductx()

    With NewProduct

        'Product Name
        If tbProductName.value <> "" Then .Name = tbProductName.value
        
        'Product Description
        If tbDescription.value <> "" Then .Description = tbDescription.value

        'Description
        If tbDescription.value <> "" Then .Description = tbDescription.value

        'Start
 ''       If tbStartDate.Text <> "" Then .StartDate = Format(CDate(tbStartDate.value), "dd/mm/yyyy")

        'End
   '     If tbEndDate.Text <> "" Then .EndDate = Format(CDate(tbEndDate.value), "dd/mm/yyyy")

        'Rate
    '    If tbRate.Text <> "" Then .UnitCost = CDbl(tbRate.value)

        'Qty
      '  If tbQty.Text <> "" Then .Quantity = CDbl(tbQty.value)

        'Total
   '    .TotalCost = .UnitCost * .Quantity
    '    tbTotal = Format(CStr(.TotalCost), "£#,##0.00")

    End With

End Sub

Private Sub btnAddProduct_Click()
    Call UpdateProduct
    With NewProduct
    
        'Loop each element
        'If not already included then add - if element present but from a different supplier to new then
        'change supplier
    
        '    Call AddRecordToTable("ProductsRaw", Array(.TxDate, .Supplier, .Description, .NC, .CostType, .StartDate, .EndDate, .UnitCost, .Quantity))
        '   Call AddRecordToTable("OOC", Array())
        
    End With
End Sub

Private Sub btnSetProductName_Click()
    Call UpdateProduct
End Sub

Private Sub btnDeleteElements_Click()
    Dim i As Long
    For i = 0 To lbProductElements.ListCount - 1
    
        If lbProductElements.Selected(i) Then
        
            MsgBox "Deleting Elements"
            'Delete Junction entries
            
'ub DeleteRecordFromTable(ByVal tableName As String, _
 '                         searchValue As Variant, _
  '                        searchField As String, _
   '                       Optional ByVal sheetName As String = "")
    '
        End If
        
    Next i
    
End Sub

Private Sub cbxElement_Change()
    Dim data As Variant
    Dim s As String
    
    s = "FILTER(Element_Supplier_Junction[Supplier],Element_Supplier_Junction[Element]="""
    s = s & cbxElement.value & """)"
    data = Application.Evaluate(s)
 '   cbxSupplier.List = data
    
End Sub

Private Sub cbxProduct_Change()
    Call UpdateProduct
    'WorkingProduct = BlankProduct
    
    'Set Product name
    With WorkingProduct
    
       .Name = cbxProduct.value
       
        Call SetProductfromRecord(WorkingProduct)
    
        Dim i As Long
        Dim Count As Integer
        
        Dim n As Long

        On Error Resume Next
            Count = UBound(WorkingProduct.Elements())
            If Err.Number <> 0 Then i = 0
        On Error GoTo 0
    
        With Me.lbProductElements
            .Clear
            .ColumnCount = 4
            For i = 1 To Count
                .AddItem WorkingProduct.Elements(i).Id
                .List(.ListCount - 1, 1) = WorkingProduct.Elements(i).Element
                .List(.ListCount - 1, 2) = WorkingProduct.Elements(i).Supplier
            Next i
        End With
        
        End With
    
    'Fill elements LB and Variable
    n = FillListBoxFiltered(Me.lbProductElements, "ProductAssy", "Product", _
                        Me.cbxProduct.value, "contains", _
                        Array("ProductId", "Element", "Supplier", "LeadTime"))
End Sub

Sub SetProductfromRecord(product_ As product)

Dim lo As ListObject
Dim results() As ElementSource

    Set lo = ThisWorkbook.Worksheets("Product").ListObjects("ProductAssy")
    If lo.DataBodyRange Is Nothing Then Exit Sub
     
    With product_
        '.Elements(1).
    
        If GetElements(lo, "Product", product_.Name, product_.Elements) > 0 Then
    '    lbProductElements.List = results(1)
        End If
    
    End With


End Sub

Private Sub tbBaseCost_Change()
    Call UpdateProduct
End Sub

Private Sub tbCostQ1_Change()
    Call UpdateProduct
End Sub

Private Sub tbCostQ2_Change()
    Call UpdateProduct
End Sub

Private Sub tbCOstQ3_Change()
    Call UpdateProduct
End Sub

Private Sub tbQ1_Change()
    Call UpdateProduct
End Sub

Private Sub tbQ2_Change()
    Call UpdateProduct
End Sub

Private Sub tbQ3_Change()
    Call UpdateProduct
End Sub

Private Sub tbRRP_Change()
    Call UpdateProduct
End Sub

Sub PopulateForm()
     
     Dim lo As ListObject
     Set lo = ThisWorkbook.Worksheets("Product").ListObjects("Products")
     If Not lo.DataBodyRange Is Nothing Then
         cbxProduct.List = lo.ListColumns("Name").DataBodyRange.value
     End If
     
         cbxProduct.value = WorkingProduct.Name
     
End Sub

Private Sub UserForm_Activate()
    Call PopulateForm
    cbxProduct.value = WorkingProduct.Name
End Sub

Private Sub UserForm_Initialize()

    Dim lo As ListObject
    
    Call PopulateForm
     
    Dim v As Variant
    v = Application.Evaluate("SORT(UNIQUE(FILTER(Element_Supplier_Junction[Element],Element_Supplier_Junction[Element]<>"""")))")
    cbxElement.List = v
    
        cbxProduct.value = WorkingProduct.Name

End Sub
