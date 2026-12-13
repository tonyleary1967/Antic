Attribute VB_Name = "ufOOCEntry"
Attribute VB_Base = "0{506C0883-434F-4208-8214-C1647FF9D1A6}{E44A372E-5298-43F2-A30B-5F9812452511}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False

Dim OOC_Tx As CostTx
Dim i As Integer

Private Sub btnClose_Click()
    Hide
End Sub
Sub EnableDisableControls(state As Boolean)

    tbDescription.Enabled = state
    cbxVendor.Enabled = state
    cbxCostType.Enabled = state
    cbxNC.Enabled = state
    cbxCostType.Enabled = state
    tbQty.Enabled = state
    tbRate.Enabled = state
    tbStartDate.Enabled = state
    tbEndDate.Enabled = state
    tbVATAmnt.Enabled = state
    tbVATRate.Enabled = state

End Sub

Private Sub btnNewTx_Click()
    'Save Tx
    If btnNewTx.caption = "Save Transaction" Then
        EnableDisableControls (False)
        btnNewTx.caption = "New Transaction"
        Call AddCostToTable
    Else
        EnableDisableControls (True)
        btnNewTx.caption = "Save Transaction"
    End If
    
End Sub

Sub AddCostToTable()
   
    Call UpdateTx
    
    With OOC_Tx
        
        'Call AddRecordToTable("OOCRaw", Array(.TxDate, .Supplier, .Description, .NC, .CostType, .StartDate, .EndDate, .UnitCost, .Quantity))
        
        AddRowByName Sheets("OOC").ListObjects("OOCRaw"), "Date", .TxDate, "Category", .Category, "Vendor", .Vendor, _
                                                              "Description", .Description, "NC", .NC, "Cost Type", .CostType, _
                                                              "Start Date", .StartDate, "End Date", .EndDate, "NetCost", .UnitNetCost, _
                                                              "Qty", .Qty, "Vat Amount", .VatAmount, "Vat Rate", .VatRate
                                                              
        Call AddRecordToTable("OOC", Array())
    
    End With
    
End Sub

Sub UpdateTx()

    With OOC_Tx

        'Tx Date
        If IsDate(lbTxDate) Then .TxDate = CDate(lbTxDate)
        
        'Cost Type
        If cbxCostType.value <> "" Then .CostType = cbxCostType.value

        'NC
        If cbxNC <> "" Then .NC = cbxNC.value
        
        'Supplier
        If cbxVendor <> "" Then .Vendor = cbxVendor.value
        
        'Description
        If tbDescription.value <> "" Then .Description = tbDescription.value

        'Start
        If IsDate(tbStartDate.Text) Then .StartDate = Format(CDate(tbStartDate.value), "dd/mm/yyyy")

        'End
        If IsDate(tbEndDate.Text) Then .EndDate = Format(CDate(tbEndDate.value), "dd/mm/yyyy")

        'Rate
        If IsNumeric(tbRate.Text) Then .UnitNetCost = CDbl(tbRate.value)

        'Qty
        If IsNumeric(tbQty.Text) Then .Qty = CDbl(tbQty.value)

        If IsNumeric(tbVATRate.Text) Then .VatRate = CDbl(tbVATRate.value)

        If IsNumeric(tbVATAmnt.Text) Then .VatAmount = CDbl(tbVATAmnt.value)
        
        .Category = cbxTxCategory.value

        'Total
        .TotalNetCost = .UnitNetCost * .Qty
        tbTotal = Format(CStr(.TotalNetCost), "£#,##0.00")

    End With

End Sub

Private Sub btnViewTx_Click()
    ufCostViewer.Show (vbModal)
End Sub

Private Sub cbxCostType_Change()
    Call UpdateTx
End Sub

Private Sub cbxVendor_Change()
    Call UpdateTx
End Sub

Private Sub tbQty_Change()
    Call UpdateTx
End Sub

Private Sub tbRate_Change()
    Call UpdateTx
End Sub

Private Sub UserForm_Initialize()

Dim lo As ListObject

     OOC_Tx.TxDate = Format(Now(), "dd/mm/yy")
     lbTxDate = OOC_Tx.TxDate
     
     EnableDisableControls (False)

     Set lo = ThisWorkbook.Worksheets("CoA").ListObjects("CostTypes")
     If Not lo.DataBodyRange Is Nothing Then
         cbxCostType.List = lo.ListColumns("Cost Type").DataBodyRange.value
     End If
     
     Set lo = ThisWorkbook.Worksheets("CoA").ListObjects("CoA")
     If Not lo.DataBodyRange Is Nothing Then
         cbxNC.List = lo.ListColumns("Cost Item").DataBodyRange.value
     End If
     
     Set lo = ThisWorkbook.Worksheets("Supplier").ListObjects("Suppliers")
     If Not lo.DataBodyRange Is Nothing Then
         cbxVendor.List = lo.ListColumns("Name").DataBodyRange.value
     End If
     
     Set lo = ThisWorkbook.Worksheets("CoA").ListObjects("TxCategory")
     If Not lo.DataBodyRange Is Nothing Then
         cbxTxCategory.List = lo.ListColumns("Category").DataBodyRange.value
     End If
     
End Sub
