Attribute VB_Name = "frmAddCustomer"
Attribute VB_Base = "0{E0CF4272-4930-469B-A40F-FE7A3E40FA78}{9CBA5E80-D308-4282-ACF9-A79D28AECE5C}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Private Sub CommandButton1_Click()
    Hide
End Sub

Private Sub btnAddCustomer_Click()
    
    WorkingCust.Name = tbCustomerName
    
    AddRowByName Sheets("Customer").ListObjects("Customers"), "Name", tbCustomerName.value, _
                        "Type", cbxCustomerType.value, "Currency", cbxFX.value, _
                        "Payment Terms", tbSettlementTerms.value
    
    'Add base terms
    
        Set lo = ThisWorkbook.Worksheets("Customer").ListObjects("CustContracts")
        If lo.DataBodyRange Is Nothing Then Exit Sub
    
        AddRowByName Sheets("Customer").ListObjects("CustContracts"), "Customer", WorkingCust.Name, "Term", "Payment Terms", _
                            "P1Amnt", tbSettlementTerms.value, "P2Amnt", 0, "P3Amnt", 0
        
        AddRowByName Sheets("Customer").ListObjects("CustContracts"), "Customer", WorkingCust.Name, "Term", "Trading Currency", _
                            "P1Amnt", cbxFX.value, "P2Amnt", 0, "P3Amnt", 0
    Hide
    
End Sub

Private Sub btnCancel_Click()
    Hide
End Sub

Private Sub UserForm_Activate()
     Dim lo As ListObject
     
     Set lo = ThisWorkbook.Worksheets("Customer").ListObjects("CustTypes")
     If Not lo.DataBodyRange Is Nothing Then
         cbxCustomerType.List = lo.ListColumns("Customer Type").DataBodyRange.value
         cbxCustomerType.ListIndex = 0
     End If
     
     Set lo = ThisWorkbook.Worksheets("FX").ListObjects("FX")
     If Not lo.DataBodyRange Is Nothing Then
         cbxFX.List = lo.ListColumns("Currency").DataBodyRange.value
         cbxFX.ListIndex = 0
     End If
     
     tbSettlementTerms = 30
End Sub

Private Sub UserForm_Initialize()

     Dim lo As ListObject
     
     Set lo = ThisWorkbook.Worksheets("Customer").ListObjects("CustTypes")
     If Not lo.DataBodyRange Is Nothing Then
         cbxCustomerType.List = lo.ListColumns("Customer Type").DataBodyRange.value
     End If
     
     Set lo = ThisWorkbook.Worksheets("FX").ListObjects("FX")
     If Not lo.DataBodyRange Is Nothing Then
         cbxFX.List = lo.ListColumns("Currency").DataBodyRange.value
     End If
     
End Sub
