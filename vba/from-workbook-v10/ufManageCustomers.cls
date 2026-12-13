Attribute VB_Name = "ufManageCustomers"
Attribute VB_Base = "0{1EB1116B-5D7E-41EB-AA58-BD613A6B6891}{EE13E358-BEF5-49BB-8BA3-3D49B9A32D06}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Dim NewCustomer As Customer

Private Sub btnAdd_Click()
    frmAddCustomer.Show
    
    With NewCustomer
        .Name = frmAddCustomer.tbCustomerName.value
        .Type = frmAddCustomer.cbxCustomerType.value
    End With
    
    cbxCustomerName.value = WorkingCust.Name
    
    Call fillTermDetails
    
End Sub

Private Sub btnClose_Click()
    Hide
End Sub

Private Sub btnContractManagement_Click()
    
    Entity = IsCustomer
    
    If cbxCustomerName = "" Then
        MsgBox "Please select a customer"
    Else:
        ufContractManagement.Show
    End If
    
End Sub
Sub fillTermDetails()
    n = FillListBoxFiltered(Me.lbContractTerms, "CustContracts", "Customer", _
                        Me.cbxCustomerName.value, "contains", _
                        Array("Term", "P1Name", "P1Amnt", "P2Name", "P2Amnt", "P3Name", "P3Amnt"))
End Sub

Private Sub cbxContractTerm_Change()
    Call fillTermDetails
End Sub

Private Sub btnNewContractualTerm_Click()
    ufAddContractualTerm.Show
End Sub

Private Sub cbxCustomerName_Change()
    WorkingCustomer.Name = cbxCustomerName.value
    Call fillTermDetails
End Sub

Private Sub CommandButton1_Click()
    Hide
End Sub

Private Sub UserForm_Activate()
     Dim lo As ListObject
     Entity = IsCustomer
     Set lo = ThisWorkbook.Worksheets("Customer").ListObjects("Customers")
     If Not lo.DataBodyRange Is Nothing Then
         cbxCustomerName.List = lo.ListColumns("Name").DataBodyRange.value
     End If
    Entity = IsCustomer
End Sub
