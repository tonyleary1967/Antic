Attribute VB_Name = "ufContractManagement"
Attribute VB_Base = "0{01E2BE6B-9BF6-4C7A-9802-D2C780A0E64F}{1CEDDB3D-621A-4F7E-9778-023C2A775367}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Sub SetParams(ByRef params1 As String, params2 As String, params3 As String, hideAll As Boolean)
    
    If params1 <> "" Then
        lbParam1.Visible = True
        lbParam1.caption = params1
        tbParam1.Visible = True
    Else:
        lbParam1.Visible = False
        tbParam1.Visible = False
    End If
    
    If params2 <> "" Then
        lbParam2.Visible = True
        lbParam2.caption = params2
        tbParam2.Visible = True
    Else:
        lbParam2.Visible = False
        tbParam2.Visible = False
    End If
    
    If params3 <> "" Then
        lbParam3.Visible = True
        lbParam3.caption = params3
        tbParam3.Visible = True
    Else:
        lbParam3.Visible = False
        tbParam3.Visible = False
    End If

End Sub

Private Sub btnAddTerm_Click()

   Select Case Entity
    
    Case IsCustomer
    
        Set lo = ThisWorkbook.Worksheets("Customer").ListObjects("CustContracts")
        If lo.DataBodyRange Is Nothing Then Exit Sub
    
        AddRowByName Sheets("Customer").ListObjects("CustContracts"), "Customer", WorkingCustomer.Name, "Term", cbxTerm.value, _
                            "P1Amnt", tbParam1.value, "P2Amnt", tbParam2.value, "P3Amnt", tbParam3.value

        n = FillListBoxFiltered(Me.lbTerms, "CustContracts", "Customer", _
                                WorkingCustomer.Name, "contains", _
                                Array("Term", "P1Name", "P1Amnt", "P2Name", "P2Amnt", "P3Name", "P3Amnt"))
                                
    Case IsSupplier
    
        Set lo = ThisWorkbook.Worksheets("Supplier").ListObjects("Supplier_Contract_Junction")
        If lo.DataBodyRange Is Nothing Then Exit Sub
    
        AddRowByName Sheets("Supplier").ListObjects("Supplier_Contract_Junction"), "Supplier", WorkingSupplier.Name, "Term", cbxTerm.value, _
                            "P1Amnt", tbParam1.value, "P2Amnt", tbParam2.value, "P3Amnt", tbParam3.value

        n = FillListBoxFiltered(Me.lbTerms, "Supplier_Contract_Junction", "Supplier", _
                                WorkingSupplier.Name, "contains", _
                                Array("Term", "P1Name", "P1Amnt", "P2Name", "P2Amnt", "P3Name", "P3Amnt"))
    
    End Select
  
End Sub

Private Sub btnDeleteTerm_Click()
    'Add delete term code here
End Sub

Private Sub btnDone_Click()
    Hide
End Sub

Private Sub cbxTerm_Change()
    
    Dim Term As String, P1Name As String, P2Name As String, P3Name As String
    
    Term = cbxTerm.value
    
    P1Name = TableLookup("CommercialTerms", "Name", Term, "P1Name")
    P2Name = TableLookup("CommercialTerms", "Name", Term, "P2Name")
    P3Name = TableLookup("CommercialTerms", "Name", Term, "P3Name")
    
    Call SetParams(P1Name, P2Name, P3Name, False)
    
End Sub

Private Sub UserForm_Activate()
     Dim lo As ListObject

     Set lo = ThisWorkbook.Worksheets("Commercial Terms").ListObjects("CommercialTerms")
     If Not lo.DataBodyRange Is Nothing Then
        If Entity = IsSupplier Then
            Call FillComboFiltered(cbxTerm, lo, "Name", "ApplieSTo", "Supplier")
        Else
            Call FillComboFiltered(cbxTerm, lo, "Name", "ApplieSTo", "Customer")
        End If
            
     End If
     
     lbCustomer.caption = WorkingCustomer.Name
     
End Sub

Private Sub UserForm_Initialize()
     Dim lo As ListObject

     Set lo = ThisWorkbook.Worksheets("Commercial Terms").ListObjects("CommercialTerms")
     If Not lo.DataBodyRange Is Nothing Then
        If Entity = IsSupplier Then
            Call FillComboFiltered(cbxTerm, lo, "Name", "ApplieSTo", "Supplier")
        Else
            Call FillComboFiltered(cbxTerm, lo, "Name", "ApplieSTo", "Customer")
        End If
            
     End If
     
End Sub
