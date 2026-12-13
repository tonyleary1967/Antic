Attribute VB_Name = "frmOrderEntry"
Attribute VB_Base = "0{5B6EB558-D81E-44BF-A538-52BD8BD52872}{D29F0622-AD78-4FA7-BAED-18FDEC3119F5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

Dim mLoading As Boolean
Dim WorkingOrder As Order
'Dim WorkingCustomer As Customer
Dim ManualDeliveryDate As Boolean
Dim ManualSell As Boolean

Sub UpdateOrder()

    Dim LeadTime As Variant
    
    'Updates Order text box with order details
    With WorkingOrder
       
        'Set Order Date
        If IsDate(txtOrderDate.value) Then .OrderDate = CDate(txtOrderDate.value)
        
        'Set customer
        If (cboCustomer.value <> "") Then .Customer = cboCustomer.value
        
        'Set Product
        If (cboProduct.value <> "") Then .product = cboProduct.value
               
        'Set Delivery date
        If (cbManualDelivery.value = True) Then
        
            If IsDate(txtDeliv.value) Then .DeliveryDate = CDate(txtDeliv.value)
        
        Else: 'Auto Del Date
                
            If .product <> "" Then
                LeadTime = CInt(TableLookup("Products", "Name", .product, "LeadTime"))
                lbLeadTime.caption = CStr(LeadTime)
                txtDeliv.Text = Format(.OrderDate + LeadTime, "dd/mm/yy")
                .DeliveryDate = CDate(txtDeliv.value)
            End If
            
        End If
        
        .RevStatus = cboStatus.value
        
        lblHead.caption = "New Order : " & .RevStatus & "-" & .OrderType
        
        If IsNumeric(txtQty.value) Then
            .Quantity = CLng(txtQty.value)
            .VolumeBracket = 1000
            If .Quantity > 2000 Then .VolumeBracket = 2000
            If .Quantity > 3000 Then .VolumeBracket = 3000
                    
            If .product <> "" Then
                'Get cost for product and qty
               ' .UnitCost = CDbl(TableLookup("Products", "Name", .product, "Cost-" & CStr(.VolumeBracket)))
                .UnitCost = CDbl(TableLookup("Products", "Name", .product, "BaseCost"))
                lbUnitCost = Format(.UnitCost, "£ #,##0.000")
            End If
        End If
        
        If IsNumeric(txtDisc.value) Then .Discount = CDbl(txtDisc.value) / 100
        
        'Set Sell Price
        If (CbManualSell.value = True) Then
        
            If IsNumeric(lbSSP.caption) Then .SellPrice = CDbl(lbSSP.caption) * (1 - .Discount)
            tbSellPrice.value = Format(.SellPrice, "£#,##0.00")
        
        Else: 'Auto price
                
            If .product <> "" Then
                .SellPrice = CDbl(TableLookup("Products", "Name", .product, "SSP"))
                lbSSP.caption = Format(.SellPrice, "£#,##0.00")
                .SellPrice = .SellPrice * (1 - .Discount)
                tbSellPrice.value = Format(.SellPrice, "£#,##0.00")
            End If
            
        End If
                
        If IsDate(.DeliveryDate) Then
            If IsNumeric(tbShipmentOffset.value) Then
                .ShippingDate = .DeliveryDate + CInt(tbShipmentOffset)
                lbShippingDate = .ShippingDate
            End If
        End If
        
        Dim pt As Integer
        
        'Set Licence Rate
        If IsNumeric(tbLicencefee) Then .LicenceRate = CDbl(tbLicencefee)
        
        If .product <> "" Then
            pt = CInt(TableLookup("Products", "Name", .product, "PayTerms"))
            .InvPaymentDate = .DeliveryDate + pt
            lbSupplierPayDate.caption = .InvPaymentDate
        End If
        
        If .Customer <> "" Then
            If IsDate(.ShippingDate) Then
                .SettlementDate = .ShippingDate + CInt(TableLookup("Customers", "Name", .Customer, "Payment Terms"))
                lbSettlementDate.caption = .SettlementDate
            End If
        End If
        
        'Calc Order Summary
        
        Dim prof As Double, marg As Double, CoR As Double
        
        'Order value
        .TotalOrderValue = .Quantity * .SellPrice
        lbTotalOrderValue = Format(.TotalOrderValue, "£ #,##0")
        
        'Term costs
        If .Customer <> "" Then
        
            If cbIncludeReturns Then
                .ReturnsDate = .ShippingDate + CInt(tbReturnsDate.value)
                If IsNumeric(tbReturnsPc) Then .ReturnsPc = CDbl(tbReturnsPc) / 100
                lbLatestReturnsDate.caption = .ReturnsDate
            
                CoR = (.Quantity * (.ReturnsPc)) * .UnitCost
                lbReturnsAmnt.caption = Format(CoR, "£#,##0")
            End If
        
            'Card charges
            If cbIncludeUFee Then
                .FeesUnit = .Quantity * CDbl(tbUnitFee.value)
                lbFees.caption = Format(.FeesUnit, "£#,##0")
                lbTotalFees.caption = Format(.FeesUnit, "£#,##0")
            End If
        
            'Licence fees
            'If .LicenceIsPc Then
                .LicenceAmnt = .Quantity * .SellPrice * .LicenceRate
            'End If
        
        End If
        
        'Order cost - excluding terms
        .TotalCost = .Quantity * .UnitCost
        lbTotalOrderCost = Format(.TotalCost, "£ #,##0")
        
        lbTotalLicence.caption = Format(.LicenceAmnt, "£ #,##0")
        lbLicenceFees.caption = Format(.LicenceAmnt, "£ #,##0")
        
        lbTotalAllCosts.caption = Format(.TotalCost + .FeesUnit + .LicenceAmnt, "£ #,##0")
        
        lbTotalFees_Licence.caption = Format(.TotalCost + .FeesUnit + .LicenceAmnt, "£ #,##0")
        
        'GP Calc
        lbGP.caption = Format(.TotalOrderValue - .TotalCost, "£ #,##0")
        
        If .TotalOrderValue > 0 Then
            .GrossMgn = (.TotalOrderValue - .TotalCost) / .TotalOrderValue
            lbGM.caption = Format(.GrossMgn, "##0.0%")
        End If
        
        prof = .TotalOrderValue - .TotalCost - .FeesUnit - .LicenceAmnt
        If (.TotalOrderValue > 0) Then marg = prof / .TotalOrderValue
        
        lbGPAfterFees.caption = Format(prof, "£ #,##0")
        lbGMAfterFees.caption = Format(marg, "0.0%")
        
        prof = .TotalOrderValue - .TotalCost - CoR
        If (.TotalOrderValue > 0) Then marg = prof / .TotalOrderValue
        lbGPAfterRets.caption = Format(prof, "£ #,##0")
        lbMgnAfterRets.caption = Format(marg, "0.0%")
        
        lbReturnsAmnt.caption = Format(CoR, "£ #,##0")
        
        'Total cost with fees
        lbCostsOverall.caption = Format(.TotalCost, "£ #,##0")
        
        lbValueAfterReturns.caption = Format(.TotalOrderValue - CoR, "£ #,##0")
        
        prof = (.TotalOrderValue - CoR) - .TotalCost - .FeesUnit - .LicenceAmnt
        
        If (.TotalOrderValue > 0) Then marg = prof / .TotalOrderValue
        
        lbGPOverall.caption = Format(prof, "£ #,##0")
        lbGMOverall.caption = Format(marg, "0.0%")
        
    End With

End Sub

Private Sub btnBulkEntry_Click()
    MsgBox "Upload data file"
End Sub

Private Sub btnManageOrder_Click()
    fmManageOrder.Show
End Sub

Private Sub btnViewOrder_Click()
    ufOrderSummary.Show
End Sub

Private Sub cbIncludeLicence_Click()
    If cbIncludeLicence Then
        tbLicencefee.Enabled = True
        lbLicenceFee.Enabled = True
        tbLicencefee.BackStyle = fmBackStyleOpaque
        Call UpdateOrder
        Exit Sub
    End If
    
    tbLicencefee.Enabled = False
    lbLicenceFee.Enabled = False
    tbLicencefee.BackStyle = fmBackStyleTransparent
    Call UpdateOrder
    
End Sub

Private Sub cbIncludeReturns_Click()
    SetReturnsOptions (cbIncludeReturns.value)
    
    If Not WorkingCustomer.hasCommission Then
        If cbIncludeReturns Then
            tbReturnsDate.BackStyle = fmBackStyleOpaque
            tbReturnsPc.BackStyle = fmBackStyleOpaque
        Else
            tbReturnsDate.BackStyle = fmBackStyleTransparent
            tbReturnsPc.BackStyle = fmBackStyleTransparent
        End If
    Else
        tbReturnsDate.BackStyle = fmBackStyleTransparent
        tbReturnsPc.BackStyle = fmBackStyleTransparent
    End If
    
    Call UpdateOrder
End Sub

Sub SetReturnsOptions(switch As Boolean)
    lbRetsDate.Enabled = switch
    tbReturnsDate.Enabled = switch
    lbPcRet.Enabled = switch
    tbReturnsPc.Enabled = switch
    lbPc.Enabled = switch
End Sub

Sub SetUFOpt(switch As Boolean)
    lbUnitFee.Enabled = switch
    tbUnitFee.Enabled = switch
End Sub

Private Sub cbIncludeUFee_Click()
    SetUFOpt (cbIncludeUFee.value)
    
       If Not WorkingCustomer.hasCommission Then
        If cbIncludeUFee Then
            tbUnitFee.BackStyle = fmBackStyleOpaque
        Else
            tbUnitFee.BackStyle = fmBackStyleTransparent
        End If
    Else
        tbUnitFee.BackStyle = fmBackStyleTransparent
    End If
    
    Call UpdateOrder
End Sub

Private Sub cbIsPercentage_Click()
    
    If cbIsPercentage Then
        lbPercentage.Visible = True
        lbPound.Visible = False
        WorkingOrder.LicenceIsPc = True
        Call UpdateOrder
        Exit Sub
    End If
    
    WorkingOrder.LicenceIsPc = False
    lbPercentage.Visible = False
    lbPound.Visible = True
    Call UpdateOrder
    
End Sub

Private Sub cbManualDelivery_Click()
    If cbManualDelivery Then
        txtDeliv.Locked = False
        ManualDeliveryDate = True
        txtDeliv.BackStyle = fmBackStyleOpaque
    Else:
        txtDeliv.Locked = True
        ManualDeliveryDate = False
        txtDeliv.BackStyle = fmBackStyleTransparent
    End If
    Call UpdateOrder
End Sub

Private Sub CbManualSell_Click()

    If CbManualSell Then
       tbSellPrice.Locked = False
       ManualSell = True
       tbSellPrice.BackStyle = fmBackStyleOpaque
    Else
       tbSellPrice.Locked = True
       ManualSell = False
       tbSellPrice.BackStyle = fmBackStyleTransparent
    End If
     
End Sub

Private Sub cboCustomer_Change()
    Dim hasCommission As Boolean
    
    Call UpdateOrder
    
    'WorkingCustomer = WorkingCust
       
    With WorkingCustomer
       
        .Name = cboCustomer.value
        .hasReturns = False
        Erase .Contract
   
        Call SetCustomerFromRecord(WorkingCustomer)
    
        Dim i As Long
        Dim Count As Integer
        Dim n As Long

        On Error Resume Next
            Count = UBound(WorkingCustomer.Contract())
            If Err.Number <> 0 Then i = 0
        On Error GoTo 0
    
        With lbContractTerms
            .Clear
            .ColumnCount = 8
            For i = 1 To Count
                .AddItem WorkingCustomer.Contract(i).Id
                .List(.ListCount - 1, 1) = WorkingCustomer.Contract(i).Term
                .List(.ListCount - 1, 2) = WorkingCustomer.Contract(i).P1Name
                .List(.ListCount - 1, 3) = WorkingCustomer.Contract(i).P1Amnt
                .List(.ListCount - 1, 4) = WorkingCustomer.Contract(i).P2Name
                .List(.ListCount - 1, 5) = WorkingCustomer.Contract(i).P2Amnt
                .List(.ListCount - 1, 6) = WorkingCustomer.Contract(i).P3Name
                .List(.ListCount - 1, 7) = WorkingCustomer.Contract(i).P3Amnt
                
                If InStr(1, WorkingCustomer.Contract(i).Term, "Return", vbTextCompare) > 0 Then
                    tbReturnsDate.value = WorkingCustomer.Contract(i).P2Amnt
                    tbReturnsPc.value = WorkingCustomer.Contract(i).P1Amnt
                End If
                
                If InStr(1, WorkingCustomer.Contract(i).Term, "Unit Fee", vbTextCompare) > 0 Then
                    tbUnitFee.value = WorkingCustomer.Contract(i).P1Amnt
                    WorkingCustomer.hasCommission = True
                End If
                
            Next i
        End With
        
        If .hasReturns Then
            SetReturnsOptions (True)
            lbReturns.ForeColor = vbGreen
            cbIncludeReturns = True
        Else:
            lbReturns.ForeColor = vbGrayText
            cbIncludeReturns = False
            SetReturnsOptions (False)
        End If
        
        If WorkingCustomer.hasCommission Then
            cbIncludeUFee = True
            lbCommission.ForeColor = vbGreen
        Else
            cbIncludeUFee = False
            tbUnitFee.value = "0.00"
            lbCommission.ForeColor = vbGrayText
        End If
        
        SetUFOpt (cbIncludeUFee)
        
    End With
    
    'Fill elements LB and Variable
 '   n = FillListBoxFiltered(Me.lbProductElements, "ProductAssy", "Product",
        '                Me.cbxProduct.value, "contains", _
         '               Array("ProductId", "Element", "Supplier", "LeadTime", "Cost"))
End Sub

Sub SetCustomerFromRecord(Cust As Customer)

Dim lo As ListObject
Dim results() As ContractTerm

    Set lo = ThisWorkbook.Worksheets("Customer").ListObjects("CustContracts")
    If lo.DataBodyRange Is Nothing Then Exit Sub
     
    With Cust
        '.Elements(1).
        
        If GetCustomer(lo, "Customer", Cust.Name, Cust.Contract(), Cust.hasReturns) > 0 Then
        End If
    
    End With

End Sub
Private Sub cboProduct_Change()
    Call UpdateOrder
End Sub

Private Sub cboStatus_Change()
    Call UpdateOrder
End Sub

Private Sub cbSupplier_Change()
    Call UpdateOrder
End Sub

Private Sub cbxFX_Change()
    Call UpdateOrder
End Sub

Private Sub cbxOrderType_Change()
    If mLoading Then Exit Sub
    Select Case cbxOrderType.value
        Case "Monthly"
           ' MsgBox "Monthly"
            ufDates.Show
        Case "Quarterly"
            'MsgBox "Quaerterly"
            ufDates.Show
        Case "Lump-Sum"
            'MsgBox "Lump Sum"
            ufDates.Show
    End Select
      
End Sub

Private Sub cbxTxType_Change()
    If mLoading Then Exit Sub
End Sub

Private Sub CommandButton1_Click()
    Call TestAdd
End Sub

Private Sub tbLicencefee_Change()
    Call UpdateOrder
End Sub

Private Sub tbReturnsDate_Change()
    Call UpdateOrder
End Sub

Private Sub tbRRP_Change()
    Call UpdateOrder
End Sub

Private Sub tbReturnsPc_Change()
    Call UpdateOrder
End Sub

Private Sub tbSellPrice_Change()
    Call UpdateOrder
End Sub

Private Sub tbShipmentOffset_Change()
    Call UpdateOrder
End Sub

Private Sub tbUnitFee_Change()
    Call UpdateOrder
End Sub

Private Sub txtDeliv_Change()
    Call UpdateOrder
End Sub

Private Sub txtDisc_Change()
    If IsNumeric(txtDisc) Then
        If CDbl(txtDisc) > 100 Then txtDisc.value = "100"
        If CDbl(txtDisc) < 0 Then txtDisc.value = "0"
        Call UpdateOrder
    Else
        txtDisc.value = WorkingOrder.Discount * 100
    End If
End Sub

Private Sub txtOrderDate_Change()
    Call UpdateOrder
End Sub

Private Sub txtPrice_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    Call UpdateOrder
End Sub

Private Sub txtQty_Change()
    Call UpdateOrder
End Sub

Private Sub UserForm_Initialize()
    Me.txtOrderDate.value = Format(Date, "dd/mm/yy")
    Me.txtDisc.value = "0"
    Me.tbShipmentOffset.value = "0"
    Me.txtDeliv.value = Format(Now(), "dd/mm/yy")
    Image1.BackColor = RGB(237, 223, 194)
    Image2.BackColor = RGB(255, 205, 216)
    Dim ColHeads(4) As String
    ColHeads(1) = "Month"
    ColHeads(2) = "Qty"
    ColHeads(3) = "Order Value"
    ColHeads(4) = "Cost"
     
     Dim lo As ListObject
     Set lo = ThisWorkbook.Worksheets("Customer").ListObjects("Customers")
     If Not lo.DataBodyRange Is Nothing Then
         cboCustomer.List = lo.ListColumns("Name").DataBodyRange.value
     End If
     
     Set lo = ThisWorkbook.Worksheets("Product").ListObjects("Products")
     If Not lo.DataBodyRange Is Nothing Then
         cboProduct.List = lo.ListColumns("Name").DataBodyRange.value
     End If
     
     Set lo = ThisWorkbook.Worksheets("Orders").ListObjects("TxTypes")
     If Not lo.DataBodyRange Is Nothing Then
         cbxTxType.List = lo.ListColumns("Tx Type").DataBodyRange.value
     End If
     
     Set lo = ThisWorkbook.Worksheets("Orders").ListObjects("OrderTypes")
     If Not lo.DataBodyRange Is Nothing Then
         cbxOrderType.List = lo.ListColumns("OrderType").DataBodyRange.value
     End If
     
          Set lo = ThisWorkbook.Worksheets("Orders").ListObjects("RevStatus")
     If Not lo.DataBodyRange Is Nothing Then
         cboStatus.List = lo.ListColumns("Status").DataBodyRange.value
     End If
     
     mLoading = True
     cbxOrderType.ListIndex = 2
     cbxTxType.ListIndex = 0
     mLoading = False
     
     Set lo = ThisWorkbook.Worksheets("FX").ListObjects("FX")
     If Not lo.DataBodyRange Is Nothing Then
         cbxFX.List = lo.ListColumns("Currency").DataBodyRange.value
     End If
     
End Sub
     
Private Sub btnSave_Click()
    
    Call UpdateOrder
    
    With WorkingOrder
    
   
    
        AddRowByName Sheets("Orders").ListObjects("Orders"), _
                                                                  "Order Date", .OrderDate, _
                                                                  "Type", .OrderType, _
                                                                  "Status", .RevStatus, _
                                                                  "Description", .Description, _
                                                                  "Customer", .Customer, _
                                                                  "Product Ordered", .product, _
                                                                  "Quantity", .Quantity, _
                                                                  "Discount", .Discount, _
                                                                  "Manual Price", .SellPrice, _
                                                                  "Manual Delivery", cbManualDelivery.value, _
                                                                  "Delivery Manual", .DeliveryDate, _
                                                                  "Shipment Offset", .ShipmentOffset, _
                                                                  "Licence Fee", .LicenceRate, _
                                                                  "Licence Unit", .LicenceRate, _
                                                                  "Licence Amount", .LicenceAmnt, _
                                                                  "Fees Unit", .FeesUnit, _
                                                                  "Fees Other", .FeesOther, _
                                                                  "Returns Date", .ReturnsDate, _
                                                                  "Returns Qty", .Returns, _
                                                                  "Currency", .Currency, _
                                                                  "FXRate2GBP", .FXRate

            
'ID
'Order Date  Type    Status  RepCat  OrderMnth   Description Customer    Cust Type   Product Ordered Quantity    Discount
'Manual Price    SP Full SP Disc Order Value Chosen Supplier Delivery Manual Delivery date
'Delivery Mnth   Shipment Offset Shipment Date   Shipment Mnth   Customer Settlement Date
'Customer Settlement Mnth    Rate    Order Cost  Licence Fee Licence Unit    Licence Amount  Fees Unit   Fees Other
'Purchase Inv date   Purchase Invoice Mnth   Purchase Settlement Date
'Purchase Settlement Mnth    Currency    FXRate2GBP  Entry Status
    
   '     AddRowByName Sheets("Orders").ListObjects("OrdersRaw"),
   ',                                                       "Order Date", .OrderDate, "Customer", .Customer, "Product Ordered", .product, _
   ',                                                       "Qty", .Quantity, "Delivery", .DeliveryDate, _
   ',                                                       "Manual Sell", .SellPrice, "Discount", .Discount, _
   ',                                                       "Supplier", .Supplier, "Type", .OrderType, _
   ',                                                       "Status", .RevStatus, "Returns Date", .ReturnsDate, _
   ',                                                       "Fees Unit", .FeesUnit, "Fees Other", .FeesOther
                                                              
    '    Call AddRecordToTable("Orders", Array())
        
        If cbIncludeReturns Then
        
            'Add a second entry in orders using negative quantity and max returns date
            
  '          AddRowByName Sheets("Orders").ListObjects("OrdersRaw"), _
   '                                                       "Order Date", .OrderDate, "Customer", .Customer, "Product Ordered", .product, _
    '                                                      "Qty", .Quantity, "Delivery", .DeliveryDate, _
     '                                                     "Manual Sell", .SellPrice, "Discount", .Discount, _
      '                                                    "Supplier", .Supplier, "Type", "Return", _
       '                                                   "Status", .RevStatus, "Returns Date", .ReturnsDate
        '
          '  Call AddRecordToTable("Orders", Array())
        End If
        
    End With
    
End Sub
'Private Sub btnClear_Click(): Wipe: End Sub
Private Sub btnClose_Click(): Unload Me: End Sub

Public Sub TestAdd()
    AddRowByName Sheets("Orders").ListObjects("Orders"), _
                "Order Date", "01/01/26", _
                "Type", "Sale", _
                "Status", "Blue Sky", _
                "Description", "0000", _
                "Customer", "Customer", _
                "Product Ordered", "Product", _
                "Quantity", "Qty", _
                "Discount", "Discount", _
                "Manual Price", "Manual Sell", _
                "Order Value", "Order Value", _
                "Delivery Manual", "02/02/26", _
                "Shipment Offset", "999", _
                "Rate", "1.26", _
                "Licence Fee", "1.26", _
                "Licence Unit", "1.26", _
                "Licence Amount", "1.26", _
                "Returns Date", "02/02/26", _
                "Returns Qty", "12345", _
                "Fees Unit", "Card", _
                "Fees Other", "FeesOther", _
                "Currency", "GBP", _
                "FXRate2GBP", "0.72", _
                "Entry Status", "Active"
End Sub

Private Function NextID2() As String
    Dim ws As Worksheet, last As Long
    On Error Resume Next: Set ws = ThisWorkbook.Worksheets("Orders"): On Error GoTo 0
    If ws Is Nothing Then NextID2 = "O-001": Exit Function
    last = ws.Cells(ws.rows.Count, 1).End(xlUp).Row
    If last < 3 Then NextID2 = "O-001" Else NextID2 = "O-" & Format(last - 1, "000")
End Function

