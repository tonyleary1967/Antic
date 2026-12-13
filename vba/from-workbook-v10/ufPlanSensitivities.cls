Attribute VB_Name = "ufPlanSensitivities"
Attribute VB_Base = "0{B9847E4F-D428-419D-BA5E-E60D615AC15C}{69FFBEA9-19B5-4AAD-A3AD-8EA05C12723D}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False

Option Explicit

Public currCase As Integer
Dim NewEmployee As Employee

Private Sub CommandButton10_Click()
    ufNewEmployee.Show
    
    If ufNewEmployee.tbEmployeeName <> "" Then
    
         With NewEmployee
             .Name = ufNewEmployee.tbEmployeeName.value
             .StartDate = ufNewEmployee.tbStartDate.value
             .BaseSalary = ufNewEmployee.tbBaseSalary.value
             Call AddRecordToTable("Employees", Array("Position", .Name, .StartDate, .BaseSalary))
             Call AddRecordToTable("Payroll", Array())
        End With
     
    End If
    
End Sub

Private Sub CommandButton14_Click()
    loadScenario (False)
End Sub

Sub loadScenario(byName As Boolean, Optional caseName As Range)
Dim r As Range


If byName Then
    Set r = caseName
Else
    Set r = Selection
End If


If (r.rows.Count < 28) Or (r.Columns.Count <> 1) Then

    Call MsgBox("Parameters not valid", vbOKCancel, "Invalid Paramters")
    
Else:
    Range("_CaseVariant").value = r(1, 1).value
    lbCurrentCase.caption = r(1, 1).value
 End If

End Sub

Private Sub CommandButton15_Click()
    Call loadScenario(True, Range("_Case1"))
    currCase = 1
    LbCaseNo.caption = currCase
End Sub

Private Sub CommandButton16_Click()
    Call loadScenario(True, Range("_Case2"))
    currCase = 2
    LbCaseNo.caption = currCase
End Sub

Private Sub CommandButton17_Click()
    Call loadScenario(True, Range("_Case3"))
    currCase = 3
    LbCaseNo.caption = currCase
End Sub

Private Sub CommandButton18_Click()
    Call loadScenario(True, Range("_Case4"))
    currCase = 4
    LbCaseNo.caption = currCase
End Sub

Private Sub CommandButton2_Click()
    Unload ufPlanSensitivities
End Sub

Private Sub CommandButton5_Click()
    Worksheets("I&E Dashboard").Activate
End Sub

Private Sub CommandButton6_Click()
    Worksheets("Cashflow DashBoard").Activate
End Sub

Private Sub CommandButton7_Click()
   Worksheets("Sales Dashboard").Activate
End Sub

Private Sub CommandButton8_Click()
    
    frmSelectOutputSheets.Show vbModal
    
    
    'Worksheets("I&E Dashboard").Select
    'Worksheets("Cashflow DashBoard").Select
    'Worksheets("Sales Dashboard").Select
    'Worksheets("Model Parameters Dashboard").Select
    'ActiveWorkbook.PrintPreview
    
 '   ThisWorkbook.Sheets(Array("Dashboard Cover", "I&E Dashboard")).Select

'ActiveSheet.ExportAsFixedFormat Type:=xlTypePDF, Filename:= _
 '   "C:\tempo.pdf", Quality:=xlQualityStandard, IncludeDocProperties:=True, _
  '   IgnorePrintAreas:=False, OpenAfterPublish:=True
    
Dim ste As String

    ste = "Front Cover," & "Dashboard Cover," & "I&E Dashboard," & "Cashflow DashBoard," & "Sales Dashboard," & "Sales Dashboard 2027," & "Model Parameters Dashboard"

   Call ExportSheetsToSinglePDF_Mac(ste)
   
End Sub

Private Sub CommandButton9_Click()
   Worksheets("Model Parameters Dashboard").Activate
End Sub

Private Sub sbCDays_Change()
    tbCDays.Text = CStr(sbCDays.value)
    Range("_CreditorDelay").value = sbCDays.value
End Sub

Private Sub sbDDays_Change()
    tbDDays.Text = CStr(sbDDays.value)
    Range("_DebtorDelay").value = sbDDays.value
End Sub

Private Sub sbGMAdjust_Change()
    If sbGMAdjust < 0 Then
        tbGMAdjust.Text = CStr(sbGMAdjust.value) & "%"
    Else:
        tbGMAdjust.Text = "+" & CStr(sbGMAdjust.value) & "%"
    End If
    Range("_GrossMargin").value = (sbGMAdjust.value / 100)
End Sub

Private Sub sbOOCAdjust_Change()
    If sbOOCAdjust < 0 Then
        tbOOCAdjust.Text = CStr(sbOOCAdjust.value) & "%"
    Else:
        tbOOCAdjust.Text = "+" & CStr(sbOOCAdjust.value) & "%"
    End If
    Range("OOC_Adjust").value = (sbOOCAdjust.value / 100)
End Sub

Private Sub sbSPAdjust_Change()
    If sbSPAdjust < 0 Then
        tbSPAdjust.Text = CStr(sbSPAdjust.value) & "%"
    Else:
        tbSPAdjust.Text = "+" & CStr(sbSPAdjust.value) & "%"
    End If
    Range("SP_Adjust").value = (sbSPAdjust.value / 100)
End Sub
Private Sub sbCPAdjust_Change()
    If sbCPAdjust < 0 Then
        tbCPAdjust.Text = CStr(sbCPAdjust.value) & "%"
    Else:
        tbCPAdjust.Text = "+" & CStr(sbCPAdjust.value) & "%"
    End If
    Range("CP_Adjust").value = (sbCPAdjust.value / 100)
End Sub

Public Function FormatPc(dblVal As Double)
    Dim pcTxt As String
    If dblVal < 0 Then
        pcTxt = CStr(Int(dblVal * 100)) & "%"
    Else:
        pcTxt = "+" & CStr(Int(dblVal * 100)) & "%"
    End If
    FormatPc = pcTxt
End Function

Private Sub tbCPAdjust_Exit(ByVal Cancel As MSForms.ReturnBoolean)
   sbCPAdjust.value = tbCPAdjust.value
    Range("CP_Adjust").value = sbCPAdjust.value / 100
End Sub


Private Sub UserForm_Activate()

    Image4.BackColor = RGB(237, 223, 194)
    Image5.BackColor = RGB(255, 205, 216)
   
    'Populate RCF Params
    Dim mth As Integer
    Dim YR As Integer
    Dim i As Integer
    Dim DTP As Date
    
    i = 2026
    mth = i Mod 12
    YR = 2016 + (Int((i - 1) / 12))
    
    LbCaseNo.caption = currCase
    
    'Set Initial Values
  '  tbCDays.value = Range("_CreditorDelay")
   ' tbDDays.value = Range("_DebtorDelay")
   ' tbSPAdjust.value = FormatPc(Range("SP_Adjust"))
 '   tbCPAdjust.value = FormatPc(Range("CP_Adjust"))
  '  tbGMAdjust.value = FormatPc(Range("_GrossMargin"))
   ' tbOOCAdjust.value = FormatPc(Range("OOC_Adjust"))
    'sbCDays.value = Range("_CreditorDelay")
  '  sbDDays.value = Range("_DebtorDelay")
     
End Sub




