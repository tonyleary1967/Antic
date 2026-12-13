Attribute VB_Name = "Outputs"
'Attribute VB_Name = "ExportSheetsToPDF"
Option Explicit

'==========================================================================
' ExportSheetsToSinglePDF
' Saves several worksheets into ONE PDF file with no prompts.
'
' HOW TO USE
'   1. Edit the sheet names in the SHEETS_TO_EXPORT constant below
'      (comma-separated, no spaces around the commas needed).
'   2. Optionally change OUTPUT_FOLDER (leave "" to save next to the workbook).
'   3. Run ExportSheetsToSinglePDF (Alt+F8), or assign it to a button.
'
' Sheets are exported in the order they appear in the workbook,
' not the order listed below.
'==========================================================================

Private Const SHEETS_TO_EXPORT As String = "Summary,Data,Charts"
Private Const OUTPUT_FOLDER As String = ""          ' "" = same folder as workbook
Private Const FILE_PREFIX As String = "Report"      ' PDF name: Report_2026-10-19_0847.pdf
Private Const OPEN_AFTER_EXPORT As Boolean = True  ' True = open the PDF when done
Private Const SHOW_PATH_WHEN_DONE As Boolean = True   ' MsgBox with saved location
Private Const USE_TEMP_COPY_METHOD As Boolean = False ' see note at bottom

Public Sub ExportSheetsToSinglePDF()
    Dim wb As Workbook
    Dim names() As String
    Dim validNames() As String
    Dim i As Long, n As Long
    Dim ws As Worksheet
    Dim pdfPath As String
    Dim folderPath As String
    Dim originalSheet As Object
    Dim prevScreenUpdating As Boolean
    Dim prevDisplayAlerts As Boolean

    Set wb = ThisWorkbook
    Set originalSheet = wb.ActiveSheet

    ' ---- Work out the output folder ----
    folderPath = OUTPUT_FOLDER
    If Len(folderPath) = 0 Then folderPath = wb.Path
    If Len(folderPath) = 0 Then folderPath = Environ$("USERPROFILE") & "\Documents"
    If Right$(folderPath, 1) <> "\" Then folderPath = folderPath & "\"

    If Dir(folderPath, vbDirectory) = "" Then
        MsgBox "Output folder not found:" & vbCrLf & folderPath, vbCritical
        Exit Sub
    End If

    pdfPath = folderPath & FILE_PREFIX & "_" & Format(Now, "yyyy-mm-dd_hhmm") & ".pdf"

    ' ---- Collect the sheets that actually exist and are visible ----
    names = Split(SHEETS_TO_EXPORT, ",")
    ReDim validNames(0 To UBound(names))
    n = 0
    For i = LBound(names) To UBound(names)
        Set ws = Nothing
        On Error Resume Next
        Set ws = wb.Worksheets(Trim$(names(i)))
        On Error GoTo 0
        If Not ws Is Nothing Then
            If ws.Visible = xlSheetVisible Then
                validNames(n) = ws.Name
                n = n + 1
            End If
        End If
    Next i

    If n = 0 Then
        MsgBox "None of the listed sheets were found (or they are hidden).", vbExclamation
        Exit Sub
    End If
    ReDim Preserve validNames(0 To n - 1)

    prevScreenUpdating = Application.ScreenUpdating
    prevDisplayAlerts = Application.DisplayAlerts
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    On Error GoTo CleanFail

    ' ---- Select all target sheets as a group, then export the group ----
    wb.Worksheets(validNames).Select
    ActiveSheet.ExportAsFixedFormat _
        Type:=xlTypePDF, _
        fileName:=pdfPath, _
        Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, _
        OpenAfterPublish:=OPEN_AFTER_EXPORT

    ' ---- Restore the user's original view ----
    originalSheet.Select

    Application.DisplayAlerts = prevDisplayAlerts
    Application.ScreenUpdating = prevScreenUpdating
    Exit Sub

CleanFail:
    Dim errMsg As String
    errMsg = "PDF export failed: " & Err.Description & " (" & Err.Number & ")"
    On Error Resume Next
    originalSheet.Select
    Application.DisplayAlerts = prevDisplayAlerts
    Application.ScreenUpdating = prevScreenUpdating
    MsgBox errMsg, vbCritical
End Sub


'==========================================================================
' Variant: export EVERY visible worksheet in the workbook to one PDF.
'==========================================================================
Public Sub ExportAllVisibleSheetsToSinglePDF()
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim names() As String
    Dim n As Long
    Dim pdfPath As String
    Dim folderPath As String
    Dim originalSheet As Object

    Set wb = ThisWorkbook
    Set originalSheet = wb.ActiveSheet

    folderPath = OUTPUT_FOLDER
    If Len(folderPath) = 0 Then folderPath = wb.Path
    If Len(folderPath) = 0 Then folderPath = Environ$("USERPROFILE") & "\Documents"
    If Right$(folderPath, 1) <> "\" Then folderPath = folderPath & "\"

    pdfPath = folderPath & FILE_PREFIX & "_All_" & Format(Now, "yyyy-mm-dd_hhmm") & ".pdf"

    ReDim names(0 To 6)
    
    names(0) = "Front Cover"
    names(1) = "Dashboard Cover"
    names(2) = "Sales Dashboard"
    names(3) = "I&E Dashboard"
    names(4) = "Cashflow Dashboard"
    names(5) = "Model Parameters Dashboard"
    names(6) = "Sales Dashboard 2027"
    n = 7

    If n = 0 Then Exit Sub
    ReDim Preserve names(0 To n - 1)

    Application.ScreenUpdating = False
    On Error GoTo CleanFail

    wb.Worksheets(names).Select
    ActiveSheet.ExportAsFixedFormat _
        Type:=xlTypePDF, _
        fileName:=pdfPath, _
        Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, _
        OpenAfterPublish:=OPEN_AFTER_EXPORT

    originalSheet.Select
    Application.ScreenUpdating = True
    Exit Sub

CleanFail:
    Dim errMsg As String
    errMsg = "PDF export failed: " & Err.Description
    On Error Resume Next
    originalSheet.Select
    Application.ScreenUpdating = True
    MsgBox errMsg, vbCritical
End Sub


'==========================================================================
' Variant: send the same sheets straight to a printer (no PDF, no prompts).
' Uses the default printer. For "Microsoft Print to PDF" you would still get
' a Save As dialog, so use the export routines above for true silent PDFs.
'==========================================================================
Public Sub PrintSheetsSilently()
    Dim wb As Workbook
    Dim names() As String
    Dim originalSheet As Object
    Dim i As Long

    Set wb = ThisWorkbook
    Set originalSheet = wb.ActiveSheet
    names = Split(SHEETS_TO_EXPORT, ",")
    For i = LBound(names) To UBound(names)
        names(i) = Trim$(names(i))
    Next i

    On Error GoTo CleanFail
    wb.Worksheets(names).PrintOut Copies:=1, Collate:=True
    originalSheet.Select
    Exit Sub

CleanFail:
    MsgBox "Print failed: " & Err.Description, vbCritical
End Sub

'==========================================================================
' ExportSheetsToSinglePDF_Mac
' Saves several worksheets into ONE PDF. Works on Excel for Mac AND Windows.
'
' WHAT'S DIFFERENT FROM THE WINDOWS VERSION
'   - Uses Application.PathSeparator ("/" on Mac, "\" on Windows)
'   - No Environ("USERPROFILE") (doesn't exist on Mac)
'   - No Dir() folder check (unreliable in the Mac sandbox)
'   - Falls back to Excel's own container folder if the chosen folder is
'     blocked by macOS sandboxing
'
' HOW TO USE
'   1. Edit SHEETS_TO_EXPORT below.
'   2. Run ExportSheetsToSinglePDF_Mac (Tools > Macro > Macros, or a button).
'   3. FIRST RUN ON MAC: macOS may show a "Grant File Access" prompt for the
'      output folder. Click Select/Grant once; after that it runs silently.
'==========================================================================

Public Sub ExportSheetsToSinglePDF_Mac(ByVal sheetsToExport As String)
    Dim wb As Workbook
    Dim names() As String
    Dim validNames() As String
    Dim i As Long, n As Long
    Dim ws As Worksheet
    Dim sep As String
    Dim folderPath As String
    Dim fileName As String
    Dim pdfPath As String
    Dim usedPath As String
    Dim originalSheet As Object
    Dim prevScreenUpdating As Boolean

    Set wb = ThisWorkbook
    Set originalSheet = wb.ActiveSheet
    sep = Application.PathSeparator

    ' ---- Collect the sheets that exist and are visible ----
    'names = Split(SHEETS_TO_EXPORT, ",")
    names = Split(sheetsToExport, ",")
    ReDim validNames(0 To UBound(names))
    For i = LBound(names) To UBound(names)
        Set ws = Nothing
        On Error Resume Next
        Set ws = wb.Worksheets(Trim$(names(i)))
        On Error GoTo 0
        If Not ws Is Nothing Then
            If ws.Visible = xlSheetVisible Then
                validNames(n) = ws.Name
                n = n + 1
            End If
        End If
    Next i

    If n = 0 Then
        MsgBox "None of the listed sheets were found (or they are hidden).", vbExclamation
        Exit Sub
    End If
    ReDim Preserve validNames(0 To n - 1)

    ' ---- Output folder ----
    folderPath = OUTPUT_FOLDER
    If Len(folderPath) = 0 Then folderPath = wb.Path
    If Len(folderPath) = 0 Then folderPath = SafeFolder()      ' unsaved workbook
    If Right$(folderPath, 1) <> sep Then folderPath = folderPath & sep

    fileName = FILE_PREFIX & "_" & Format(Now, "yyyy-mm-dd_hhmm") & ".pdf"
    pdfPath = folderPath & fileName

    prevScreenUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False

    ' ---- Try the chosen folder first, then the sandbox-safe folder ----
    If TryExport(wb, validNames, pdfPath) Then
        usedPath = pdfPath
    Else
        pdfPath = SafeFolder() & sep & fileName
        If TryExport(wb, validNames, pdfPath) Then
            usedPath = pdfPath
        End If
    End If

    On Error Resume Next
    originalSheet.Select
    On Error GoTo 0
    Application.ScreenUpdating = prevScreenUpdating

    If Len(usedPath) = 0 Then
        MsgBox "PDF export failed. If macOS asked for file access, choose " & _
               "Select/Grant and run the macro again.", vbCritical
    ElseIf SHOW_PATH_WHEN_DONE Then
        MsgBox "PDF saved to:" & vbCrLf & usedPath, vbInformation
    End If
End Sub


'--------------------------------------------------------------------------
' Attempts one export. Returns True on success, False on any error.
'--------------------------------------------------------------------------
Private Function TryExport(ByVal wb As Workbook, _
                           ByRef sheetNames() As String, _
                           ByVal pdfPath As String) As Boolean
    Dim tmpWb As Workbook

    On Error GoTo Fail

    If USE_TEMP_COPY_METHOD Then
        ' Copy the sheets to a temporary workbook and export that
        wb.Worksheets(sheetNames).Copy
        Set tmpWb = ActiveWorkbook
        tmpWb.ExportAsFixedFormat _
            Type:=xlTypePDF, _
            fileName:=pdfPath, _
            Quality:=xlQualityStandard, _
            IncludeDocProperties:=True, _
            IgnorePrintAreas:=False, _
            OpenAfterPublish:=False
        tmpWb.Close SaveChanges:=False
        Set tmpWb = Nothing
    Else
        ' Group-select the sheets, then export the selection
        wb.Worksheets(sheetNames).Select
        ActiveSheet.ExportAsFixedFormat _
            Type:=xlTypePDF, _
            fileName:=pdfPath, _
            Quality:=xlQualityStandard, _
            IncludeDocProperties:=True, _
            IgnorePrintAreas:=False, _
            OpenAfterPublish:=False
    End If

    TryExport = True
    Exit Function

Fail:
    On Error Resume Next
    If Not tmpWb Is Nothing Then tmpWb.Close SaveChanges:=False
    TryExport = False
End Function


'--------------------------------------------------------------------------
' A folder Excel can always write to without a permission prompt.
'   Mac     : Excel's own container (Environ("HOME") points inside it)
'   Windows : the user's Documents folder
'--------------------------------------------------------------------------
Private Function SafeFolder() As String
    #If Mac Then
        SafeFolder = Environ$("HOME")
    #Else
        SafeFolder = Environ$("USERPROFILE") & "\Documents"
    #End If
End Function


'==========================================================================
' NOTES
'
' * Where is the PDF on a Mac if the fallback was used?
'   ~/Library/Containers/com.microsoft.Excel/Data
'   (In Finder: Go > Go to Folder..., paste the path above.)
'
' * To always save somewhere specific, set OUTPUT_FOLDER, e.g.
'       "/Users/yourname/Documents/Reports"
'   The first run will ask for access to that folder; grant it once.
'
' * If the PDF only contains ONE sheet (the active one) instead of all of
'   them, change USE_TEMP_COPY_METHOD to True. That copies the sheets to a
'   temporary workbook and exports that instead. Caveat: formulas that point
'   at sheets you did NOT include become links back to the original file.
'
' * Printing straight to a physical printer silently is not reliably
'   scriptable on Mac Excel (PrintOut/print dialogs vary by version), so
'   export-to-PDF is the supported route.
'==========================================================================



