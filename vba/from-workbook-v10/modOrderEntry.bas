Attribute VB_Name = "modOrderEntry"
Option Explicit

' Tache / Orders register â€” runtime UserForm
' Import this module, then run:  ShowOrderEntry
' Writes one row to sheet "Orders" (created if missing).
' Yellow input columns: A B D E F G H I K L N P Q
' Formula columns are written by the sheet, or filled here if blank.


Private Const SHEET_NAME As String = "Orders"
Private Const FIRST_DATA As Long = 3

