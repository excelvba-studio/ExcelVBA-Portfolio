' DemoSetup.bas
Option Explicit

Public Sub ShowCleaner()
    On Error Resume Next
    frmCleaner.Show
    If Err.Number <> 0 Then
        MsgBox "Create a UserForm 'frmCleaner' with btnClean (Start Cleaning) and LabelStatus. In btnClean_Click, call: RunDataCleaning_PreserveFormat 2", vbInformation
        Err.Clear
    End If
End Sub

Public Sub GenerateTestData_English()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("RawData")
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Sheets.Add
        ws.Name = "RawData"
    End If
    On Error GoTo 0

    ws.Cells.Clear
    ws.Range("A1").Value = "Raw data sample (header starts on row 2)"
    ws.Range("A2:E2").Value = Array("Customer", "Phone", "Amount", "Date", "Note")
    ws.Range("A3:E3").Value = Array("John", "138 0000 1234", "1000", "2025/9/1", "VIP")
    ws.Range("A4:E4").Value = Array("Mary", "+1 (202)-555-7890", "800.5", "1-Sep-25", "null")
    ws.Range("A5:E5").Value = Array("ClientA", "91234567", "1200USD", "September 2, 2025", "")
    ws.Range("A6:E6").Value = Array("ClientA", "91234567", "1200USD", "2025-09-02", "Duplicate")
    ws.Range("A7:E7").Value = Array("David", "(44) 7777-8888", "500", "Sep/03/2025", "urgent")
    ws.Columns("A:E").AutoFit
    MsgBox "English test data generated in 'RawData' (header on row 2).", vbInformation
End Sub

Public Sub GenerateInstructionsSheet()
    Dim ws As Worksheet
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Sheets("Instructions").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set ws = ThisWorkbook.Sheets.Add
    ws.Name = "Instructions"

    Dim txt As String
    txt = "Project: Excel Data Cleaner" & vbCrLf & vbCrLf & _
          "Description:" & vbCrLf & _
          "This tool automatically cleans and standardizes raw data in Excel." & vbCrLf & _
          "It preserves formatting by copying 'RawData' into 'CleanData' first." & vbCrLf & vbCrLf & _
          "How to Use:" & vbCrLf & _
          "1. Open the sheet 'RawData' and paste your raw data into it (headers on row 2)." & vbCrLf & _
          "2. Go to the sheet 'Instructions'." & vbCrLf & _
          "3. Click the button 'Start Data Cleaning'." & vbCrLf & _
          "4. A small window may appear to show progress." & vbCrLf & _
          "5. When finished, the cleaned data will be available in 'CleanData'." & vbCrLf & vbCrLf & _
          "Features:" & vbCrLf & _
          "- Preserves formatting in the output sheet." & vbCrLf & _
          "- Standardizes headers to: CustomerName, Phone, Amount, Date." & vbCrLf & _
          "- Formats phone numbers (digits only), amounts (two decimals), and dates (YYYY-MM-DD)." & vbCrLf & _
          "- Removes duplicates by CustomerName + Phone + Amount + Date."

    ws.Range("A1").Value = txt
    ws.Range("A1").WrapText = True
    ws.Columns("A:A").ColumnWidth = 110
    ws.Rows("1:40").RowHeight = 20
    ws.Range("A1").Font.Name = "Calibri"
    ws.Range("A1").Font.Size = 11
    ws.Rows("1:40").VerticalAlignment = xlTop

    Dim btn As Object
    Set btn = ws.Buttons.Add(20, 320, 200, 40)
    With btn
        .Caption = "Start Data Cleaning"
        .OnAction = "ShowCleaner"
        .Font.Size = 12
        .Font.Bold = True
    End With

    MsgBox "Instructions sheet and button created.", vbInformation
End Sub
