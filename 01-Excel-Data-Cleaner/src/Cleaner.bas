' ===========================
' Cleaner.bas  (REPLACEMENT)
' Keep original sheet format
' ===========================
Option Explicit

' Main entry: preserve original formatting by copying RawData first.
' HeaderRow: which row contains column headers (default = 2)
' renameHeaders: whether to replace headers with normalized names
' useFallbackDedup: if RemoveDuplicates fails, fall back to dictionary dedup
Public Sub RunDataCleaning_PreserveFormat( _
        Optional ByVal HeaderRow As Long = 2, _
        Optional ByVal renameHeaders As Boolean = True, _
        Optional ByVal useFallbackDedup As Boolean = True)

    On Error GoTo EH
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    Dim wsSrc As Worksheet, wsDst As Worksheet
    Set wsSrc = SheetByName_("RawData")
    If wsSrc Is Nothing Then
        MsgBox "Sheet 'RawData' not found.", vbExclamation
        GoTo CleanExit
    End If

    ' 1) Delete old CleanData if exists
    DeleteSheetIfExists_ "CleanData"

    ' 2) Copy entire RawData (formats/column widths/shapes all preserved)
    wsSrc.Copy After:=wsSrc
    Set wsDst = ActiveSheet
    On Error Resume Next
    wsDst.Name = "CleanData"
    On Error GoTo 0

    ' 3) Detect real used range from HeaderRow downwards
    Dim lastRow As Long, lastCol As Long
    lastRow = LastUsedRow_(wsDst)
    If lastRow < HeaderRow Then
        MsgBox "No data beneath the specified header row (" & HeaderRow & ").", vbInformation
        GoTo CleanExit
    End If
    lastCol = LastUsedColInRow_(wsDst, HeaderRow)
    If lastCol = 0 Then
        MsgBox "No headers detected on row " & HeaderRow & ".", vbInformation
        GoTo CleanExit
    End If

    Dim rg As Range, arr, rows&, cols&, r&, c&, firstCol&
    Set rg = wsDst.Range(wsDst.Cells(HeaderRow, 1), wsDst.Cells(lastRow, lastCol))
    arr = rg.Value
    rows = UBound(arr, 1)
    cols = UBound(arr, 2)
    firstCol = rg.Column

    ' 4) Normalize headers (text only, keep styles)
    Dim hdr() As String: ReDim hdr(1 To cols)
    For c = 1 To cols
        hdr(c) = NormalizeHeader(CStr(arr(1, c)))
        If renameHeaders Then arr(1, c) = hdr(c)
    Next

    ' 5) Set display formats only for specific columns (do not touch other styles)
    Dim idxPhone&, idxAmt&, idxDate&, sheetCol&
    idxPhone = IndexOfHeader(hdr, "Phone")
    idxAmt = IndexOfHeader(hdr, "Amount")
    idxDate = IndexOfHeader(hdr, "Date")
    If idxPhone > 0 Then
        sheetCol = firstCol + idxPhone - 1
        wsDst.Columns(sheetCol).NumberFormat = "@"
    End If
    If idxAmt > 0 Then
        sheetCol = firstCol + idxAmt - 1
        wsDst.Columns(sheetCol).NumberFormat = "#,##0.00"
    End If
    If idxDate > 0 Then
        sheetCol = firstCol + idxDate - 1
        wsDst.Columns(sheetCol).NumberFormat = "yyyy-mm-dd"
    End If

    ' 6) Clean values by column (change values only; styles untouched)
    Dim v As String, numStr As String, dtStr As String, hasData As Boolean
    For r = 2 To rows
        hasData = False
        For c = 1 To cols
            If LenB(arr(r, c)) <> 0 Then hasData = True: Exit For
        Next
        If Not hasData Then GoTo NextR

        For c = 1 To cols
            v = TrimAll(CStr(arr(r, c)))
            Select Case hdr(c)
                Case "CustomerName"
                    v = NormalizeCustomerName(v)

                Case "Phone"
                    v = NormalizePhone(v)            ' digits only
                    arr(r, c) = v
                    GoTo NextC

                Case "Amount"
                    numStr = RemoveNonNumeric(v)     ' keep 0-9 . -
                    If Len(numStr) > 0 And IsNumeric(numStr) Then
                        arr(r, c) = CDbl(numStr)     ' numeric; display by column format
                        GoTo NextC
                    End If

                Case "Date"
                    dtStr = ParseDateFlexible(v)     ' "yyyy-mm-dd" or original
                    If IsDate(dtStr) Then
                        arr(r, c) = CDate(dtStr)     ' real date value
                        GoTo NextC
                    Else
                        v = dtStr                    ' keep as text if cannot parse
                    End If
            End Select
            arr(r, c) = v
NextC:
        Next c
NextR:
    Next r

    ' 7) Write values back into same range (100% style preservation)
    rg.Value = arr

    ' 8) De-duplicate
    Dim keys As Variant, colsVar As Variant
    keys = Array("CustomerName", "Phone", "Amount", "Date")
    colsVar = BuildDedupColumns(hdr, keys)       ' one-based Variant array of relative column indices

    If Not IsEmpty(colsVar) Then
        On Error Resume Next
        rg.RemoveDuplicates Columns:=colsVar, Header:=xlYes
        If Err.Number <> 0 Then
            ' fallback if RemoveDuplicates errors (e.g., merged cells)
            Err.Clear
            On Error GoTo EH
            If useFallbackDedup Then
                DedupInPlace rg, hdr
            Else
                MsgBox "RemoveDuplicates failed. Consider unmerging cells or enable fallback dedup.", vbExclamation
            End If
        End If
        On Error GoTo EH
    End If

    MsgBox "CleanData created (format preserved).", vbInformation

CleanExit:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Exit Sub
EH:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    MsgBox "RunDataCleaning_PreserveFormat error: " & Err.Number & " - " & Err.Description, vbCritical
End Sub

' ---------------------------
' Helpers (self-contained)
' ---------------------------

Private Function SheetByName_(ByVal nm As String) As Worksheet
    On Error Resume Next
    Set SheetByName_ = ThisWorkbook.Worksheets(nm)
    On Error GoTo 0
End Function

Private Sub DeleteSheetIfExists_(ByVal nm As String)
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Worksheets(nm).Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
End Sub

Private Function LastUsedRow_(ByVal ws As Worksheet) As Long
    On Error Resume Next
    LastUsedRow_ = ws.Cells.Find(What:="*", LookIn:=xlFormulas, _
                     SearchOrder:=xlByRows, SearchDirection:=xlPrevious).Row
    On Error GoTo 0
    If LastUsedRow_ = 0 Then LastUsedRow_ = 1
End Function

Private Function LastUsedColInRow_(ByVal ws As Worksheet, ByVal r As Long) As Long
    On Error Resume Next
    LastUsedColInRow_ = ws.Rows(r).Find(What:="*", LookIn:=xlFormulas, _
                           SearchOrder:=xlByColumns, SearchDirection:=xlPrevious).Column
    On Error GoTo 0
End Function

Private Function IndexOfHeader(ByRef hdr() As String, ByVal name As String) As Long
    Dim i&
    For i = LBound(hdr) To UBound(hdr)
        If StrComp(hdr(i), name, vbTextCompare) = 0 Then IndexOfHeader = i: Exit Function
    Next
End Function

' Build a safe one-based Variant array of relative column indices for RemoveDuplicates
Private Function BuildDedupColumns(ByRef hdr() As String, ByVal keys As Variant) As Variant
    Dim idx As Long, i As Long, k As Long
    Dim buf() As Variant

    For i = LBound(keys) To UBound(keys)
        idx = IndexOfHeader(hdr, CStr(keys(i)))
        If idx > 0 Then
            k = k + 1
            If k = 1 Then
                ReDim buf(1 To 1)
            Else
                ReDim Preserve buf(1 To k)
            End If
            buf(k) = idx
        End If
    Next i

    If k = 0 Then
        BuildDedupColumns = Empty
    Else
        BuildDedupColumns = buf
    End If
End Function

' Fallback dedup (keeps first occurrence) – operates inside rg only
Private Sub DedupInPlace(ByVal rg As Range, ByRef hdr() As String)
    Dim keys As Variant: keys = Array("CustomerName", "Phone", "Amount", "Date")
    Dim map As Object: Set map = CreateObject("Scripting.Dictionary")
    map.CompareMode = 1 ' vbTextCompare

    Dim idxs() As Long, i As Long, k As Long, cKey As Long
    ReDim idxs(1 To 1): k = 0
    For i = LBound(keys) To UBound(keys)
        cKey = IndexOfHeader(hdr, CStr(keys(i)))
        If cKey > 0 Then
            k = k + 1
            If k = 1 Then
                ReDim idxs(1 To 1)
            Else
                ReDim Preserve idxs(1 To k)
            End If
            idxs(k) = cKey
        End If
    Next i
    If k = 0 Then Exit Sub

    Dim r As Long
    For r = rg.Rows.Count To 2 Step -1          ' first row in rg is header
        Dim key As String: key = BuildRowKey_(rg.Rows(r), idxs)
        If map.Exists(key) Then
            rg.Rows(r).Delete                    ' delete within region; preserves styles above
        Else
            map.Add key, True
        End If
    Next r
End Sub

Private Function BuildRowKey_(ByVal oneRow As Range, ByRef idxs() As Long) As String
    Dim s As String, i As Long
    s = ""
    For i = LBound(idxs) To UBound(idxs)
        s = s & "|" & CStr(oneRow.Cells(1, idxs(i)).Value)
    Next
    BuildRowKey_ = s
End Function

' ----- Column-specific cleaners -----

Private Function NormalizeHeader(ByVal s As String) As String
    s = LCase$(TrimAll(s))
    Select Case s
        Case "customer", "client", "name", "customer name"
            NormalizeHeader = "CustomerName"
        Case "phone", "telephone", "mobile", "contact"
            NormalizeHeader = "Phone"
        Case "amount", "price", "value", "cost"
            NormalizeHeader = "Amount"
        Case "date", "time", "created", "order date"
            NormalizeHeader = "Date"
        Case Else
            NormalizeHeader = StrConv(s, vbProperCase)
    End Select
End Function

Private Function NormalizeCustomerName(ByVal s As String) As String
    NormalizeCustomerName = StrConv(s, vbProperCase)
End Function

Private Function NormalizePhone(ByVal s As String) As String
    NormalizePhone = ExtractDigits(s)    ' from RegexHelper.bas
End Function

Private Function RemoveNonNumeric(ByVal s As String) As String
    Dim re As Object: Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "[^\d\.\-]"
    re.Global = True
    RemoveNonNumeric = re.Replace(s, "")
End Function

Private Function ParseDateFlexible(ByVal s As String) As String
    Dim dt As Date

    ' Try native conversion first
    On Error Resume Next
    dt = CDate(s)
    On Error GoTo 0
    If dt > 0 Then
        ParseDateFlexible = Format(dt, "yyyy-mm-dd")
        Exit Function
    End If

    ' Pattern 1: 2-Sept-25 / 2-Sep-2025
    Dim re As Object, m As Object, d As Integer, mm As Integer, yy As Integer
    Set re = CreateObject("VBScript.RegExp")
    re.IgnoreCase = True: re.Global = False
    re.Pattern = "^\s*(\d{1,2})\s*[-/ ]\s*([A-Za-z]+)\s*[-/ ]\s*(\d{2,4})\s*$"
    If re.Test(s) Then
        Set m = re.Execute(s)(0).SubMatches
        d = CInt(m(0)): mm = MonthFromName(CStr(m(1))): yy = YearFix(CStr(m(2)))
        If mm > 0 Then ParseDateFlexible = Format(DateSerial(yy, mm, d), "yyyy-mm-dd"): Exit Function
    End If

    ' Pattern 2: Sep/03/2025 or Sep 03, 25
    re.Pattern = "^\s*([A-Za-z]+)\s*[-/ ]\s*(\d{1,2})(?:\D+)?(\d{2,4})\s*$"
    If re.Test(s) Then
        Set m = re.Execute(s)(0).SubMatches
        mm = MonthFromName(CStr(m(0))): d = CInt(m(1)): yy = YearFix(CStr(m(2)))
        If mm > 0 Then ParseDateFlexible = Format(DateSerial(yy, mm, d), "yyyy-mm-dd"): Exit Function
    End If

    ' Not parsable – return original for manual review
    ParseDateFlexible = s
End Function

Private Function MonthFromName(ByVal s As String) As Integer
    Dim m As String: m = LCase$(Trim$(s))
    If Left$(m, 3) = "jan" Then MonthFromName = 1: Exit Function
    If Left$(m, 3) = "feb" Then MonthFromName = 2: Exit Function
    If Left$(m, 3) = "mar" Then MonthFromName = 3: Exit Function
    If Left$(m, 3) = "apr" Then MonthFromName = 4: Exit Function
    If Left$(m, 3) = "may" Then MonthFromName = 5: Exit Function
    If Left$(m, 3) = "jun" Then MonthFromName = 6: Exit Function
    If Left$(m, 3) = "jul" Then MonthFromName = 7: Exit Function
    If Left$(m, 3) = "aug" Then MonthFromName = 8: Exit Function
    If Left$(m, 3) = "sep" Or Left$(m, 4) = "sept" Then MonthFromName = 9: Exit Function
    If Left$(m, 3) = "oct" Then MonthFromName = 10: Exit Function
    If Left$(m, 3) = "nov" Then MonthFromName = 11: Exit Function
    If Left$(m, 3) = "dec" Then MonthFromName = 12: Exit Function
End Function

Private Function YearFix(ByVal s As String) As Integer
    Dim y As Integer: y = Val(s)
    If y < 100 Then
        If y <= 30 Then YearFix = 2000 + y Else YearFix = 1900 + y
    Else
        YearFix = y
    End If
End Function
