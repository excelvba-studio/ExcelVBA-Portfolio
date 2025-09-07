' RegexHelper.bas
Option Explicit

Public Function TrimAll(ByVal s As String) As String
    s = Replace(s, Chr(160), " ")
    s = Application.WorksheetFunction.Trim(s)
    TrimAll = s
End Function

Public Function ExtractDigits(ByVal s As String) As String
    Dim re As Object: Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "\D+"
    re.Global = True
    ExtractDigits = re.Replace(s, "")
End Function
