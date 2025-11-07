Function FormatSize(size)
    On Error Resume Next
    Dim sizeNum
    sizeNum = CLng(size)
    If Err.Number <> 0 Then
        FormatSize = size & " bytes"
        Exit Function
    End If
    If sizeNum < 1024 Then
        FormatSize = sizeNum & " bytes"
    ElseIf sizeNum < 1048576 Then
        FormatSize = Round(sizeNum / 1024, 2) & " KB"
    ElseIf sizeNum < 1073741824 Then
        FormatSize = Round(sizeNum / 1048576, 2) & " MB"
    Else
        FormatSize = Round(sizeNum / 1073741824, 2) & " GB"
    End If
End Function

' Test cases
WScript.Echo "Testing FormatSize function:"
WScript.Echo "512 bytes = " & FormatSize(512)
WScript.Echo "1024 bytes = " & FormatSize(1024)
WScript.Echo "1048576 bytes = " & FormatSize(1048576)
WScript.Echo "1073741824 bytes = " & FormatSize(1073741824)
WScript.Echo "2147483648 bytes = " & FormatSize(2147483648)

