Option Explicit

' Windows native Unicode file picker. WPS cloud dialog is never called.
#If VBA7 Then
Private Type OPENFILENAMEW
    lStructSize As Long
    hwndOwner As LongPtr
    hInstance As LongPtr
    lpstrFilter As LongPtr
    lpstrCustomFilter As LongPtr
    nMaxCustFilter As Long
    nFilterIndex As Long
    lpstrFile As LongPtr
    nMaxFile As Long
    lpstrFileTitle As LongPtr
    nMaxFileTitle As Long
    lpstrInitialDir As LongPtr
    lpstrTitle As LongPtr
    Flags As Long
    nFileOffset As Integer
    nFileExtension As Integer
    lpstrDefExt As LongPtr
    lCustData As LongPtr
    lpfnHook As LongPtr
    lpTemplateName As LongPtr
    pvReserved As LongPtr
    dwReserved As Long
    FlagsEx As Long
End Type
Private Declare PtrSafe Function GetOpenFileNameW Lib "comdlg32.dll" (ByRef lpofn As OPENFILENAMEW) As Long
#Else
Private Type OPENFILENAMEW
    lStructSize As Long
    hwndOwner As Long
    hInstance As Long
    lpstrFilter As Long
    lpstrCustomFilter As Long
    nMaxCustFilter As Long
    nFilterIndex As Long
    lpstrFile As Long
    nMaxFile As Long
    lpstrFileTitle As Long
    nMaxFileTitle As Long
    lpstrInitialDir As Long
    lpstrTitle As Long
    Flags As Long
    nFileOffset As Integer
    nFileExtension As Integer
    lpstrDefExt As Long
    lCustData As Long
    lpfnHook As Long
    lpTemplateName As Long
    pvReserved As Long
    dwReserved As Long
    FlagsEx As Long
End Type
Private Declare Function GetOpenFileNameW Lib "comdlg32.dll" (ByRef lpofn As OPENFILENAMEW) As Long
#End If

Public Function FD_PickExcel(ByVal titleText As String, Optional ByVal initialPath As String = "") As String
    Dim ofn As OPENFILENAMEW
    Dim fileBuf As String, filter As String, result As String
    Dim flags As Long, ok As Long, nulPos As Long
    On Error GoTo Failed
    filter = "Excel 线表/EBOM (*.xlsx;*.xls;*.xlsm)" & vbNullChar & "*.xlsx;*.xls;*.xlsm" & vbNullChar & _
             "所有文件 (*.*)" & vbNullChar & "*.*" & vbNullChar & vbNullChar
    fileBuf = String$(2048, vbNullChar)
    If Len(initialPath) > 0 Then fileBuf = Left$(initialPath, 2047) & Mid$(fileBuf, Len(initialPath) + 1)
    flags = &H1000 Or &H800 Or &H8 Or &H80000 Or &H2
    With ofn
        .lStructSize = LenB(ofn)
        .hwndOwner = 0
        .hInstance = 0
        .lpstrFilter = StrPtr(filter)
        .nFilterIndex = 1
        .lpstrFile = StrPtr(fileBuf)
        .nMaxFile = 2048
        .lpstrInitialDir = 0
        .lpstrTitle = StrPtr(titleText)
        .Flags = flags
    End With
    ok = GetOpenFileNameW(ofn)
    If ok = 0 Then
        FD_PickExcel = ""
        Exit Function
    End If
    nulPos = InStr(1, fileBuf, vbNullChar, vbBinaryCompare)
    If nulPos > 0 Then result = Left$(fileBuf, nulPos - 1) Else result = PyStrip(fileBuf)
    FD_PickExcel = result
    Exit Function
Failed:
    FD_PickExcel = ""
End Function

Public Function FD_DirName(ByVal p As String) As String
    Dim i As Long, ch As String
    For i = Len(p) To 1 Step -1
        ch = Mid$(p, i, 1)
        If ch = "\" Or ch = "/" Then
            FD_DirName = Left$(p, i - 1)
            Exit Function
        End If
    Next i
End Function
