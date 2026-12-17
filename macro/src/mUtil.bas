Option Explicit

' wire2mbom 表格宏 · 通用工具
' 纯 VBA + Scripting.Dictionary / VBScript.RegExp，无外部进程依赖。

Public Function NewDict() As Object
    Set NewDict = CreateObject("Scripting.Dictionary")
End Function

Public Function CloneDict(ByVal src As Object) As Object
    Dim d As Object, k As Variant
    Set d = NewDict()
    For Each k In src.Keys
        d.Add k, src(k)
    Next k
    Set CloneDict = d
End Function

Public Function CopyDictItems(ByVal src As Object, Optional ByVal skipInternal As Boolean = False) As Object
    Dim d As Object, k As Variant
    Set d = NewDict()
    For Each k In src.Keys
        If Not (skipInternal And Left$(CStr(k), 1) = "_") Then d.Add k, src(k)
    Next k
    Set CopyDictItems = d
End Function

Public Function HasKey(ByVal d As Object, ByVal k As String) As Boolean
    If d Is Nothing Then Exit Function
    HasKey = d.Exists(k)
End Function

Public Function DictCount(ByVal d As Object) As Long
    If d Is Nothing Then Exit Function
    DictCount = d.Count
End Function

' Python 风格的真值：空字符串、空集合、None/Empty/Null 为假。
Public Function Truthy(ByVal v As Variant) As Boolean
    If IsObject(v) Then
        If v Is Nothing Then Exit Function
        If TypeName(v) = "Dictionary" Then
            Truthy = (v.Count > 0)
            Exit Function
        End If
        Truthy = True
        Exit Function
    End If
    If IsArray(v) Then
        Truthy = (UBound(v) >= LBound(v))
        Exit Function
    End If
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    If VarType(v) = vbBoolean Then Truthy = CBool(v): Exit Function
    If VarType(v) = vbString Then Truthy = (Len(v) > 0): Exit Function
    If IsNumeric(v) Then Truthy = (CDbl(v) <> 0#): Exit Function
    Truthy = True
End Function

Public Function IsPySpace(ByVal code As Long) As Boolean
    If code >= 9 And code <= 13 Then IsPySpace = True: Exit Function
    If code = 32 Or code = 133 Or code = 160 Or code = 5760 Or code = 12288 Then IsPySpace = True: Exit Function
    If code >= 8192 And code <= 8202 Then IsPySpace = True: Exit Function
    If code = 8232 Or code = 8233 Or code = 8239 Or code = 8287 Or code = 65279 Then IsPySpace = True
End Function

' 近似 Python str.strip()：去除首尾 ASCII/Unicode 常见空白。
Public Function PyStrip(ByVal s As String) As String
    Dim a As Long, b As Long
    a = 1
    b = Len(s)
    Do While a <= b
        If IsPySpace(AscW(Mid$(s, a, 1))) Then a = a + 1 Else Exit Do
    Loop
    Do While b >= a
        If IsPySpace(AscW(Mid$(s, b, 1))) Then b = b - 1 Else Exit Do
    Loop
    If b >= a Then PyStrip = Mid$(s, a, b - a + 1)
End Function

' 把工作簿单元格值转成与 Python 核心一致的文本。
Public Function CellText(ByVal v As Variant) As String
    Dim t As Long, d As Double
    If IsError(v) Then Exit Function
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    If IsArray(v) Then Exit Function
    If IsObject(v) Then Exit Function
    t = VarType(v)
    If t = vbBoolean Then
        If CBool(v) Then CellText = "是" Else CellText = "否"
        Exit Function
    End If
    If t = vbDate Then
        CellText = Format$(v, "yyyy-mm-dd")
        Exit Function
    End If
    If t = vbDouble Or t = vbSingle Or t = vbCurrency Or t = vbDecimal Then
        d = CDbl(v)
        CellText = SafeNumText(d)
        Exit Function
    End If
    If t = vbLong Or t = vbInteger Or t = vbByte Or t = 20 Then
        CellText = CStr(v)
        Exit Function
    End If
    CellText = PyStrip(CStr(v))
End Function

' Numeric-to-text without Format$: WPS VBA can stall in Format$ numeric branches.
' Integer-valued doubles print without a decimal part; other values use decimal text
' rounded to 10 places like the Python core's "%.10f".rstrip("0").rstrip(".").
Public Function SafeNumText(ByVal d As Double) As String
    Dim s As String, i As Long, neg As Boolean
    Dim a As Double, scaled As Double, ip As Double, frac As Double
    Dim fp As String, ipText As String
    If d <> d Then SafeNumText = "nan": Exit Function
    neg = (d < 0)
    If d = Fix(d) And Abs(d) < 1E+15 Then
        s = CStr(d)
        i = InStr(1, s, ".", vbBinaryCompare)
        If i = 0 Then i = InStr(1, s, ",", vbBinaryCompare)
        If i > 0 Then s = Left$(s, i - 1)
        SafeNumText = s
        Exit Function
    End If
    a = Abs(d)
    If a >= 1E-10 And a < 1E+05 Then
        scaled = Fix(a * 10000000000# + 0.5)
        If scaled = 0 Then SafeNumText = "0": Exit Function
        ip = Fix(scaled / 10000000000#)
        frac = scaled - ip * 10000000000#
        ipText = CStr(ip)
        i = InStr(1, ipText, ".", vbBinaryCompare)
        If i = 0 Then i = InStr(1, ipText, ",", vbBinaryCompare)
        If i > 0 Then ipText = Left$(ipText, i - 1)
        fp = CStr(frac)
        i = InStr(1, fp, ".", vbBinaryCompare)
        If i = 0 Then i = InStr(1, fp, ",", vbBinaryCompare)
        If i > 0 Then fp = Left$(fp, i - 1)
        Do While Len(fp) < 10
            fp = "0" & fp
        Loop
        Do While Len(fp) > 0
            If Right$(fp, 1) = "0" Then fp = Left$(fp, Len(fp) - 1) Else Exit Do
        Loop
        s = ipText
        If Len(fp) > 0 Then s = s & "." & fp
        If neg And s <> "0" Then s = "-" & s
        SafeNumText = s
        Exit Function
    End If
    s = Replace(CStr(d), ",", ".")
    SafeNumText = s
End Function

Public Function NzText(ByVal v As Variant) As String
    On Error Resume Next
    NzText = CellText(v)
End Function

Public Function StrOf(ByVal v As Variant) As String
    If IsNull(v) Or IsEmpty(v) Then Exit Function
    StrOf = CStr(v)
End Function

' 表头归一化：去空白/换行/全角空格。
Public Function NormHeader(ByVal s As Variant) As String
    Dim x As String
    x = CellText(s)
    x = Replace(x, " ", "")
    x = Replace(x, ChrW(12288), "")
    x = Replace(x, vbCr, "")
    x = Replace(x, vbLf, "")
    x = Replace(x, vbTab, "")
    NormHeader = x
End Function

Public Function NormAlias(ByVal s As Variant) As String
    NormAlias = LCase$(NormHeader(s))
End Function

Public Function NewRegex(ByVal pattern As String, Optional ByVal globalFlag As Boolean = True, Optional ByVal ignoreCase As Boolean = False) As Object
    Dim rx As Object
    Set rx = CreateObject("VBScript.RegExp")
    rx.pattern = pattern
    rx.Global = globalFlag
    rx.IgnoreCase = ignoreCase
    Set NewRegex = rx
End Function

Public Function RegexFirstGroup(ByVal text As String, ByVal pattern As String) As String
    Dim rx As Object, ms As Object
    Set rx = NewRegex(pattern, False, False)
    Set ms = rx.Execute(text)
    If ms.Count > 0 Then RegexFirstGroup = ms(0).SubMatches(0)
End Function

Public Function RegexMatch(ByVal text As String, ByVal pattern As String) As Boolean
    Dim rx As Object
    Set rx = NewRegex(pattern, False, False)
    RegexMatch = rx.Test(text)
End Function

Public Function RegexReplace(ByVal text As String, ByVal pattern As String, ByVal replacement As String) As String
    Dim rx As Object
    Set rx = NewRegex(pattern, True, False)
    RegexReplace = rx.Replace(text, replacement)
End Function

' 宽松归一化：去括号单位与常见标点，²→2。
Public Function NormLoose(ByVal s As Variant) As String
    Dim x As String
    x = CellText(s)
    x = Replace(x, ChrW(178), "2")   ' ²
    x = Replace(x, ChrW(179), "3")   ' ³
    x = RegexReplace(x, "[(（\[【][^)）\]】]*[)）\]】]", "")
    x = RegexReplace(x, "[\s\-_.:：,，;；*#`'""/\\]+", "")
    NormLoose = LCase$(x)
End Function

' 拆分双语/换行复合表头，保序去重。
Public Function HeaderSegments(ByVal cell As Variant) As Collection
    Dim raw As String, parts As Collection, seps As Variant, si As Long
    Dim tmp As Variant, i As Long, s As String, seen As Object
    Set parts = New Collection
    Set seen = NewDict()
    raw = PyStrip(CellText(cell))
    If Len(raw) = 0 Then Set HeaderSegments = parts: Exit Function
    parts.Add raw: seen.Add raw, True
    seps = Array("/", "|", vbLf, "\")
    For si = LBound(seps) To UBound(seps)
        If InStr(raw, seps(si)) > 0 Then
            tmp = Split(raw, seps(si))
            For i = LBound(tmp) To UBound(tmp)
                s = PyStrip(CStr(tmp(i)))
                If Len(s) > 0 And Not seen.Exists(s) Then
                    parts.Add s: seen.Add s, True
                End If
            Next i
        End If
    Next si
    Set HeaderSegments = parts
End Function

Public Function ColToArray(ByVal col As Collection) As Variant
    Dim arr() As Variant, i As Long, n As Long
    n = col.Count
    If n = 0 Then
        ColToArray = Array()
        Exit Function
    End If
    ReDim arr(0 To n - 1)
    For i = 0 To n - 1
        arr(i) = col(i + 1)
    Next i
    ColToArray = arr
End Function

Public Function ArrIsEmpty(ByVal arr As Variant) As Boolean
    On Error GoTo EmptyArr
    If Not IsArray(arr) Then ArrIsEmpty = True: Exit Function
    If UBound(arr) < LBound(arr) Then ArrIsEmpty = True
    Exit Function
EmptyArr:
    ArrIsEmpty = True
End Function

Public Function ArrJoin(ByVal arr As Variant, Optional ByVal sep As String = "") As String
    Dim i As Long, s As String
    If ArrIsEmpty(arr) Then ArrJoin = "": Exit Function
    For i = LBound(arr) To UBound(arr)
        If i > LBound(arr) Then s = s & sep
        s = s & CStr(arr(i))
    Next i
    ArrJoin = s
End Function

' 数组的规范字符串，用于字典键/相等性判断。
Public Function ArrKey(ByVal arr As Variant, Optional ByVal sep As String = vbTab) As String
    If ArrIsEmpty(arr) Then Exit Function
    ArrKey = ChrW(30) & ArrJoin(arr, sep)
End Function

Public Function ArrContains(ByVal arr As Variant, ByVal value As Variant) As Boolean
    Dim i As Long
    If ArrIsEmpty(arr) Then Exit Function
    For i = LBound(arr) To UBound(arr)
        If CStr(arr(i)) = CStr(value) Then ArrContains = True: Exit Function
    Next i
End Function

Public Function IsNumType(ByVal v As Variant) As Boolean
    Dim t As Long
    If IsArray(v) Or IsObject(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    t = VarType(v)
    IsNumType = (t = vbDouble Or t = vbSingle Or t = vbLong Or t = vbInteger Or t = vbByte Or t = vbCurrency Or t = vbDecimal Or t = 20)
End Function

' Python 元组比较语义的通用比较器：数值 / 字符串 / 嵌套数组。
Public Function CmpVariant(ByVal a As Variant, ByVal b As Variant) As Long
    Dim i As Long, n As Long, r As Long, la As Long, lb As Long
    If IsArray(a) Or IsArray(b) Then
        If Not IsArray(a) Then CmpVariant = -1: Exit Function
        If Not IsArray(b) Then CmpVariant = 1: Exit Function
        If ArrIsEmpty(a) And ArrIsEmpty(b) Then Exit Function
        If ArrIsEmpty(a) Then CmpVariant = -1: Exit Function
        If ArrIsEmpty(b) Then CmpVariant = 1: Exit Function
        la = UBound(a) - LBound(a) + 1
        lb = UBound(b) - LBound(b) + 1
        n = la
        If lb < n Then n = lb
        For i = 0 To n - 1
            r = CmpVariant(a(LBound(a) + i), b(LBound(b) + i))
            If r <> 0 Then CmpVariant = r: Exit Function
        Next i
        If la < lb Then CmpVariant = -1 Else If la > lb Then CmpVariant = 1
        Exit Function
    End If
    If IsNumType(a) And IsNumType(b) Then
        If CDbl(a) < CDbl(b) Then CmpVariant = -1 Else If CDbl(a) > CDbl(b) Then CmpVariant = 1
        Exit Function
    End If
    If VarType(a) = vbBoolean And VarType(b) = vbBoolean Then
        If CBool(a) < CBool(b) Then CmpVariant = -1 Else If CBool(a) > CBool(b) Then CmpVariant = 1
        Exit Function
    End If
    r = StrComp(CStr(a), CStr(b), vbBinaryCompare)
    If r < 0 Then CmpVariant = -1 Else If r > 0 Then CmpVariant = 1
End Function

' 对 Object 的 Collection 做稳定归并排序，键由 SortKeyFn 计算（函数名）。
Public Function StableSortCol(ByVal col As Collection, ByVal keyName As String) As Collection
    Dim arr() As Variant, keys() As Variant
    Dim tmpArr() As Variant, tmpKeys() As Variant
    Dim n As Long, i As Long, width As Long, left As Long, mid As Long, right As Long
    Dim a As Long, b As Long, k As Long, r As Long
    n = col.Count
    If n <= 1 Then Set StableSortCol = col: Exit Function
    ReDim arr(0 To n - 1): ReDim keys(0 To n - 1)
    For i = 0 To n - 1
        arr(i) = col(i + 1)
        keys(i) = Application.Run(keyName, arr(i))
    Next i
    ReDim tmpArr(0 To n - 1): ReDim tmpKeys(0 To n - 1)
    width = 1
    Do While width < n
        left = 0
        Do While left < n
            mid = left + width
            If mid > n Then mid = n
            right = left + 2 * width
            If right > n Then right = n
            a = left: b = mid: k = left
            Do While a < mid And b < right
                If CmpVariant(keys(a), keys(b)) <= 0 Then
                    tmpArr(k) = arr(a): tmpKeys(k) = keys(a): a = a + 1
                Else
                    tmpArr(k) = arr(b): tmpKeys(k) = keys(b): b = b + 1
                End If
                k = k + 1
            Loop
            Do While a < mid
                tmpArr(k) = arr(a): tmpKeys(k) = keys(a): a = a + 1: k = k + 1
            Loop
            Do While b < right
                tmpArr(k) = arr(b): tmpKeys(k) = keys(b): b = b + 1: k = k + 1
            Loop
            left = left + 2 * width
        Loop
        For i = 0 To n - 1
            arr(i) = tmpArr(i): keys(i) = tmpKeys(i)
        Next i
        width = width * 2
    Loop
    Set col = New Collection
    For i = 0 To n - 1
        col.Add arr(i)
    Next i
    Set StableSortCol = col
End Function

' 字符串数组的简单稳定排序（自然/二进制字典序）。
Public Function SortStringArray(ByVal arr As Variant) As Variant
    Dim tmp() As String, i As Long, j As Long, n As Long, v As String
    n = UBound(arr) - LBound(arr) + 1
    If n <= 0 Then SortStringArray = Array(): Exit Function
    ReDim tmp(0 To n - 1)
    For i = 0 To n - 1
        tmp(i) = CStr(arr(LBound(arr) + i))
    Next i
    For i = 1 To n - 1
        v = tmp(i): j = i - 1
        Do While j >= 0
            If StrComp(tmp(j), v, vbBinaryCompare) <= 0 Then Exit Do
            tmp(j + 1) = tmp(j): j = j - 1
        Loop
        tmp(j + 1) = v
    Next i
    SortStringArray = tmp
End Function

Public Function FormatPathTitle(ByVal p As String) As String
    Dim i As Long, parts As Variant
    parts = Split(Replace(p, "/", "\"), "\")
    If UBound(parts) >= LBound(parts) Then FormatPathTitle = CStr(parts(UBound(parts)))
End Function

Public Function FileNameOnly(ByVal p As String) As String
    FileNameOnly = FormatPathTitle(p)
End Function

Public Function JoinNonEmpty(ByVal items As Variant, ByVal sep As String) As String
    Dim i As Long, s As String
    If Not IsArray(items) Then Exit Function
    For i = LBound(items) To UBound(items)
        If Len(CStr(items(i))) > 0 Then
            If Len(s) > 0 Then s = s & sep
            s = s & CStr(items(i))
        End If
    Next i
    JoinNonEmpty = s
End Function

' Optional diagnostics: set environment variable W2M_TRACE to a log path before launching the host.
Public Sub W2M_Trace(ByVal msg As String)
    Dim p As String, fso As Object, ts As Object
    On Error Resume Next
    p = Environ$("W2M_TRACE")
    If Len(p) = 0 Then Exit Sub
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set ts = fso.OpenTextFile(p, 8, True)
    ts.WriteLine Format$(Now, "hh:nn:ss") & " " & msg
    ts.Close
End Sub
