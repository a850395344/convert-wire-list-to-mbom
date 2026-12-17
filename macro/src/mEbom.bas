Option Explicit

' wire2mbom 表格宏 · EBOM 补全
' 纯 VBA 移植 core/ebom.py：
'   EB_Load        读取 EBOM（只读首个工作表 A..W 列）并建立端子/雨塞/工艺映射
'   EB_EnrichRows  按映射就地补全 MBOM 输出行的端子、Jetty 码、处理方式与绝缘方式

Private Const EB_NULL As String = "-"

' ---------------------------------------------------------------- 基础工具
Private Function EB_Fail(ByVal msg As String) As Object
    Dim d As Object
    Set d = NewDict()
    d.Add "ok", False
    d.Add "error", msg
    Set EB_Fail = d
End Function

' 不直接依赖 mUtil.CellText：部分 WPS VBE 不认识 vbLongLong（会报“编译错误: 变量未定义”）。
' 模块内实现等价的安全文本化，不使用 Format$，也不引用 vbLongLong（VarType 20 用数字表示）。
Private Function EB_IsSpaceCode(ByVal code As Long) As Boolean
    If code >= 9 And code <= 13 Then EB_IsSpaceCode = True: Exit Function
    If code = 32 Or code = 133 Or code = 160 Or code = 5760 Or code = 12288 Then EB_IsSpaceCode = True: Exit Function
    If code >= 8192 And code <= 8202 Then EB_IsSpaceCode = True: Exit Function
    If code = 8232 Or code = 8233 Or code = 8239 Or code = 8287 Or code = 65279 Then EB_IsSpaceCode = True
End Function

' 近似 Python str.strip()：去首尾 ASCII/Unicode 常见空白。
Private Function EB_Strip(ByVal s As String) As String
    Dim a As Long, b As Long, code As Long
    a = 1
    b = Len(s)
    Do While a <= b
        code = AscW(Mid$(s, a, 1))
        If code < 0 Then code = code + 65536
        If EB_IsSpaceCode(code) Then a = a + 1 Else Exit Do
    Loop
    Do While b >= a
        code = AscW(Mid$(s, b, 1))
        If code < 0 Then code = code + 65536
        If EB_IsSpaceCode(code) Then b = b - 1 Else Exit Do
    Loop
    If b >= a Then EB_Strip = Mid$(s, a, b - a + 1)
End Function

' 安全的单元格值转文本（与 mUtil.CellText 约定同口径，不依赖 mUtil）。
Private Function EB_SafeText(ByVal v As Variant) As String
    Dim t As Long, d As Double, s As String
    If IsError(v) Then Exit Function
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    If IsArray(v) Then Exit Function
    If IsObject(v) Then Exit Function
    t = VarType(v)
    If t = vbBoolean Then
        If CBool(v) Then EB_SafeText = "是" Else EB_SafeText = "否"
        Exit Function
    End If
    If t = vbDate Then
        EB_SafeText = CStr(Year(v)) & "-" & Right$("0" & CStr(Month(v)), 2) & "-" & Right$("0" & CStr(Day(v)), 2)
        Exit Function
    End If
    If t = vbDouble Or t = vbSingle Or t = vbCurrency Or t = vbDecimal Then
        d = CDbl(v)
        If d = Fix(d) And Abs(d) < 1E+15 Then
            s = CStr(d)
            If InStr(1, s, ".", vbBinaryCompare) > 0 Then s = Left$(s, InStr(1, s, ".", vbBinaryCompare) - 1)
            EB_SafeText = s
        Else
            EB_SafeText = CStr(d)
        End If
        Exit Function
    End If
    If t = vbLong Or t = vbInteger Or t = vbByte Or t = 20 Then
        EB_SafeText = CStr(v)
        Exit Function
    End If
    EB_SafeText = EB_Strip(CStr(v))
End Function

' Python _text：str(value).strip()（None/空为 ""），数值 0 也是 "0"。
Private Function EB_CellText(ByVal v As Variant) As String
    On Error Resume Next
    EB_CellText = EB_SafeText(v)
End Function

' 按需读取字典字段（missing 等同 Python 的 None/空）。
Private Function EB_ValOf(ByVal d As Object, ByVal k As String) As Variant
    If d Is Nothing Then
        EB_ValOf = Empty
    ElseIf d.Exists(k) Then
        EB_ValOf = d(k)
    Else
        EB_ValOf = Empty
    End If
End Function

' Python dict.get(k) 的原始值；缺失为 Null。
Private Function EB_RawOf(ByVal d As Object, ByVal k As String) As Variant
    If d Is Nothing Then
        EB_RawOf = Null
    ElseIf d.Exists(k) Then
        EB_RawOf = d(k)
    Else
        EB_RawOf = Null
    End If
End Function

' Python _text(value): str(value).strip()（空值为 ""）。
Private Function EB_TextOf(ByVal d As Object, ByVal k As String) As String
    EB_TextOf = EB_CellText(EB_ValOf(d, k))
End Function

' Python _norm(value): _text(value).upper().replace(" ","").replace("\u3000","")
Private Function EB_NormVal(ByVal v As Variant) As String
    Dim s As String
    s = EB_CellText(v)
    EB_NormVal = Replace(Replace(UCase$(s), " ", ""), ChrW(&H3000), "")
End Function

' 字典字段的归一化值。
Private Function EB_NormOf(ByVal d As Object, ByVal k As String) As String
    EB_NormOf = EB_NormVal(EB_ValOf(d, k))
End Function

' Python 的 `item[key] or NULL`：空、None、0 为 "-"，非空字符串（含 "0"）保留。
Private Function EB_FieldOrNull(ByVal d As Object, ByVal k As String) As String
    Dim v As Variant
    If d Is Nothing Then EB_FieldOrNull = EB_NULL: Exit Function
    If Not d.Exists(k) Then EB_FieldOrNull = EB_NULL: Exit Function
    v = d(k)
    If Truthy(v) Then
        If IsObject(v) Then
            EB_FieldOrNull = EB_NULL
        Else
            EB_FieldOrNull = CStr(v)
        End If
    Else
        EB_FieldOrNull = EB_NULL
    End If
End Function

' 复合键 (draw, code) 的无碰撞字符串编码：<len(draw)>:<draw><code>
Private Function EB_PairKey(ByVal draw As String, ByVal code As String) As String
    EB_PairKey = CStr(Len(draw)) & ":" & draw & code
End Function

' 从复合键取回 code 部分。
Private Function EB_PairCode(ByVal key As String) As String
    Dim p As Long, n As Long
    p = InStr(1, key, ":", vbBinaryCompare)
    If p < 2 Then Exit Function
    n = CLng(Val(Mid$(key, 1, p - 1)))
    If n < 0 Then Exit Function
    EB_PairCode = Mid$(key, p + 1 + n)
End Function

' 取 maps 里的子字典（缺失返回 Nothing）。
Private Function EB_MapPart(ByVal maps As Object, ByVal k As String) As Object
    If maps Is Nothing Then Exit Function
    If Not maps.Exists(k) Then Exit Function
    If IsObject(maps(k)) Then
        If TypeName(maps(k)) = "Dictionary" Then Set EB_MapPart = maps(k)
    End If
End Function

' 取规则子字典。
Private Function EB_RuleSection(ByVal rulesObj As Object, ByVal k As String) As Object
    If rulesObj Is Nothing Then Exit Function
    If Not rulesObj.Exists(k) Then Exit Function
    If IsObject(rulesObj(k)) Then
        If TypeName(rulesObj(k)) = "Dictionary" Then Set EB_RuleSection = rulesObj(k)
    End If
End Function

' rules["weld"]["bridge_separator"]，缺失/空时默认 "&"。
Private Function EB_Separator(ByVal rulesObj As Object) As String
    Dim w As Object, s As String
    Set w = EB_RuleSection(rulesObj, "weld")
    If Not w Is Nothing Then
        If w.Exists("bridge_separator") Then
            If Not IsNull(w("bridge_separator")) And Not IsEmpty(w("bridge_separator")) Then
                s = CStr(w("bridge_separator"))
            End If
        End If
    End If
    If Len(s) = 0 Then s = "&"
    EB_Separator = s
End Function

' rules["weld"]["direction_values"]，默认 ["R","L"]；返回大写集合。
Private Function EB_DirectionSet(ByVal rulesObj As Object) As Object
    Dim d As Object, w As Object, dirs As Variant, v As Variant, s As String
    Set d = NewDict()
    Set w = EB_RuleSection(rulesObj, "weld")
    If Not w Is Nothing Then
        If w.Exists("direction_values") Then dirs = w("direction_values")
    End If
    If IsArray(dirs) Then
        If Not ArrIsEmpty(dirs) Then
            For Each v In dirs
                s = UCase$(CStr(v))
                If Not d.Exists(s) Then d.Add s, True
            Next v
            Set EB_DirectionSet = d
            Exit Function
        End If
    End If
    d.Add "R", True
    d.Add "L", True
    Set EB_DirectionSet = d
End Function

' rules.is_rl：孔位去首尾空白后大写，在 direction_values 内。
Private Function EB_IsRl(ByVal v As Variant, ByVal dirs As Object) As Boolean
    Dim s As String
    If Not Truthy(v) Then Exit Function
    s = UCase$(EB_CellText(v))
    If dirs Is Nothing Then Exit Function
    EB_IsRl = dirs.Exists(s)
End Function

' _is_point_end：孔位 R/L，或护套归一化后以 GB/BDS 开头。
Private Function EB_IsPointEnd(ByVal row As Object, ByVal side As String, ByVal dirs As Object) As Boolean
    Dim point As String
    If EB_IsRl(EB_ValOf(row, "孔位" & side), dirs) Then
        EB_IsPointEnd = True
        Exit Function
    End If
    point = EB_NormVal(EB_ValOf(row, "护套" & side))
    If Len(point) > 0 Then
        If Left$(point, 2) = "GB" Or Left$(point, 3) = "BDS" Then EB_IsPointEnd = True
    End If
End Function

' _is_press_point：非搭铁压接点（孔位 R/L 或 BDS 压接钉；不再写死只认 BDS 前缀）。
' SP/SC/SPAU 等只要该端为压接点即属于压接端；GB 开头的搭铁点不填处理方式。
Private Function EB_IsPressPoint(ByVal row As Object, ByVal side As String, Optional ByVal dirs As Object = Nothing) As Boolean
    Dim point As String, d As Object
    point = EB_NormVal(EB_ValOf(row, "护套" & side))
    If Len(point) = 0 Or point = EB_NULL Or Left$(point, 2) = "GB" Then Exit Function
    If dirs Is Nothing Then
        Set d = EB_DirectionSet(Nothing)
    Else
        Set d = dirs
    End If
    If EB_IsPointEnd(row, side, d) Then EB_IsPressPoint = True
End Function

' _is_press_point_code：焊点代号拆出的单个点位是否为可补处理方式的非搭铁压接点。
Private Function EB_IsPressPointCode(ByVal pt As String) As Boolean
    Dim p As String
    p = EB_NormVal(pt)
    If Len(p) = 0 Or p = EB_NULL Or Left$(p, 2) = "GB" Then Exit Function
    EB_IsPressPointCode = True
End Function

' 单焊点/非过桥线的工艺：点端端子、点端工艺、雨塞都在此处补全。
Private Function EB_StatsNew() As Object
    Dim stats As Object
    Set stats = NewDict()
    stats.Add "客户号已填", 0&
    stats.Add "客户号Jetty已填", 0&
    stats.Add "客户号Jetty缺失", 0&
    stats.Add "压接端端子已填", 0&
    stats.Add "压接端端子缺失", 0&
    stats.Add "连接器端子Jetty已填", 0&
    stats.Add "连接器端子Jetty缺失", 0&
    stats.Add "雨塞Jetty已填", 0&
    stats.Add "雨塞Jetty缺失", 0&
    stats.Add "处理方式已填", 0&
    stats.Add "处理方式缺失", 0&
    stats.Add "绝缘方式已填", 0&
    stats.Add "绝缘方式缺失", 0&
    stats.Add "工艺冲突", New Collection
    stats.Add "缺失端子点", NewDict()
    stats.Add "缺失连接器端子", New Collection
    stats.Add "缺失雨塞", New Collection
    Set EB_StatsNew = stats
End Function

' 缺失端子点：键 = _text(护套原文)，值 = {源表行 -> True}。
Private Function EB_AddMissingPoint(ByVal stats As Object, ByVal rawPoint As String, ByVal src As Variant)
    Dim outer As Object, inner As Object, k As Variant
    Set outer = stats("缺失端子点")
    If Not outer.Exists(rawPoint) Then
        Set inner = NewDict()
        outer.Add rawPoint, inner
    Else
        Set inner = outer(rawPoint)
    End If
    If IsObject(src) Or IsArray(src) Then
        k = CStr(src)
    Else
        k = src
    End If
    If IsEmpty(k) Or IsNull(k) Then k = ""
    If Not inner.Exists(k) Then inner.Add k, True
End Function

' _bridge_weld_points：多焊点返回按焊点代号顺序的点位列表；单焊点/非过桥返回空集合。
Private Function EB_BridgeWeldPoints(ByVal row As Object, ByVal sep As String) As Collection
    Dim out As Collection, weldRaw As String, parts As Variant, i As Long, p As String
    Set out = New Collection
    weldRaw = EB_TextOf(row, "焊点代号")
    If Len(weldRaw) > 0 And weldRaw <> EB_NULL Then
        If InStr(1, weldRaw, sep, vbBinaryCompare) > 0 Then
            parts = Split(weldRaw, sep)
            For i = LBound(parts) To UBound(parts)
                p = EB_NormVal(parts(i))
                If Len(p) > 0 Then out.Add p
            Next i
            If out.Count > 1 Then
                Set EB_BridgeWeldPoints = out
                Exit Function
            End If
        End If
    End If
    Set out = New Collection
    If EB_IsPressPoint(row, "1") And EB_IsPressPoint(row, "2") Then
        out.Add EB_NormVal(EB_ValOf(row, "护套1"))
        out.Add EB_NormVal(EB_ValOf(row, "护套2"))
    End If
    Set EB_BridgeWeldPoints = out
End Function

' 过桥线焊点里是否有任何非搭铁的压接点（BDS/SP/SC/SPAU…均可）。
Private Function EB_AnyPressPoint(ByVal pts As Collection) As Boolean
    Dim i As Long, p As String
    For i = 1 To pts.Count
        p = CStr(pts(i))
        If EB_IsPressPointCode(p) Then
            EB_AnyPressPoint = True
            Exit Function
        End If
    Next i
End Function

' _unique_terminal：按 terminal_by_pair 的插入顺序，找所有第二键 == norm(term) 的记录。
' 归一化 (spn, jetty) 唯一时取首条，否则无结果。
Private Function EB_UniqueTerminal(ByVal maps As Object, ByVal term As String) As Object
    Dim pairMap As Object, k As Variant, rec As Object, want As String
    Dim uniq As Object, sig As String, a As String, b As String, firstRec As Object, hasFirst As Boolean
    If Len(term) = 0 Then Exit Function
    Set pairMap = EB_MapPart(maps, "terminal_by_pair")
    If pairMap Is Nothing Then Exit Function
    want = EB_NormVal(term)
    Set uniq = NewDict()
    For Each k In pairMap.Keys
        If EB_PairCode(CStr(k)) = want Then
            If IsObject(pairMap(k)) Then
                If TypeName(pairMap(k)) = "Dictionary" Then
                    Set rec = pairMap(k)
                    If Not hasFirst Then
                        Set firstRec = rec
                        hasFirst = True
                    End If
                    a = EB_NormOf(rec, "spn")
                    b = EB_NormOf(rec, "jetty")
                    sig = CStr(Len(a)) & ":" & a & b
                    If Not uniq.Exists(sig) Then
                        uniq.Add sig, True
                        If uniq.Count > 1 Then Exit Function
                    End If
                End If
            End If
        End If
    Next k
    If hasFirst And uniq.Count = 1 Then Set EB_UniqueTerminal = firstRec
End Function

Private Function EB_Cancelled(ByVal src As String) As Object
    Dim d As Object
    Set d = NewDict()
    d.Add "ok", False
    d.Add "cancelled", True
    d.Add "source", src
    d.Add "error", "已取消选择 EBOM 工作表。"
    Set EB_Cancelled = d
End Function

Private Function EB_IsAsciiDigits(ByVal s As String) As Boolean
    Dim i As Long, ch As Integer
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        ch = AscW(Mid$(s, i, 1))
        If ch < 48 Or ch > 57 Then Exit Function
    Next i
    EB_IsAsciiDigits = True
End Function

' 检测单元格值是否为 A 型配置矩阵的选用信号（X / √ / ✓ / Y / 是 / ● / 正数字）。
Private Function EB_SignalValue(ByVal v As Variant) As Boolean
    Dim t As Long, s As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Or IsArray(v) Or IsObject(v) Then Exit Function
    t = VarType(v)
    If t = vbBoolean Then Exit Function
    If t = vbDouble Or t = vbSingle Or t = vbCurrency Or t = vbDecimal _
       Or t = vbLong Or t = vbInteger Or t = vbByte Or t = 20 Then
        EB_SignalValue = (CDbl(v) > 0#)
        Exit Function
    End If
    s = UCase$(EB_SafeText(v))
    If s = "X" Or s = ChrW(&H221A) Or s = ChrW(&H2713) Or s = "Y" Or s = "是" Or s = ChrW(&H25CF) Then
        EB_SignalValue = True
    End If
End Function

Private Function EB_IsWirePart(ByVal part As String) As Boolean
    Dim u As String
    u = UCase$(EB_Strip(part))
    Select Case u
        Case "电线", "导线", "WIRE", "屏蔽线", "SHIELD WIRE", "双绞线", "铝线", "总成", "ZC"
            EB_IsWirePart = True
    End Select
End Function

Private Function EB_SplitCircuits(ByVal raw As String) As Collection
    Dim s As String, parts As Variant, i As Long, tok As String, out As Collection
    Set out = New Collection
    s = EB_Strip(raw)
    If Len(s) = 0 Then
        Set EB_SplitCircuits = out
        Exit Function
    End If
    s = Replace(s, ",", "/")
    s = Replace(s, "，", "/")
    s = Replace(s, "、", "/")
    s = Replace(s, ";", "/")
    s = Replace(s, "；", "/")
    parts = Split(s, "/")
    For i = LBound(parts) To UBound(parts)
        tok = EB_Strip(CStr(parts(i)))
        If Len(tok) > 0 Then out.Add tok
    Next i
    Set EB_SplitCircuits = out
End Function

Private Function EB_PromptSheet(ByVal wb As Object, ByVal fileName As String, ByRef cancelled As Boolean) As Long
    Dim nSheets As Long, i As Long, recIdx As Long
    Dim names() As String, nm As String, nmU As String
    Dim msg As String, ans As String, idx As Long, oldScr As Boolean
    cancelled = False
    nSheets = CLng(wb.Worksheets.Count)
    ReDim names(0 To nSheets - 1)
    recIdx = 0
    For i = 0 To nSheets - 1
        nm = CStr(wb.Worksheets(i + 1).Name)
        names(i) = nm
        nmU = UCase$(nm)
        If recIdx = 0 Then
            If InStr(1, nmU, "EBOM", vbBinaryCompare) > 0 Or InStr(1, nmU, "汇总", vbBinaryCompare) > 0 Or InStr(1, nmU, "总表", vbBinaryCompare) > 0 Then
                recIdx = i
            End If
        End If
    Next i

    msg = "检测到该 EBOM 工作簿共有 " & CStr(nSheets) & " 个工作表，请输入要导入的工作表序号（或完整表名）：" & vbLf & vbLf
    For i = 0 To nSheets - 1
        msg = msg & CStr(i + 1) & ". " & names(i)
        If i = recIdx Then msg = msg & "  [推荐]"
        msg = msg & vbLf
    Next i
    msg = msg & vbLf & "提示：直接确定使用默认推荐序号，点击“取消”中止导入。"
    oldScr = Application.ScreenUpdating
    Application.ScreenUpdating = True
    Do
        ans = InputBox(msg, "选择 EBOM 工作表", CStr(recIdx + 1))
        If StrPtr(ans) = 0 Then
            cancelled = True
            Application.ScreenUpdating = oldScr
            Exit Function
        End If
        ans = EB_Strip(ans)
        If Len(ans) = 0 Then
            cancelled = True
            Application.ScreenUpdating = oldScr
            Exit Function
        End If
        If EB_IsAsciiDigits(ans) Then
            idx = CLng(Val(ans))
            If idx >= 1 And idx <= nSheets Then
                Application.ScreenUpdating = oldScr
                EB_PromptSheet = idx
                Exit Function
            End If
        End If
        For i = 0 To nSheets - 1
            If StrComp(names(i), ans, vbTextCompare) = 0 Then
                Application.ScreenUpdating = oldScr
                EB_PromptSheet = i + 1
                Exit Function
            End If
        Next i
        MsgBox "未找到序号或名称为“" & ans & "”的工作表，请输入 1~" & CStr(nSheets) & " 之间的序号或准确表名。", vbExclamation, "选择 EBOM 工作表"
    Loop
End Function

' ================================================================ EB_Load
' 读取 EBOM 工作簿；支持多工作表手动选择及 A 型（横向配置矩阵）/ B 型（纵向模块堆叠）双格式。
' 成功：{ok:True, cancelled:False, sheetName, formatType, rows, terminal_by_point, terminal_by_pair,
'       seal_by_pair, process_by_point, wire_by_circuit, wire_by_spn, wire_by_mc, source, error:""}
' 失败：{ok:False, error:"中文错误..."}，不抛异常、不弹 MsgBox。
Public Function EB_Load(ByVal pathText As String, Optional ByVal sheetNameArg As String = "", Optional ByVal allowPrompt As Boolean = False) As Object
    Dim fso As Object, wb As Object, ws As Object
    Dim stage As String, fileName As String
    Dim res As Object
    Dim lastRow As Long, lastCol As Long, hdrRows As Long, hdrRowIdx As Long, r As Long, c As Long
    Dim hdrVals As Variant, vals As Variant
    Dim header() As String, t() As String
    Dim headerFound As Boolean, hasPart As Boolean, hasDraw As Boolean
    Dim s As String, nonempty As Boolean
    Dim c_part As Long, c_draw As Long, c_jetty As Long, c_spn As Long, c_supplier As Long
    Dim c_cust As Long, c_spec As Long, c_cfg As Long
    Dim terminal_by_point As Object, terminal_by_pair As Object, seal_by_pair As Object, process_by_point As Object
    Dim wire_by_circuit As Object, wire_by_spn As Object, wire_by_mc As Object
    Dim draw As String, drawRaw As String, part As String, partU As String
    Dim jetty As String, spn As String, supplier As String, cust As String, spec As String, custVal As String
    Dim rec As Object, p As Object, wrec As Object
    Dim fmtA As Boolean, tok As Variant, toks As Collection, kn As String, sn As String, mn As String
    Dim wsIdx As Long, cancelled As Boolean, matchedWs As Object
    Dim eDesc As String
    Dim oldAlerts As Boolean

    stage = "init"
    Set res = Nothing
    oldAlerts = True
    On Error GoTo EH
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(pathText) Then
        Set EB_Load = EB_Fail("EBOM 文件不存在：" & pathText)
        Exit Function
    End If
    fileName = CStr(fso.GetFileName(pathText))
    If LCase$(CStr(fso.GetExtensionName(pathText))) = "xls" Then
        Set EB_Load = EB_Fail("EBOM 请另存为 .xlsx 后再上传。")
        Exit Function
    End If

    ' 后台静默读取：临时关闭宿主提示，结束/异常时恢复原值。
    On Error Resume Next
    oldAlerts = CBool(Application.DisplayAlerts)
    Application.DisplayAlerts = False
    On Error GoTo EH
    stage = "open"
    Set wb = Application.Workbooks.Open(pathText, 0, True)
    stage = "read"
    If Not EB_IsOoxmlWorkbook(wb) Then
        Set res = EB_Fail("EBOM 打开失败：" & fileName & vbLf & "文件不是有效的 .xlsx/.xlsm 工作簿。")
        GoTo Done
    End If

    Set ws = Nothing
    If Len(sheetNameArg) > 0 Then
        For Each matchedWs In wb.Worksheets
            If StrComp(CStr(matchedWs.Name), sheetNameArg, vbTextCompare) = 0 Then
                Set ws = matchedWs
                Exit For
            End If
        Next matchedWs
    End If
    If ws Is Nothing Then
        If allowPrompt And CLng(wb.Worksheets.Count) > 1 Then
            wsIdx = EB_PromptSheet(wb, fileName, cancelled)
            If cancelled Or wsIdx < 1 Then
                Set res = EB_Cancelled(pathText)
                GoTo Done
            End If
            Set ws = wb.Worksheets(wsIdx)
        Else
            Set ws = wb.Worksheets(1)
        End If
    End If

    ' 已用区域末行/末列；表头扫描固定从 A1 起，前 15 行、至少 23 列以兼容 A 型配置矩阵。
    lastRow = 15
    lastCol = 23
    On Error Resume Next
    lastRow = CLng(ws.UsedRange.Row) + CLng(ws.UsedRange.Rows.Count) - 1
    If Err.Number <> 0 Then
        Err.Clear
        lastRow = 15
    End If
    lastCol = CLng(ws.UsedRange.Column) + CLng(ws.UsedRange.Columns.Count) - 1
    If Err.Number <> 0 Then
        Err.Clear
        lastCol = 23
    End If
    On Error GoTo EH
    If lastRow < 1 Then lastRow = 1
    If lastCol < 23 Then lastCol = 23
    If lastCol > 256 Then lastCol = 256

    hdrRows = lastRow
    If hdrRows > 15 Then hdrRows = 15
    ReDim header(1 To lastCol)
    ReDim t(1 To lastCol)
    hdrVals = ws.Range(ws.Cells(1, 1), ws.Cells(hdrRows, lastCol)).Value
    headerFound = False
    hdrRowIdx = 0
    For r = 1 To hdrRows
        hasPart = False
        hasDraw = False
        For c = 1 To lastCol
            s = EB_SafeText(hdrVals(r, c))
            If InStr(1, s, "材料名称", vbBinaryCompare) > 0 Or InStr(1, s, "Part Name", vbBinaryCompare) > 0 Then hasPart = True
            If InStr(1, s, "图纸号", vbBinaryCompare) > 0 Or InStr(1, s, "Drawing ID", vbBinaryCompare) > 0 Then hasDraw = True
        Next c
        If hasPart And hasDraw Then
            headerFound = True
            hdrRowIdx = r
            For c = 1 To lastCol
                header(c) = EB_SafeText(hdrVals(r, c))
            Next c
            Exit For
        End If
    Next r
    If Not headerFound Then
        Set res = EB_Fail("EBOM 没找到表头：需要「材料名称/Part Name」「图纸号/Drawing ID」列，且表头在前 15 行内。")
        GoTo Done
    End If

    c_part = EB_FindCol(header, "材料名称", "Part Name")
    If c_part < 0 Then c_part = EB_FindCol(header, "材料名称")
    If c_part < 0 Then c_part = EB_FindCol(header, "Part Name")

    c_draw = EB_FindCol(header, "图纸号", "Drawing ID")
    If c_draw < 0 Then c_draw = EB_FindCol(header, "图纸号")
    If c_draw < 0 Then c_draw = EB_FindCol(header, "Drawing ID")

    c_jetty = EB_FindCol(header, "捷翼号", "生产", True)
    If c_jetty < 0 Then c_jetty = EB_FindCol(header, "Jetty", "生产", True)
    If c_jetty < 0 Then c_jetty = EB_FindCol(header, "捷翼号", , True)

    c_spn = EB_FindCol(header, "厂家号", "生产", True)
    If c_spn < 0 Then c_spn = EB_FindCol(header, "SPN", "生产", True)
    If c_spn < 0 Then c_spn = EB_FindCol(header, "厂家号", , True)

    c_supplier = EB_FindCol(header, "厂家", "生产", True)
    If c_supplier < 0 Then c_supplier = EB_FindCol(header, "Supplier", "生产", True)
    If c_supplier < 0 Then c_supplier = EB_FindCol(header, "厂家", , True)

    c_cust = EB_FindCol(header, "顾客号")
    If c_cust < 0 Then c_cust = EB_FindCol(header, "Customer Part No")

    c_spec = EB_FindCol(header, "规格")
    If c_spec < 0 Then c_spec = EB_FindCol(header, "Spec")

    c_cfg = EB_FindCol(header, "配置")

    If c_part < 0 Or c_draw < 0 Or c_jetty < 0 Or c_spn < 0 Then
        Set res = EB_Fail("EBOM 缺少生产列：需要「捷翼号/Jetty No.(生产)」「厂家号/SPN(生产）」和「材料名称/Part Name」「图纸号/Drawing ID」。")
        GoTo Done
    End If

    Set terminal_by_point = NewDict()
    Set terminal_by_pair = NewDict()
    Set seal_by_pair = NewDict()
    Set process_by_point = NewDict()
    Set wire_by_circuit = NewDict()
    Set wire_by_spn = NewDict()
    Set wire_by_mc = NewDict()
    Set res = NewDict()
    res.Add "ok", True
    res.Add "cancelled", False
    res.Add "sheetName", CStr(ws.Name)
    res.Add "formatType", "B"
    res.Add "rows", 0&
    res.Add "terminal_by_point", terminal_by_point
    res.Add "terminal_by_pair", terminal_by_pair
    res.Add "seal_by_pair", seal_by_pair
    res.Add "process_by_point", process_by_point
    res.Add "wire_by_circuit", wire_by_circuit
    res.Add "wire_by_spn", wire_by_spn
    res.Add "wire_by_mc", wire_by_mc
    res.Add "source", pathText
    res.Add "error", ""

    fmtA = False
    If lastRow > hdrRowIdx Then
        vals = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol)).Value
        For r = hdrRowIdx + 1 To UBound(vals, 1)
            nonempty = False
            For c = 1 To lastCol
                t(c) = EB_SafeText(vals(r, c))
                If Len(t(c)) > 0 Then nonempty = True
            Next c
            If Not nonempty Then GoTo NextRow

            If Not fmtA And c_cfg >= 1 And lastCol > c_cfg Then
                For c = c_cfg + 1 To lastCol
                    If Len(header(c)) > 0 And EB_SignalValue(vals(r, c)) Then
                        fmtA = True
                        Exit For
                    End If
                Next c
            End If

            part = t(c_part)
            drawRaw = t(c_draw)
            If part = header(c_part) And drawRaw = header(c_draw) Then GoTo NextRow

            jetty = t(c_jetty)
            spn = t(c_spn)
            If c_supplier >= 1 Then supplier = t(c_supplier) Else supplier = ""
            If c_cust >= 1 Then cust = t(c_cust) Else cust = ""
            If c_spec >= 1 Then spec = t(c_spec) Else spec = ""
            draw = EB_NormVal(drawRaw)
            partU = UCase$(part)

            If EB_IsWirePart(part) And (Len(jetty) > 0 Or Len(spn) > 0 Or Len(cust) > 0) Then
                res("rows") = CLng(res("rows")) + 1
                If Len(cust) > 0 And cust <> EB_NULL And cust <> "/" Then
                    custVal = cust
                Else
                    custVal = spn
                End If
                Set wrec = NewDict()
                wrec.Add "part", part
                wrec.Add "draw", drawRaw
                wrec.Add "jetty", jetty
                wrec.Add "spn", spn
                wrec.Add "cust", custVal
                wrec.Add "spec", spec

                Set toks = EB_SplitCircuits(drawRaw)
                For Each tok In toks
                    kn = EB_NormVal(tok)
                    If Len(kn) > 0 And kn <> EB_NULL Then
                        If Not wire_by_circuit.Exists(kn) Then wire_by_circuit.Add kn, wrec
                    End If
                Next tok
                sn = EB_NormVal(spn)
                If Len(sn) > 0 And sn <> EB_NULL And sn <> "/" Then
                    If Not wire_by_spn.Exists(sn) Then wire_by_spn.Add sn, wrec
                End If
                sn = EB_NormVal(cust)
                If Len(sn) > 0 And sn <> EB_NULL And sn <> "/" Then
                    If Not wire_by_spn.Exists(sn) Then wire_by_spn.Add sn, wrec
                End If
                If Len(spec) > 0 And (InStr(1, part, "屏蔽", vbBinaryCompare) > 0 Or InStr(1, partU, "SHIELD", vbBinaryCompare) > 0) Then
                    mn = EB_NormVal(spec)
                    If Len(mn) > 0 And mn <> EB_NULL Then
                        If Not wire_by_mc.Exists(mn) Then wire_by_mc.Add mn, wrec
                    End If
                End If
                GoTo NextRow
            End If

            If Len(draw) = 0 Or draw = EB_NULL Then GoTo NextRow

            Set rec = NewDict()
            rec.Add "draw", drawRaw
            rec.Add "part", part
            rec.Add "jetty", jetty
            rec.Add "spn", spn
            rec.Add "supplier", supplier
            res("rows") = CLng(res("rows")) + 1

            If part = "端子" Then
                If Not terminal_by_point.Exists(draw) Then terminal_by_point.Add draw, rec
                Set terminal_by_pair(EB_PairKey(draw, EB_NormVal(spn))) = rec
                Set terminal_by_pair(EB_PairKey(draw, EB_NormVal(jetty))) = rec
            ElseIf part = "防水塞" Then
                Set seal_by_pair(EB_PairKey(draw, EB_NormVal(spn))) = rec
            ElseIf part = "收缩管" Or part = "胶带" Then
                If Not process_by_point.Exists(draw) Then
                    Set p = NewDict()
                    p.Add "part", part
                    If part = "收缩管" Then
                        p.Add "kind", "shrink"
                    Else
                        p.Add "kind", "tape"
                    End If
                    p.Add "spn", spn
                    p.Add "jetty", jetty
                    process_by_point.Add draw, p
                End If
            End If
NextRow:
        Next r
    End If
    If fmtA Then res("formatType") = "A" Else res("formatType") = "B"

Done:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
    Set wb = Nothing
    Application.DisplayAlerts = oldAlerts
    On Error GoTo 0
    Set EB_Load = res
    Exit Function

EH:
    eDesc = Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
    Set wb = Nothing
    Application.DisplayAlerts = oldAlerts
    On Error GoTo 0
    If stage = "open" Then
        Set EB_Load = EB_Fail("EBOM 打开失败：" & fileName & vbLf & eDesc)
    Else
        Set EB_Load = EB_Fail("EBOM 读取失败：" & fileName & vbLf & eDesc)
    End If
End Function

' WPS 对扩展名为 .xlsx 的文本/CSV/旧二进制可能宽容打开；按实际 FileFormat 判定是否为 OOXML 工作簿。
Private Function EB_IsOoxmlWorkbook(ByVal wb As Object) As Boolean
    Dim ff As Long
    On Error Resume Next
    ff = CLng(wb.FileFormat)
    If Err.Number <> 0 Then Exit Function
    If ff = 51 Or ff = 52 Or ff = 53 Or ff = 54 Or ff = 55 Or ff = 61 Then EB_IsOoxmlWorkbook = True
End Function

' 在表头数组中找包含全部 needle 的列，找不到 -1；rightmost=True 时返回最右匹配列（兼容 B 型双 Jetty 列）。
Private Function EB_FindCol(ByRef header() As String, ByVal a As String, Optional ByVal b As String = "", Optional ByVal rightmost As Boolean = False) As Long
    Dim i As Long, s As String, hit As Long
    hit = -1
    For i = LBound(header) To UBound(header)
        s = header(i)
        If InStr(1, s, a, vbBinaryCompare) > 0 Then
            If Len(b) = 0 Or InStr(1, s, b, vbBinaryCompare) > 0 Then
                hit = i
                If Not rightmost Then
                    EB_FindCol = hit
                    Exit Function
                End If
            End If
        End If
    Next i
    EB_FindCol = hit
End Function

' ================================================================ EB_EnrichRows
' 就地补全 rows；返回与 Python enrich_rows 相同的 stats。
Public Function EB_EnrichRows(ByVal rows As Collection, ByVal rulesObj As Object, ByVal maps As Object) As Object
    Dim stats As Object, row As Object, dirs As Object
    Dim terminal_by_point As Object, terminal_by_pair As Object, seal_by_pair As Object, process_by_point As Object
    Dim wire_by_circuit As Object, wire_by_spn As Object, wire_by_mc As Object
    Dim sep As String
    Dim circKey As String, custVal As String, custKey As String, mcKey As String
    Dim w As Object, fillCust As String, custJettyVal As String, wJetty As String
    Dim hasWireCirc As Boolean, hasWireSpn As Boolean
    Dim side As String, sideIdx As Long, point As String, term As String, jetty As String
    Dim seal As String, sealJetty As String, pk As String
    Dim t As Object, s As Object, p As Object, missRec As Object
    Dim bridgePts As Collection, i As Long, pt As String
    Dim anyItem As Boolean, joinedSpn As String, joinedJetty As String
    Dim itemSpn As String, itemJetty As String
    Dim pointTermSides As Collection, pointTermPoints As Collection, pointTermItems As Collection
    Dim pointProcPoints As Collection, pointProcItems As Collection
    Dim pressFound As Boolean, chosenIdx As Long, chosenKind As String
    Dim kindSet As Object, kind As String, kinds As Variant, k As Variant
    Dim ptsTxt As String, kindsTxt As String, conflict As Object

    Set stats = EB_StatsNew()
    Set dirs = EB_DirectionSet(rulesObj)
    sep = EB_Separator(rulesObj)
    Set terminal_by_point = EB_MapPart(maps, "terminal_by_point")
    Set terminal_by_pair = EB_MapPart(maps, "terminal_by_pair")
    Set seal_by_pair = EB_MapPart(maps, "seal_by_pair")
    Set process_by_point = EB_MapPart(maps, "process_by_point")
    Set wire_by_circuit = EB_MapPart(maps, "wire_by_circuit")
    Set wire_by_spn = EB_MapPart(maps, "wire_by_spn")
    Set wire_by_mc = EB_MapPart(maps, "wire_by_mc")

    If Not wire_by_circuit Is Nothing Then hasWireCirc = (wire_by_circuit.Count > 0)
    If Not wire_by_spn Is Nothing Then hasWireSpn = (wire_by_spn.Count > 0)

    For Each row In rows
        ' ---- 导线客户号与客户号Jetty码（回路号 -> 客户号 -> 屏蔽MC）
        circKey = EB_NormVal(EB_ValOf(row, "图纸号"))
        custVal = EB_TextOf(row, "客户号")
        custKey = EB_NormVal(custVal)
        mcKey = EB_NormVal(EB_ValOf(row, "_shield_mc"))
        Set w = Nothing
        If Not wire_by_circuit Is Nothing And Len(circKey) > 0 Then
            If wire_by_circuit.Exists(circKey) Then Set w = wire_by_circuit(circKey)
        End If
        If w Is Nothing And Not wire_by_spn Is Nothing And Len(custKey) > 0 And custKey <> EB_NULL Then
            If wire_by_spn.Exists(custKey) Then Set w = wire_by_spn(custKey)
        End If
        If w Is Nothing And Not wire_by_mc Is Nothing And Len(mcKey) > 0 And mcKey <> EB_NULL Then
            If wire_by_mc.Exists(mcKey) Then Set w = wire_by_mc(mcKey)
        End If
        If Not w Is Nothing Then
            If Len(custVal) = 0 Or custVal = EB_NULL Then
                fillCust = EB_TextOf(w, "cust")
                If Len(fillCust) = 0 Then fillCust = EB_TextOf(w, "spn")
                If Len(fillCust) > 0 Then
                    row("客户号") = fillCust
                    stats("客户号已填") = CLng(stats("客户号已填")) + 1
                End If
            End If
            custJettyVal = EB_TextOf(row, "客户号Jetty码")
            If Len(custJettyVal) = 0 Or custJettyVal = EB_NULL Then
                wJetty = EB_TextOf(w, "jetty")
                If Len(wJetty) > 0 Then
                    row("客户号Jetty码") = wJetty
                    stats("客户号Jetty已填") = CLng(stats("客户号Jetty已填")) + 1
                Else
                    stats("客户号Jetty缺失") = CLng(stats("客户号Jetty缺失")) + 1
                End If
            End If
        ElseIf hasWireCirc Or hasWireSpn Then
            custJettyVal = EB_TextOf(row, "客户号Jetty码")
            If Len(custJettyVal) = 0 Or custJettyVal = EB_NULL Then
                stats("客户号Jetty缺失") = CLng(stats("客户号Jetty缺失")) + 1
            End If
        End If

        ' ---- 端子 / 雨塞（两侧）
        For sideIdx = 1 To 2
            side = CStr(sideIdx)
            point = EB_NormVal(EB_ValOf(row, "护套" & side))
            term = EB_TextOf(row, "端子" & side)
            jetty = EB_TextOf(row, "端子" & side & "Jetty码")

            If EB_IsPointEnd(row, side, dirs) Then
                Set t = Nothing
                If Not terminal_by_point Is Nothing Then
                    If terminal_by_point.Exists(point) Then Set t = terminal_by_point(point)
                End If
                If Not t Is Nothing Then
                    row("端子" & side) = EB_FieldOrNull(t, "spn")
                    row("端子" & side & "Jetty码") = EB_FieldOrNull(t, "jetty")
                    row("_ebom_terminal" & side) = True
                    stats("压接端端子已填") = CLng(stats("压接端端子已填")) + 1
                Else
                    stats("压接端端子缺失") = CLng(stats("压接端端子缺失")) + 1
                    EB_AddMissingPoint stats, EB_TextOf(row, "护套" & side), EB_ValOf(row, "_src")
                End If
            ElseIf Len(term) > 0 And term <> EB_NULL Then
                Set t = Nothing
                If Not terminal_by_pair Is Nothing Then
                    pk = EB_PairKey(point, EB_NormVal(term))
                    If terminal_by_pair.Exists(pk) Then Set t = terminal_by_pair(pk)
                End If
                If t Is Nothing Then Set t = EB_UniqueTerminal(maps, term)
                If Not t Is Nothing Then
                    If Len(jetty) = 0 Or jetty = EB_NULL Then
                        row("端子" & side & "Jetty码") = EB_FieldOrNull(t, "jetty")
                        row("_ebom_terminal_jetty" & side) = True
                        stats("连接器端子Jetty已填") = CLng(stats("连接器端子Jetty已填")) + 1
                    End If
                Else
                    stats("连接器端子Jetty缺失") = CLng(stats("连接器端子Jetty缺失")) + 1
                    Set missRec = NewDict()
                    missRec.Add "回路号", EB_RawOf(row, "图纸号")
                    missRec.Add "源表行", EB_RawOf(row, "_src")
                    missRec.Add "护套", EB_RawOf(row, "护套" & side)
                    missRec.Add "端子", term
                    stats("缺失连接器端子").Add missRec
                End If
            End If

            seal = EB_TextOf(row, "雨塞" & side)
            sealJetty = EB_TextOf(row, "雨塞" & side & "Jetty码")
            If Len(seal) > 0 And seal <> EB_NULL Then
                If Len(sealJetty) = 0 Or sealJetty = EB_NULL Then
                    Set s = Nothing
                    If Not seal_by_pair Is Nothing Then
                        pk = EB_PairKey(point, EB_NormVal(seal))
                        If seal_by_pair.Exists(pk) Then Set s = seal_by_pair(pk)
                    End If
                    If Not s Is Nothing Then
                        row("雨塞" & side & "Jetty码") = EB_FieldOrNull(s, "jetty")
                        stats("雨塞Jetty已填") = CLng(stats("雨塞Jetty已填")) + 1
                    Else
                        stats("雨塞Jetty缺失") = CLng(stats("雨塞Jetty缺失")) + 1
                        Set missRec = NewDict()
                        missRec.Add "回路号", EB_RawOf(row, "图纸号")
                        missRec.Add "源表行", EB_RawOf(row, "_src")
                        missRec.Add "护套", EB_RawOf(row, "护套" & side)
                        missRec.Add "雨塞", seal
                        stats("缺失雨塞").Add missRec
                    End If
                End If
            End If
        Next sideIdx

        ' ---- 多焊点过桥线：按焊点顺序逐项拼接（同值也不得去重，缺失侧保留 "-" 占位）
        Set bridgePts = EB_BridgeWeldPoints(row, sep)
        If bridgePts.Count > 0 Then
            anyItem = False
            joinedSpn = ""
            joinedJetty = ""
            For i = 1 To bridgePts.Count
                pt = CStr(bridgePts(i))
                Set t = Nothing
                If EB_IsPressPointCode(pt) And Not terminal_by_point Is Nothing Then
                    If terminal_by_point.Exists(pt) Then Set t = terminal_by_point(pt)
                End If
                If Not t Is Nothing Then
                    itemSpn = EB_FieldOrNull(t, "spn")
                    itemJetty = EB_FieldOrNull(t, "jetty")
                    anyItem = True
                Else
                    itemSpn = EB_NULL
                    itemJetty = EB_NULL
                End If
                If i > 1 Then
                    joinedSpn = joinedSpn & sep
                    joinedJetty = joinedJetty & sep
                End If
                joinedSpn = joinedSpn & itemSpn
                joinedJetty = joinedJetty & itemJetty
            Next i
            If anyItem Then
                row("处理方式") = joinedSpn
                row("处理方式Jetty码") = joinedJetty
                stats("处理方式已填") = CLng(stats("处理方式已填")) + 1
            ElseIf EB_AnyPressPoint(bridgePts) Or EB_IsPressPoint(row, "1", dirs) Or EB_IsPressPoint(row, "2", dirs) Then
                stats("处理方式缺失") = CLng(stats("处理方式缺失")) + 1
            End If

            anyItem = False
            joinedSpn = ""
            joinedJetty = ""
            For i = 1 To bridgePts.Count
                pt = CStr(bridgePts(i))
                Set p = Nothing
                If Not process_by_point Is Nothing Then
                    If process_by_point.Exists(pt) Then Set p = process_by_point(pt)
                End If
                If Not p Is Nothing Then
                    itemSpn = EB_FieldOrNull(p, "spn")
                    itemJetty = EB_FieldOrNull(p, "jetty")
                    anyItem = True
                Else
                    itemSpn = EB_NULL
                    itemJetty = EB_NULL
                End If
                If i > 1 Then
                    joinedSpn = joinedSpn & sep
                    joinedJetty = joinedJetty & sep
                End If
                joinedSpn = joinedSpn & itemSpn
                joinedJetty = joinedJetty & itemJetty
            Next i
            If anyItem Then
                row("绝缘方式") = joinedSpn
                row("绝缘方式Jetty码") = joinedJetty
                stats("绝缘方式已填") = CLng(stats("绝缘方式已填")) + 1
            ElseIf EB_IsPointEnd(row, "1", dirs) Or EB_IsPointEnd(row, "2", dirs) Then
                stats("绝缘方式缺失") = CLng(stats("绝缘方式缺失")) + 1
            End If
            GoTo RowDone
        End If

        ' ---- 单焊点：收集点端的端子与胶带/收缩管工艺
        Set pointTermSides = New Collection
        Set pointTermPoints = New Collection
        Set pointTermItems = New Collection
        Set pointProcPoints = New Collection
        Set pointProcItems = New Collection
        For sideIdx = 1 To 2
            side = CStr(sideIdx)
            If EB_IsPointEnd(row, side, dirs) Then
                point = EB_NormVal(EB_ValOf(row, "护套" & side))
                Set t = Nothing
                If Not terminal_by_point Is Nothing Then
                    If terminal_by_point.Exists(point) Then Set t = terminal_by_point(point)
                End If
                If Not t Is Nothing Then
                    pointTermSides.Add side
                    pointTermPoints.Add point
                    pointTermItems.Add t
                End If
                Set p = Nothing
                If Not process_by_point Is Nothing Then
                    If process_by_point.Exists(point) Then Set p = process_by_point(point)
                End If
                If Not p Is Nothing Then
                    pointProcPoints.Add point
                    pointProcItems.Add p
                End If
            End If
        Next sideIdx

        ' 处理方式：全部非搭铁压接点（R/L 或 BDS 等），按 side 1、2 顺序取首个可用点端端子；GB 搭铁除外
        pressFound = False
        Set t = Nothing
        For i = 1 To pointTermItems.Count
            If EB_IsPressPoint(row, CStr(pointTermSides(i)), dirs) Then
                Set t = pointTermItems(i)
                pressFound = True
                Exit For
            End If
        Next i
        If pressFound Then
            row("处理方式") = EB_FieldOrNull(t, "spn")
            row("处理方式Jetty码") = EB_FieldOrNull(t, "jetty")
            stats("处理方式已填") = CLng(stats("处理方式已填")) + 1
        ElseIf EB_IsPressPoint(row, "1", dirs) Or EB_IsPressPoint(row, "2", dirs) Then
            stats("处理方式缺失") = CLng(stats("处理方式缺失")) + 1
        End If

        ' 绝缘方式：胶带/收缩管；多工艺时收缩管优先并记工艺冲突
        If pointProcItems.Count > 0 Then
            chosenIdx = 1
            For i = 1 To pointProcItems.Count
                If EB_TextOf(pointProcItems(i), "kind") = "shrink" Then
                    chosenIdx = i
                    Exit For
                End If
            Next i
            Set p = pointProcItems(chosenIdx)
            chosenKind = EB_TextOf(p, "kind")
            row("绝缘方式") = EB_FieldOrNull(p, "spn")
            row("绝缘方式Jetty码") = EB_FieldOrNull(p, "jetty")
            stats("绝缘方式已填") = CLng(stats("绝缘方式已填")) + 1

            Set kindSet = NewDict()
            For i = 1 To pointProcItems.Count
                kind = EB_TextOf(pointProcItems(i), "kind")
                If Not kindSet.Exists(kind) Then kindSet.Add kind, True
            Next i
            If kindSet.Count > 1 Then
                kinds = SortStringArray(kindSet.Keys)
                kindsTxt = ArrJoin(kinds, "、")
                ptsTxt = ""
                For i = 1 To pointProcPoints.Count
                    If i > 1 Then ptsTxt = ptsTxt & "、"
                    ptsTxt = ptsTxt & CStr(pointProcPoints(i))
                Next i
                Set conflict = NewDict()
                conflict.Add "回路号", EB_RawOf(row, "图纸号")
                conflict.Add "源表行", EB_RawOf(row, "_src")
                conflict.Add "压接点", ptsTxt
                conflict.Add "工艺", kindsTxt
                conflict.Add "采用", chosenKind
                stats("工艺冲突").Add conflict
            End If
        ElseIf EB_IsPointEnd(row, "1", dirs) Or EB_IsPointEnd(row, "2", dirs) Then
            stats("绝缘方式缺失") = CLng(stats("绝缘方式缺失")) + 1
        End If
RowDone:
    Next row
    Set EB_EnrichRows = stats
End Function
