Option Explicit

' wire2mbom 表格宏 · 业务规则（core/rules.py 的纯 VBA 移植）
' 规则数据全部来自内置配置 gRules（mConfig.bas），不在代码里硬编码词表。
' 注意：Scripting.Dictionary 默认区分大小写；VBA 的 And 不短路，缺键访问一律先 Exists。

' ============================================================ 公开接口

Private mColorRulesRef As Object
Private mColorDict As Object
Private mWeldRulesRef As Object
Private mWeldCatsCache As Object
Private mGroupedRulesRef As Object
Private mGroupedCatsCache As Object
Private mMatOrderRulesRef As Object
Private mMatOrderCache As Object

' 返回内置 gRules 对象（字典）。
Public Function RL_Rules() As Object
    Set RL_Rules = CFG_RulesObject()
End Function

Private Function RL_GetColorDict(ByVal r As Object) As Object
    Dim codes As Variant, pair As Variant, k As String, v As String
    If Not mColorDict Is Nothing Then
        If r Is mColorRulesRef Then
            Set RL_GetColorDict = mColorDict
            Exit Function
        End If
    End If
    Set mColorDict = NewDict()
    Set mColorRulesRef = r
    If r.Exists("color_codes") Then
        If IsArray(r("color_codes")) Then
            codes = r("color_codes")
            For Each pair In codes
                If IsArray(pair) Then
                    If UBound(pair) >= LBound(pair) + 1 Then
                        k = RL_Str(pair(0))
                        v = RL_Str(pair(1))
                        If Not mColorDict.Exists(k) Then mColorDict.Add k, v
                    End If
                End If
            Next pair
        End If
    End If
    Set RL_GetColorDict = mColorDict
End Function

' 线色代码 -> 中文（Gr→灰，B/W→黑/白）。未知颜色原样返回。
Public Function RL_ColorCn(ByVal code As String, Optional ByVal rulesObj As Object = Nothing) As String
    Dim r As Object, s As String, cmap As Object
    Dim parts() As String, rawParts() As String, i As Long
    Dim p As String, out As String, nOut As Long
    Set r = RL_RulesOr(rulesObj)
    s = RL_Strip(code)
    If Len(s) = 0 Or s = "-" Then
        RL_ColorCn = "-"
        Exit Function
    End If
    Set cmap = RL_GetColorDict(r)
    s = Replace(s, ChrW(65295), "/")   ' ／ -> /
    rawParts = Split(s, "/")
    nOut = 0
    For i = LBound(rawParts) To UBound(rawParts)
        p = RL_Strip(rawParts(i))
        If Len(p) > 0 Then
            ReDim Preserve parts(0 To nOut)
            If cmap.Exists(p) Then parts(nOut) = CStr(cmap(p)) Else parts(nOut) = p
            nOut = nOut + 1
        End If
    Next i
    If nOut > 0 Then
        ReDim Preserve parts(0 To nOut - 1)
        out = Join(parts, "/")
    End If
    RL_ColorCn = out
End Function

' 线径：0.5/25→2.5/60→6.0 等规范化。
Public Function RL_GaugeTxt(ByVal v As Variant, Optional ByVal rulesObj As Object = Nothing) As String
    Dim r As Object, s As String, fixDict As Variant, k As String
    Set r = RL_RulesOr(rulesObj)
    s = RL_Strip(RL_Str(v))
    If r.Exists("gauge_fix") Then
        If TypeName(r("gauge_fix")) = "Dictionary" Then
            Set fixDict = r("gauge_fix")
            If fixDict.Exists(s) Then
                RL_GaugeTxt = RL_Str(fixDict(s))
                Exit Function
            End If
        End If
    End If
    If Len(s) = 1 And RL_IsAsciiDigits(s) Then
        RL_GaugeTxt = s & ".0"
        Exit Function
    End If
    If Len(s) = 0 Then
        RL_GaugeTxt = "-"
    Else
        RL_GaugeTxt = s
    End If
End Function

' 孔位是否为压接点方向（R/L，取自 rules.weld.direction_values）。
Public Function RL_IsRL(ByVal value As Variant, Optional ByVal rulesObj As Object = Nothing) As Boolean
    Dim r As Object, s As String, weld As Variant, dirs As Variant, x As Variant
    Dim su As String
    Set r = RL_RulesOr(rulesObj)
    If Not RL_Truthy(value) Then
        s = ""
    Else
        s = RL_Str(value)
    End If
    su = UCase$(RL_Strip(s))
    dirs = Array("R", "L")
    If r.Exists("weld") Then
        If TypeName(r("weld")) = "Dictionary" Then
            Set weld = r("weld")
            If weld.Exists("direction_values") Then
                If IsArray(weld("direction_values")) Then
                    dirs = weld("direction_values")
                ElseIf Not IsNull(weld("direction_values")) And Not IsEmpty(weld("direction_values")) Then
                    dirs = Array(weld("direction_values"))
                End If
            End If
        End If
    End If
    If IsArray(dirs) Then
        For Each x In dirs
            If su = UCase$(RL_Str(x)) Then
                RL_IsRL = True
                Exit Function
            End If
        Next x
    End If
End Function

' 按 material_rules 顺序归类材料名称。f 是记录 fields 字典。
Public Function RL_ClassifyMaterial(ByVal f As Object, Optional ByVal has_weld As Boolean = False, Optional rulesObj As Object = Nothing) As String
    Dim r As Object, list As Variant, rule As Variant
    Dim cat As String, sf As String, suffix As String
    Set r = RL_RulesOr(rulesObj)
    If r.Exists("material_rules") Then
        If IsArray(r("material_rules")) Then
            list = r("material_rules")
            For Each rule In list
                If TypeName(rule) = "Dictionary" Then
                    If RL_MatchRule(f, rule, has_weld) Then
                        If rule.Exists("category") Then cat = RL_Str(rule("category")) Else cat = ""
                        If rule.Exists("suffix_field") Then
                            sf = RL_Str(rule("suffix_field"))
                            If Len(sf) > 0 Then
                                suffix = RL_TruthyField(f, sf)
                                If Len(suffix) > 0 Then
                                    RL_ClassifyMaterial = cat & suffix
                                    Exit Function
                                End If
                            End If
                        End If
                        RL_ClassifyMaterial = cat
                        Exit Function
                    End If
                End If
            Next rule
        End If
    End If
    RL_ClassifyMaterial = "单线"
End Function

' 材料名称 -> 类别（去掉 TW/MC 等后缀）。先查 material_categories，再按默认前缀顺序兜底。
Public Function RL_Category(ByVal mat As String, Optional ByVal rulesObj As Object = Nothing) As String
    Dim r As Object, list As Variant, pre As Variant, s As String
    Dim fallback As Variant
    Set r = RL_RulesOr(rulesObj)
    If r.Exists("material_categories") Then
        If IsArray(r("material_categories")) Then
            list = r("material_categories")
            For Each pre In list
                s = RL_Str(pre)
                If RL_StartsWith(mat, s) Then
                    RL_Category = s
                    Exit Function
                End If
            Next pre
        End If
    End If
    fallback = Array("双绞压接线", "双绞线", "屏蔽层引线", "屏蔽线", "气囊总成", "天线", _
                     "铝线", "搭铁单线", "压接搭铁线", "并头搭铁线", "单线", "压接线")
    For Each pre In fallback
        If RL_StartsWith(mat, CStr(pre)) Then
            RL_Category = CStr(pre)
            Exit Function
        End If
    Next pre
    RL_Category = mat
End Function

' weld_categories -> 集合（Dictionary：类别字符串 -> True）。
Public Function RL_WeldCats(Optional ByVal rulesObj As Object = Nothing) As Object
    Dim r As Object, src As Variant, d As Object, x As Variant
    Set r = RL_RulesOr(rulesObj)
    If Not mWeldCatsCache Is Nothing Then
        If r Is mWeldRulesRef Then
            Set RL_WeldCats = mWeldCatsCache
            Exit Function
        End If
    End If
    If r.Exists("weld_categories") Then
        src = r("weld_categories")
    Else
        src = Array("压接线", "双绞压接线", "屏蔽层引线")
    End If
    Set d = NewDict()
    If IsArray(src) Then
        For Each x In src
            d(RL_Str(x)) = True
        Next x
    End If
    Set mWeldRulesRef = r
    Set mWeldCatsCache = d
    Set RL_WeldCats = d
End Function

' grouped_categories -> 集合（Dictionary：类别字符串 -> True）。
Public Function RL_GroupedCats(Optional ByVal rulesObj As Object = Nothing) As Object
    Dim r As Object, src As Variant, d As Object, x As Variant
    Set r = RL_RulesOr(rulesObj)
    If Not mGroupedCatsCache Is Nothing Then
        If r Is mGroupedRulesRef Then
            Set RL_GroupedCats = mGroupedCatsCache
            Exit Function
        End If
    End If
    If r.Exists("grouped_categories") Then
        src = r("grouped_categories")
    Else
        src = Array("压接线", "双绞压接线", "屏蔽线", "屏蔽层引线", "天线", "气囊总成", "铝线")
    End If
    Set d = NewDict()
    If IsArray(src) Then
        For Each x In src
            d(RL_Str(x)) = True
        Next x
    End If
    Set mGroupedRulesRef = r
    Set mGroupedCatsCache = d
    Set RL_GroupedCats = d
End Function

' material_order -> Dictionary(材料类别 -> 0-based 序号)。供排序使用（rules.py 无此函数，便利辅助）。
Public Function RL_MaterialOrder(Optional ByVal rulesObj As Object = Nothing) As Object
    Dim r As Object, src As Variant, d As Object, i As Long
    Set r = RL_RulesOr(rulesObj)
    If Not mMatOrderCache Is Nothing Then
        If r Is mMatOrderRulesRef Then
            Set RL_MaterialOrder = mMatOrderCache
            Exit Function
        End If
    End If
    Set d = NewDict()
    If r.Exists("material_order") Then
        If IsArray(r("material_order")) Then
            src = r("material_order")
            For i = LBound(src) To UBound(src)
                d(RL_Str(src(i))) = i - LBound(src)
            Next i
        End If
    End If
    Set mMatOrderRulesRef = r
    Set mMatOrderCache = d
    Set RL_MaterialOrder = d
End Function

' 配置文本：等价 Python " ".join(str(rec.get("_cfg","")).split()) or "(空配置)"。
Public Function RL_CfgText(ByVal row As Object) As String
    Dim s As String, out As String, i As Long, n As Long, ch As String, code As Long
    Dim inWord As Boolean
    s = RL_FVal(row, "_cfg")
    n = Len(s)
    inWord = False
    For i = 1 To n
        ch = Mid$(s, i, 1)
        code = AscW(ch)
        If IsPySpace(code) Then
            inWord = False
        Else
            If inWord Then
                out = out & ch
            Else
                If Len(out) > 0 Then out = out & " "
                out = out & ch
                inWord = True
            End If
        End If
    Next i
    If Len(out) = 0 Then out = "(空配置)"
    RL_CfgText = out
End Function

' 配置权重："ALL"→0；以 "(空" 开头→1；其它→2。
Public Function RL_CfgWeight(ByVal cfg As String) As Long
    If cfg = "ALL" Then
        RL_CfgWeight = 0
    ElseIf Left$(cfg, 2) = "(空" Then
        RL_CfgWeight = 1
    Else
        RL_CfgWeight = 2
    End If
End Function

' 已停用从备注识别焊点：仅当配置显式提供非空 weld.note_pattern 时才匹配；无匹配返回 ""。
Public Function RL_NoteWeldCode(ByVal note As String, Optional ByVal rulesObj As Object = Nothing) As String
    Dim r As Object, weld As Variant, pattern As String
    pattern = ""
    Set r = RL_RulesOr(rulesObj)
    If r.Exists("weld") Then
        If TypeName(r("weld")) = "Dictionary" Then
            Set weld = r("weld")
            If weld.Exists("note_pattern") Then
                pattern = PyStrip(RL_Str(weld("note_pattern")))
            End If
        End If
    End If
    If Len(pattern) = 0 Then Exit Function
    Dim rx As Object, ms As Object
    Set rx = CreateObject("VBScript.RegExp")
    rx.Global = False
    rx.IgnoreCase = False
    rx.pattern = pattern
    Set ms = rx.Execute(note)
    If ms.Count > 0 Then RL_NoteWeldCode = ms(0).SubMatches(0)
End Function

' wire_pat 是否覆盖 grp_pat（线在该组每个变体都存在）。按 zip 语义只比较较短长度。
Public Function RL_PatSub(ByVal wirePat As String, ByVal grpPat As String) As Boolean
    Dim lim As Long, i As Long
    lim = Len(wirePat)
    If Len(grpPat) < lim Then lim = Len(grpPat)
    For i = 1 To lim
        If Mid$(wirePat, i, 1) <> "1" Then
            If Mid$(grpPat, i, 1) <> "0" Then Exit Function
        End If
    Next i
    RL_PatSub = True
End Function

' 从 fields 字典取值并转成字符串；缺键/空/Null 返回 ""。保持原字符串（不额外 strip）。
Public Function RL_FVal(ByVal f As Object, ByVal k As String) As String
    Dim raw As Variant
    If f Is Nothing Then Exit Function
    If Not f.Exists(k) Then Exit Function
    raw = f(k)
    RL_FVal = RL_Str(raw)
End Function

' ============================================================ 私有辅助

Private Function RL_RulesOr(ByVal rulesObj As Object) As Object
    If rulesObj Is Nothing Then
        Set RL_RulesOr = RL_Rules()
    Else
        Set RL_RulesOr = rulesObj
    End If
End Function

' 字段值 str(...) 的近似。fields 正常是字符串；数值按十进制文本，布尔按 Python True/False。
Private Function RL_Str(ByVal v As Variant) As String
    Dim t As Long, d As Double
    If IsObject(v) Then
        If v Is Nothing Then Exit Function
        RL_Str = CStr(v)
        Exit Function
    End If
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    t = VarType(v)
    If t = vbBoolean Then
        If CBool(v) Then RL_Str = "True" Else RL_Str = "False"
        Exit Function
    End If
    If t = vbString Then
        RL_Str = CStr(v)
        Exit Function
    End If
    If t = vbDouble Or t = vbSingle Or t = vbCurrency Or t = vbDecimal Then
        d = CDbl(v)
        RL_Str = RL_NumText(d)
        Exit Function
    End If
    If t = vbLong Or t = vbInteger Or t = vbByte Or t = 20 Then
        RL_Str = CStr(v)
        Exit Function
    End If
    RL_Str = CStr(v)
End Function

' 数值转文本：不调用 Format$（本机 WPS 上 mUtil.CellText 的 Format 路径实测会卡死）。
Private Function RL_NumText(ByVal d As Double) As String
    Dim s As String
    If d = Fix(d) And Abs(d) < 1E+15 Then
        s = CStr(d)
        If InStr(s, ".") > 0 Then s = Left$(s, InStr(s, ".") - 1)
        RL_NumText = s
    Else
        RL_NumText = CStr(d)
    End If
End Function

' 近似 Python str.strip()：不依赖 mUtil.PyStrip（本机 WPS 运行时该函数会挂起）。
Private Function RL_Strip(ByVal s As String) As String
    Dim a As Long, b As Long, code As Long
    a = 1
    b = Len(s)
    Do While a <= b
        code = AscW(Mid$(s, a, 1))
        If RL_IsSpaceCode(code) Then a = a + 1 Else Exit Do
    Loop
    Do While b >= a
        code = AscW(Mid$(s, b, 1))
        If RL_IsSpaceCode(code) Then b = b - 1 Else Exit Do
    Loop
    If b >= a Then RL_Strip = Mid$(s, a, b - a + 1)
End Function

Private Function RL_IsSpaceCode(ByVal code As Long) As Boolean
    If code >= 9 And code <= 13 Then RL_IsSpaceCode = True: Exit Function
    If code = 32 Or code = 133 Or code = 160 Or code = 5760 Or code = 12288 Then RL_IsSpaceCode = True: Exit Function
    If code >= 8192 And code <= 8202 Then RL_IsSpaceCode = True: Exit Function
    If code = 8232 Or code = 8233 Then RL_IsSpaceCode = True: Exit Function
    If code = 8239 Or code = 8287 Or code = 65279 Then RL_IsSpaceCode = True
End Function

Private Function RL_Truthy(ByVal v As Variant) As Boolean
    If IsObject(v) Then
        If v Is Nothing Then Exit Function
        If TypeName(v) = "Dictionary" Then
            RL_Truthy = (v.Count > 0)
            Exit Function
        End If
        RL_Truthy = True
        Exit Function
    End If
    If IsArray(v) Then
        On Error Resume Next
        RL_Truthy = (UBound(v) >= LBound(v))
        Exit Function
    End If
    If IsEmpty(v) Then Exit Function
    If IsNull(v) Then Exit Function
    Select Case VarType(v)
        Case vbBoolean: RL_Truthy = CBool(v)
        Case vbString: RL_Truthy = (Len(CStr(v)) > 0)
        Case vbDouble, vbSingle, vbLong, vbInteger, vbByte, vbCurrency, vbDecimal, 20: RL_Truthy = (CDbl(v) <> 0#)
        Case Else: RL_Truthy = True
    End Select
End Function

Private Function RL_IsAsciiDigits(ByVal s As String) As Boolean
    Dim i As Long, c As Long
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1))
        If c < 48 Or c > 57 Then Exit Function
    Next i
    RL_IsAsciiDigits = True
End Function

Private Function RL_StartsWith(ByVal s As String, ByVal pre As String) As Boolean
    If Len(pre) = 0 Then
        RL_StartsWith = True
    ElseIf Len(s) < Len(pre) Then
        RL_StartsWith = False
    Else
        RL_StartsWith = (StrComp(Left$(s, Len(pre)), pre, vbBinaryCompare) = 0)
    End If
End Function

Private Function RL_Contains(ByVal hay As String, ByVal needle As String) As Boolean
    If Len(needle) = 0 Then
        RL_Contains = True
    Else
        RL_Contains = (InStr(1, hay, needle, vbBinaryCompare) > 0)
    End If
End Function

' Python: str(rec.get(k, "") or "")
Private Function RL_TruthyField(ByVal f As Object, ByVal k As String) As String
    Dim raw As Variant
    If f Is Nothing Then Exit Function
    If Not f.Exists(k) Then Exit Function
    raw = f(k)
    If Not RL_Truthy(raw) Then Exit Function
    RL_TruthyField = RL_Str(raw)
End Function

' 单条材料分类规则匹配（与 core.rules._match_rule 等价）。
Private Function RL_MatchRule(ByVal rec As Object, ByVal rule As Object, ByVal has_weld As Boolean) As Boolean
    Dim notes As String, s As String, rv As Variant, x As Variant, ok As Boolean
    notes = RL_FVal(rec, "备注")
    If rule.Exists("note_contains") Then
        s = RL_Str(rule("note_contains"))
        If Not RL_Contains(notes, s) Then Exit Function
    End If
    If rule.Exists("note_any") Then
        rv = rule("note_any")
        ok = False
        If IsArray(rv) Then
            For Each x In rv
                If RL_Contains(notes, RL_Str(x)) Then
                    ok = True
                    Exit For
                End If
            Next x
        End If
        If Not ok Then Exit Function
    End If
    If rule.Exists("线种_equals") Then
        If StrComp(RL_FVal(rec, "线种"), RL_Str(rule("线种_equals")), vbBinaryCompare) <> 0 Then Exit Function
    End If
    If rule.Exists("绞合线_prefix") Then
        If Not RL_StartsWith(RL_FVal(rec, "绞合线"), RL_Str(rule("绞合线_prefix"))) Then Exit Function
    End If
    If rule.Exists("绞合线_nonempty") Then
        If (Len(RL_FVal(rec, "绞合线")) > 0) <> RL_Truthy(rule("绞合线_nonempty")) Then Exit Function
    End If
    If rule.Exists("has_weld") Then
        If has_weld <> RL_Truthy(rule("has_weld")) Then Exit Function
    End If
    RL_MatchRule = True
End Function

' MBOM 导出时的材料名称展示：单线/压接/搭铁统一为「电线」，双绞去掉前缀直写编号，其余保留原名。
Public Function RL_DisplayMaterialName(ByVal mat As String, Optional ByVal rulesObj As Object = Nothing) As String
    Dim s As String, cat As String, rest As String
    s = RL_Strip(mat)
    If Len(s) = 0 Or s = "-" Then
        RL_DisplayMaterialName = "-"
        Exit Function
    End If
    cat = RL_Category(s, rulesObj)
    If cat = "单线" Or cat = "压接线" Or cat = "搭铁单线" Or cat = "压接搭铁线" Or cat = "并头搭铁线" Then
        RL_DisplayMaterialName = "电线"
    ElseIf cat = "双绞线" Or cat = "双绞压接线" Then
        rest = RL_Strip(Mid$(s, Len(cat) + 1))
        If Len(rest) > 0 Then RL_DisplayMaterialName = rest Else RL_DisplayMaterialName = "电线"
    Else
        RL_DisplayMaterialName = s
    End If
End Function
