Option Explicit

' wire2mbom · 看板号编码（对应 Python core/coding.py）
' 看板号 1/2/3 = W + 级别 + 项目号 + 部位 + 5 位流水；看板号 4 不做，固定 "-"。
' 无地址数据（address_data_present=false）时按首次出现顺序生成占位码并返回告警。

Public Function KC_Assign(ByVal rows As Collection, ByVal meta As Object, Optional ByVal rulesObj As Object = Nothing, Optional ByVal points As Object = Nothing, Optional ByVal lookup As Variant = Empty) As Collection
    Dim issues As Collection
    Dim kanban As Object, state As Object, levels As Object, seqs As Object
    Dim byGroup As Object, byGroupKey As Object, byCode As Object
    Dim row As Object, rs As Collection
    Dim g As Variant, gkey As String
    Dim key1 As String, key2 As String, code As String
    Dim level2 As String, level3 As String, cat As String
    Dim grouped As Object
    Dim lv As Variant, d As Object, startSeq As Long
    Dim addrPresent As Boolean, placeholderUsed As Boolean
    Dim missing As String

    Set issues = New Collection
    If rulesObj Is Nothing Then Set rulesObj = CFG_RulesObject()
    If meta Is Nothing Then Set meta = NewDict()
    If rows Is Nothing Then Set KC_Assign = issues: Exit Function

    Set kanban = KC_DictOrEmpty(rulesObj, "kanban")
    Set state = NewDict()
    state.Add "project", KC_ProjectCode(meta, kanban)
    state.Add "area", KC_TextOr(kanban, "area_default", "1")
    startSeq = 1
    If kanban.Exists("seq_start") Then
        If Not IsEmpty(kanban("seq_start")) And Not IsNull(kanban("seq_start")) Then startSeq = CLng(kanban("seq_start"))
    End If
    state.Add "start", startSeq
    state.Add "pattern", KC_TextOr(kanban, "code_pattern", "W{level}{project}{area}{seq:05d}")
    addrPresent = False
    If kanban.Exists("address_data_present") Then addrPresent = Truthy(kanban("address_data_present"))
    state.Add "addressPresent", addrPresent
    state.Add "placeholderUsed", False
    state.Add "lookupProvided", False
    state.Add "lookup", Empty
    If Not IsEmpty(lookup) And Not IsNull(lookup) Then
        If IsObject(lookup) Then
            If Not lookup Is Nothing Then
                state("lookupProvided") = True
                Set state("lookup") = lookup
            End If
        ElseIf VarType(lookup) = vbString Then
            If Len(CStr(lookup)) > 0 Then
                state("lookupProvided") = True
                state("lookup") = CStr(lookup)
            End If
        End If
    End If

    Set levels = NewDict()
    Set seqs = NewDict()
    For Each lv In Array("1", "2", "3")
        Set d = NewDict()
        levels.Add CStr(lv), d
        seqs.Add CStr(lv), startSeq
    Next lv
    state.Add "levels", levels
    state.Add "seq", seqs

    Set byGroup = NewDict()
    Set byGroupKey = NewDict()
    Set byCode = NewDict()

    ' 第一遍：按行保序建分组（首次出现顺序）并分配看板 1
    For Each row In rows
        g = TR_GroupKey(row, rulesObj)
        If KC_IsGrouped(g) Then
            gkey = KC_Canon(g)
            If Not byGroup.Exists(gkey) Then
                Set rs = New Collection
                byGroup.Add gkey, rs
                byGroupKey.Add gkey, KC_CacheKey(g)
            End If
            Set rs = byGroup(gkey)
            rs.Add row
        End If
        key1 = KC_RowStr(row, "图纸号", "")
        If Not byCode.Exists(key1) Then byCode.Add key1, KC_Code(state, "1", key1)
        row("看板号1") = byCode(key1)
    Next row

    ' 第二遍：每个分组分配看板 2/3（按 byGroup 的插入顺序）
    For Each lv In byGroup.Keys
        gkey = CStr(lv)
        Set rs = byGroup(gkey)
        cat = RL_Category(KC_RowStr(rs(1), "材料名称", ""), rulesObj)
        key2 = CStr(byGroupKey(gkey))
        level2 = KC_Code(state, "2", key2)
        level3 = KC_GroupLevel3(state, rs, key2, points, rulesObj)
        For Each row In rs
            row("看板号2") = level2
            row("看板号3") = level3
            row("看板号4") = "-"
        Next row
    Next lv

    ' 单线/双绞线等不在 grouped_categories 的行：只有看板 1
    Set grouped = RL_GroupedCats(rulesObj)
    For Each row In rows
        cat = RL_Category(KC_RowStr(row, "材料名称", ""), rulesObj)
        If Not grouped.Exists(cat) Then
            row("看板号2") = "-"
            row("看板号3") = "-"
            row("看板号4") = "-"
        End If
    Next row

    placeholderUsed = CBool(state("placeholderUsed"))
    If placeholderUsed Then
        issues.Add KC_MakeIssue("warn", "KANBAN_PLACEHOLDER", "看板号地址系统数据未提供：看板号 1~3 已生成占位码（" & CStr(state("pattern")) & "），不可直接投产", Empty, "看板号")
    End If
    If addrPresent Then
        missing = ""
        For Each lv In Array("1", "2", "3")
            If KC_CacheHasMissing(levels(CStr(lv))) Then
                If Len(missing) > 0 Then missing = missing & "、"
                missing = missing & CStr(lv)
            End If
        Next lv
        If Len(missing) > 0 Then
            issues.Add KC_MakeIssue("warn", "KANBAN_NOT_FOUND", "地址数据里缺少看板 " & missing & " 的编码", Empty, "看板号")
        End If
    End If
    Set KC_Assign = issues
End Function

' 看板 3：点位表显式指定优先；否则按复杂焊点规则自动判。
Private Function KC_GroupLevel3(ByVal state As Object, ByVal rs As Collection, ByVal cacheKey As String, ByVal points As Object, ByVal rulesObj As Object) As String
    Dim explicitAny As Boolean, explicit3 As Boolean
    Dim weld As Object, row As Object, info As Object
    Dim weldCode As String, lvTxt As String, part As Variant
    Dim parts As Variant, p As Variant
    explicitAny = False
    explicit3 = False
    If Not points Is Nothing Then
        Set weld = KC_DictOrEmpty(points, "weld")
        If weld.Count > 0 Then
            For Each row In rs
                parts = Split(KC_RowStr(row, "焊点代号", ""), "&")
                For Each p In parts
                    weldCode = UCase$(PyStrip(CStr(p)))
                    If Len(weldCode) > 0 And weldCode <> "-" Then
                        If weld.Exists(weldCode) Then
                            Set info = Nothing
                            If IsObject(weld(weldCode)) Then
                                If TypeName(weld(weldCode)) = "Dictionary" Then Set info = weld(weldCode)
                            End If
                            If Not info Is Nothing Then
                                If info.Count > 0 Then
                                    lvTxt = KC_RowStr(info, "level", "")
                                    If lvTxt = "2" Or lvTxt = "3" Then
                                        explicitAny = True
                                        If lvTxt = "3" Then explicit3 = True
                                    End If
                                End If
                            End If
                        End If
                    End If
                Next p
            Next row
        End If
    End If
    If explicitAny Then
        If explicit3 Then KC_GroupLevel3 = KC_Code(state, "3", cacheKey) Else KC_GroupLevel3 = "-"
    Else
        If KC_IsComplex(rs, rulesObj) Then KC_GroupLevel3 = KC_Code(state, "3", cacheKey) Else KC_GroupLevel3 = "-"
    End If
End Function

' 复杂焊点：类别命中，或最大线径 >= min_gauge。
Private Function KC_IsComplex(ByVal rs As Collection, ByVal rulesObj As Object) As Boolean
    Dim cr As Object, cats As Variant, row As Object
    Dim i As Long, rmat As String, rcat As String
    Dim minG As Double, best As Double, txt As String, dv As Double
    Set cr = KC_DictOrEmpty(rulesObj, "complex_weld")
    cats = Empty
    If cr.Exists("contains_categories") Then cats = cr("contains_categories")
    minG = 2.5
    If cr.Exists("min_gauge") Then
        If Not IsEmpty(cr("min_gauge")) And Not IsNull(cr("min_gauge")) Then minG = CDbl(cr("min_gauge"))
    End If
    If IsArray(cats) Then
        For Each row In rs
            rmat = KC_RowStr(row, "材料名称", "")
            rcat = RL_Category(rmat, rulesObj)
            For i = LBound(cats) To UBound(cats)
                If CStr(cats(i)) = rcat Then KC_IsComplex = True: Exit Function
            Next i
        Next row
    End If
    best = 0#
    For Each row In rs
        txt = KC_RowStr(row, "规格", "0")
        If Len(txt) > 0 Then
            On Error Resume Next
            If IsNumeric(txt) Then
                dv = CDbl(txt)
                If Err.Number = 0 Then
                    If dv > best Then best = dv
                End If
            End If
            Err.Clear
            On Error GoTo 0
        End If
    Next row
    KC_IsComplex = (best >= minG)
End Function

' 项目号：按 kanban.project_from 从 meta 字段切片；失败用 fallback。
Private Function KC_ProjectCode(ByVal meta As Object, ByVal kanban As Object) As String
    Dim rule As Object, raw As String, sl As Variant
    Dim fieldName As String, code As String
    Dim p1 As Long, p2 As Long, n As Long, stPos As Long
    Set rule = KC_DictOrEmpty(kanban, "project_from")
    fieldName = KC_TextOr(rule, "field", "图纸号")
    raw = ""
    If Not meta Is Nothing Then
        If meta.Exists(fieldName) Then
            If Not IsObject(meta(fieldName)) Then
                If Truthy(meta(fieldName)) Then raw = CStr(meta(fieldName))
            End If
        End If
    End If
    code = ""
    If Len(raw) > 0 And rule.Exists("slice") Then
        sl = rule("slice")
        If IsArray(sl) Then
            If Not ArrIsEmpty(sl) Then
                If UBound(sl) - LBound(sl) + 1 = 2 Then
                    On Error Resume Next
                    p1 = CLng(sl(LBound(sl)))
                    p2 = CLng(sl(LBound(sl) + 1))
                    If Err.Number = 0 Then
                        n = p2 - p1
                        If n > 0 Then
                            stPos = p1
                            If stPos < 0 Then stPos = Len(raw) + stPos
                            If stPos < 0 Then stPos = 0
                            If stPos < Len(raw) Then code = Mid$(raw, stPos + 1, n)
                        End If
                    End If
                    Err.Clear
                    On Error GoTo 0
                End If
            End If
        End If
    End If
    If Len(code) > 0 Then
        KC_ProjectCode = code
    Else
        KC_ProjectCode = KC_TextOr(rule, "fallback", "00000")
    End If
End Function

Private Function KC_Code(ByRef state As Object, ByVal lv As String, ByVal cacheKey As String) As String
    Dim levels As Object, cache As Object, seqs As Object
    Dim code As String, seq As Long
    Set levels = state("levels")
    Set cache = levels(lv)
    If cache.Exists(cacheKey) Then
        KC_Code = CStr(cache(cacheKey))
        Exit Function
    End If
    code = ""
    If CBool(state("lookupProvided")) Then code = KC_LookupCode(state, lv, cacheKey)
    If Len(code) = 0 Then
        If CBool(state("addressPresent")) Then
            code = "-"
        Else
            state("placeholderUsed") = True
            Set seqs = state("seq")
            seq = CLng(seqs(lv))
            seqs(lv) = CLng(seq + 1)
            code = KC_FormatCode(CStr(state("pattern")), lv, CStr(state("project")), CStr(state("area")), seq)
        End If
    End If
    cache.Add cacheKey, code
    KC_Code = code
End Function

Private Function KC_FormatCode(ByVal pat As String, ByVal lv As String, ByVal project As String, ByVal area As String, ByVal seq As Long) As String
    Dim s As String, seqTxt As String
    seqTxt = CStr(seq)
    If Len(seqTxt) < 5 Then seqTxt = String$(5 - Len(seqTxt), "0") & seqTxt
    s = pat
    s = Replace(s, "{level}", lv)
    s = Replace(s, "{project}", project)
    s = Replace(s, "{area}", area)
    s = Replace(s, "{seq:05d}", seqTxt)
    s = Replace(s, "{seq}", seqTxt)
    KC_FormatCode = s
End Function

' 可选的地址编码回调查找（当前规则不启用）。支持的形态：
' 1) Dictionary: level -> {key: code}；2) Dictionary: "level|key" -> code；3) Dictionary: key -> code；
' 4) 字符串（Public 函数名）：Application.Run(fn, level, key)。查不到/出错返回空串。
Private Function KC_LookupCode(ByVal state As Object, ByVal lv As String, ByVal cacheKey As String) As String
    Dim lk As Variant, subObj As Object, fn As String, code As String
    code = ""
    If IsObject(state("lookup")) Then
        Set lk = state("lookup")
        If TypeName(lk) = "Dictionary" Then
            If lk.Exists(lv) Then
                If IsObject(lk(lv)) Then
                    If TypeName(lk(lv)) = "Dictionary" Then
                        Set subObj = lk(lv)
                        If subObj.Exists(cacheKey) Then code = CStr(subObj(cacheKey))
                    End If
                End If
            End If
            If Len(code) = 0 Then
                If lk.Exists(lv & "|" & cacheKey) Then
                    code = CStr(lk(lv & "|" & cacheKey))
                ElseIf lk.Exists(cacheKey) Then
                    code = CStr(lk(cacheKey))
                End If
            End If
        End If
    ElseIf VarType(state("lookup")) = vbString Then
        fn = CStr(state("lookup"))
        On Error Resume Next
        code = CStr(Application.Run(fn, lv, cacheKey))
        If Err.Number <> 0 Then code = "": Err.Clear
        On Error GoTo 0
    End If
    KC_LookupCode = code
End Function

Private Function KC_CacheHasMissing(ByVal cache As Object) As Boolean
    Dim v As Variant
    For Each v In cache.Items
        If CStr(v) = "-" Then KC_CacheHasMissing = True: Exit Function
    Next v
End Function

' 分组键 Canon：递归、类型标记、长度前缀，保证不同嵌套 tuple 不会撞键。
Private Function KC_Canon(ByVal v As Variant) As String
    Dim s As String, i As Long, n As Long, t As Long
    If IsArray(v) Then
        If ArrIsEmpty(v) Then KC_Canon = "A0:": Exit Function
        n = UBound(v) - LBound(v) + 1
        s = "A" & CStr(n) & ":"
        For i = LBound(v) To UBound(v)
            s = s & KC_Canon(v(i))
        Next i
        KC_Canon = s
        Exit Function
    End If
    If IsObject(v) Then
        If v Is Nothing Then KC_Canon = "Z" Else KC_Canon = "O" & TypeName(v)
        Exit Function
    End If
    If IsEmpty(v) Then
        KC_Canon = "E"
        Exit Function
    End If
    If IsNull(v) Then
        KC_Canon = "N"
        Exit Function
    End If
    t = VarType(v)
    If t = vbString Then
        s = CStr(v)
        KC_Canon = "S" & CStr(Len(s)) & ":" & s
    ElseIf t = vbBoolean Then
        If CBool(v) Then KC_Canon = "BT" Else KC_Canon = "BF"
    Else
        KC_Canon = "V" & CStr(t) & ":" & CStr(v)
    End If
End Function

' 编码缓存键：扁平分组的普通键沿用 Python 的 "|".join(map(str,g))；
' 含嵌套元组的分组用带前缀的 Canon，既唯一又不会与普通字符串键混淆。
Private Function KC_CacheKey(ByVal g As Variant) As String
    Dim i As Long, s As String, flat As Boolean
    If IsArray(g) Then
        flat = True
        For i = LBound(g) To UBound(g)
            If IsArray(g(i)) Then flat = False: Exit For
            If IsObject(g(i)) Then flat = False: Exit For
        Next i
        If flat Then
            s = ""
            For i = LBound(g) To UBound(g)
                If i > LBound(g) Then s = s & "|"
                s = s & KC_ScalarStr(g(i))
            Next i
            KC_CacheKey = s
            Exit Function
        End If
    End If
    KC_CacheKey = ChrW(31) & KC_Canon(g)
End Function

Private Function KC_ScalarStr(ByVal v As Variant) As String
    If IsEmpty(v) Or IsNull(v) Then KC_ScalarStr = "" Else KC_ScalarStr = CStr(v)
End Function

Private Function KC_IsGrouped(ByVal g As Variant) As Boolean
    If IsEmpty(g) Or IsNull(g) Then Exit Function
    If IsObject(g) Then
        If g Is Nothing Then Exit Function
    End If
    KC_IsGrouped = True
End Function

Private Function KC_DictOrEmpty(ByVal parent As Object, ByVal key As String) As Object
    If parent Is Nothing Then Set KC_DictOrEmpty = NewDict(): Exit Function
    If Not parent.Exists(key) Then Set KC_DictOrEmpty = NewDict(): Exit Function
    If IsObject(parent(key)) Then
        If TypeName(parent(key)) = "Dictionary" Then Set KC_DictOrEmpty = parent(key): Exit Function
    End If
    Set KC_DictOrEmpty = NewDict()
End Function

Private Function KC_TextOr(ByVal d As Object, ByVal key As String, ByVal def As String) As String
    If d Is Nothing Then KC_TextOr = def: Exit Function
    If Not d.Exists(key) Then KC_TextOr = def: Exit Function
    If IsObject(d(key)) Then KC_TextOr = def: Exit Function
    If IsEmpty(d(key)) Or IsNull(d(key)) Then KC_TextOr = def Else KC_TextOr = CStr(d(key))
End Function

Private Function KC_RowStr(ByVal row As Object, ByVal key As String, ByVal def As String) As String
    If row Is Nothing Then KC_RowStr = def: Exit Function
    If Not row.Exists(key) Then KC_RowStr = def: Exit Function
    If IsObject(row(key)) Then KC_RowStr = def: Exit Function
    If IsEmpty(row(key)) Or IsNull(row(key)) Then KC_RowStr = "" Else KC_RowStr = CStr(row(key))
End Function

Private Function KC_MakeIssue(ByVal level As String, ByVal code As String, ByVal message As String, ByVal srcRow As Variant, ByVal fieldVal As Variant) As Object
    Dim d As Object
    Set d = NewDict()
    d.Add "level", level
    d.Add "code", code
    d.Add "message", message
    d.Add "src_row", srcRow
    d.Add "field", fieldVal
    d.Add "sheet", ""
    Set KC_MakeIssue = d
End Function
