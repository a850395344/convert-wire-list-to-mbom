Option Explicit

' wire2mbom 表格宏 · 核心转换（core/transform.py 移植）
' 线表 WireRecord(Dictionary) -> MBOM 行(Dictionary, 43 业务列 + _ 内部键)
' 依赖 mUtil（NewDict/CloneDict/CellText/PyStrip/ArrJoin/CmpVariant...）、
' mConfig（CFG_RulesObject）、mRules（RL_*）、mGround（GR_ApplyGroundGrouping）。

Private Const TR_NULL As String = "-"
Private Const TR_ME_VERIFY_PRE_LEN As String = "需要ME验证后填写"
Private Const TR_ASM_NO_CUT_TAG As String = "总成，不开线"
Private gTR_TwRx As Object
Private gTR_NumRx As Object

' 备注加工：总成不开线类（气囊总成/天线/原备注含“总成”或“不开线”）追加“总成，不开线”，已有则不重复。
Private Function TR_FormatAssemblyNote(ByVal noteRaw As String, ByVal isAsm As Boolean) As String
    Dim s As String
    s = PyStrip(noteRaw)
    If Not isAsm Then
        If Len(s) > 0 Then TR_FormatAssemblyNote = s Else TR_FormatAssemblyNote = TR_NULL
        Exit Function
    End If
    If Len(s) = 0 Or s = TR_NULL Then
        TR_FormatAssemblyNote = TR_ASM_NO_CUT_TAG
    ElseIf InStr(1, s, "不开线", vbBinaryCompare) > 0 Then
        TR_FormatAssemblyNote = s
    Else
        TR_FormatAssemblyNote = s & "；" & TR_ASM_NO_CUT_TAG
    End If
End Function

Private Function TR_Rules(ByVal rulesObj As Object) As Object
    If rulesObj Is Nothing Then
        Set TR_Rules = CFG_RulesObject()
    Else
        Set TR_Rules = rulesObj
    End If
End Function

' Python str(v or "")：空/None/False/0 返回 ""；字符串保持原样。
Private Function TR_RawStr(ByVal v As Variant) As String
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    If IsObject(v) Then Exit Function
    If IsArray(v) Then Exit Function
    If VarType(v) = vbBoolean Then
        If CBool(v) Then TR_RawStr = "True" Else TR_RawStr = "False"
        Exit Function
    End If
    If VarType(v) = vbString Then
        TR_RawStr = CStr(v)
        Exit Function
    End If
    If IsNumType(v) Then
        TR_RawStr = CellText(v)
        Exit Function
    End If
    TR_RawStr = CStr(v)
End Function

' 业务文本：真值转 CellText（字符串会按 Python strip 口径去掉首尾空白）。
Private Function TR_TxtOrEmpty(ByVal v As Variant) As String
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    If IsObject(v) Then Exit Function
    If IsArray(v) Then Exit Function
    If VarType(v) = vbBoolean Then
        If Not CBool(v) Then Exit Function
    ElseIf IsNumType(v) Then
        If CDbl(v) = 0# Then Exit Function
    End If
    TR_TxtOrEmpty = CellText(v)
End Function

Private Function TR_Bool(ByVal v As Variant) As Boolean
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    If VarType(v) = vbBoolean Then
        TR_Bool = CBool(v)
    ElseIf IsNumType(v) Then
        TR_Bool = (CDbl(v) <> 0#)
    ElseIf VarType(v) = vbString Then
        TR_Bool = (Len(CStr(v)) > 0)
    End If
End Function

Private Function TR_FRaw(ByVal f As Object, ByVal k As String) As String
    If f Is Nothing Then Exit Function
    If Not f.Exists(k) Then Exit Function
    TR_FRaw = TR_RawStr(f(k))
End Function

Private Function TR_FValOrNull(ByVal f As Object, ByVal k As String) As String
    If f Is Nothing Then
        TR_FValOrNull = TR_NULL
        Exit Function
    End If
    If f.Exists(k) Then
        If Truthy(f(k)) Then
            Dim s As String
            s = CellText(f(k))
            If Len(s) > 0 Then
                TR_FValOrNull = s
                Exit Function
            End If
        End If
    End If
    TR_FValOrNull = TR_NULL
End Function

Private Function TR_FArg(ByVal f As Object, ByVal k As String) As Variant
    If f Is Nothing Then Exit Function
    If f.Exists(k) Then TR_FArg = f(k)
End Function

Private Function TR_FTruthy(ByVal f As Object, ByVal k As String) As Boolean
    If f Is Nothing Then Exit Function
    If Not f.Exists(k) Then Exit Function
    TR_FTruthy = Truthy(f(k))
End Function

Private Function TR_RowGet(ByVal row As Object, ByVal k As String) As Variant
    If row Is Nothing Then Exit Function
    If row.Exists(k) Then TR_RowGet = row(k)
End Function

Private Function TR_RowRaw(ByVal row As Object, ByVal k As String) As String
    If row Is Nothing Then Exit Function
    If Not row.Exists(k) Then Exit Function
    TR_RowRaw = TR_RawStr(row(k))
End Function

Private Function TR_RowTruthy(ByVal row As Object, ByVal k As String) As Boolean
    If row Is Nothing Then Exit Function
    If Not row.Exists(k) Then Exit Function
    TR_RowTruthy = Truthy(row(k))
End Function

Private Function TR_RowFirstStr(ByVal row As Object, ByVal keys As Variant) As String
    Dim i As Long
    If row Is Nothing Then Exit Function
    For i = LBound(keys) To UBound(keys)
        If row.Exists(CStr(keys(i))) Then
            If Truthy(row(CStr(keys(i)))) Then
                TR_RowFirstStr = TR_RawStr(row(CStr(keys(i))))
                Exit Function
            End If
        End If
    Next i
End Function

Private Function TR_ArrLen(ByVal arr As Variant) As Long
    On Error GoTo ZeroLen
    If IsArray(arr) Then TR_ArrLen = UBound(arr) - LBound(arr) + 1
    Exit Function
ZeroLen:
    TR_ArrLen = 0
End Function

Private Function TR_SeqLen(ByVal v As Variant) As Long
    If IsObject(v) Then
        If TypeName(v) = "Collection" Then TR_SeqLen = v.Count
        Exit Function
    End If
    If IsArray(v) Then
        If Not ArrIsEmpty(v) Then TR_SeqLen = UBound(v) - LBound(v) + 1
        Exit Function
    End If
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    If VarType(v) = vbString Then
        If Len(v) > 0 Then TR_SeqLen = 1
    ElseIf IsNumType(v) Then
        If CDbl(v) <> 0# Then TR_SeqLen = 1
    End If
End Function

Private Function TR_IsZeroPattern(ByVal pat As Variant) As Boolean
    Dim s As String, i As Long
    s = TR_RawStr(pat)
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        If Mid$(s, i, 1) <> "0" Then Exit Function
    Next i
    TR_IsZeroPattern = True
End Function

Private Function TR_PatToVariants(ByVal pat As String) As Variant
    Dim n As Long, i As Long
    If Len(pat) = 0 Then
        TR_PatToVariants = Array()
        Exit Function
    End If
    n = Len(pat)
    Dim a() As Variant
    ReDim a(0 To n - 1)
    For i = 1 To n
        If Mid$(pat, i, 1) = "1" Then
            a(i - 1) = "X"
        Else
            a(i - 1) = TR_NULL
        End If
    Next i
    TR_PatToVariants = a
End Function

Private Function TR_FlagsFromSet(ByVal count As Long, ByVal active As Object) As Variant
    If count <= 0 Then
        TR_FlagsFromSet = Array()
        Exit Function
    End If
    Dim a() As Variant
    ReDim a(0 To count - 1)
    Dim j As Long
    For j = 0 To count - 1
        If active.Exists(j) Then
            a(j) = "X"
        Else
            a(j) = TR_NULL
        End If
    Next j
    TR_FlagsFromSet = a
End Function

Private Function TR_TryFloat(ByVal s As String, ByRef d As Double) As Boolean
    Dim t As String
    t = PyStrip(s)
    If Len(t) = 0 Then Exit Function
    If gTR_NumRx Is Nothing Then
        Set gTR_NumRx = NewRegex("^[+-]?([0-9]+(\.[0-9]*)?|\.[0-9]+)([eE][+-]?[0-9]+)?$", False, False)
    End If
    If Not gTR_NumRx.Test(t) Then Exit Function
    On Error GoTo BadNum
    d = CDbl(t)
    TR_TryFloat = True
    Exit Function
BadNum:
    TR_TryFloat = False
End Function

' 绞合线自然排序键：返回 (组, 前缀, 数字, 原文) 的四元 Variant 数组。
Private Function TR_TwSortKey(ByVal tw As Variant) As Variant
    Dim text As String
    text = UCase$(PyStrip(TR_RawStr(tw)))
    If Len(text) = 0 Then
        TR_TwSortKey = Array(1, "", 0, "")
        Exit Function
    End If
    If gTR_TwRx Is Nothing Then
        Set gTR_TwRx = NewRegex("^([A-Z]*)[-_ ]?([0-9]+)", False, False)
    End If
    Dim ms As Object
    Set ms = gTR_TwRx.Execute(text)
    If ms.Count > 0 Then
        Dim g1 As String, numText As String
        Dim numVal As Variant
        g1 = ms(0).SubMatches(0)
        numText = ms(0).SubMatches(1)
        Do While Len(numText) > 1 And Left$(numText, 1) = "0"
            numText = Mid$(numText, 2)
        Loop
        If Len(numText) > 9 Then
            numVal = CDbl(numText)
        Else
            numVal = CLng(numText)
        End If
        TR_TwSortKey = Array(0, g1, numVal, text)
    Else
        TR_TwSortKey = Array(0, text, 0, text)
    End If
End Function

Private Function TR_CountChar(ByVal s As String, ByVal ch As String) As Long
    TR_CountChar = Len(s) - Len(Replace(s, ch, ""))
End Function

Private Function TR_BitOr(ByVal a As String, ByVal b As String) As String
    Dim n As Long, i As Long, s As String
    n = Len(a)
    If Len(b) < n Then n = Len(b)
    For i = 1 To n
        If Mid$(a, i, 1) = "1" Or Mid$(b, i, 1) = "1" Then
            s = s & "1"
        Else
            s = s & "0"
        End If
    Next i
    TR_BitOr = s
End Function

Private Function TR_BitNot(ByVal a As String) As String
    Dim i As Long, s As String
    For i = 1 To Len(a)
        If Mid$(a, i, 1) = "1" Then s = s & "0" Else s = s & "1"
    Next i
    TR_BitNot = s
End Function

Private Function TR_BitRest(ByVal a As String, ByVal b As String) As String
    Dim n As Long, i As Long, s As String
    n = Len(a)
    If Len(b) < n Then n = Len(b)
    For i = 1 To n
        If Mid$(a, i, 1) = "1" And Mid$(b, i, 1) = "0" Then s = s & "1" Else s = s & "0"
    Next i
    TR_BitRest = s
End Function

Private Function TR_SortedKeys(ByVal d As Object) As Variant
    Dim n As Long, i As Long
    Dim tmp() As Variant
    Dim k As Variant
    n = d.Count
    If n = 0 Then
        TR_SortedKeys = Array()
        Exit Function
    End If
    ReDim tmp(0 To n - 1)
    i = 0
    For Each k In d.Keys
        tmp(i) = CStr(k)
        i = i + 1
    Next k
    TR_SortedKeys = SortStringArray(tmp)
End Function

Private Sub TR_SortLongs(ByRef a() As Long)
    Dim i As Long, j As Long, v As Long
    If UBound(a) < LBound(a) Then Exit Sub
    For i = LBound(a) + 1 To UBound(a)
        v = a(i)
        j = i - 1
        Do While j >= LBound(a)
            If a(j) <= v Then Exit Do
            a(j + 1) = a(j)
            j = j - 1
        Loop
        a(j + 1) = v
    Next i
End Sub

Private Function TR_PointsWeldTable(ByVal points As Object) As Object
    If points Is Nothing Then Exit Function
    If Not points.Exists("weld") Then Exit Function
    If TypeName(points("weld")) = "Dictionary" Then Set TR_PointsWeldTable = points("weld")
End Function

Private Function TR_DictText(ByVal d As Object, ByVal k As String) As String
    If d Is Nothing Then Exit Function
    If Not d.Exists(k) Then Exit Function
    TR_DictText = UCase$(PyStrip(TR_TxtOrEmpty(d(k))))
End Function

' 返回 Array(焊点代号, 焊点方向)。
Public Function TR_WeldOf(ByVal rec As Object, Optional ByVal rulesObj As Object = Nothing, Optional ByVal points As Object = Nothing) As Variant
    Dim rules As Object
    W2M_Trace "TR_WeldOf: start"
    Set rules = TR_Rules(rulesObj)
    Dim sep As String
    sep = "&"
    If rules.Exists("weld") Then
        Dim wdict As Object
        If TypeName(rules("weld")) = "Dictionary" Then
            Set wdict = rules("weld")
            If wdict.Exists("bridge_separator") Then sep = CStr(wdict("bridge_separator"))
        End If
    End If
    Dim f As Object
    W2M_Trace "TR_WeldOf: rules and sep=" & sep
    Set f = rec("fields")
    Dim codes As Collection, dirs As Collection
    Set codes = New Collection
    Set dirs = New Collection
    W2M_Trace "TR_WeldOf: reading weld flags"
    If TR_Bool(rec("left_weld")) Then
        codes.Add TR_FRaw(f, "左标号")
        dirs.Add UCase$(PyStrip(TR_FRaw(f, "左孔位")))
    End If
    If TR_Bool(rec("right_weld")) Then
        codes.Add TR_FRaw(f, "右标号")
        dirs.Add UCase$(PyStrip(TR_FRaw(f, "右孔位")))
    End If
    If codes.Count > 0 Then
        W2M_Trace "TR_WeldOf: endpoint weld codes count=" & CStr(codes.Count)
        Dim i As Long
        Dim carr() As Variant, darr() As Variant
        ReDim carr(0 To codes.Count - 1)
        ReDim darr(0 To dirs.Count - 1)
        For i = 1 To codes.Count
            If Len(CStr(codes(i))) = 0 Then
                carr(i - 1) = TR_NULL
            Else
                carr(i - 1) = CStr(codes(i))
            End If
            darr(i - 1) = CStr(dirs(i))
        Next i
        TR_WeldOf = Array(JoinExact(carr, sep), JoinExact(darr, sep))
        Exit Function
    End If
    Dim pw As Object, info As Object, iv As Variant, d As String
    Set pw = TR_PointsWeldTable(points)
    ' 点位表能识别压接点：左/右标号本身是压接点时，按压接处理（不参考备注）。
    If Not pw Is Nothing Then
        Dim fn As String
        For i = 1 To 2
            If i = 1 Then fn = "左标号" Else fn = "右标号"
            Dim lab As String
            lab = UCase$(PyStrip(TR_FRaw(f, fn)))
            If Len(lab) > 0 Then
                If pw.Exists(lab) Then
                    Set info = Nothing
                    iv = pw(lab)
                    If IsObject(iv) Then Set info = iv
                    d = TR_DictText(info, "dir")
                    If Len(d) = 0 Then
                        If fn = "右标号" Then
                            d = "R"
                        Else
                            d = "L"
                        End If
                    End If
                    TR_WeldOf = Array(lab, d)
                    Exit Function
                End If
            End If
        Next i
    End If
    TR_WeldOf = Array(TR_NULL, TR_NULL)
End Function

' 严格按 sep 连接全部元素（保留空串段），对应 Python str.join。
Private Function JoinExact(ByVal arr As Variant, ByVal sep As String) As String
    Dim i As Long, s As String
    If Not IsArray(arr) Then Exit Function
    For i = LBound(arr) To UBound(arr)
        If i > LBound(arr) Then s = s & sep
        s = s & CStr(arr(i))
    Next i
    JoinExact = s
End Function

' ---------------------------------------------------------------- 焊点/过桥
' 屏蔽线 / 屏蔽层引线连到的压接点 -> 屏蔽 MC（支持沿压接点连通图传递）。
Public Function TR_ShieldPressMap(ByVal records As Collection, ByVal rulesObj As Object, ByVal points As Object) As Object
    Dim rules As Object
    Set rules = TR_Rules(rulesObj)
    Dim pointMc As Object, adj As Object, gndDict As Object
    Set pointMc = NewDict()
    Set adj = NewDict()
    Set gndDict = Nothing
    If Not points Is Nothing Then
        If points.Exists("ground") Then
            If TypeName(points("ground")) = "Dictionary" Then Set gndDict = points("ground")
        End If
    End If

    Dim queue As Collection
    Set queue = New Collection
    Dim rec As Object, f As Object, patStr As String
    Dim hasWeld As Boolean, mat As String, cat As String, mc As String, code As String
    Dim wd As Variant, parts As Variant, pts As Collection, i As Long, j As Long, part As String
    Dim pA As String, pB As String, adjSet As Object, skipCat As Boolean

    For Each rec In records
        patStr = TR_RawStr(rec("pattern"))
        If Not TR_IsZeroPattern(patStr) Then
            Set f = rec("fields")
            hasWeld = TR_Bool(rec("left_weld")) Or TR_Bool(rec("right_weld"))
            mat = RL_ClassifyMaterial(f, hasWeld, rules)
            cat = RL_Category(mat, rules)
            skipCat = (cat = "双绞压接线" Or cat = "天线" Or cat = "气囊总成" Or cat = "铝线")
            If Not skipCat Then
                mc = PyStrip(TR_FRaw(f, "绞合线"))
                wd = TR_WeldOf(rec, rules, points)
                code = CStr(wd(0))
                If code <> "" And code <> TR_NULL Then
                    Set pts = New Collection
                    parts = Split(code, "&")
                    For i = LBound(parts) To UBound(parts)
                        part = UCase$(PyStrip(CStr(parts(i))))
                        If Len(part) > 0 And part <> TR_NULL Then
                            If gndDict Is Nothing Then
                                pts.Add part
                            ElseIf Not gndDict.Exists(part) Then
                                pts.Add part
                            End If
                        End If
                    Next i
                    If pts.Count > 0 Then
                        If (cat = "屏蔽线" Or cat = "屏蔽层引线") And Len(mc) > 0 Then
                            For i = 1 To pts.Count
                                pA = CStr(pts(i))
                                If Not pointMc.Exists(pA) Then
                                    pointMc.Add pA, mc
                                    queue.Add pA
                                End If
                            Next i
                        ElseIf pts.Count >= 2 Then
                            For i = 1 To pts.Count
                                pA = CStr(pts(i))
                                If Not adj.Exists(pA) Then adj.Add pA, NewDict()
                                Set adjSet = adj(pA)
                                For j = 1 To pts.Count
                                    If i <> j Then adjSet(CStr(pts(j))) = True
                                Next j
                            Next i
                        End If
                    End If
                End If
            End If
        End If
    Next rec

    Dim qIdx As Long, curP As String, curMc As String, nxtK As Variant
    qIdx = 1
    Do While qIdx <= queue.Count
        curP = CStr(queue(qIdx))
        qIdx = qIdx + 1
        curMc = CStr(pointMc(curP))
        If adj.Exists(curP) Then
            Set adjSet = adj(curP)
            For Each nxtK In adjSet.Keys
                pB = CStr(nxtK)
                If Not pointMc.Exists(pB) Then
                    pointMc.Add pB, curMc
                    queue.Add pB
                End If
            Next nxtK
        End If
    Loop
    W2M_Trace "TR_ShieldPressMap: done points=" & CStr(pointMc.Count)
    Set TR_ShieldPressMap = pointMc
End Function

Private Function TR_ObjInCol(ByVal col As Collection, ByVal obj As Object) As Boolean
    Dim x As Object
    For Each x In col
        If x Is obj Then
            TR_ObjInCol = True
            Exit Function
        End If
    Next x
End Function

Private Function TR_CoverUnion(ByVal wirePat As String, ByVal minimal As Object, ByVal n As Long) As String
    Dim cov As String
    cov = String$(n, "0")
    Dim gp As Variant
    For Each gp In minimal.Keys
        If RL_PatSub(wirePat, CStr(gp)) Then cov = TR_BitOr(cov, CStr(gp))
    Next gp
    TR_CoverUnion = cov
End Function

' 一个焊点：按配置组展开，通用线复制到每组，超集线立剩余变体组，覆盖不到的立 leftover 组。
Private Function TR_ExpandWeld(ByVal rs As Collection, ByVal rules As Object) As Collection
    Dim first As Object
    Set first = rs(1)
    Dim n As Long
    n = Len(TR_RowRaw(first, "_pat"))
    Dim FULL As String, ZERO As String
    FULL = String$(n, "1")
    ZERO = String$(n, "0")
    Dim r As Object, pat As String
    Dim zeroRows As Collection
    Set zeroRows = New Collection
    Dim effective As Object
    Set effective = NewDict()
    For Each r In rs
        pat = TR_RowRaw(r, "_pat")
        If Len(pat) = 0 Or pat = ZERO Then zeroRows.Add r
        If Len(pat) > 0 And pat <> ZERO Then effective(pat) = True
    Next r
    Dim specific As Object
    Set specific = NewDict()
    Dim k As Variant
    For Each k In effective.Keys
        If CStr(k) <> FULL Then specific(CStr(k)) = True
    Next k
    Dim minimal As Object
    Set minimal = NewDict()
    For Each k In specific.Keys
        Dim p As String, q As Variant, qs As String
        Dim dominated As Boolean
        p = CStr(k)
        dominated = False
        For Each q In specific.Keys
            qs = CStr(q)
            If qs <> p Then
                If RL_PatSub(p, qs) Then
                    dominated = True
                    Exit For
                End If
            End If
        Next q
        If Not dominated Then minimal(p) = True
    Next k
    Dim out As Collection
    Set out = New Collection
    Dim nr As Object
    If minimal.Count = 0 Then
        ' 只有通用线/空标记线
        For Each r In rs
            Set nr = CloneDict(r)
            pat = TR_RowRaw(r, "_pat")
            If Len(pat) > 0 Then
                nr("_grp_pat") = pat
            Else
                nr("_grp_pat") = FULL
            End If
            nr("_pat_zero") = CBool(Len(pat) = 0 Or pat = ZERO)
            out.Add nr
        Next r
        Set TR_ExpandWeld = out
        Exit Function
    End If

    Dim gp As Variant
    Dim covered As String
    covered = ZERO
    For Each gp In minimal.Keys
        covered = TR_BitOr(covered, CStr(gp))
    Next gp
    Dim remPat As String
    remPat = ""
    If covered <> FULL Then remPat = TR_BitNot(covered)

    Dim fullRows As Collection
    Set fullRows = New Collection
    For Each r In rs
        pat = TR_RowRaw(r, "_pat")
        If pat = FULL Then fullRows.Add r
    Next r

    Dim groups As Collection
    Set groups = New Collection
    Dim gd As Object
    Dim members As Collection
    Dim minList As Variant
    minList = TR_SortedKeys(minimal)
    Dim zeroPending As Boolean
    zeroPending = (zeroRows.Count > 0)
    Dim gi As Long
    For gi = LBound(minList) To UBound(minList)
        gp = CStr(minList(gi))
        Set members = New Collection
        For Each r In fullRows
            members.Add r
        Next r
        For Each r In rs
            pat = TR_RowRaw(r, "_pat")
            If Len(pat) > 0 And pat <> FULL Then
                If RL_PatSub(pat, CStr(gp)) Then members.Add r
            End If
        Next r
        If zeroPending Then
            For Each r In zeroRows
                members.Add r
            Next r
            zeroPending = False
        End If
        Set gd = NewDict()
        gd.Add "pat", CStr(gp)
        gd.Add "rows", members
        groups.Add gd
    Next gi
    If Len(remPat) > 0 And fullRows.Count > 0 Then
        Set members = New Collection
        For Each r In fullRows
            members.Add r
        Next r
        Set gd = NewDict()
        gd.Add "pat", remPat
        gd.Add "rows", members
        groups.Add gd
    End If
    Dim leftover As Object
    Set leftover = NewDict()
    For Each r In rs
        pat = TR_RowRaw(r, "_pat")
        If Len(pat) > 0 And pat <> ZERO And pat <> FULL Then
            Dim cu As String
            cu = TR_CoverUnion(pat, minimal, n)
            If cu <> pat Then
                Dim rest As String
                rest = TR_BitRest(pat, cu)
                If InStr(rest, "1") > 0 Then
                    If Not leftover.Exists(rest) Then leftover.Add rest, New Collection
                    leftover(rest).Add r
                End If
            End If
        End If
    Next r
    Dim leftKeys As Variant
    leftKeys = TR_SortedKeys(leftover)
    Dim li As Long
    For li = LBound(leftKeys) To UBound(leftKeys)
        Set gd = NewDict()
        gd.Add "pat", CStr(leftKeys(li))
        gd.Add "rows", leftover(CStr(leftKeys(li)))
        groups.Add gd
    Next li

    ' 输出：每组复制一份，覆盖所有组成员；seen 记录原始行身份（对象引用）。
    Dim seen As Collection
    Set seen = New Collection
    Dim g As Object
    For Each g In groups
        gp = CStr(g("pat"))
        For Each r In g("rows")
            Set nr = CloneDict(r)
            nr("_grp_pat") = CStr(gp)
            pat = TR_RowRaw(r, "_pat")
            nr("_pat_zero") = CBool(Len(pat) = 0 Or pat = ZERO)
            nr("_pat") = CStr(gp)
            If Not CBool(nr("_pat_zero")) Then nr("_variants") = TR_PatToVariants(CStr(gp))
            out.Add nr
            seen.Add r
        Next r
    Next g
    For Each r In rs
        If Not TR_ObjInCol(seen, r) Then
            Set nr = CloneDict(r)
            pat = TR_RowRaw(r, "_pat")
            If Len(pat) > 0 Then
                nr("_grp_pat") = pat
            Else
                nr("_grp_pat") = FULL
            End If
            nr("_pat") = nr("_grp_pat")
            out.Add nr
        End If
    Next r
    Set TR_ExpandWeld = out
End Function

' 双绞压接线按焊点预展开；普通压接线与带屏蔽 MC 的行保留原始行交给统一大组。
Public Function TR_ExpandWeldRows(ByVal rows As Collection, Optional ByVal rulesObj As Object = Nothing) As Collection
    Dim rules As Object
    Set rules = TR_Rules(rulesObj)
    Dim weldCats As Object
    Set weldCats = RL_WeldCats(rules)
    Dim others As Collection, weldRows As Collection
    Set others = New Collection
    Set weldRows = New Collection
    Dim r As Object, cat As String
    For Each r In rows
        cat = RL_Category(TR_RowRaw(r, "材料名称"), rules)
        If cat = "压接线" Or TR_RowTruthy(r, "_shield_mc") Then
            others.Add r
        ElseIf weldCats.Exists(cat) Then
            weldRows.Add r
        Else
            others.Add r
        End If
    Next r
    Dim byWeld As Object
    Set byWeld = NewDict()
    Dim bridge As Collection
    Set bridge = New Collection
    Dim w As String
    For Each r In weldRows
        w = TR_RowRaw(r, "焊点代号")
        If w = "" Or w = TR_NULL Then
            others.Add r
        ElseIf InStr(w, "&") > 0 Then
            bridge.Add r
        Else
            If Not byWeld.Exists(w) Then byWeld.Add w, New Collection
            byWeld(w).Add r
        End If
    Next r
    Dim expanded As Collection
    Set expanded = New Collection
    Dim k As Variant, subRows As Collection
    For Each k In byWeld.Keys
        Set subRows = TR_ExpandWeld(byWeld(k), rules)
        For Each r In subRows
            expanded.Add r
        Next r
    Next k
    Dim nr As Object
    For Each r In bridge
        Set nr = CloneDict(r)
        nr("_bridge") = True
        expanded.Add nr
    Next r
    Dim out As Collection
    Set out = New Collection
    For Each r In others
        out.Add r
    Next r
    For Each r In expanded
        out.Add r
    Next r
    Set TR_ExpandWeldRows = out
End Function

' ---------------------------------------------------------------- 组键
' Python None -> Empty；Python tuple -> 0-based Variant 数组（嵌套保持嵌套，数值保持数值）。
Public Function TR_GroupKey(ByVal row As Object, Optional ByVal rulesObj As Object = Nothing) As Variant
    Dim rules As Object
    Set rules = TR_Rules(rulesObj)
    If row.Exists("_grp_key") Then
        Dim ov As Variant
        ov = row("_grp_key")
        If Not IsEmpty(ov) And Not IsNull(ov) Then
            If IsArray(ov) Then
                If Not ArrIsEmpty(ov) Then
                    TR_GroupKey = ov
                    Exit Function
                End If
            Else
                TR_GroupKey = ov
                Exit Function
            End If
        End If
    End If
    Dim cat As String
    cat = RL_Category(TR_RowRaw(row, "材料名称"), rules)
    ' 屏蔽线/屏蔽层引线及通过压接点并入的压接线：统一按 MC 归组，保留各自原材料名称
    If TR_RowTruthy(row, "_shield_mc") Then
        TR_GroupKey = Array("屏蔽层引线", TR_RawStr(row("_shield_mc")))
        Exit Function
    End If
    Dim grouped As Object
    Set grouped = RL_GroupedCats(rules)
    If Not grouped.Exists(cat) Then
        TR_GroupKey = Empty
        Exit Function
    End If
    Dim v As Variant
    If cat = "屏蔽线" Or cat = "屏蔽层引线" Then
        v = Empty
        If TR_RowTruthy(row, "_tw") Then
            v = row("_tw")
        ElseIf TR_RowTruthy(row, "备注") Then
            v = row("备注")
        Else
            v = TR_NULL
        End If
        TR_GroupKey = Array("屏蔽层引线", v)
        Exit Function
    End If
    Dim w As String
    w = TR_RowRaw(row, "焊点代号")
    Dim weldCats As Object
    Set weldCats = RL_WeldCats(rules)
    If weldCats.Exists(cat) And Len(w) > 0 And w <> TR_NULL Then
        Dim gpRaw As Variant
        gpRaw = TR_RowGet(row, "_grp_pat")
        If Not Truthy(gpRaw) Then gpRaw = TR_RowGet(row, "_pat")
        If TR_RowTruthy(row, "_bridge") Then
            TR_GroupKey = Array(cat, "过桥：" & w, TR_RawStr(gpRaw))
        Else
            TR_GroupKey = Array(cat, w, gpRaw)
        End If
        Exit Function
    End If
    If cat = "天线" Then
        v = TR_RowGet(row, "备注")
        If Not Truthy(v) Then v = TR_NULL
        TR_GroupKey = Array(cat, v)
        Exit Function
    End If
    If cat = "气囊总成" Then
        ' 气囊总成与双绞线一致：优先按绞合线 TW 分组；无 TW 时回退客户号 -> 备注
        Dim abKey As String
        abKey = TR_RowRaw(row, "_tw")
        If Len(abKey) = 0 Or abKey = TR_NULL Then abKey = TR_RowRaw(row, "客户号")
        If Len(abKey) = 0 Or abKey = TR_NULL Then abKey = TR_RowRaw(row, "备注")
        If Len(abKey) = 0 Then abKey = TR_NULL
        TR_GroupKey = Array(cat, abKey)
        Exit Function
    End If
    If cat = "双绞压接线" Then
        v = TR_RowGet(row, "材料名称")
        If Truthy(v) Then
            v = TR_RawStr(v)
        Else
            v = TR_NULL
        End If
        gpRaw = TR_RowGet(row, "_grp_pat")
        If Not Truthy(gpRaw) Then gpRaw = TR_RowGet(row, "_pat")
        TR_GroupKey = Array(cat, CStr(v), TR_RawStr(gpRaw))
        Exit Function
    End If
    v = TR_RowGet(row, "客户号")
    If Not Truthy(v) Then v = TR_NULL
    TR_GroupKey = Array(cat, v)
End Function

' ---------------------------------------------------------------- 双绞/过桥分组
Private Function TR_UFFind(ByRef parent() As Long, ByVal x As Long) As Long
    Do While parent(x) <> x
        parent(x) = parent(parent(x))
        x = parent(x)
    Loop
    TR_UFFind = x
End Function

Private Sub TR_UFUnion(ByRef parent() As Long, ByVal a As Long, ByVal b As Long)
    Dim ra As Long, rb As Long
    ra = TR_UFFind(parent, a)
    rb = TR_UFFind(parent, b)
    If ra <> rb Then parent(rb) = ra
End Sub

Private Function TR_SetSignature(ByVal setDict As Object) As String
    Dim keys As Variant, i As Long, s As String, sig As String
    keys = TR_SortedKeys(setDict)
    For i = LBound(keys) To UBound(keys)
        s = CStr(keys(i))
        sig = sig & CStr(Len(s)) & ":" & s & ";"
    Next i
    TR_SetSignature = sig
End Function

Private Function TR_SortConfigGroups(ByVal groups As Collection) As Collection
    Dim out As Collection
    Set out = New Collection
    Dim g As Object, pos As Long
    For Each g In groups
        pos = out.Count + 1
        Do While pos > 1
            If CmpVariant(out(pos - 1)("configs"), g("configs")) <= 0 Then Exit Do
            pos = pos - 1
        Loop
        If pos > out.Count Then
            out.Add g
        Else
            out.Add g, , pos
        End If
    Next g
    Set TR_SortConfigGroups = out
End Function

Private Function TR_GetOrEmpty(ByVal d As Object, ByVal k As Variant) As Variant
    If d Is Nothing Then
        TR_GetOrEmpty = ""
        Exit Function
    End If
    If d.Exists(k) Then
        TR_GetOrEmpty = d(k)
    Else
        TR_GetOrEmpty = ""
    End If
End Function

' 一行输出涉及的压接点集合（过桥 A&B 拆两端；大写去空白；忽略空与 '-'）。
Private Function TR_RowPressCodes(ByVal row As Object) As Object
    Dim d As Object, raw As String, parts As Variant, i As Long, p As String
    Set d = NewDict()
    raw = TR_RowRaw(row, "焊点代号")
    parts = Split(raw, "&")
    For i = LBound(parts) To UBound(parts)
        p = UCase$(PyStrip(CStr(parts(i))))
        If Len(p) > 0 And p <> TR_NULL Then d(p) = True
    Next i
    Set TR_RowPressCodes = d
End Function

' 物料汇总去重键：同一根物理线只计一次。
' 优先物理源行号 _src（reader 一条记录 = 一根物理线）；_src 缺失/为空时回退该行副本的 _row_uid。
' 双绞压接线经 TR_ExpandWeld 预拆分出的多个副本共享同一个 _src，复制到多个配置组后
' 只有首次出现 _dup = False，其余副本 _dup = True。
Private Function TR_DupKey(ByVal r As Object) As String
    Dim src As Variant
    If r.Exists("_src") Then
        src = r("_src")
        If Not IsEmpty(src) And Not IsNull(src) Then
            If Len(CStr(src)) > 0 And CStr(src) <> TR_NULL Then
                TR_DupKey = "S|" & CStr(src)
                Exit Function
            End If
        End If
    End If
    TR_DupKey = "U|" & CStr(CLng(r("_row_uid")))
End Function

' 双绞压接线按「同压接点 + 同绞合线」连通成大组，再按配置列回路号集合拆分；
' 共享焊点的非双绞线并入双绞大组；输出保留非双绞行原相对顺序。
Public Function TR_ApplyConfigGrouping(ByVal rows As Collection, ByVal records As Collection, ByVal variants As Variant, Optional ByVal rulesObj As Object = Nothing) As Collection
    Dim rules As Object
    Set rules = TR_Rules(rulesObj)
    W2M_Trace "TR_ApplyConfigGrouping: classification start n=" & CStr(records.Count)
    Dim nInfo As Long
    nInfo = records.Count
    Dim recArr() As Object
    ReDim recArr(0 To nInfo - 1)
    Dim catArr() As String, patArr() As String, noArr() As String
    ReDim catArr(0 To nInfo - 1)
    ReDim patArr(0 To nInfo - 1)
    ReDim noArr(0 To nInfo - 1)
    Dim i As Long, rec As Object, f As Object
    Dim hasW As Boolean, mat As String
    ' 大组输出/普通压接线变量统一提前声明（twinCount=0 时直接进入 OrdinaryStage 也必须可见）
    Dim r As Object, twinRows As Collection, nonTwin As Collection, twinPress As Object
    Dim assigned As Object, keepNon As Collection, newRows As Collection, seenSrc As Object
    Dim crows As Collection, gr As Object, cfgIdx As Variant, nr As Object
    Dim vcount As Long, active As Object, jv As Variant, uidVal As String, patR As String
    Dim ordRows As Collection, ordIdxBySrc As Object, ordCodes As Object, ordCode As Variant
    Dim ordN As Long, ordOi As Long, ordRoot As Long, ordParent() As Long
    Dim ordPointMap As Object, ordRootMap As Object, ordComps As Collection, ordCompCodes As Collection
    Dim ordPure As Collection, ordAttached As Object, ordSeen As Object
    Dim ordIsOrd As Boolean, ordHasHit As Boolean, ordCi As Long, ordIdx As Long, ordK As Variant
    Dim ordSet As Object, ordByIdx As Variant, ordPat As String, ordDup As Object
    Dim ordCompSet As Object, ordHit As Long, ordUid As Long, ordSig As String
    Dim ordGroups As Collection, ordGroup As Object, ordActive As Object, ordJ As Long
    Dim ordAttRows As Collection, ordAttCids As Collection, ordAttSeen As Object
    Dim shieldRows As Collection, shieldByMc As Object, shieldSeen As Object, mcKey As Variant, mcId As String
    For i = 0 To nInfo - 1
        Set rec = records(i + 1)
        Set recArr(i) = rec
        Set f = rec("fields")
        hasW = TR_FTruthy(f, "左标号") Or TR_FTruthy(f, "右标号")
        mat = RL_ClassifyMaterial(f, hasW, rules)
        catArr(i) = RL_Category(mat, rules)
        patArr(i) = TR_RawStr(rec("pattern"))
        noArr(i) = TR_FRaw(f, "回路号")
    Next i
    W2M_Trace "TR_ApplyConfigGrouping: classification done"
    Dim twinCount As Long
    twinCount = 0
    For i = 0 To nInfo - 1
        If catArr(i) = "双绞压接线" Then twinCount = twinCount + 1
    Next i
    ' 即使没有双绞大组，也必须继续处理普通压接线的大组（含过桥 A&B）。
    If twinCount = 0 Then
        Set twinRows = New Collection
        Set nonTwin = New Collection
        For Each r In rows
            ordIsOrd = False
            If RL_Category(TR_RowRaw(r, "材料名称"), rules) = "压接线" Then
                Set ordCodes = TR_RowPressCodes(r)
                If ordCodes.Count > 0 Then ordIsOrd = True
            End If
            If Not ordIsOrd Then nonTwin.Add r
        Next r
        Set twinPress = NewDict()
        Set assigned = NewDict()
        Set newRows = New Collection
        GoTo OrdinaryStage
    End If
    W2M_Trace "TR_ApplyConfigGrouping: twinCount=" & CStr(twinCount)
    Dim twinIdx() As Long
    ReDim twinIdx(0 To twinCount - 1)
    Dim ti As Long
    ti = 0
    For i = 0 To nInfo - 1
        If catArr(i) = "双绞压接线" Then
            twinIdx(ti) = i
            ti = ti + 1
        End If
    Next i

    Dim parent() As Long
    ReDim parent(0 To nInfo - 1)
    For i = 0 To nInfo - 1
        parent(i) = i
    Next i
    Dim bySp As Object, byTw As Object
    Set bySp = NewDict()
    Set byTw = NewDict()
    Dim j As Long, side As Variant
    Dim dir As String, sp As String, tw As String
    For j = 0 To twinCount - 1
        i = twinIdx(j)
        Set f = recArr(i)("fields")
        For Each side In Array("左", "右")
            dir = UCase$(PyStrip(TR_FRaw(f, CStr(side) & "孔位")))
            If dir = "R" Or dir = "L" Then
                sp = PyStrip(TR_FRaw(f, CStr(side) & "标号"))
                If Len(sp) > 0 And sp <> TR_NULL Then
                    If Not bySp.Exists(sp) Then bySp.Add sp, New Collection
                    bySp(sp).Add i
                End If
            End If
        Next side
        tw = PyStrip(TR_FRaw(f, "绞合线"))
        If Len(tw) > 0 Then
            If Not byTw.Exists(tw) Then byTw.Add tw, New Collection
            byTw(tw).Add i
        End If
    Next j
    Dim k As Variant, idxs As Collection, pos As Long
    For Each k In bySp.Keys
        Set idxs = bySp(k)
        For pos = 2 To idxs.Count
            TR_UFUnion parent, CLng(idxs(1)), CLng(idxs(pos))
        Next pos
    Next k
    W2M_Trace "TR_ApplyConfigGrouping: union done"
    For Each k In byTw.Keys
        Set idxs = byTw(k)
        For pos = 2 To idxs.Count
            TR_UFUnion parent, CLng(idxs(1)), CLng(idxs(pos))
        Next pos
    Next k

    Dim comps As Object
    Set comps = NewDict()
    Dim root As Long
    For j = 0 To twinCount - 1
        i = twinIdx(j)
        root = TR_UFFind(parent, i)
        If Not comps.Exists(root) Then comps.Add root, New Collection
        comps(root).Add i
    Next j
    Dim roots() As Long
    ReDim roots(0 To comps.Count - 1)
    Dim rkeys As Variant
    rkeys = comps.Keys
    For i = 0 To UBound(rkeys)
        roots(i) = CLng(rkeys(i))
    Next i
    TR_SortLongs roots
    W2M_Trace "TR_ApplyConfigGrouping: components collected count=" & CStr(comps.Count)
    Dim compId As Object
    Set compId = NewDict()
    For i = 0 To UBound(roots)
        compId.Add roots(i), i + 1
    Next i

    Dim srcComp As Object, compGroups As Object
    Set srcComp = NewDict()
    Set compGroups = NewDict()
    Dim rk As Variant, cid As Long
    Dim sets As Object, bySig As Object
    Dim pat As String, sdict As Object, jk As Variant, jj As Long
    Dim sig As String
    Dim groups As Collection, js As Collection, cfgs() As Long, gd As Object
    For Each rk In comps.Keys
        root = CLng(rk)
        cid = CLng(compId(root))
        Set idxs = comps(root)
        Set sets = NewDict()
        For pos = 1 To idxs.Count
            i = CLng(idxs(pos))
            srcComp(recArr(i)("src_row")) = cid
            pat = patArr(i)
            For j = 0 To Len(pat) - 1
                If Mid$(pat, j + 1, 1) = "1" Then
                    If Not sets.Exists(j) Then sets.Add j, NewDict()
                    Set sdict = sets(j)
                    sdict(noArr(i)) = True
                End If
            Next j
        Next pos
        Set bySig = NewDict()
        For Each jk In sets.Keys
            jj = CLng(jk)
            sig = TR_SetSignature(sets(jj))
            If Not bySig.Exists(sig) Then bySig.Add sig, New Collection
            bySig(sig).Add jj
        Next jk
        Set groups = New Collection
        Dim sk As Variant
        For Each sk In bySig.Keys
            Set js = bySig(sk)
            ReDim cfgs(0 To js.Count - 1)
            For pos = 1 To js.Count
                cfgs(pos - 1) = CLng(js(pos))
            Next pos
            TR_SortLongs cfgs
            Set gd = NewDict()
            gd.Add "configs", cfgs
            groups.Add gd
        Next sk
        Set groups = TR_SortConfigGroups(groups)
        compGroups.Add cid, groups
    Next rk
    W2M_Trace "TR_ApplyConfigGrouping: compGroups built count=" & CStr(compGroups.Count)

    ' 行级：双绞行 / 非双绞行
    Set twinRows = New Collection
    Set nonTwin = New Collection
    For Each r In rows
        If RL_Category(TR_RowRaw(r, "材料名称"), rules) = "双绞压接线" Then
            twinRows.Add r
        Else
            nonTwin.Add r
        End If
    Next r
    W2M_Trace "TR_ApplyConfigGrouping: rows split twinRows=" & CStr(twinRows.Count) & " nonTwin=" & CStr(nonTwin.Count)

    Set twinPress = NewDict()
    Dim wasFound As Boolean, pressSetObj As Object
    Dim wp As Variant, part As String
    For Each r In twinRows
        wasFound = False
        If r.Exists("_src") Then
            If Not IsEmpty(r("_src")) And Not IsNull(r("_src")) Then
                If srcComp.Exists(r("_src")) Then
                    cid = CLng(srcComp(r("_src")))
                    wasFound = True
                End If
            End If
        End If
        If wasFound Then
            If Not twinPress.Exists(cid) Then twinPress.Add cid, NewDict()
            Set pressSetObj = twinPress(cid)
            wp = Split(TR_RowRaw(r, "焊点代号"), "&")
            For pos = LBound(wp) To UBound(wp)
                part = UCase$(PyStrip(CStr(wp(pos))))
                If Len(part) > 0 And part <> TR_NULL Then pressSetObj(part) = True
            Next pos
        End If
    Next r
    W2M_Trace "TR_ApplyConfigGrouping: twinPress done count=" & CStr(twinPress.Count)

    Set assigned = NewDict()
    Set keepNon = New Collection
    Dim codes As Object, hit As Long, hasHit As Boolean, ok As Boolean
    Dim cidv As Variant, codev As Variant
    For Each r In nonTwin
        ordIsOrd = False
        If Not TR_RowTruthy(r, "_shield_mc") Then
            If RL_Category(TR_RowRaw(r, "材料名称"), rules) = "压接线" Then
                Set ordCodes = TR_RowPressCodes(r)
                If ordCodes.Count > 0 Then ordIsOrd = True
            End If
        End If
        If Not ordIsOrd Then
            Set codes = NewDict()
            wp = Split(TR_RowRaw(r, "焊点代号"), "&")
            For pos = LBound(wp) To UBound(wp)
                part = PyStrip(CStr(wp(pos)))
                If Len(part) > 0 And part <> TR_NULL Then codes(UCase$(part)) = True
            Next pos
            hasHit = False
            For Each cidv In twinPress.Keys
                Set pressSetObj = twinPress(cidv)
                ok = False
                For Each codev In codes.Keys
                    If pressSetObj.Exists(CStr(codev)) Then
                        ok = True
                        Exit For
                    End If
                Next codev
                If ok Then
                    hit = CLng(cidv)
                    hasHit = True
                    Exit For
                End If
            Next cidv
            If hasHit Then
                If Not assigned.Exists(hit) Then assigned.Add hit, New Collection
                assigned(hit).Add r
            ElseIf Not TR_RowTruthy(r, "_shield_mc") Then
                keepNon.Add r
            End If
        End If
    Next r
    Set nonTwin = keepNon
    ' 普通压接线（单焊点及过桥）不保留在 nonTwin 原样输出；下面统一进入大组处理。
    W2M_Trace "TR_ApplyConfigGrouping: assigned=" & CStr(assigned.Count) & " nonTwin=" & CStr(nonTwin.Count)

    ' 每大组代表绞合线：按 _tw_sort_key 取最小（并列取先出现）
    Dim compTw As Object
    Set compTw = NewDict()
    Dim oldTw As String
    For Each r In twinRows
        wasFound = False
        If r.Exists("_src") Then
            If Not IsEmpty(r("_src")) And Not IsNull(r("_src")) Then
                If srcComp.Exists(r("_src")) Then
                    cid = CLng(srcComp(r("_src")))
                    wasFound = True
                End If
            End If
        End If
        tw = TR_RawStr(TR_RowGet(r, "_tw"))
        If wasFound And Len(tw) > 0 Then
            If Not compTw.Exists(cid) Then
                compTw.Add cid, tw
            Else
                oldTw = CStr(compTw(cid))
                If CmpVariant(TR_TwSortKey(tw), TR_TwSortKey(oldTw)) < 0 Then compTw(cid) = tw
            End If
        End If
    Next r
    W2M_Trace "TR_ApplyConfigGrouping: compTw done count=" & CStr(compTw.Count)

    Dim allGroup As Collection, av As Collection, uid As Long
    Set allGroup = New Collection
    For Each r In twinRows
        allGroup.Add r
    Next r
    W2M_Trace "TR_ApplyConfigGrouping: row_uid assigned total=" & CStr(allGroup.Count)
    For Each cidv In assigned.Keys
        Set av = assigned(cidv)
        For Each r In av
            allGroup.Add r
        Next r
    Next cidv
    uid = 0
    For Each r In allGroup
        r("_row_uid") = uid
        uid = uid + 1
    Next r
    W2M_Trace "TR_ApplyConfigGrouping: row_uid assigned count=" & CStr(allGroup.Count)

    Set newRows = New Collection
    Set seenSrc = NewDict()
    vcount = TR_SeqLen(variants)
    For Each cidv In compGroups.Keys
        W2M_Trace "TR_ApplyConfigGrouping: emitting cid=" & CStr(cidv)
        cid = CLng(cidv)
        Set groups = compGroups(cid)
        Set crows = New Collection
        For Each r In twinRows
            If r.Exists("_src") Then
                If Not IsEmpty(r("_src")) And Not IsNull(r("_src")) Then
                    If srcComp.Exists(r("_src")) Then
                        If CLng(srcComp(r("_src"))) = cid Then crows.Add r
                    End If
                End If
            End If
        Next r
        If assigned.Exists(cid) Then
            Set av = assigned(cid)
            For Each r In av
                crows.Add r
            Next r
        End If
        If vcount = 0 Then
            For Each r In crows
                Set nr = CloneDict(r)
                nr("_grp_key") = Array("双绞压接线", cid, Array())
                nr("_grp_tw") = TR_GetOrEmpty(compTw, cid)
                nr("_configs") = Array()
                nr("_variants") = Array()
                uidVal = TR_DupKey(nr)
                If seenSrc.Exists(uidVal) Then
                    nr("_dup") = True
                Else
                    seenSrc(uidVal) = True
                    nr("_dup") = False
                End If
                newRows.Add nr
            Next r
        Else
            For Each gr In groups
                cfgIdx = gr("configs")
                For Each r In crows
                    patR = TR_RawStr(TR_RowGet(r, "_pat"))
                    Set active = NewDict()
                    For Each jv In cfgIdx
                        j = CLng(jv)
                        If j < Len(patR) Then
                            If Mid$(patR, j + 1, 1) = "1" Then active(j) = True
                        End If
                    Next jv
                    If active.Count > 0 Then
                        Set nr = CloneDict(r)
                        nr("_grp_key") = Array("双绞压接线", cid, cfgIdx)
                        nr("_grp_tw") = TR_GetOrEmpty(compTw, cid)
                        nr("_configs") = cfgIdx
                        nr("_variants") = TR_FlagsFromSet(vcount, active)
                        uidVal = TR_DupKey(nr)
                        If seenSrc.Exists(uidVal) Then
                            nr("_dup") = True
                        Else
                            seenSrc(uidVal) = True
                            nr("_dup") = False
                        End If
                        newRows.Add nr
                    End If
                Next r
            Next gr
        End If
        W2M_Trace "TR_ApplyConfigGrouping: emitted cid=" & CStr(cidv) & " newRows=" & CStr(newRows.Count)
    Next cidv
OrdinaryStage:
    ' ============================================================ 屏蔽组按配置组合拆组
    Set shieldRows = New Collection
    Set shieldByMc = NewDict()
    For Each r In rows
        If RL_Category(TR_RowRaw(r, "材料名称"), rules) <> "双绞压接线" Then
            If TR_RowTruthy(r, "_shield_mc") Then
                shieldRows.Add r
                mcId = TR_RawStr(r("_shield_mc"))
                If Not shieldByMc.Exists(mcId) Then shieldByMc.Add mcId, New Collection
                shieldByMc(mcId).Add r
            End If
        End If
    Next r
    If shieldRows.Count > 0 Then
        ordUid = 0
        For Each r In shieldRows
            r("_row_uid") = ordUid
            ordUid = ordUid + 1
        Next r
        Set shieldSeen = NewDict()
        vcount = TR_SeqLen(variants)
        For Each mcKey In shieldByMc.Keys
            mcId = CStr(mcKey)
            TR_EmitComponentByConfigs shieldByMc(mcId), "屏蔽层引线", mcId, mcId, vcount, shieldSeen, newRows, True
        Next mcKey
    End If

    ' ============================================================ 普通压接线统一大组
    ' 普通压接线（含两端 R/L 的过桥 A&B）按共享压接点并查集连通；过桥线是连通边也是普通成员行。
    ' 纯普通大组按各配置列实际有 X 的回路号集合拆组；与双绞压接点相连的整个普通大组归入该双绞大组。
    Set ordRows = New Collection
    Set ordIdxBySrc = NewDict()
    For Each r In rows
        If Not TR_RowTruthy(r, "_shield_mc") And RL_Category(TR_RowRaw(r, "材料名称"), rules) = "压接线" Then
            If r.Exists("_src") Then
                If Not IsEmpty(r("_src")) And Not IsNull(r("_src")) Then
                    Set ordCodes = TR_RowPressCodes(r)
                    If ordCodes.Count > 0 Then
                        ordRows.Add r
                        ordIdxBySrc(CLng(r("_src"))) = ordRows.Count - 1
                    End If
                End If
            End If
        End If
    Next r
    ordN = ordRows.Count
    If ordN > 0 Then
        ReDim ordParent(0 To ordN - 1)
        For ordOi = 0 To ordN - 1
            ordParent(ordOi) = ordOi
        Next ordOi
        Set ordPointMap = NewDict()
        For ordOi = 0 To ordN - 1
            Set ordCodes = TR_RowPressCodes(ordRows(ordOi + 1))
            For Each ordCode In ordCodes.Keys
                If Not ordPointMap.Exists(CStr(ordCode)) Then ordPointMap.Add CStr(ordCode), New Collection
                ordPointMap(CStr(ordCode)).Add ordOi
            Next ordCode
        Next ordOi
        For Each ordK In ordPointMap.Keys
            Set idxs = ordPointMap(ordK)
            For pos = 2 To idxs.Count
                TR_UFUnion ordParent, CLng(idxs(1)), CLng(idxs(pos))
            Next pos
        Next ordK

        ' 元件按首个原始行出现顺序编号（与 Python ordinary_components 排序等价）
        Set ordRootMap = NewDict()
        Set ordComps = New Collection
        Set ordCompCodes = New Collection
        For ordOi = 0 To ordN - 1
            ordRoot = TR_UFFind(ordParent, ordOi)
            If Not ordRootMap.Exists(ordRoot) Then
                ordRootMap.Add ordRoot, ordComps.Count
                ordComps.Add New Collection
                ordCompCodes.Add NewDict()
            End If
            ordCi = CLng(ordRootMap(ordRoot))
            ordComps(ordCi + 1).Add ordRows(ordOi + 1)
            Set ordCompSet = ordCompCodes(ordCi + 1)
            Set ordCodes = TR_RowPressCodes(ordRows(ordOi + 1))
            For Each ordCode In ordCodes.Keys
                ordCompSet(CStr(ordCode)) = True
            Next ordCode
        Next ordOi

        Set ordPure = New Collection
        Set ordAttached = NewDict()
        Set ordAttRows = New Collection
        Set ordAttCids = New Collection
        For ordCi = 0 To ordComps.Count - 1
            Set ordCompSet = ordCompCodes(ordCi + 1)
            ordHasHit = False
            ordHit = 0
            For Each cidv In twinPress.Keys
                Set pressSetObj = twinPress(cidv)
                For Each ordCode In ordCompSet.Keys
                    If pressSetObj.Exists(CStr(ordCode)) Then
                        ordHasHit = True
                        ordHit = CLng(cidv)
                        Exit For
                    End If
                Next ordCode
                If ordHasHit Then Exit For
            Next cidv
            If ordHasHit Then
                ' 大组中任一行共享双绞压接点，整个普通大组随该双绞大组输出（过桥传递性）。
                ' 双绞固定行已在进入 OrdinaryStage 前输出，这里把随组普通行按同一大组配置集合输出。
                ordAttRows.Add ordComps(ordCi + 1)
                ordAttCids.Add ordHit
            Else
                ordPure.Add ordComps(ordCi + 1)
            End If
        Next ordCi

        If ordAttRows.Count > 0 Then
            ordUid = 0
            For Each crows In ordAttRows
                For Each r In crows
                    r("_row_uid") = ordUid
                    ordUid = ordUid + 1
                Next r
            Next crows
            Set ordAttSeen = NewDict()
            vcount = TR_SeqLen(variants)
            For ordCi = 1 To ordAttRows.Count
                Set crows = ordAttRows(ordCi)
                ordHit = CLng(ordAttCids(ordCi))
                If vcount = 0 Then
                    For Each r In crows
                        Set nr = CloneDict(r)
                        nr("_grp_key") = Array("双绞压接线", ordHit, Array())
                        nr("_grp_tw") = TR_GetOrEmpty(compTw, ordHit)
                        nr("_configs") = Array()
                        nr("_variants") = Array()
                        uidVal = TR_DupKey(nr)
                        If ordAttSeen.Exists(uidVal) Then
                            nr("_dup") = True
                        Else
                            ordAttSeen(uidVal) = True
                            nr("_dup") = False
                        End If
                        newRows.Add nr
                    Next r
                Else
                    Set ordGroups = compGroups(ordHit)
                    For Each ordGroup In ordGroups
                        cfgIdx = ordGroup("configs")
                        For Each r In crows
                            ordPat = TR_RawStr(TR_RowGet(r, "_pat"))
                            Set ordActive = NewDict()
                            For Each jv In cfgIdx
                                ordJ = CLng(jv)
                                If ordJ < Len(ordPat) Then
                                    If Mid$(ordPat, ordJ + 1, 1) = "1" Then ordActive(ordJ) = True
                                End If
                            Next jv
                            If ordActive.Count > 0 Then
                                Set nr = CloneDict(r)
                                nr("_grp_key") = Array("双绞压接线", ordHit, cfgIdx)
                                nr("_grp_tw") = TR_GetOrEmpty(compTw, ordHit)
                                nr("_configs") = cfgIdx
                                nr("_variants") = TR_FlagsFromSet(vcount, ordActive)
                                uidVal = TR_DupKey(nr)
                                If ordAttSeen.Exists(uidVal) Then
                                    nr("_dup") = True
                                Else
                                    ordAttSeen(uidVal) = True
                                    nr("_dup") = False
                                End If
                                newRows.Add nr
                            End If
                        Next r
                    Next ordGroup
                End If
            Next ordCi
        End If

        ' 纯普通大组：原始行仅在第一次输出配置组时计入汇总（_dup）。
        ordUid = 0
        For Each crows In ordPure
            For Each r In crows
                r("_row_uid") = ordUid
                ordUid = ordUid + 1
            Next r
        Next crows
        Set ordSeen = NewDict()
        vcount = TR_SeqLen(variants)
        For ordCi = 1 To ordPure.Count
            TR_EmitComponentByConfigs ordPure(ordCi), "压接线", ordCi, "", vcount, ordSeen, newRows, False
        Next ordCi
        W2M_Trace "TR_ApplyConfigGrouping: ordinary components=" & CStr(ordComps.Count) & " pure=" & CStr(ordPure.Count) & " newRows=" & CStr(newRows.Count)
    End If
    Dim out As Collection
    Set out = New Collection
    For Each r In nonTwin
        out.Add r
    Next r
    For Each r In newRows
        out.Add r
    Next r
    Set TR_ApplyConfigGrouping = out
    W2M_Trace "TR_ApplyConfigGrouping: finished rows=" & CStr(out.Count)
End Function

' 按配置列实际有效回路号集合拆分单个大组；singleTwoTuple=True 且只有 1 个配置组时生成 2 元素 _grp_key。
Private Sub TR_EmitComponentByConfigs(ByVal crows As Collection, ByVal grpCat As String, ByVal grpId As Variant, ByVal grpTw As String, ByVal vcount As Long, ByVal seenDict As Object, ByVal outRows As Collection, ByVal singleTwoTuple As Boolean)
    Dim r As Object, nr As Object, uidVal As String
    Dim sets As Object, bySig As Object, ordGroups As Collection, ordGroup As Object
    Dim ordPat As String, j As Long, sdict As Object
    Dim jk As Variant, jj As Long, ordSig As String
    Dim sk As Variant, js As Collection, cfgs() As Long, pos As Long, gd As Object
    Dim cfgIdx As Variant, ordActive As Object, jv As Variant, ordJ As Long
    Dim gkey As Variant

    If vcount = 0 Then
        If singleTwoTuple Then
            gkey = Array(grpCat, grpId)
        Else
            gkey = Array(grpCat, grpId, Array())
        End If
        For Each r In crows
            Set nr = CloneDict(r)
            nr("_grp_key") = gkey
            nr("_grp_tw") = grpTw
            nr("_configs") = Array()
            nr("_variants") = Array()
            uidVal = TR_DupKey(nr)
            If seenDict.Exists(uidVal) Then
                nr("_dup") = True
            Else
                seenDict(uidVal) = True
                nr("_dup") = False
            End If
            outRows.Add nr
        Next r
        Exit Sub
    End If

    Set sets = NewDict()
    For Each r In crows
        ordPat = TR_RawStr(TR_RowGet(r, "_pat"))
        For j = 0 To Len(ordPat) - 1
            If Mid$(ordPat, j + 1, 1) = "1" Then
                If Not sets.Exists(j) Then sets.Add j, NewDict()
                Set sdict = sets(j)
                sdict(TR_RowRaw(r, "图纸号")) = True
            End If
        Next j
    Next r
    Set bySig = NewDict()
    For Each jk In sets.Keys
        jj = CLng(jk)
        ordSig = TR_SetSignature(sets(jj))
        If Not bySig.Exists(ordSig) Then bySig.Add ordSig, New Collection
        bySig(ordSig).Add jj
    Next jk
    Set ordGroups = New Collection
    For Each sk In bySig.Keys
        Set js = bySig(sk)
        ReDim cfgs(0 To js.Count - 1)
        For pos = 1 To js.Count
            cfgs(pos - 1) = CLng(js(pos))
        Next pos
        TR_SortLongs cfgs
        Set gd = NewDict()
        gd.Add "configs", cfgs
        ordGroups.Add gd
    Next sk
    Set ordGroups = TR_SortConfigGroups(ordGroups)
    For Each ordGroup In ordGroups
        cfgIdx = ordGroup("configs")
        If singleTwoTuple And ordGroups.Count = 1 Then
            gkey = Array(grpCat, grpId)
        Else
            gkey = Array(grpCat, grpId, cfgIdx)
        End If
        For Each r In crows
            ordPat = TR_RawStr(TR_RowGet(r, "_pat"))
            Set ordActive = NewDict()
            For Each jv In cfgIdx
                ordJ = CLng(jv)
                If ordJ < Len(ordPat) Then
                    If Mid$(ordPat, ordJ + 1, 1) = "1" Then ordActive(ordJ) = True
                End If
            Next jv
            If ordActive.Count > 0 Then
                Set nr = CloneDict(r)
                nr("_grp_key") = gkey
                nr("_grp_tw") = grpTw
                nr("_configs") = cfgIdx
                nr("_variants") = TR_FlagsFromSet(vcount, ordActive)
                uidVal = TR_DupKey(nr)
                If seenDict.Exists(uidVal) Then
                    nr("_dup") = True
                Else
                    seenDict(uidVal) = True
                    nr("_dup") = False
                End If
                outRows.Add nr
            End If
        Next r
    Next ordGroup
End Sub

' ---------------------------------------------------------------- 排序
Private Function TR_OrderGet(ByVal order As Object, ByVal key As String, ByVal dflt As Long) As Long
    If order.Exists(key) Then
        TR_OrderGet = CLng(order(key))
    Else
        TR_OrderGet = dflt
    End If
End Function

' 行排序键（与 Python sort_rows.key 的嵌套元组逐位对应）。
Private Function TR_SortKeyFor(ByVal r As Object, ByVal rules As Object, ByVal order As Object, ByVal weldCats As Object) As Variant
    Dim cat0 As String
    cat0 = RL_Category(TR_RowRaw(r, "材料名称"), rules)
    Dim srcVal As Variant
    srcVal = TR_RowGet(r, "_src")
    Dim g As Variant
    If TR_RowTruthy(r, "_grp_key") Then
        g = r("_grp_key")
        Dim gcat As String
        gcat = TR_RawStr(g(LBound(g)))
        Dim gtw As String, rtw As String
        gtw = TR_RowRaw(r, "_grp_tw")
        rtw = TR_RowRaw(r, "_tw")
        ' 第二位与下方通用分支同为字符串，兼容同类别无焊点普通压接线；大组顺序仍由 tw/组键决定。
        TR_SortKeyFor = Array(TR_OrderGet(order, gcat, TR_OrderGet(order, cat0, 99)), "", TR_TwSortKey(gtw), g, TR_TwSortKey(rtw), TR_RowRaw(r, "材料名称"), TR_RowRaw(r, "焊点代号"), srcVal)
        Exit Function
    End If
    ' 屏蔽线 / 屏蔽层引线 + 它延伸到的压接线：同一屏蔽组连续排列
    If TR_RowTruthy(r, "_shield_mc") Or cat0 = "屏蔽层引线" Or cat0 = "屏蔽线" Then
        g = TR_GroupKey(r, rules)
        TR_SortKeyFor = Array(TR_OrderGet(order, "屏蔽层引线", 99), 0, g, TR_RawStr(srcVal))
        Exit Function
    End If
    ' 双绞线（没有焊点、两端连接器）：按绞合线名称自然排序，同 TW 连续
    If cat0 = "双绞线" Then
        Dim tw As String, cfg As String
        tw = TR_RowFirstStr(r, Array("_tw", "备注"))
        cfg = RL_CfgText(r)
        TR_SortKeyFor = Array(TR_OrderGet(order, cat0, 99), 0, TR_TwSortKey(tw), Array(RL_CfgWeight(cfg), cfg), srcVal)
        Exit Function
    End If
    Dim w As String
    w = TR_RowRaw(r, "焊点代号")
    If weldCats.Exists(cat0) And Len(w) > 0 And w <> TR_NULL Then
        Dim gp As String, negCount As Long
        gp = TR_RowFirstStr(r, Array("_grp_pat", "_pat"))
        negCount = -TR_CountChar(gp, "1")
        If TR_RowTruthy(r, "_bridge") Then
            TR_SortKeyFor = Array(TR_OrderGet(order, cat0, 99), Split(w, "&")(0), 1, Array(negCount, gp), srcVal)
        Else
            TR_SortKeyFor = Array(TR_OrderGet(order, cat0, 99), w, 0, Array(negCount, gp), srcVal)
        End If
        Exit Function
    End If
    g = TR_GroupKey(r, rules)
    If Not IsArray(g) Then
        TR_SortKeyFor = Array(TR_OrderGet(order, cat0, 99), "", 2, Array(0, ""), srcVal)
    Else
        Dim cfg2 As String
        cfg2 = RL_CfgText(r)
        TR_SortKeyFor = Array(TR_OrderGet(order, cat0, 99), g(LBound(g) + 1), 0, Array(RL_CfgWeight(cfg2), cfg2), srcVal)
    End If
End Function

' Python sorted 的稳定排序；键先算好，归并排序逐项 CmpVariant（字符串二进制比较）。
Public Function TR_SortRows(ByVal rows As Collection, Optional ByVal rulesObj As Object = Nothing) As Collection
    Dim rules As Object
    Set rules = TR_Rules(rulesObj)
    Dim n As Long
    n = rows.Count
    If n <= 1 Then
        Set TR_SortRows = rows
        Exit Function
    End If
    Dim order As Object
    Set order = NewDict()
    If rules.Exists("material_order") Then
        Dim mo As Variant, mi As Long
        mo = rules("material_order")
        If IsArray(mo) Then
            If Not ArrIsEmpty(mo) Then
                For mi = LBound(mo) To UBound(mo)
                    order(CStr(mo(mi))) = CLng(mi - LBound(mo))
                Next mi
            End If
        End If
    End If
    Dim weldCats As Object
    Set weldCats = RL_WeldCats(rules)
    Dim arr() As Variant, keys() As Variant
    ReDim arr(0 To n - 1)
    ReDim keys(0 To n - 1)
    Dim i As Long
    For i = 0 To n - 1
        Set arr(i) = rows(i + 1)
        keys(i) = TR_SortKeyFor(arr(i), rules, order, weldCats)
    Next i
    Dim tmpArr() As Variant, tmpKeys() As Variant
    ReDim tmpArr(0 To n - 1)
    ReDim tmpKeys(0 To n - 1)
    Dim width As Long, leftPos As Long, midPos As Long, rightPos As Long
    Dim a As Long, b As Long, k As Long
    width = 1
    Do While width < n
        leftPos = 0
        Do While leftPos < n
            midPos = leftPos + width
            If midPos > n Then midPos = n
            rightPos = leftPos + 2 * width
            If rightPos > n Then rightPos = n
            a = leftPos
            b = midPos
            k = leftPos
            Do While a < midPos And b < rightPos
                If CmpVariant(keys(a), keys(b)) <= 0 Then
                    Set tmpArr(k) = arr(a)
                    tmpKeys(k) = keys(a)
                    a = a + 1
                Else
                    Set tmpArr(k) = arr(b)
                    tmpKeys(k) = keys(b)
                    b = b + 1
                End If
                k = k + 1
            Loop
            Do While a < midPos
                Set tmpArr(k) = arr(a)
                tmpKeys(k) = keys(a)
                a = a + 1
                k = k + 1
            Loop
            Do While b < rightPos
                Set tmpArr(k) = arr(b)
                tmpKeys(k) = keys(b)
                b = b + 1
                k = k + 1
            Loop
            leftPos = leftPos + 2 * width
        Loop
        For i = 0 To n - 1
            Set arr(i) = tmpArr(i)
            keys(i) = tmpKeys(i)
        Next i
        width = width * 2
    Loop
    Dim out As Collection
    Set out = New Collection
    For i = 0 To n - 1
        out.Add arr(i)
    Next i
    Set TR_SortRows = out
End Function

' ---------------------------------------------------------------- 统计
Private Function TR_KeyEncode(ByVal v As Variant) As String
    If IsArray(v) Then
        If ArrIsEmpty(v) Then
            TR_KeyEncode = "A0["
            Exit Function
        End If
        Dim s As String, i As Long
        s = "A" & CStr(UBound(v) - LBound(v) + 1) & "["
        For i = LBound(v) To UBound(v)
            s = s & TR_KeyEncode(v(i))
        Next i
        TR_KeyEncode = s & "]"
        Exit Function
    End If
    If IsObject(v) Then
        TR_KeyEncode = "O:" & TypeName(v)
        Exit Function
    End If
    If IsEmpty(v) Then
        TR_KeyEncode = "E"
        Exit Function
    End If
    If IsNull(v) Then
        TR_KeyEncode = "Z"
        Exit Function
    End If
    If VarType(v) = vbBoolean Then
        If CBool(v) Then TR_KeyEncode = "B1" Else TR_KeyEncode = "B0"
        Exit Function
    End If
    If IsNumType(v) Then
        TR_KeyEncode = "N" & Trim$(Str$(CDbl(v)))
        Exit Function
    End If
    Dim t As String
    t = CStr(v)
    TR_KeyEncode = "S" & CStr(Len(t)) & ":" & t
End Function

' 统计：键与 compute_stats 完全一致（行数/类别行数/焊点行数/过桥行数/组数/总组数/绞后长度合计）。
Public Function TR_ComputeStats(ByVal rows As Collection, Optional ByVal rulesObj As Object = Nothing) As Object
    Dim rules As Object
    Set rules = TR_Rules(rulesObj)
    Dim cats As Object, groups As Object
    Set cats = NewDict()
    Set groups = NewDict()
    Dim weldCount As Long, bridgeCount As Long
    weldCount = 0
    bridgeCount = 0
    Dim totalLen As Double
    totalLen = 0#
    Dim r As Object, cat As String, w As String
    Dim g As Variant, gcat As String, gset As Object
    Dim v As Variant, vs As String, dv As Double
    For Each r In rows
        cat = RL_Category(TR_RowRaw(r, "材料名称"), rules)
        If cats.Exists(cat) Then
            cats(cat) = CLng(cats(cat)) + 1
        Else
            cats.Add cat, 1
        End If
        w = TR_RowRaw(r, "焊点代号")
        If Len(w) > 0 And w <> TR_NULL Then weldCount = weldCount + 1
        If InStr(w, "&") > 0 Then bridgeCount = bridgeCount + 1
        g = TR_GroupKey(r, rules)
        If IsArray(g) Then
            If Not ArrIsEmpty(g) Then
                gcat = CStr(g(LBound(g)))
                If Not groups.Exists(gcat) Then groups.Add gcat, NewDict()
                Set gset = groups(gcat)
                gset(TR_KeyEncode(g)) = True
            End If
        End If
        v = TR_RowGet(r, "下料长度_绞合后")
        If IsEmpty(v) Then vs = TR_NULL Else vs = TR_RawStr(v)
        If TR_TryFloat(vs, dv) Then totalLen = totalLen + dv
    Next r
    Dim groupCounts As Object
    Set groupCounts = NewDict()
    Dim totalGroups As Long
    totalGroups = 0
    Dim k As Variant
    For Each k In groups.Keys
        Set gset = groups(k)
        groupCounts.Add CStr(k), gset.Count
        totalGroups = totalGroups + gset.Count
    Next k
    Dim stats As Object
    Set stats = NewDict()
    stats.Add "行数", rows.Count
    stats.Add "类别行数", cats
    stats.Add "焊点行数", weldCount
    stats.Add "过桥行数", bridgeCount
    stats.Add "组数", groupCounts
    stats.Add "总组数", totalGroups
    stats.Add "绞后长度合计", Round(totalLen, 1)
    Set TR_ComputeStats = stats
End Function

' ---------------------------------------------------------------- 合压端子
' 连接器端同 (护套,孔位,端子) 且配置唯一：第一根保留型号，其余端子与 Jetty 改成 siehe <首回路由>；
' 配置不同 -> 列入「合压待确认」。原地修改 rows。
Public Function TR_ApplyCrimp(ByVal rows As Collection, Optional ByVal rulesObj As Object = Nothing) As Object
    Dim rules As Object
    Set rules = TR_Rules(rulesObj)
    Dim stats As Object
    Set stats = NewDict()
    stats.Add "端子1", 0
    stats.Add "端子2", 0
    Dim suspects As Collection
    Set suspects = New Collection
    Dim sides As Variant
    sides = Array(Array("1", "护套1", "孔位1", "端子1", "端子1Jetty码"), Array("2", "护套2", "孔位2", "端子2", "端子2Jetty码"))
    Dim si As Long, spec As Variant
    Dim side As String, labKey As String, cavKey As String, termKey As String, jettyKey As String
    Dim r As Object
    For si = 0 To 1
        spec = sides(si)
        side = CStr(spec(0))
        labKey = CStr(spec(1))
        cavKey = CStr(spec(2))
        termKey = CStr(spec(3))
        jettyKey = CStr(spec(4))
        Dim groups As Object
        Set groups = NewDict()
        For Each r In rows
            If Not RL_IsRL(TR_RowGet(r, cavKey), rules) Then
                Dim lv As String, cv As String, tv As String
                lv = TR_RowRaw(r, labKey)
                cv = TR_RowRaw(r, cavKey)
                tv = TR_RowRaw(r, termKey)
                If Not (lv = TR_NULL Or lv = "" Or cv = TR_NULL Or cv = "" Or tv = TR_NULL Or tv = "") Then
                    Dim ek As String
                    ek = TR_KeyEncode(Array(lv, cv, tv))
                    If Not groups.Exists(ek) Then
                        Dim g As Object
                        Set g = NewDict()
                        g("key") = Array(lv, cv, tv)
                        Set g("rows") = New Collection
                        groups.Add ek, g
                    End If
                    groups(ek)("rows").Add r
                End If
            End If
        Next r
        Dim gk As Variant, gd As Object, rs As Collection
        Dim seen As Object, uniq As Collection
        Dim draw As String, r2 As Object
        For Each gk In groups.Keys
            Set gd = groups(gk)
            Set rs = gd("rows")
            Set seen = NewDict()
            Set uniq = New Collection
            For Each r In rs
                draw = TR_RowRaw(r, "图纸号")
                If Not seen.Exists(draw) Then
                    seen(draw) = True
                    uniq.Add r
                End If
            Next r
            If uniq.Count >= 2 Then
                Dim cfgSet As Object
                Set cfgSet = NewDict()
                Dim cfgs As String
                For Each r In uniq
                    cfgs = PyStrip(TR_RawStr(TR_RowGet(r, "_cfg")))
                    cfgSet(cfgs) = True
                Next r
                Dim keyArr As Variant, idx As Long
                keyArr = gd("key")
                If cfgSet.Count = 1 Then
                    Dim memArr() As String, sortedMem As Variant, ckey As String
                    ReDim memArr(0 To uniq.Count - 1)
                    For idx = 1 To uniq.Count
                        memArr(idx - 1) = TR_RowRaw(uniq(idx), "图纸号")
                    Next idx
                    sortedMem = SortStringArray(memArr)
                    ckey = "CRIMP|" & CStr(keyArr(0)) & "|" & CStr(keyArr(1)) & "|" & CStr(keyArr(2)) & "|" & Join(sortedMem, ",")
                    For Each r2 In rs
                        If Len(TR_RowRaw(r2, "_crimp_key")) = 0 Then
                            r2("_crimp_key") = ckey
                        End If
                    Next r2
                    stats("端子" & side) = CLng(stats("端子" & side)) + (uniq.Count - 1)
                Else
                    Dim sCircuit As String, sCfg As String, sRows As String
                    sCircuit = ""
                    sCfg = ""
                    sRows = ""
                    Dim cv2 As String
                    For idx = 1 To uniq.Count
                        Set r2 = uniq(idx)
                        If idx > 1 Then
                            sCircuit = sCircuit & "、"
                            sCfg = sCfg & " | "
                            sRows = sRows & "、"
                        End If
                        sCircuit = sCircuit & TR_RowRaw(r2, "图纸号")
                        cv2 = TR_RawStr(TR_RowGet(r2, "_cfg"))
                        If Len(cv2) = 0 Then cv2 = "(空)"
                        sCfg = sCfg & cv2
                        sRows = sRows & TR_RawStr(TR_RowGet(r2, "_src"))
                    Next idx
                    Dim susp As Object
                    Set susp = NewDict()
                    susp.Add "侧", "端子" & side
                    susp.Add "护套", CStr(keyArr(0))
                    susp.Add "孔位", CStr(keyArr(1))
                    susp.Add "端子", CStr(keyArr(2))
                    susp.Add "回路", sCircuit
                    susp.Add "配置", sCfg
                    susp.Add "行号", sRows
                    suspects.Add susp
                End If
            End If
        Next gk
    Next si
    Dim result As Object
    Set result = NewDict()
    result.Add "stats", stats
    result.Add "suspects", suspects
    Set TR_ApplyCrimp = result
End Function

' ---------------------------------------------------------------- 主转换
Private Function TR_MetaOrNull(ByVal meta As Object, ByVal k As String) As String
    If meta Is Nothing Then
        TR_MetaOrNull = TR_NULL
        Exit Function
    End If
    If meta.Exists(k) Then
        If Truthy(meta(k)) Then
            Dim s As String
            s = CellText(meta(k))
            If Len(s) > 0 Then
                TR_MetaOrNull = s
                Exit Function
            End If
        End If
    End If
    TR_MetaOrNull = TR_NULL
End Function

' 构建并返回 Dictionary：rows = Collection of row Dictionary；stats = TR_ComputeStats。
' 顺序：基本行 -> expand_weld_rows -> apply_config_grouping -> apply_ground_grouping -> sort_rows -> stats。
Public Function TR_BuildRows(ByVal meta As Object, ByVal variants As Variant, ByVal records As Collection, Optional ByVal points As Object = Nothing, Optional ByVal rulesObj As Object = Nothing) As Object
    Dim rules As Object
    Set rules = TR_Rules(rulesObj)
    Dim out As Collection
    Set out = New Collection
    Dim shieldPress As Object
    W2M_Trace "TR_BuildRows: shieldPress map start"
    Set shieldPress = TR_ShieldPressMap(records, rules, points)
    W2M_Trace "TR_BuildRows: shieldPress map done count=" & CStr(shieldPress.Count)
    Dim rec As Object, f As Object
    Dim patStr As String, hasWeld As Boolean, mat As String
    Dim tw As String, net As String, netNum As Double, netOk As Boolean
    Dim wd As Variant, weld As String, wdir As String
    Dim shieldMc As String, parts As Variant, pi As Long, part As String
    Dim row As Object
    Dim preLen As String, postLen As String
    Dim cfgStr As String
    Dim catMat As String
    For Each rec In records
        patStr = TR_RawStr(rec("pattern"))
        If Not TR_IsZeroPattern(patStr) Then
            Set f = rec("fields")
            hasWeld = TR_Bool(rec("left_weld")) Or TR_Bool(rec("right_weld"))
            mat = RL_ClassifyMaterial(f, hasWeld, rules)
            catMat = RL_Category(mat, rules)
            tw = TR_FRaw(f, "绞合线")
            net = TR_FRaw(f, "净长度")
            netOk = False
            If Len(net) > 0 Then netOk = TR_TryFloat(Replace(net, ",", ""), netNum)
            wd = TR_WeldOf(rec, rules, points)
            weld = CStr(wd(0))
            wdir = CStr(wd(1))
            shieldMc = ""
            If (catMat = "屏蔽线" Or catMat = "屏蔽层引线") And Len(tw) > 0 Then
                shieldMc = tw
            ElseIf catMat <> "双绞压接线" And catMat <> "天线" And catMat <> "气囊总成" And catMat <> "铝线" Then
                parts = Split(weld, "&")
                For pi = LBound(parts) To UBound(parts)
                    part = UCase$(PyStrip(CStr(parts(pi))))
                    If shieldPress.Exists(part) Then
                        shieldMc = CStr(shieldPress(part))
                        Exit For
                    End If
                Next pi
            End If
            Dim noteRaw As String, isAsmNoCut As Boolean, rowNote As String
            noteRaw = TR_FRaw(f, "备注")
            isAsmNoCut = (catMat = "气囊总成") Or (catMat = "天线") _
                Or (InStr(1, noteRaw, "总成", vbBinaryCompare) > 0) _
                Or (InStr(1, noteRaw, "不开线", vbBinaryCompare) > 0)
            If (catMat = "气囊总成") Or ((catMat = "双绞线" Or catMat = "双绞压接线") And (Not isAsmNoCut)) Then
                preLen = TR_ME_VERIFY_PRE_LEN
            Else
                preLen = TR_NULL
            End If
            rowNote = TR_FormatAssemblyNote(noteRaw, isAsmNoCut)
            If netOk Then postLen = net Else postLen = TR_NULL
            cfgStr = TR_FRaw(f, "_cfg")
            Set row = NewDict()
            ' ---- 43 个标准业务列（顺序与 config mbom_output.columns 一致，默认 "-"）
            row.Add "车型", TR_MetaOrNull(meta, "车型")
            row.Add "版本", TR_MetaOrNull(meta, "版本")
            row.Add "线束图纸号", TR_MetaOrNull(meta, "图纸号")
            row.Add "图纸日期", TR_MetaOrNull(meta, "日期")
            row.Add "线束型号", TR_NULL
            row.Add "线束型号Jetty码", TR_NULL
            row.Add "看板号4", TR_NULL
            row.Add "看板号3", TR_NULL
            row.Add "看板号2", TR_NULL
            row.Add "看板号1", TR_NULL
            row.Add "材料名称", mat
            row.Add "图纸号", TR_FValOrNull(f, "回路号")
            row.Add "客户号", TR_FValOrNull(f, "供应商零件号")
            row.Add "客户号Jetty码", TR_NULL
            row.Add "规格", RL_GaugeTxt(TR_RawStr(TR_FArg(f, "线径")), rules)
            row.Add "颜色", RL_ColorCn(TR_RawStr(TR_FArg(f, "颜色")), rules)
            row.Add "下料长度_绞合前", preLen
            row.Add "下料长度_绞合后", postLen
            row.Add "用量", TR_NULL
            row.Add "单位", "mm"
            row.Add "端子1", TR_FValOrNull(f, "左端子")
            row.Add "端子1Jetty码", TR_NULL
            row.Add "雨塞1", TR_FValOrNull(f, "左防水栓")
            row.Add "雨塞1Jetty码", TR_NULL
            row.Add "压接类型1", TR_NULL
            row.Add "端子2", TR_FValOrNull(f, "右端子")
            row.Add "端子2Jetty码", TR_NULL
            row.Add "雨塞2", TR_FValOrNull(f, "右防水栓")
            row.Add "雨塞2Jetty码", TR_NULL
            row.Add "压接类型2", TR_NULL
            row.Add "焊点代号", weld
            row.Add "焊点方向", wdir
            row.Add "处理方式", TR_NULL
            row.Add "处理方式Jetty码", TR_NULL
            row.Add "绝缘方式", TR_NULL
            row.Add "绝缘方式Jetty码", TR_NULL
            row.Add "护套1", TR_FValOrNull(f, "左标号")
            row.Add "孔位1", TR_FValOrNull(f, "左孔位")
            row.Add "护套2", TR_FValOrNull(f, "右标号")
            row.Add "孔位2", TR_FValOrNull(f, "右孔位")
            row.Add "送料工序", TR_NULL
            row.Add "lose率", TR_NULL
            row.Add "备注", rowNote
            ' ---- 内部键
            row.Add "_tw", tw
            row.Add "_shield_mc", shieldMc
            row.Add "_src", rec("src_row")
            row.Add "_pat", patStr
            row.Add "_cfg", cfgStr
            row.Add "_left", TR_Bool(rec("left_weld"))
            row.Add "_right", TR_Bool(rec("right_weld"))
            row.Add "_variants", TR_PatToVariants(patStr)
            out.Add row
            If out.Count Mod 200 = 0 Then W2M_Trace "TR_BuildRows: base rows=" & CStr(out.Count)
        End If
    Next rec
    W2M_Trace "TR_BuildRows: base rows done count=" & CStr(out.Count)
    Set out = TR_ExpandWeldRows(out, rules)
    W2M_Trace "TR_BuildRows: expand done count=" & CStr(out.Count)
    Set out = TR_ApplyConfigGrouping(out, records, variants, rules)
    W2M_Trace "TR_BuildRows: config grouping done count=" & CStr(out.Count)
    Set out = GR_ApplyGroundGrouping(out, records, variants, rules, points)
    W2M_Trace "TR_BuildRows: ground done count=" & CStr(out.Count)
    Set out = TR_SortRows(out, rules)
    W2M_Trace "TR_BuildRows: sort done count=" & CStr(out.Count)
    Dim stats As Object
    Set stats = TR_ComputeStats(out, rules)
    W2M_Trace "TR_BuildRows: stats done"
    Dim result As Object
    Set result = NewDict()
    result.Add "rows", out
    result.Add "stats", stats
    Set TR_BuildRows = result
End Function
