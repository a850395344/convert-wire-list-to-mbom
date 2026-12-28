Option Explicit

' wire2mbom · 看板号编码（对应 Python core/coding.py，逻辑 100% 对称）
' 规则摘要：
'   - 优先使用首页 W1/W2/W3 完整初始看板号按十进制字符串顺延递增（保前导零、不溢出）；看板号 4 固定 "-"；
'   - W1 按回路号发放（跨配置共用）；单线仅 W1；合压单线/纯双绞/搭铁单线与并头搭铁/单焊点压接/单焊点压接搭铁/屏蔽/铝/天线/气囊整组 W2；
'   - 多焊点/过桥压接、多焊点/过桥压接搭铁、双绞压接大组整组 W3（W2 按过桥拓扑分配，TW 按对复用）；无初始号时生成占位码并告警。

Public Function KC_Assign(ByVal rows As Collection, ByVal meta As Object, Optional ByVal rulesObj As Object = Nothing, Optional ByVal points As Object = Nothing, Optional ByVal lookup As Variant = Empty, Optional ByVal kanbanStarts As Object = Nothing) As Collection
    Dim issues As Collection
    Dim kanban As Object, state As Object, levels As Object, seqs As Object
    Dim byGroup As Object, byGroupKey As Object, byGroupCat As Object, byCode As Object
    Dim continuous As Collection
    Dim pureTw As Object, crimpSingles As Object
    Dim row As Object, rs As Collection, trs As Collection, crs As Collection
    Dim g As Variant, gkey As String, gcat As String, gCache As String
    Dim key1 As String, cat As String, tw As String, ck As String
    Dim w2 As String, w3 As String, fb As String
    Dim lv As Variant, d As Object, startSeq As Long
    Dim addrPresent As Boolean, placeholderUsed As Boolean
    Dim missing As String
    Dim groundCats As Object, crObj As Object, bridgeIsComplex As Boolean
    Dim explicitLv As String, welds As Object, hasBridge As Boolean
    Dim wp As Variant, i As Long, needW3 As Boolean, isMultiWeld As Boolean
    Dim twBuckets As Object, otherRows As Collection, twWelds As Object
    Dim anyBlankW2 As Boolean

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
        If Not IsEmpty(kanban("seq_start")) And Not IsNull(kanban("seq_start")) Then
            If IsNumeric(kanban("seq_start")) Then
                Dim dvSeq As Double
                dvSeq = CDbl(kanban("seq_start"))
                If dvSeq >= 0# And dvSeq <= 2147483647# Then startSeq = CLng(dvSeq)
            End If
        End If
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
    Dim startPfx As Object, startCur As Object, rawStart As String, sp As String, sd As String, sErr As String
    Set startPfx = NewDict()
    Set startCur = NewDict()
    If Not kanbanStarts Is Nothing Then
        For Each lv In Array("1", "2", "3")
            rawStart = ""
            If kanbanStarts.Exists(CStr(lv)) Then
                rawStart = PyStrip(CStr(kanbanStarts(CStr(lv))))
            ElseIf kanbanStarts.Exists("W" & CStr(lv)) Then
                rawStart = PyStrip(CStr(kanbanStarts("W" & CStr(lv))))
            End If
            If Len(rawStart) > 0 Then
                If Not KC_ParseStart(CStr(lv), rawStart, sp, sd, sErr) Then
                    Err.Raise vbObjectError + 513, "KC_Assign", sErr
                End If
                startPfx.Add CStr(lv), sp
                startCur.Add CStr(lv), sd
            End If
        Next lv
    End If
    state.Add "startPrefix", startPfx
    state.Add "startCur", startCur

    Set byGroup = NewDict()
    Set byGroupKey = NewDict()
    Set byGroupCat = NewDict()
    Set byCode = NewDict()
    Set pureTw = NewDict()
    Set crimpSingles = NewDict()
    Set continuous = New Collection  ' 复用为按首次出现顺序存放各单元 Array(kind, key)

    ' 第一遍：按输出行从上到下顺序分配 W1，并记录所有分组/双绞/合压单元的首次出现顺序
    For Each row In rows
        key1 = KC_RowStr(row, "图纸号", "")
        If Not byCode.Exists(key1) Then byCode.Add key1, KC_Code(state, "1", key1)
        row("看板号1") = byCode(key1)
        row("看板号2") = "-"
        row("看板号3") = "-"
        row("看板号4") = "-"
        g = TR_GroupKey(row, rulesObj)
        If KC_IsGrouped(g) Then
            gkey = KC_Canon(g)
            If Not byGroup.Exists(gkey) Then
                Set rs = New Collection
                byGroup.Add gkey, rs
                byGroupKey.Add gkey, KC_CacheKey(g)
                byGroupCat.Add gkey, KC_GroupCat(g)
                continuous.Add Array("G", gkey)
            End If
            Set rs = byGroup(gkey)
            rs.Add row
        Else
            cat = RL_Category(KC_RowStr(row, "材料名称", ""), rulesObj)
            If cat = "双绞线" Then
                tw = PyStrip(KC_RowStr(row, "_tw", ""))
                If Len(tw) = 0 Or tw = "-" Then tw = PyStrip(KC_RowStr(row, "备注", ""))
                If Len(tw) > 0 And tw <> "-" Then
                    If Not pureTw.Exists(tw) Then
                        Set trs = New Collection
                        pureTw.Add tw, trs
                        continuous.Add Array("TW", tw)
                    End If
                    pureTw(tw).Add row
                End If
            Else
                ck = PyStrip(KC_RowStr(row, "_crimp_key", ""))
                If Len(ck) > 0 Then
                    If Not crimpSingles.Exists(ck) Then
                        Set crs = New Collection
                        crimpSingles.Add ck, crs
                        continuous.Add Array("CRIMP", ck)
                    End If
                    crimpSingles(ck).Add row
                End If
            End If
        End If
    Next row

    ' 第二遍：严格按 MBOM 从上到下首次出现顺序分配 W2 / W3（首条 W2/W3 即等于首页初始看板）
    Set groundCats = KC_GroundCats(rulesObj)
    Set crObj = KC_DictOrEmpty(rulesObj, "complex_weld")
    bridgeIsComplex = True
    If crObj.Exists("bridge_is_complex") Then bridgeIsComplex = Truthy(crObj("bridge_is_complex"))

    Dim unitItem As Variant, uKind As String
    For Each unitItem In continuous
        uKind = CStr(unitItem(0))
        If uKind = "TW" Then
            tw = CStr(unitItem(1))
            Set trs = pureTw(tw)
            w2 = KC_Code(state, "2", "TW|" & tw & "|" & KC_MemberSig(trs))
            For Each row In trs
                row("看板号2") = w2
            Next row
        ElseIf uKind = "CRIMP" Then
            ck = CStr(unitItem(1))
            Set crs = crimpSingles(ck)
            w2 = KC_Code(state, "2", ck)
            For Each row In crs
                row("看板号2") = w2
            Next row
        Else
            gkey = CStr(unitItem(1))
        Set rs = byGroup(gkey)
        gCache = CStr(byGroupKey(gkey))
        gcat = CStr(byGroupCat(gkey))
        explicitLv = KC_ExplicitLevels(rs, points)

        Set welds = NewDict()
        hasBridge = False
        For Each row In rs
            wp = KC_WeldParts(row)
            If Not ArrIsEmpty(wp) Then
                If UBound(wp) - LBound(wp) + 1 >= 2 Then hasBridge = True
                For i = LBound(wp) To UBound(wp)
                    welds(CStr(wp(i))) = True
                Next i
            End If
        Next row

        If gcat = "双绞压接线" Then
            If Len(explicitLv) > 0 Then needW3 = (explicitLv = "3") Else needW3 = True
            Set twBuckets = NewDict()
            Set otherRows = New Collection
            For Each row In rs
                tw = PyStrip(KC_RowStr(row, "_tw", ""))
                If Len(tw) > 0 And tw <> "-" Then
                    If Not twBuckets.Exists(tw) Then
                        Set trs = New Collection
                        twBuckets.Add tw, trs
                    End If
                    twBuckets(tw).Add row
                Else
                    otherRows.Add row
                End If
            Next row
            Set twWelds = NewDict()
            Dim tk As Variant
            For Each tk In twBuckets.Keys
                tw = CStr(tk)
                Set trs = twBuckets(tw)
                w2 = KC_Code(state, "2", "TW|" & tw & "|" & KC_MemberSig(trs))
                For Each row In trs
                    row("看板号2") = w2
                    wp = KC_WeldParts(row)
                    If Not ArrIsEmpty(wp) Then
                        If UBound(wp) - LBound(wp) + 1 = 1 Then twWelds(CStr(wp(LBound(wp)))) = True
                    End If
                Next row
            Next tk
            If otherRows.Count > 0 Then
                KC_AssignWeldSidesW2 state, otherRows, twWelds
            End If
            If needW3 Then
                w3 = KC_Code(state, "3", gCache)
                For Each row In rs
                    row("看板号3") = w3
                Next row
            Else
                anyBlankW2 = False
                For Each row In rs
                    If KC_RowStr(row, "看板号2", "-") = "-" Then anyBlankW2 = True: Exit For
                Next row
                If anyBlankW2 Then
                    fb = KC_Code(state, "2", gCache)
                    For Each row In rs
                        If KC_RowStr(row, "看板号2", "-") = "-" Then row("看板号2") = fb
                    Next row
                End If
            End If

        ElseIf (gcat = "搭铁" Or groundCats.Exists(gcat)) And welds.Count > 0 Then
            ' 单焊点 + 搭铁（无过桥）：搭铁端在 W1 已压接，不涉及二次合压，仅给 W2（W3='-'）
            ' 多焊点 / 含过桥 + 搭铁：压接点间仍需合压，按过桥拓扑分配 W2 并给整组 W3
            isMultiWeld = (welds.Count >= 2) Or (bridgeIsComplex And hasBridge)
            If Len(explicitLv) > 0 Then needW3 = (explicitLv = "3") Else needW3 = isMultiWeld
            If needW3 Then
                If isMultiWeld Then
                    KC_AssignWeldSidesW2 state, rs, Nothing
                Else
                    w2 = KC_Code(state, "2", gCache)
                    For Each row In rs
                        row("看板号2") = w2
                    Next row
                End If
                w3 = KC_Code(state, "3", gCache)
                For Each row In rs
                    row("看板号3") = w3
                Next row
            Else
                w2 = KC_Code(state, "2", gCache)
                For Each row In rs
                    row("看板号2") = w2
                Next row
            End If

        ElseIf gcat = "压接线" Then
            isMultiWeld = (welds.Count >= 2) Or (bridgeIsComplex And hasBridge)
            If Len(explicitLv) > 0 Then needW3 = (explicitLv = "3") Else needW3 = isMultiWeld
            If needW3 Then
                If isMultiWeld Then
                    KC_AssignWeldSidesW2 state, rs, Nothing
                Else
                    w2 = KC_Code(state, "2", gCache)
                    For Each row In rs
                        row("看板号2") = w2
                    Next row
                End If
                w3 = KC_Code(state, "3", gCache)
                For Each row In rs
                    row("看板号3") = w3
                Next row
            Else
                w2 = KC_Code(state, "2", gCache)
                For Each row In rs
                    row("看板号2") = w2
                Next row
            End If

        ElseIf gcat = "气囊总成" Then
            ' 气囊总成与双绞线一致：按绞合线 TW 分别发 W2（W3='-'）；无 TW 时按当前组（客户号/备注）发 W2
            Dim abTwBuckets As Object, abOther As Collection, abTw As String, abKey As Variant, abTrs As Collection
            If Len(explicitLv) > 0 Then needW3 = (explicitLv = "3") Else needW3 = False
            If needW3 Then w3 = KC_Code(state, "3", gCache) Else w3 = "-"
            Set abTwBuckets = NewDict()
            Set abOther = New Collection
            For Each row In rs
                abTw = PyStrip(KC_RowStr(row, "_tw", ""))
                If Len(abTw) > 0 And abTw <> "-" Then
                    If Not abTwBuckets.Exists(abTw) Then
                        Set abTrs = New Collection
                        abTwBuckets.Add abTw, abTrs
                    End If
                    abTwBuckets(abTw).Add row
                Else
                    abOther.Add row
                End If
            Next row
            For Each abKey In abTwBuckets.Keys
                Set abTrs = abTwBuckets(CStr(abKey))
                w2 = KC_Code(state, "2", "TW|" & CStr(abKey) & "|" & KC_MemberSig(abTrs))
                For Each row In abTrs
                    row("看板号2") = w2
                    row("看板号3") = w3
                Next row
            Next abKey
            If abOther.Count > 0 Then
                w2 = KC_Code(state, "2", gCache)
                For Each row In abOther
                    row("看板号2") = w2
                    row("看板号3") = w3
                Next row
            End If

        Else
            ' 搭铁单线 / 纯并头搭铁线 / 屏蔽线 / 屏蔽层引线 / 铝线 / 天线：整组 W2
            If Len(explicitLv) > 0 Then needW3 = (explicitLv = "3") Else needW3 = False
            w2 = KC_Code(state, "2", gCache)
            If needW3 Then w3 = KC_Code(state, "3", gCache) Else w3 = "-"
            For Each row In rs
                row("看板号2") = w2
                row("看板号3") = w3
            Next row
        End If
        End If
    Next unitItem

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

' 提取行焊点代号列表（按 & 拆分、去空与 "-"、转大写）
Private Function KC_WeldParts(ByVal row As Object) As Variant
    Dim raw As String, parts As Variant, p As Variant, s As String
    Dim col As Collection, arr() As String, i As Long
    raw = KC_RowStr(row, "焊点代号", "")
    If Len(raw) = 0 Or raw = "-" Then KC_WeldParts = Array(): Exit Function
    Set col = New Collection
    parts = Split(raw, "&")
    For Each p In parts
        s = UCase$(PyStrip(CStr(p)))
        If Len(s) > 0 And s <> "-" Then col.Add s
    Next p
    If col.Count = 0 Then KC_WeldParts = Array(): Exit Function
    ReDim arr(0 To col.Count - 1)
    For i = 1 To col.Count
        arr(i - 1) = CStr(col(i))
    Next i
    KC_WeldParts = arr
End Function

' 成员回路签名：去重并按二进制字典序升序排序后以逗号连接
Private Function KC_MemberSig(ByVal rs As Collection) As String
    Dim seen As Object, row As Object, code As String
    Dim arr() As String, k As Variant, i As Long, sorted As Variant
    Set seen = NewDict()
    For Each row In rs
        code = KC_RowStr(row, "图纸号", "")
        If Not seen.Exists(code) Then seen.Add code, True
    Next row
    If seen.Count = 0 Then KC_MemberSig = "": Exit Function
    ReDim arr(0 To seen.Count - 1)
    i = 0
    For Each k In seen.Keys
        arr(i) = CStr(k)
        i = i + 1
    Next k
    sorted = SortStringArray(arr)
    KC_MemberSig = Join(sorted, ",")
End Function

' 查点位表显式指定的看板级别：返回 "" / "2" / "3"（含 "3" 则优先返回 "3"）
Private Function KC_ExplicitLevels(ByVal rs As Collection, ByVal points As Object) As String
    Dim has2 As Boolean, has3 As Boolean
    Dim weld As Object, row As Object, info As Object
    Dim wp As Variant, i As Long, weldCode As String, lvTxt As String
    has2 = False
    has3 = False
    If Not points Is Nothing Then
        Set weld = KC_DictOrEmpty(points, "weld")
        If weld.Count > 0 Then
            For Each row In rs
                wp = KC_WeldParts(row)
                If Not ArrIsEmpty(wp) Then
                    For i = LBound(wp) To UBound(wp)
                        weldCode = CStr(wp(i))
                        If weld.Exists(weldCode) Then
                            Set info = Nothing
                            If IsObject(weld(weldCode)) Then
                                If TypeName(weld(weldCode)) = "Dictionary" Then Set info = weld(weldCode)
                            End If
                            If Not info Is Nothing Then
                                If info.Count > 0 Then
                                    lvTxt = PyStrip(KC_RowStr(info, "level", ""))
                                    If lvTxt = "2" Then has2 = True
                                    If lvTxt = "3" Then has3 = True
                                End If
                            End If
                        End If
                    Next i
                End If
            Next row
        End If
    End If
    If has3 Then
        KC_ExplicitLevels = "3"
    ElseIf has2 Then
        KC_ExplicitLevels = "2"
    Else
        KC_ExplicitLevels = ""
    End If
End Function

' 记录焊点拓扑节点与首次出现行序
Private Sub KC_TouchWeldNode(ByVal node As String, ByVal pos As Long, ByRef firstPos As Object, ByRef allNodes As Collection, ByRef bridgeAdj As Object)
    Dim adj As Object
    If Not firstPos.Exists(node) Then
        firstPos.Add node, pos
        allNodes.Add node
    End If
    If Not bridgeAdj.Exists(node) Then
        Set adj = NewDict()
        bridgeAdj.Add node, adj
    End If
End Sub

' 过桥/多焊点子组件 W2 分配（避免过桥两端都被预压导致 W3 无法再压接）
' · 2 焊点相桥：线多的一侧 SP + 过桥线给同一个 W2，线少一侧给 "-"；
' · >=3 焊点相连：中间同时连接多个其他 SP 的枢纽（度>=2）给 "-"，各外端叶 SP（度==1）连各自过桥给 W2；
' · 若闭环无叶焊点，按互不邻接独立集择线多侧给 W2；严格按表序首次出现递增。
Private Sub KC_AssignWeldSidesW2(ByRef state As Object, ByVal rs As Collection, ByVal excludeWelds As Object)
    Dim bySingle As Object, firstPos As Object, bridgeAdj As Object, allNodes As Collection
    Dim bridges As Collection, buckets As Object, bucketMinPos As Object
    Dim row As Object, wp As Variant, w As String, idx As Long, nRows As Long
    Dim okAdd As Boolean, activeWp As Collection, activeArr() As String
    Dim i As Long, j As Long, u As String, v As String, sCol As Collection
    Dim visited As Object, selectedSps As Object, startItem As Variant, startNode As String
    Dim comp As Collection, qIdx As Long, curNode As String, adjSet As Object, nb As Variant, nxt As String
    Dim eligible As Collection, item As Variant, bestW As String, bestCnt As Long, bestPos As Long
    Dim candCnt As Long, candPos As Long, isBetter As Boolean
    Dim leaves As Collection, ranked() As String, rCnt As Long, aW As String, posKey As String
    Dim nbConflict As Boolean, brItem As Variant, brIdx As Long, brWp As Variant, chosenW As String
    Dim orderedSps() As String, ordCnt As Long, tmpW As String, wrs As Collection, w2 As String
    Dim bItems As Collection, bi As Variant

    Set bySingle = NewDict()
    Set firstPos = NewDict()
    Set bridgeAdj = NewDict()
    Set allNodes = New Collection
    Set bridges = New Collection
    nRows = rs.Count

    For idx = 1 To nRows
        Set row = rs(idx)
        row("看板号2") = "-"
        wp = KC_WeldParts(row)
        If Not ArrIsEmpty(wp) Then
            If UBound(wp) - LBound(wp) + 1 = 1 Then
                w = CStr(wp(LBound(wp)))
                okAdd = True
                If Not excludeWelds Is Nothing Then
                    If excludeWelds.Exists(w) Then okAdd = False
                End If
                If okAdd Then
                    KC_TouchWeldNode w, idx, firstPos, allNodes, bridgeAdj
                    If Not bySingle.Exists(w) Then
                        Set sCol = New Collection
                        bySingle.Add w, sCol
                    End If
                    bySingle(w).Add idx
                End If
            Else
                Set activeWp = New Collection
                Dim seenActive As Object
                Set seenActive = NewDict()
                For i = LBound(wp) To UBound(wp)
                    w = CStr(wp(i))
                    okAdd = True
                    If Not excludeWelds Is Nothing Then
                        If excludeWelds.Exists(w) Then okAdd = False
                    End If
                    If okAdd Then
                        KC_TouchWeldNode w, idx, firstPos, allNodes, bridgeAdj
                        If Not seenActive.Exists(w) Then
                            seenActive.Add w, True
                            activeWp.Add w
                        End If
                    End If
                Next i
                If activeWp.Count > 0 Then
                    ReDim activeArr(0 To activeWp.Count - 1)
                    For i = 1 To activeWp.Count
                        activeArr(i - 1) = CStr(activeWp(i))
                    Next i
                    For i = 0 To UBound(activeArr)
                        u = activeArr(i)
                        For j = i + 1 To UBound(activeArr)
                            v = activeArr(j)
                            bridgeAdj(u)(v) = True
                            bridgeAdj(v)(u) = True
                        Next j
                    Next i
                    bridges.Add Array(idx, activeArr)
                End If
            End If
        End If
    Next idx

    Set visited = NewDict()
    Set selectedSps = NewDict()
    For Each startItem In allNodes
        startNode = CStr(startItem)
        If Not visited.Exists(startNode) Then
            Set comp = New Collection
            visited.Add startNode, True
            comp.Add startNode
            qIdx = 1
            Do While qIdx <= comp.Count
                curNode = CStr(comp(qIdx))
                qIdx = qIdx + 1
                Set adjSet = bridgeAdj(curNode)
                For Each nb In adjSet.Keys
                    nxt = CStr(nb)
                    If Not visited.Exists(nxt) Then
                        visited.Add nxt, True
                        comp.Add nxt
                    End If
                Next nb
            Loop

            Set eligible = New Collection
            For Each item In comp
                w = CStr(item)
                If bySingle.Exists(w) Then
                    If bySingle(w).Count > 0 Then eligible.Add w
                End If
            Next item

            If eligible.Count > 0 Then
                If comp.Count = 1 Then
                    selectedSps(CStr(comp(1))) = True
                ElseIf comp.Count = 2 Then
                    bestW = ""
                    bestCnt = -1
                    bestPos = nRows + 1
                    For Each item In eligible
                        w = CStr(item)
                        candCnt = bySingle(w).Count
                        candPos = CLng(firstPos(w))
                        isBetter = (candCnt > bestCnt)
                        If candCnt = bestCnt Then isBetter = (candPos < bestPos)
                        If isBetter Then
                            bestW = w
                            bestCnt = candCnt
                            bestPos = candPos
                        End If
                    Next item
                    If Len(bestW) > 0 Then selectedSps(bestW) = True
                Else
                    Set leaves = New Collection
                    For Each item In eligible
                        w = CStr(item)
                        If bridgeAdj(w).Count = 1 Then leaves.Add w
                    Next item
                    If leaves.Count > 0 Then
                        For Each item In leaves
                            selectedSps(CStr(item)) = True
                        Next item
                    Else
                        rCnt = eligible.Count
                        ReDim ranked(0 To rCnt - 1)
                        For i = 1 To rCnt
                            ranked(i - 1) = CStr(eligible(i))
                        Next i
                        For i = 1 To rCnt - 1
                            tmpW = ranked(i)
                            candCnt = bySingle(tmpW).Count
                            candPos = CLng(firstPos(tmpW))
                            j = i - 1
                            Do While j >= 0
                                bestCnt = bySingle(ranked(j)).Count
                                bestPos = CLng(firstPos(ranked(j)))
                                isBetter = (candCnt > bestCnt)
                                If candCnt = bestCnt Then isBetter = (candPos < bestPos)
                                If Not isBetter Then Exit Do
                                ranked(j + 1) = ranked(j)
                                j = j - 1
                            Loop
                            ranked(j + 1) = tmpW
                        Next i
                        For i = 0 To rCnt - 1
                            aW = ranked(i)
                            nbConflict = False
                            Set adjSet = bridgeAdj(aW)
                            For Each nb In adjSet.Keys
                                If selectedSps.Exists(CStr(nb)) Then
                                    nbConflict = True
                                    Exit For
                                End If
                            Next nb
                            If Not nbConflict Then selectedSps(aW) = True
                        Next i
                    End If
                End If
            End If
        End If
    Next startItem

    Set buckets = NewDict()
    Set bucketMinPos = NewDict()
    For Each item In selectedSps.Keys
        w = CStr(item)
        Set sCol = New Collection
        buckets.Add w, sCol
        bucketMinPos.Add w, nRows + 1
        If bySingle.Exists(w) Then
            For Each bi In bySingle(w)
                idx = CLng(bi)
                sCol.Add idx
                If idx < CLng(bucketMinPos(w)) Then bucketMinPos(w) = idx
            Next bi
        End If
    Next item

    For Each brItem In bridges
        brIdx = CLng(brItem(0))
        brWp = brItem(1)
        chosenW = ""
        For i = LBound(brWp) To UBound(brWp)
            w = CStr(brWp(i))
            If selectedSps.Exists(w) Then
                chosenW = w
                Exit For
            End If
        Next i
        If Len(chosenW) > 0 Then
            buckets(chosenW).Add brIdx
            If brIdx < CLng(bucketMinPos(chosenW)) Then bucketMinPos(chosenW) = brIdx
        End If
    Next brItem

    ordCnt = 0
    For Each item In buckets.Keys
        w = CStr(item)
        If buckets(w).Count > 0 Then ordCnt = ordCnt + 1
    Next item
    If ordCnt = 0 Then Exit Sub

    ReDim orderedSps(0 To ordCnt - 1)
    i = 0
    For Each item In buckets.Keys
        w = CStr(item)
        If buckets(w).Count > 0 Then
            orderedSps(i) = w
            i = i + 1
        End If
    Next item
    For i = 1 To ordCnt - 1
        tmpW = orderedSps(i)
        candPos = CLng(bucketMinPos(tmpW))
        j = i - 1
        Do While j >= 0
            If CLng(bucketMinPos(orderedSps(j))) <= candPos Then Exit Do
            orderedSps(j + 1) = orderedSps(j)
            j = j - 1
        Loop
        orderedSps(j + 1) = tmpW
    Next i

    For i = 0 To ordCnt - 1
        w = orderedSps(i)
        Set bItems = buckets(w)
        Set wrs = New Collection
        For Each bi In bItems
            wrs.Add rs(CLng(bi))
        Next bi
        w2 = KC_Code(state, "2", "WELD|" & w & "|" & KC_MemberSig(wrs))
        For Each row In wrs
            row("看板号2") = w2
        Next row
    Next i
End Sub

Private Function KC_GroundCats(ByVal rulesObj As Object) As Object
    Dim d As Object, gg As Object, arr As Variant, i As Long
    Set d = NewDict()
    Set gg = KC_DictOrEmpty(rulesObj, "ground_grouping")
    If gg.Exists("material_categories") Then
        arr = gg("material_categories")
        If IsArray(arr) Then
            If Not ArrIsEmpty(arr) Then
                For i = LBound(arr) To UBound(arr)
                    d(CStr(arr(i))) = True
                Next i
            End If
        End If
    End If
    If d.Count = 0 Then
        d("搭铁单线") = True
        d("压接搭铁线") = True
        d("并头搭铁线") = True
    End If
    Set KC_GroundCats = d
End Function

Private Function KC_GroupCat(ByVal g As Variant) As String
    If IsArray(g) Then
        If Not ArrIsEmpty(g) Then
            KC_GroupCat = KC_ScalarStr(g(LBound(g)))
            Exit Function
        End If
    End If
    KC_GroupCat = KC_ScalarStr(g)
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
        Dim spDict As Object, scDict As Object, curDigs As String
        Set spDict = state("startPrefix")
        Set scDict = state("startCur")
        If scDict.Exists(lv) Then
            curDigs = CStr(scDict(lv))
            code = CStr(spDict(lv)) & curDigs
            scDict(lv) = KC_IncDigits(curDigs)
        ElseIf CBool(state("addressPresent")) Then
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

' 解析完整初始看板号（如 W1T09Y1100001）：必须以 W1/W2/W3 开头且以数字流水结尾。
Public Function KC_ParseStart(ByVal lv As String, ByVal raw As String, ByRef outPrefix As String, ByRef outDigits As String, ByRef outErr As String) As Boolean
    Dim s As String, expected As String, pos As Long, ch As String
    outPrefix = "": outDigits = "": outErr = ""
    s = UCase$(PyStrip(raw))
    expected = "W" & lv
    If Len(s) = 0 Then
        outErr = "请填写 " & expected & " 完整初始看板号（如 " & expected & "T09Y1100001）"
        Exit Function
    End If
    If Left$(s, Len(expected)) <> expected Then
        outErr = expected & " 初始看板必须以 " & expected & " 开头（如 " & expected & "T09Y1100001），当前为：" & s
        Exit Function
    End If
    pos = Len(s)
    Do While pos > 2
        ch = Mid$(s, pos, 1)
        If ch >= "0" And ch <= "9" Then
            pos = pos - 1
        Else
            Exit Do
        End If
    Loop
    outPrefix = Left$(s, pos)
    outDigits = Mid$(s, pos + 1)
    If Len(outDigits) = 0 Then
        outErr = expected & " 初始看板必须以数字流水号结尾（如 " & expected & "T09Y1100001），当前为：" & s
        Exit Function
    End If
    KC_ParseStart = True
End Function

' 十进制字符串加 1（保前导零宽度、任意长度不溢出）。
Public Function KC_IncDigits(ByVal digits As String) As String
    Dim n As Long, i As Long, d As Long, carry As Long, res As String
    n = Len(digits)
    If n = 0 Then KC_IncDigits = "1": Exit Function
    carry = 1
    res = digits
    For i = n To 1 Step -1
        d = (Asc(Mid$(res, i, 1)) - 48) + carry
        If d >= 10 Then
            Mid$(res, i, 1) = "0"
            carry = 1
        Else
            Mid$(res, i, 1) = Chr$(48 + d)
            carry = 0
            Exit For
        End If
    Next i
    If carry > 0 Then res = "1" & res
    KC_IncDigits = res
End Function
