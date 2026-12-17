Option Explicit

' wire2mbom 表格宏 · 搭铁连通大组（core/ground.py 移植）
' 规则：只认用户上传的点位表（points("ground") / points("weld")，键为大写）；
' 从搭铁点出发，把挂在它上面的压接点及其线补齐，只沿「搭铁—压接」扩张；
' 大组形成后按配置列的回路号集合拆分，集合相同合并。

Private Const GR_NULL As String = "-"

Private Function GR_Rules(ByVal rulesObj As Object) As Object
    If rulesObj Is Nothing Then
        Set GR_Rules = CFG_RulesObject()
    Else
        Set GR_Rules = rulesObj
    End If
End Function

' Python str(v or "")：空/None/False/0 返回 ""。
Private Function GR_RawStr(ByVal v As Variant) As String
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    If IsObject(v) Then Exit Function
    If IsArray(v) Then Exit Function
    If VarType(v) = vbBoolean Then
        If CBool(v) Then GR_RawStr = "True" Else GR_RawStr = "False"
        Exit Function
    End If
    If VarType(v) = vbString Then
        GR_RawStr = CStr(v)
        Exit Function
    End If
    If IsNumType(v) Then
        GR_RawStr = CellText(v)
        Exit Function
    End If
    GR_RawStr = CStr(v)
End Function

Private Function GR_TextOrEmpty(ByVal v As Variant) As String
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    If IsObject(v) Then Exit Function
    If IsArray(v) Then Exit Function
    If VarType(v) = vbBoolean Then Exit Function
    If IsNumType(v) Then
        If CDbl(v) = 0# Then Exit Function
    End If
    GR_TextOrEmpty = CellText(v)
End Function

Private Function GR_FGet(ByVal f As Object, ByVal k As String) As String
    If f Is Nothing Then Exit Function
    If Not f.Exists(k) Then Exit Function
    GR_FGet = GR_TextOrEmpty(f(k))
End Function

Private Function GR_ArrLen(ByVal arr As Variant) As Long
    On Error GoTo ZeroLen
    If IsArray(arr) Then GR_ArrLen = UBound(arr) - LBound(arr) + 1
    Exit Function
ZeroLen:
    GR_ArrLen = 0
End Function

Private Function GR_IsZeroPattern(ByVal pat As Variant) As Boolean
    Dim s As String, i As Long
    s = GR_RawStr(pat)
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        If Mid$(s, i, 1) <> "0" Then Exit Function
    Next i
    GR_IsZeroPattern = True
End Function

Private Function GR_PointsHas(ByVal points As Object, ByVal tableName As String, ByVal codeUpper As String) As Boolean
    If points Is Nothing Then Exit Function
    If Not points.Exists(tableName) Then Exit Function
    Dim t As Object
    If TypeName(points(tableName)) <> "Dictionary" Then Exit Function
    Set t = points(tableName)
    If t Is Nothing Then Exit Function
    Dim k As Variant
    For Each k In t.Keys
        If UCase$(CStr(k)) = codeUpper Then
            GR_PointsHas = True
            Exit Function
        End If
    Next k
End Function

Private Sub GR_SortLongs(ByRef a() As Long)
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

Private Function GR_SortedKeys(ByVal d As Object) As Variant
    Dim n As Long, i As Long
    Dim tmp() As Variant
    Dim k As Variant
    n = d.Count
    If n = 0 Then
        GR_SortedKeys = Array()
        Exit Function
    End If
    ReDim tmp(0 To n - 1)
    i = 0
    For Each k In d.Keys
        tmp(i) = CStr(k)
        i = i + 1
    Next k
    GR_SortedKeys = SortStringArray(tmp)
End Function

Private Function GR_SortedLongKeys(ByVal d As Object) As Variant
    Dim n As Long, i As Long
    Dim tmp() As Long
    Dim k As Variant
    n = d.Count
    If n = 0 Then
        GR_SortedLongKeys = Array()
        Exit Function
    End If
    ReDim tmp(0 To n - 1)
    i = 0
    For Each k In d.Keys
        tmp(i) = CLng(k)
        i = i + 1
    Next k
    GR_SortLongs tmp
    GR_SortedLongKeys = tmp
End Function

' 搭铁编号只能来自用户上传的点位表；不做 GB 前缀兜底。
Public Function GR_IsGroundLabel(ByVal label As Variant, ByVal rulesObj As Object, ByVal points As Object) As Boolean
    Dim lab As String
    If points Is Nothing Then Exit Function
    lab = UCase$(PyStrip(GR_RawStr(label)))
    If Len(lab) = 0 Then Exit Function
    GR_IsGroundLabel = GR_PointsHas(points, "ground", lab)
End Function

' 本行自己的压接点代号集合（大写）。
Public Function GR_PressCodes(ByVal rec As Object, ByVal rulesObj As Object, ByVal points As Object) As Object
    Dim rules As Object
    Set rules = GR_Rules(rulesObj)
    Dim f As Object
    Set f = rec("fields")
    Dim out As Object
    Set out = NewDict()
    Dim side As Variant
    Dim lab As String
    For Each side In Array("左", "右")
        lab = PyStrip(GR_FGet(f, CStr(side) & "标号"))
        If Len(lab) > 0 And lab <> GR_NULL Then
            If Not GR_IsGroundLabel(lab, rules, points) Then
                If RL_IsRL(GR_FGet(f, CStr(side) & "孔位"), rules) Then
                    out(UCase$(lab)) = True
                ElseIf Not points Is Nothing Then
                    If GR_PointsHas(points, "weld", UCase$(lab)) Then out(UCase$(lab)) = True
                End If
            End If
        End If
    Next side
    Dim note As String
    note = PyStrip(GR_FGet(f, "_note_weld"))
    If Len(note) = 0 Then note = RL_NoteWeldCode(GR_FGet(f, "备注"), rules)
    If Len(note) > 0 Then out(UCase$(note)) = True
    Set GR_PressCodes = out
End Function

' 返回 Array(groundsArr, pressesArr)，两个数组均已去重、按二进制字典序排序。
Public Function GR_Endpoints(ByVal rec As Object, ByVal rulesObj As Object, ByVal points As Object) As Variant
    Dim rules As Object
    Set rules = GR_Rules(rulesObj)
    Dim f As Object
    Set f = rec("fields")
    Dim gset As Object
    Set gset = NewDict()
    Dim side As Variant
    Dim lab As String
    For Each side In Array("左", "右")
        lab = PyStrip(GR_FGet(f, CStr(side) & "标号"))
        If Len(lab) > 0 And lab <> GR_NULL Then
            If GR_IsGroundLabel(lab, rules, points) Then gset(UCase$(lab)) = True
        End If
    Next side
    Dim grounds As Variant, presses As Variant
    grounds = GR_SortedKeys(gset)
    presses = GR_SortedKeys(GR_PressCodes(rec, rules, points))
    GR_Endpoints = Array(grounds, presses)
End Function

Private Sub GR_AddEdge(ByVal edges As Object, ByVal a As String, ByVal b As String)
    If Not edges.Exists(a) Then edges.Add a, NewDict()
    Dim nb As Object
    Set nb = edges(a)
    nb(b) = True
End Sub

Private Function GR_GroundEnabled(ByVal rules As Object) As Boolean
    GR_GroundEnabled = True
    If Not rules.Exists("ground_grouping") Then Exit Function
    Dim gd As Object
    If TypeName(rules("ground_grouping")) <> "Dictionary" Then Exit Function
    Set gd = rules("ground_grouping")
    If gd Is Nothing Then Exit Function
    If gd.Exists("enabled") Then GR_GroundEnabled = Truthy(gd("enabled"))
End Function

Private Function GR_ScopeSet(ByVal rules As Object) As Object
    Dim scope As Object
    Set scope = NewDict()
    Dim sc As Variant
    sc = Empty
    If rules.Exists("ground_grouping") Then
        If TypeName(rules("ground_grouping")) = "Dictionary" Then
            Dim gd As Object
            Set gd = rules("ground_grouping")
            If gd.Exists("scope_categories") Then sc = gd("scope_categories")
        End If
    End If
    Dim useDefault As Boolean
    useDefault = True
    If IsArray(sc) Then
        If Not ArrIsEmpty(sc) Then useDefault = False
    End If
    If useDefault Then
        scope("单线") = True
        scope("压接线") = True
    Else
        Dim i As Long
        For i = LBound(sc) To UBound(sc)
            scope(CStr(sc(i))) = True
        Next i
    End If
    Set GR_ScopeSet = scope
End Function

' 返回 Array(wires, components)。wires: src_row -> {rec,grounds,presses,nodes}；
' components: Collection of {nodes,rows,grounds,presses}（均为排序后的数组）。
Public Function GR_BuildComponents(ByVal records As Collection, ByVal rulesObj As Object, ByVal points As Object) As Variant
    Dim rules As Object
    Set rules = GR_Rules(rulesObj)
    Dim scope As Object
    Set scope = GR_ScopeSet(rules)
    Dim wires As Object, byNode As Object, edges As Object
    Set wires = NewDict()
    Set byNode = NewDict()
    Set edges = NewDict()
    Dim rec As Object, f As Object
    Dim pat As String, mat As String, cat As String
    Dim ep As Variant, grounds As Variant, presses As Variant
    Dim nG As Long, nP As Long, i As Long
    Dim srcRow As Variant
    Dim nodes() As String
    Dim wire As Object
    Dim sset As Object
    Dim g As Variant, p As Variant
    Dim s As Variant
    Dim n As String
    For Each rec In records
        pat = GR_RawStr(rec("pattern"))
        If Not GR_IsZeroPattern(pat) Then
            Set f = rec("fields")
            mat = RL_ClassifyMaterial(f, CBool(rec("left_weld")) Or CBool(rec("right_weld")), rules)
            cat = RL_Category(mat, rules)
            If scope.Exists(cat) Then
                ep = GR_Endpoints(rec, rules, points)
                grounds = ep(0)
                presses = ep(1)
                nG = GR_ArrLen(grounds)
                nP = GR_ArrLen(presses)
                If nG + nP > 0 Then
                    ReDim nodes(0 To nG + nP - 1)
                    For i = 0 To nG - 1
                        nodes(i) = "G:" & CStr(grounds(LBound(grounds) + i))
                    Next i
                    For i = 0 To nP - 1
                        nodes(nG + i) = "P:" & CStr(presses(LBound(presses) + i))
                    Next i
                    srcRow = rec("src_row")
                    Set wire = NewDict()
                    wire.Add "rec", rec
                    wire.Add "grounds", grounds
                    wire.Add "presses", presses
                    wire.Add "nodes", nodes
                    If wires.Exists(srcRow) Then
                        Set wires(srcRow) = wire
                    Else
                        wires.Add srcRow, wire
                    End If
                    For i = 0 To UBound(nodes)
                        n = nodes(i)
                        If Not byNode.Exists(n) Then byNode.Add n, NewDict()
                        Set sset = byNode(n)
                        sset(srcRow) = True
                    Next i
                    For Each g In grounds
                        For Each p In presses
                            GR_AddEdge edges, "G:" & CStr(g), "P:" & CStr(p)
                            GR_AddEdge edges, "P:" & CStr(p), "G:" & CStr(g)
                        Next p
                    Next g
                    For i = 1 To nG - 1
                        GR_AddEdge edges, "G:" & CStr(grounds(LBound(grounds))), "G:" & CStr(grounds(LBound(grounds) + i))
                        GR_AddEdge edges, "G:" & CStr(grounds(LBound(grounds) + i)), "G:" & CStr(grounds(LBound(grounds)))
                    Next i
                    For i = 1 To nP - 1
                        GR_AddEdge edges, "P:" & CStr(presses(LBound(presses))), "P:" & CStr(presses(LBound(presses) + i))
                        GR_AddEdge edges, "P:" & CStr(presses(LBound(presses) + i)), "P:" & CStr(presses(LBound(presses)))
                    Next i
                End If
            End If
        End If
    Next rec

    ' 起点：by_node 中的搭铁节点，按名称排序。
    Dim startSet As Object
    Set startSet = NewDict()
    Dim k As Variant
    For Each k In byNode.Keys
        If Left$(CStr(k), 1) = "G" Then startSet(CStr(k)) = True
    Next k
    Dim starts As Variant
    starts = GR_SortedKeys(startSet)
    Dim seen As Object
    Set seen = NewDict()
    Dim components As Collection
    Set components = New Collection
    Dim start As Variant
    Dim queue As Collection, head As Long, cur As String, nxt As Variant
    Dim nodesSet As Object, rowIds As Object
    Dim gNames As Object, pNames As Object
    Dim gSorted As Variant, pSorted As Variant
    Dim nodeKeys() As String
    Dim rowsArr As Variant, groundsArr As Variant, pressesArr As Variant
    Dim comp As Object
    Dim rgs As Object, pss As Object
    Dim gn As Long, pn As Long
    For Each start In starts
        If Not seen.Exists(CStr(start)) Then
            Set queue = New Collection
            queue.Add CStr(start)
            head = 1
            Set nodesSet = NewDict()
            Do While head <= queue.Count
                cur = CStr(queue(head))
                head = head + 1
                If Not nodesSet.Exists(cur) Then
                    nodesSet(cur) = True
                    If edges.Exists(cur) Then
                        For Each nxt In edges(cur).Keys
                            If Not nodesSet.Exists(CStr(nxt)) Then queue.Add CStr(nxt)
                        Next nxt
                    End If
                End If
            Loop
            For Each k In nodesSet.Keys
                seen(CStr(k)) = True
            Next k
            Set rowIds = NewDict()
            For Each k In nodesSet.Keys
                If byNode.Exists(CStr(k)) Then
                    For Each s In byNode(CStr(k)).Keys
                        rowIds(s) = True
                    Next s
                End If
            Next k
            If rowIds.Count > 0 Then
                Set gNames = NewDict()
                Set pNames = NewDict()
                For Each k In nodesSet.Keys
                    If Left$(CStr(k), 1) = "G" Then
                        gNames(Mid$(CStr(k), 3)) = True
                    Else
                        pNames(Mid$(CStr(k), 3)) = True
                    End If
                Next k
                gSorted = GR_SortedKeys(gNames)
                pSorted = GR_SortedKeys(pNames)
                gn = GR_ArrLen(gSorted)
                pn = GR_ArrLen(pSorted)
                ReDim nodeKeys(0 To gn + pn - 1)
                For i = 0 To gn - 1
                    nodeKeys(i) = "G:" & CStr(gSorted(LBound(gSorted) + i))
                Next i
                For i = 0 To pn - 1
                    nodeKeys(gn + i) = "P:" & CStr(pSorted(LBound(pSorted) + i))
                Next i
                rowsArr = GR_SortedLongKeys(rowIds)
                Set rgs = NewDict()
                For Each s In rowIds.Keys
                    Set wire = wires(s)
                    grounds = wire("grounds")
                    For i = LBound(grounds) To UBound(grounds)
                        rgs(CStr(grounds(i))) = True
                    Next i
                Next s
                groundsArr = GR_SortedKeys(rgs)
                Set pss = NewDict()
                For i = 0 To pn - 1
                    pss(CStr(pSorted(LBound(pSorted) + i))) = True
                Next i
                pressesArr = GR_SortedKeys(pss)
                Set comp = NewDict()
                comp.Add "nodes", nodeKeys
                comp.Add "rows", rowsArr
                comp.Add "grounds", groundsArr
                comp.Add "presses", pressesArr
                components.Add comp
            End If
        End If
    Next start
    GR_BuildComponents = Array(wires, components)
End Function

Private Function GR_VariantsLen(ByVal variants As Variant) As Long
    If IsObject(variants) Then
        If TypeName(variants) = "Collection" Then GR_VariantsLen = variants.Count
        Exit Function
    End If
    If IsArray(variants) Then
        If Not ArrIsEmpty(variants) Then GR_VariantsLen = UBound(variants) - LBound(variants) + 1
        Exit Function
    End If
End Function

' 回路号集合的规范签名（排序 + 长度前缀），仅用于把相同集合归到同一配置组。
Private Function GR_SetSignature(ByVal setDict As Object) As String
    Dim keys As Variant, i As Long, s As String, sig As String
    keys = GR_SortedKeys(setDict)
    For i = LBound(keys) To UBound(keys)
        s = CStr(keys(i))
        sig = sig & CStr(Len(s)) & ":" & s & ";"
    Next i
    GR_SetSignature = sig
End Function

Private Function GR_ConfigGroupsSorted(ByVal groups As Collection) As Collection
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
    Set GR_ConfigGroupsSorted = out
End Function

' 返回 Collection of {configs: Long数组, rows: Collection of {w, idxs, active}}。
Public Function GR_ConfigGroups(ByVal component As Object, ByVal wires As Object, ByVal variants As Variant) As Collection
    Dim result As Collection
    Set result = New Collection
    Dim compRows As Variant
    compRows = component("rows")
    Dim nRows As Long, i As Long
    nRows = GR_ArrLen(compRows)
    If nRows = 0 Then
        Set GR_ConfigGroups = result
        Exit Function
    End If
    Dim vcount As Long
    vcount = GR_VariantsLen(variants)
    Dim s As Variant, w As Object, rec As Object, pat As String
    Dim gr As Object, tr As Object, idxs As Variant
    Dim activeArr() As Variant
    Dim triples As Collection
    If vcount = 0 Then
        Set triples = New Collection
        For Each s In compRows
            Set w = wires(s)
            Set tr = NewDict()
            tr.Add "w", w
            tr.Add "idxs", Array()
            tr.Add "active", Array()
            triples.Add tr
        Next s
        Set gr = NewDict()
        gr.Add "configs", Array()
        gr.Add "rows", triples
        result.Add gr
        Set GR_ConfigGroups = result
        Exit Function
    End If
    Dim sets As Object
    Set sets = NewDict()
    Dim j As Long
    Dim sd As Object, lbl As String
    For j = 0 To vcount - 1
        For Each s In compRows
            Set w = wires(s)
            Set rec = w("rec")
            pat = GR_RawStr(rec("pattern"))
            If Len(pat) > j Then
                If Mid$(pat, j + 1, 1) = "1" Then
                    If Not sets.Exists(j) Then sets.Add j, NewDict()
                    Set sd = sets(j)
                    lbl = GR_FGet(rec("fields"), "回路号")
                    sd(lbl) = True
                End If
            End If
        Next s
    Next j
    Dim bySig As Object, sig As String
    Set bySig = NewDict()
    Dim k As Variant
    For Each k In sets.Keys
        sig = GR_SetSignature(sets(k))
        If Not bySig.Exists(sig) Then bySig.Add sig, New Collection
        bySig(sig).Add CLng(k)
    Next k
    Dim groups As Collection
    Set groups = New Collection
    Dim js As Collection, cfgs() As Long, p As Long
    Dim active As Object, jv As Variant, jj As Long, cnt As Long
    Dim sk As Variant
    For Each sk In bySig.Keys
        Set js = bySig(sk)
        ReDim cfgs(0 To js.Count - 1)
        For p = 1 To js.Count
            cfgs(p - 1) = CLng(js(p))
        Next p
        GR_SortLongs cfgs
        Set triples = New Collection
        For Each s In compRows
            Set w = wires(s)
            Set rec = w("rec")
            pat = GR_RawStr(rec("pattern"))
            Set active = NewDict()
            For p = 0 To UBound(cfgs)
                jj = cfgs(p)
                If jj < Len(pat) Then
                    If Mid$(pat, jj + 1, 1) = "1" Then active(jj) = True
                End If
            Next p
            If active.Count > 0 Then
                cnt = active.Count
                ReDim activeArr(0 To cnt - 1)
                p = 0
                For Each jv In active.Keys
                    activeArr(p) = CLng(jv)
                    p = p + 1
                Next jv
                Set tr = NewDict()
                tr.Add "w", w
                tr.Add "idxs", cfgs
                tr.Add "active", activeArr
                triples.Add tr
            End If
        Next s
        If triples.Count > 0 Then
            Set gr = NewDict()
            gr.Add "configs", cfgs
            gr.Add "rows", triples
            groups.Add gr
        End If
    Next sk
    Set GR_ConfigGroups = GR_ConfigGroupsSorted(groups)
End Function

' 大组材料：多根并头 / 单根带压接点 / 单根搭铁单线。
Public Function GR_GroundMaterial(ByVal component As Object) As String
    If GR_ArrLen(component("rows")) > 1 Then
        GR_GroundMaterial = "并头搭铁线"
    ElseIf GR_ArrLen(component("presses")) > 0 Then
        GR_GroundMaterial = "压接搭铁线"
    Else
        GR_GroundMaterial = "搭铁单线"
    End If
End Function

Private Function GR_RowHasSrc(ByVal row As Object) As Boolean
    If row Is Nothing Then Exit Function
    If Not row.Exists("_src") Then Exit Function
    If IsEmpty(row("_src")) Or IsNull(row("_src")) Then Exit Function
    GR_RowHasSrc = True
End Function

Public Function GR_ApplyGroundGrouping(ByVal rows As Collection, ByVal records As Collection, ByVal variants As Variant, ByVal rulesObj As Object, ByVal points As Object) As Collection
    Dim rules As Object
    Set rules = GR_Rules(rulesObj)
    If Not GR_GroundEnabled(rules) Then
        Set GR_ApplyGroundGrouping = rows
        Exit Function
    End If
    Dim built As Variant
    built = GR_BuildComponents(records, rules, points)
    Dim wires As Object, components As Collection
    Set wires = built(0)
    Set components = built(1)
    If components.Count = 0 Then
        Set GR_ApplyGroundGrouping = rows
        Exit Function
    End If

    Dim bySrc As Object
    Set bySrc = NewDict()
    Dim row As Object, key As Variant
    For Each row In rows
        If GR_RowHasSrc(row) Then
            key = row("_src")
        Else
            key = "__NO_SRC__"
        End If
        If Not bySrc.Exists(key) Then bySrc.Add key, New Collection
        bySrc(key).Add row
    Next row
    Dim comp As Object, compSrc As Object, s As Variant, out As Collection
    Set compSrc = NewDict()
    For Each comp In components
        For Each s In comp("rows")
            compSrc(s) = True
        Next s
    Next comp
    Set out = New Collection
    For Each row In rows
        If GR_RowHasSrc(row) Then
            key = row("_src")
        Else
            key = "__NO_SRC__"
        End If
        If Not compSrc.Exists(key) Then out.Add row
    Next row

    Dim ci As Long, cid As String, groups As Collection, g As Object
    Dim mat As String, vcount As Long, j As Long
    Dim cfgPat As String
    Dim seen As Object, tr As Object, w As Object, rec As Object
    Dim baseCol As Collection, nr As Object, base0 As Object
    Dim code As String, dup As Boolean
    Dim presses As Variant, rg As Variant, nPress As Long, nGround As Long
    Dim weldCode As String, idxs As Variant, active As Variant
    Dim flags() As Variant, a As Long
    Dim srcVal As Variant
    Dim oldNote As String, noteTxt As String

    For ci = 1 To components.Count
        Set comp = components(ci)
                If ci < 10 Then cid = "G0" & CStr(ci) Else cid = "G" & CStr(ci)
        Set groups = GR_ConfigGroups(comp, wires, variants)
        If groups.Count > 0 Then
            mat = GR_GroundMaterial(comp)
            Set seen = NewDict()
            vcount = GR_VariantsLen(variants)
            For Each g In groups
                cfgPat = ""
                For j = 0 To vcount - 1
                    If ArrContains(g("configs"), j) Then
                        cfgPat = cfgPat & "1"
                    Else
                        cfgPat = cfgPat & "0"
                    End If
                Next j
                idxs = g("configs")
                For Each tr In g("rows")
                    Set w = tr("w")
                    Set rec = w("rec")
                    srcVal = rec("src_row")
                    Set baseCol = Nothing
                    If bySrc.Exists(srcVal) Then Set baseCol = bySrc(srcVal)
                    If Not baseCol Is Nothing Then
                        If baseCol.Count > 0 Then
                            Set base0 = baseCol(1)
                            Set nr = CloneDict(base0)
                            code = GR_FGet(rec("fields"), "回路号")
                            dup = seen.Exists(code)
                            If Not dup Then seen(code) = True
                            nr("材料名称") = mat
                            presses = w("presses")
                            nPress = GR_ArrLen(presses)
                            If nPress > 0 Then
                                weldCode = ArrJoin(presses, "&")
                                nr("焊点代号") = weldCode
                                If base0.Exists("焊点方向") Then
                                    nr("焊点方向") = base0("焊点方向")
                                Else
                                    nr("焊点方向") = GR_NULL
                                End If
                            Else
                                nr("焊点代号") = GR_NULL
                                nr("焊点方向") = GR_NULL
                            End If
                            rg = w("grounds")
                            nGround = GR_ArrLen(rg)
                            If nGround = 0 Then
                                rg = comp("grounds")
                                nGround = GR_ArrLen(rg)
                            End If
                            If nGround = 0 Then rg = Array()
                            If GR_ArrLen(rg) > 0 Then
                                oldNote = PyStrip(GR_RawStr(GetItemOrEmpty(nr, "备注")))
                                If oldNote = "" Or oldNote = GR_NULL Then oldNote = ""
                                noteTxt = "搭铁点：" & ArrJoin(rg, "、")
                                If Len(oldNote) > 0 Then
                                    nr("备注") = oldNote & "；" & noteTxt
                                Else
                                    nr("备注") = noteTxt
                                End If
                            End If
                            nr("_grp_key") = Array("搭铁", cid, idxs)
                            nr("_grp_pat") = cfgPat
                            nr("_configs") = idxs
                            active = tr("active")
                            If vcount > 0 Then
                                ReDim flags(0 To vcount - 1)
                                For a = 0 To vcount - 1
                                    If ArrContains(active, a) Then
                                        flags(a) = "X"
                                    Else
                                        flags(a) = GR_NULL
                                    End If
                                Next a
                                nr("_variants") = flags
                            Else
                                nr("_variants") = Array()
                            End If
                            nr("_dup") = dup
                            nr("_ground_group") = cid
                            out.Add nr
                        End If
                    End If
                Next tr
            Next g
        End If
    Next ci
    Set GR_ApplyGroundGrouping = out
End Function

Private Function GetItemOrEmpty(ByVal d As Object, ByVal k As String) As Variant
    If d Is Nothing Then Exit Function
    If d.Exists(k) Then GetItemOrEmpty = d(k)
End Function
