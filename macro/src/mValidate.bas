Option Explicit

' wire2mbom · 转换前校验 / 源表缺项 / 来源追溯（对应 Python core/validate.py 与 pipeline._source_gaps/_trace）
' 问题定位到「源表行号 + 字段」；level: error 阻断 / warn 可导出需复核 / info 提示。

Public Function VD_Validate(ByVal meta As Object, ByVal records As Collection, ByVal rows As Collection, ByVal rulesObj As Object, ByVal templateObj As Object, Optional ByVal points As Object = Nothing) As Collection
    Dim issues As Collection
    Dim vcfg As Object, req As Variant, i As Long, fieldName As String
    Dim groundSet As Object, weldSet As Object
    Dim seen As Object, rec As Object, f As Object, row As Object
    Dim srcRow As Variant, leftW As Boolean, rightW As Boolean, hasWeld As Boolean
    Dim mat As String, isBought As Boolean
    Dim valRaw As String, valClean As String, rawFull As String
    Dim codeClean As String, lst As Collection, dupKey As Variant
    Dim remRaw As String, noteWeld As Boolean, hasGround As Boolean
    Dim dirRaw As String, codeRaw As String
    Dim sideIdx As Long, sideTxt As String, cavk As String, termk As String, flagk As String
    Dim skip As Boolean, termClean As String

    Set issues = New Collection
    If rulesObj Is Nothing Then Set rulesObj = CFG_RulesObject()
    If templateObj Is Nothing Then Set templateObj = CFG_TemplateObject("")
    If meta Is Nothing Then Set meta = NewDict()
    If records Is Nothing Then Set records = New Collection
    If rows Is Nothing Then Set rows = New Collection
    Set vcfg = VD_DictOrEmpty(rulesObj, "validation")

    ' 必填字段：模板 required_fields 优先，其次规则，最后兜底 回路号
    req = Empty
    If templateObj.Exists("required_fields") Then req = templateObj("required_fields")
    If Not VD_HasItems(req) Then
        req = Empty
        If vcfg.Exists("required_fields") Then req = vcfg("required_fields")
    End If
    If Not VD_HasItems(req) Then req = Array("回路号")

    ' ---- 模板/元信息级
    If Not VD_MetaTruthy(meta, "图纸号") Then
        issues.Add VD_MakeIssue("warn", "META_图纸号", "表头没找到线束图纸号，将用数据列兜底或留空", Empty, Empty)
    End If
    If Not VD_MetaTruthy(meta, "车型") Then
        issues.Add VD_MakeIssue("warn", "META_车型", "表头没找到车型", Empty, Empty)
    End If

    Set groundSet = NewDict()
    Set weldSet = NewDict()
    VD_FillPointSets points, groundSet, weldSet
    Set seen = NewDict()

    ' ---- 逐条记录
    For Each rec In records
        Set f = VD_DictOrEmpty(rec, "fields")
        srcRow = Empty
        If rec.Exists("src_row") Then srcRow = rec("src_row")
        leftW = False
        If rec.Exists("left_weld") Then leftW = Truthy(rec("left_weld"))
        rightW = False
        If rec.Exists("right_weld") Then rightW = Truthy(rec("right_weld"))

        For i = LBound(req) To UBound(req)
            fieldName = CStr(req(i))
            valRaw = VD_OrText(VD_Get(f, fieldName, ""))
            valClean = PyStrip(valRaw)
            rawFull = VD_PlainStr(VD_Get(f, fieldName, ""))
            If Len(valClean) = 0 Or rawFull = "-" Then
                issues.Add VD_MakeIssue("error", "REQ_" & fieldName, "必填字段为空：" & fieldName, srcRow, fieldName)
            End If
        Next i

        If VD_CfgBool(vcfg, "warn_empty_length", True) Then
            valClean = PyStrip(VD_OrText(VD_Get(f, "净长度", "")))
            If valClean = "" Or valClean = "-" Then
                issues.Add VD_MakeIssue("warn", "GAP_长度", "净长度为空（下料长度会留 '-'）", srcRow, "净长度")
            End If
        End If

        hasWeld = leftW Or rightW
        mat = RL_ClassifyMaterial(f, hasWeld, rulesObj)
        isBought = (mat = "天线") Or (mat = "气囊总成")

        If VD_CfgBool(vcfg, "warn_connector_terminal_empty", True) And Not isBought Then
            If (Not leftW) And VD_IsEmptyOrDash(VD_Get(f, "左端子", "")) _
                    And Not VD_CodeInSet(f, "左标号", groundSet) And Not VD_CodeInSet(f, "左标号", weldSet) Then
                issues.Add VD_MakeIssue("warn", "GAP_端子1", "连接器端缺端子型号（源表该格为空）", srcRow, "左端子")
            End If
            If (Not rightW) And VD_IsEmptyOrDash(VD_Get(f, "右端子", "")) _
                    And Not VD_CodeInSet(f, "右标号", groundSet) And Not VD_CodeInSet(f, "右标号", weldSet) Then
                issues.Add VD_MakeIssue("warn", "GAP_端子2", "连接器端缺端子型号（源表该格为空）", srcRow, "右端子")
            End If
        End If

        codeClean = PyStrip(VD_OrText(VD_Get(f, "回路号", "")))
        If Len(codeClean) > 0 Then
            If Not seen.Exists(codeClean) Then
                Set lst = New Collection
                seen.Add codeClean, lst
            End If
            Set lst = seen(codeClean)
            lst.Add srcRow
        End If
    Next rec

    ' ---- 回路号重复（seen 的插入顺序）
    For Each dupKey In seen.Keys
        Set lst = seen(CStr(dupKey))
        If lst.Count > 1 Then
            issues.Add VD_MakeIssue("info", "DUP_回路号", "同一回路号出现 " & CStr(lst.Count) & " 次（源表重复行，请确认是否多根线）", lst(1), "回路号")
        End If
    Next dupKey

    ' ---- 输出行级
    For Each row In rows
        remRaw = VD_OrText(VD_Get(row, "备注", ""))
        noteWeld = (InStr(1, remRaw, "焊点", vbBinaryCompare) > 0) And (remRaw <> "-")
        hasGround = False
        If row.Exists("_ground_group") Then hasGround = Truthy(row("_ground_group"))
        dirRaw = VD_PlainStr(VD_Get(row, "焊点方向", ""))
        codeRaw = VD_PlainStr(VD_Get(row, "焊点代号", ""))

        If (Not hasGround) And (Not noteWeld) Then
            If VD_IsEmptyOrDash(PyStrip(dirRaw)) And codeRaw <> "" And codeRaw <> "-" Then
                issues.Add VD_MakeIssue("warn", "OUT_焊点方向", "焊点方向为空", VD_Get(row, "_src", Empty), "焊点方向")
            End If
        End If
        If VD_IsEmptyOrDash(PyStrip(codeRaw)) Then GoTo NextRow

        For sideIdx = 1 To 2
            sideTxt = CStr(sideIdx)
            cavk = "孔位" & sideTxt
            termk = "端子" & sideTxt
            flagk = "_ebom_terminal" & sideTxt
            skip = False
            If row.Exists(flagk) Then skip = Truthy(row(flagk))
            If Not skip Then
                If RL_IsRL(VD_Get(row, cavk, Empty), rulesObj) Then
                    termClean = PyStrip(VD_PlainStr(VD_Get(row, termk, "")))
                    If Not VD_IsEmptyOrDash(termClean) Then
                        issues.Add VD_MakeIssue("warn", "OUT_焊点端子", "压接点端（孔位 R/L）填了端子型号，请确认是否中压端子", VD_Get(row, "_src", Empty), termk)
                    End If
                End If
            End If
        Next sideIdx
NextRow:
    Next row

    ' 稳定排序：级别(rank) -> 源表行号(空=0) -> code 字典序
    Set VD_Validate = VD_StableSort(issues)
End Function

' 问题排序键（error=0, warn=1, 其它=2; src_row or 0; code）；模块内稳定排序直接调用。
Public Function VD_IssueSortKey(ByVal issue As Object) As Variant
    Dim lev As String, rank As Long, srcK As Double, v As Variant, codeK As String
    lev = VD_PlainStr(VD_Get(issue, "level", ""))
    If lev = "error" Then
        rank = 0
    ElseIf lev = "warn" Then
        rank = 1
    Else
        rank = 2
    End If
    srcK = 0#
    v = VD_Get(issue, "src_row", Empty)
    If Not IsObject(v) Then
        If Not IsEmpty(v) And Not IsNull(v) Then
            If IsNumeric(v) Then srcK = CDbl(v)
        End If
    End If
    codeK = VD_PlainStr(VD_Get(issue, "code", ""))
    VD_IssueSortKey = Array(rank, srcK, codeK)
End Function

' 模块内稳定归并排序（不依赖 Application.Run，WPS/Excel 均可用）。
Private Function VD_StableSort(ByVal col As Collection) As Collection
    Dim arr() As Variant, keys() As Variant
    Dim tmpArr() As Variant, tmpKeys() As Variant
    Dim n As Long, i As Long, width As Long, left As Long, mid As Long, right As Long
    Dim a As Long, b As Long, kk As Long
    n = col.Count
    If n <= 1 Then Set VD_StableSort = col: Exit Function
    ReDim arr(0 To n - 1): ReDim keys(0 To n - 1)
    For i = 0 To n - 1
        Set arr(i) = col(i + 1)
        keys(i) = VD_IssueSortKey(arr(i))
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
            a = left: b = mid: kk = left
            Do While a < mid And b < right
                If CmpVariant(keys(a), keys(b)) <= 0 Then
                    Set tmpArr(kk) = arr(a): tmpKeys(kk) = keys(a): a = a + 1
                Else
                    Set tmpArr(kk) = arr(b): tmpKeys(kk) = keys(b): b = b + 1
                End If
                kk = kk + 1
            Loop
            Do While a < mid
                Set tmpArr(kk) = arr(a): tmpKeys(kk) = keys(a): a = a + 1: kk = kk + 1
            Loop
            Do While b < right
                Set tmpArr(kk) = arr(b): tmpKeys(kk) = keys(b): b = b + 1: kk = kk + 1
            Loop
            left = left + 2 * width
        Loop
        For i = 0 To n - 1
            Set arr(i) = tmpArr(i): keys(i) = tmpKeys(i)
        Next i
        width = width * 2
    Loop
    Set VD_StableSort = New Collection
    For i = 0 To n - 1
        VD_StableSort.Add arr(i)
    Next i
End Function

' 源表缺项统计（镜像 pipeline._source_gaps；不按 _dup 过滤，与 Python 一致）。
Public Function VD_SourceGaps(ByVal rows As Collection, ByVal rulesObj As Object, Optional ByVal points As Object = Nothing) As Collection
    Dim gaps As Collection
    Dim groundSet As Object, weldSet As Object
    Dim row As Object, codeVal As Variant, nameTxt As String, mat As String, isBought As Boolean
    Dim sideIdx As Long, cavk As String, termk As String, labk As String
    Dim skip As Boolean, labTxt As String, termVal As Variant
    Set gaps = New Collection
    If rulesObj Is Nothing Then Set rulesObj = CFG_RulesObject()
    If rows Is Nothing Then Set VD_SourceGaps = gaps: Exit Function
    Set groundSet = NewDict()
    Set weldSet = NewDict()
    VD_FillPointSets points, groundSet, weldSet

    For Each row In rows
        codeVal = VD_Get(row, "图纸号", "-")
        If IsEmpty(codeVal) Or IsNull(codeVal) Then codeVal = "-"
        If IsObject(codeVal) Then codeVal = "-"
        nameTxt = VD_PlainStr(VD_Get(row, "材料名称", ""))
        mat = RL_Category(nameTxt, rulesObj)
        isBought = (mat = "天线") Or (mat = "气囊总成")

        For sideIdx = 1 To 2
            cavk = "孔位" & CStr(sideIdx)
            termk = "端子" & CStr(sideIdx)
            labk = "护套" & CStr(sideIdx)
            skip = isBought
            If Not skip Then
                If RL_IsRL(VD_Get(row, cavk, Empty), rulesObj) Then skip = True
            End If
            If Not skip Then
                labTxt = UCase$(PyStrip(VD_OrText(VD_Get(row, labk, ""))))
                If Len(labTxt) > 0 Then
                    If groundSet.Exists(labTxt) Or weldSet.Exists(labTxt) Then skip = True
                End If
            End If
            If Not skip Then
                termVal = VD_Get(row, termk, Empty)
                If VD_IsExactDash(termVal) Then
                    gaps.Add VD_MakeGap(codeVal, VD_Get(row, "材料名称", Empty), termk, "连接器端缺端子型号（源表该格为空）", VD_Get(row, "_src", Empty))
                End If
            End If
        Next sideIdx

        If VD_IsExactDash(VD_Get(row, "客户号", Empty)) Then
            gaps.Add VD_MakeGap(codeVal, VD_Get(row, "材料名称", Empty), "客户号", "源表供应商零件号为空", VD_Get(row, "_src", Empty))
        End If
    Next row
    Set VD_SourceGaps = gaps
End Function

' 来源追溯（镜像 pipeline._trace）；输出行号从 1 开始。
Public Function VD_Trace(ByVal rows As Collection) As Collection
    Dim out As Collection
    Dim row As Object, i As Long, grp As Variant
    Set out = New Collection
    If rows Is Nothing Then Set VD_Trace = out: Exit Function
    For i = 1 To rows.Count
        Set row = rows(i)
        grp = Empty
        If row.Exists("_grp_pat") Then
            If Truthy(row("_grp_pat")) Then grp = row("_grp_pat")
        End If
        If Not Truthy(grp) Then
            If row.Exists("_pat") Then grp = row("_pat")
        End If
        out.Add VD_MakeTrace(i, VD_Get(row, "_src", Empty), VD_Get(row, "图纸号", Empty), VD_Get(row, "材料名称", Empty), VD_Get(row, "焊点代号", Empty), grp, VD_Get(row, "看板号2", Empty), VD_Get(row, "看板号1", Empty))
    Next i
    Set VD_Trace = out
End Function

Private Function VD_MakeTrace(ByVal outRow As Long, ByVal src As Variant, ByVal circuit As Variant, ByVal mat As Variant, ByVal weld As Variant, ByVal cfg As Variant, ByVal b2 As Variant, ByVal b1 As Variant) As Object
    Dim d As Object
    Set d = NewDict()
    d.Add "输出行号", outRow
    d.Add "源表行号", src
    d.Add "回路号", circuit
    d.Add "材料名称", mat
    d.Add "焊点代号", weld
    d.Add "配置组", cfg
    d.Add "看板号2", b2
    d.Add "看板号1", b1
    Set VD_MakeTrace = d
End Function

Private Function VD_MakeGap(ByVal circuit As Variant, ByVal mat As Variant, ByVal miss As String, ByVal desc As String, ByVal src As Variant) As Object
    Dim d As Object
    Set d = NewDict()
    d.Add "回路号", circuit
    d.Add "材料名称", mat
    d.Add "缺失字段", miss
    d.Add "说明", desc
    d.Add "源表行号", src
    Set VD_MakeGap = d
End Function

Private Function VD_MakeIssue(ByVal level As String, ByVal code As String, ByVal message As String, ByVal srcRow As Variant, ByVal fieldVal As Variant) As Object
    Dim d As Object
    Set d = NewDict()
    d.Add "level", level
    d.Add "code", code
    d.Add "message", message
    d.Add "src_row", srcRow
    d.Add "field", fieldVal
    d.Add "sheet", ""
    Set VD_MakeIssue = d
End Function

' points 的 ground/weld 键集合（大写）；points 为 Nothing/缺键时集合为空。
Private Sub VD_FillPointSets(ByVal points As Object, ByRef groundSet As Object, ByRef weldSet As Object)
    Dim k As Variant
    If points Is Nothing Then Exit Sub
    If Not points.Exists("ground") Then GoTo DoWeld
    If IsObject(points("ground")) Then
        If TypeName(points("ground")) = "Dictionary" Then
            For Each k In points("ground").Keys
                groundSet(UCase$(CStr(k))) = True
            Next k
        End If
    End If
DoWeld:
    If Not points.Exists("weld") Then Exit Sub
    If IsObject(points("weld")) Then
        If TypeName(points("weld")) = "Dictionary" Then
            For Each k In points("weld").Keys
                weldSet(UCase$(CStr(k))) = True
            Next k
        End If
    End If
End Sub

Private Function VD_CodeInSet(ByVal f As Object, ByVal labelField As String, ByVal codeSet As Object) As Boolean
    Dim lab As String
    lab = UCase$(PyStrip(VD_OrText(VD_Get(f, labelField, ""))))
    If Len(lab) > 0 Then
        If codeSet.Exists(lab) Then VD_CodeInSet = True
    End If
End Function

Private Function VD_HasItems(ByVal v As Variant) As Boolean
    If IsObject(v) Then
        If TypeName(v) = "Collection" Then VD_HasItems = (v.Count > 0)
        Exit Function
    End If
    If IsArray(v) Then
        If Not ArrIsEmpty(v) Then VD_HasItems = True
    End If
End Function

Private Function VD_MetaTruthy(ByVal d As Object, ByVal key As String) As Boolean
    If d Is Nothing Then Exit Function
    If Not d.Exists(key) Then Exit Function
    VD_MetaTruthy = Truthy(d(key))
End Function

Private Function VD_DictOrEmpty(ByVal parent As Object, ByVal key As String) As Object
    If parent Is Nothing Then Set VD_DictOrEmpty = NewDict(): Exit Function
    If Not parent.Exists(key) Then Set VD_DictOrEmpty = NewDict(): Exit Function
    If IsObject(parent(key)) Then
        If TypeName(parent(key)) = "Dictionary" Then Set VD_DictOrEmpty = parent(key): Exit Function
    End If
    Set VD_DictOrEmpty = NewDict()
End Function

Private Function VD_Get(ByVal d As Object, ByVal key As String, ByVal def As Variant) As Variant
    If d Is Nothing Then VD_Get = def: Exit Function
    If Not d.Exists(key) Then VD_Get = def: Exit Function
    VD_Get = d(key)
End Function

' str(v or "")：空/None/零值按空串处理。
Private Function VD_OrText(ByVal v As Variant) As String
    If IsObject(v) Then Exit Function
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    If Truthy(v) Then VD_OrText = CStr(v)
End Function

' str(v)：缺失默认由调用方给出；这里对 Empty/Null 返回空串。
Private Function VD_PlainStr(ByVal v As Variant) As String
    If IsObject(v) Then Exit Function
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    VD_PlainStr = CStr(v)
End Function

Private Function VD_IsEmptyOrDash(ByVal s As String) As Boolean
    If s = "" Or s = "-" Then VD_IsEmptyOrDash = True
End Function

Private Function VD_IsExactDash(ByVal v As Variant) As Boolean
    If IsObject(v) Then Exit Function
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    If VarType(v) = vbString Then
        VD_IsExactDash = (CStr(v) = "-")
    End If
End Function

Private Function VD_CfgBool(ByVal d As Object, ByVal key As String, ByVal def As Boolean) As Boolean
    If d Is Nothing Then VD_CfgBool = def: Exit Function
    If Not d.Exists(key) Then VD_CfgBool = def: Exit Function
    VD_CfgBool = Truthy(d(key))
End Function
