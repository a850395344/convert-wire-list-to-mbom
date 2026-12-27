Option Explicit

' wire2mbom · 主转换流水线（对应 Python core/pipeline.py，逻辑 100% 对称）
' 执行顺序：读取线表 -> 可选点位表/EBOM -> 构建分组与排序 -> EBOM 补端子与工艺 -> 合压识别 -> 看板号分配
'          -> 纯导线物料汇总/源数据缺项/校验/追溯 -> 可选插入 EBOM 辅料独立行（端子/收缩管/胶带）-> 返回结果字典。

Public Function PL_NewIssue(ByVal level As String, ByVal code As String, ByVal message As String, Optional ByVal srcRow As Variant, Optional ByVal field As String = "") As Object
    Dim d As Object
    Set d = NewDict()
    d.Add "level", level
    d.Add "code", code
    d.Add "message", message
    d.Add "src_row", srcRow
    d.Add "field", field
    d.Add "sheet", ""
    Set PL_NewIssue = d
End Function

Public Function PL_Run(ByVal srcPath As String, Optional ByVal ebomPath As String = "", Optional ByVal pointsPath As String = "", Optional ByVal templateId As String = "", Optional ByVal wireSheet As String = "", Optional ByVal ebomSheet As String = "", Optional ByVal cachedRd As Object = Nothing, Optional ByVal cachedEbom As Object = Nothing, Optional ByVal cachedPoints As Object = Nothing, Optional ByVal kanbanStarts As Object = Nothing) As Object
    Dim rules As Object, res As Object, rd As Object, meta As Object
    Dim variants As Variant, records As Collection, points As Object, maps As Object, pts As Object, ebom As Object
    Dim build As Object, rows As Collection, stats As Object, crimp As Object, coder As Collection
    Dim rdIssues As Collection, agg As Collection, gaps As Collection, vdIssues As Collection, combined As Collection
    Dim ex As String, reads As String, i As Long, trace As Collection
    Dim allIssues As Collection, enrich As Object, errs As Collection
    Dim t0 As Double, stage As String
    t0 = Timer
    On Error GoTo PLFail
    CFG_Ensure
    Set rules = gRules
    Set res = NewDict()
    res.Add "ok", False
    res.Add "error", ""
    res.Add "srcPath", srcPath
    res.Add "ebomPath", ebomPath
    res.Add "pointsPath", pointsPath
    res.Add "templateId", IIf(Len(templateId) = 0, "auto_wirelist", templateId)
    res.Add "sourceName", FileNameOnly(srcPath)
    res.Add "meta", NewDict()
    res.Add "variants", Array()
    res.Add "variantCount", 0
    res.Add "rows", New Collection
    res.Add "stats", NewDict()
    res.Add "aggregation", New Collection
    res.Add "issues", New Collection
    res.Add "trace", New Collection
    Set allIssues = New Collection

    If Len(Trim$(srcPath)) = 0 Then
        ex = "未选择线表文件。"
        GoTo FatalExit
    End If
    If Not FileExists(srcPath) Then
        ex = "线表文件不存在：" & srcPath
        GoTo FatalExit
    End If

    If Not cachedRd Is Nothing Then
        UI_Progress 10, "复用已读取线表：" & FileNameOnly(srcPath)
        Set rd = cachedRd
    Else
        UI_Progress 5, "读取线表：" & FileNameOnly(srcPath)
        Set rd = RD_Read(srcPath, templateId, wireSheet, False)
    End If
    If Not CBool(rd("ok")) Then
        ex = CStr(rd("error"))
        allIssues.Add PL_NewIssue("error", "READ_FAIL", ex, Null, "")
        GoTo FatalExit
    End If
    Set meta = rd("meta")
    variants = rd("variants")
    Set records = rd("records")
    Set res("meta") = meta
    res("variants") = variants
    res("variantCount") = CLng(rd("variantCount"))
    Set res("records") = records

    ' Optional points table
    Set points = Nothing
    If Len(Trim$(pointsPath)) > 0 Then
        If Not cachedPoints Is Nothing Then
            Set pts = cachedPoints
        Else
            Set pts = PT_Load(pointsPath)
        End If
        If Not CBool(pts("ok")) Then
            ex = CStr(pts("error"))
            allIssues.Add PL_NewIssue("error", "POINTS_FAIL", ex, Null, "")
            GoTo FatalExit
        End If
        Set points = pts
        Set res("points") = pts
    End If

    ' Optional EBOM maps
    Set ebom = Nothing
    If Len(Trim$(ebomPath)) > 0 Then
        If Not cachedEbom Is Nothing Then
            Set ebom = cachedEbom
        Else
            Set ebom = EB_Load(ebomPath, ebomSheet, False)
        End If
        If Not CBool(ebom("ok")) Then
            ex = CStr(ebom("error"))
            allIssues.Add PL_NewIssue("error", "EBOM_FAIL", ex, Null, "")
            GoTo FatalExit
        End If
        Set res("ebomMaps") = ebom
    End If

    UI_Progress 25, "转换与分组"
    stage = "TR_BuildRows"
    W2M_Trace "PL_Run: calling TR_BuildRows"
    Set build = TR_BuildRows(meta, variants, records, points, rules)
    W2M_Trace "PL_Run: TR_BuildRows returned"
    Set rows = build("rows")
    Set stats = build("stats")
    Set res("rows") = rows
    Set res("stats") = stats
    res("ok") = True

    If Not ebom Is Nothing Then
        UI_Progress 45, "EBOM 补端子与工艺"
        stage = "EB_EnrichRows"
        Set enrich = EB_EnrichRows(rows, rules, ebom)
        stats.Add "ebom", enrich
    End If

    UI_Progress 55, "合压端子处理"
    stage = "TR_ApplyCrimp"
    Set crimp = TR_ApplyCrimp(rows, rules)
    W2M_Trace "PL_Run: crimp returned"
    stats.Add "crimp", crimp("stats")
    stats.Add "suspects", crimp("suspects")

    UI_Progress 65, "生成看板号"
    stage = "KC_Assign"
    Set coder = KC_Assign(rows, meta, rules, points, Empty, kanbanStarts)
    W2M_Trace "PL_Run: KC_Assign returned"
    Set res("kanbanIssues") = coder
    stats.Add "kanban_placeholder", (coder.Count > 0)
    If Not kanbanStarts Is Nothing Then
        If kanbanStarts.Count > 0 Then stats.Add "kanban_starts", kanbanStarts
    End If

    UI_Progress 75, "相同物料聚合"
    stage = "AG_Aggregate"
    Set agg = AG_Aggregate(rows, rules)
    W2M_Trace "PL_Run: AG_Aggregate returned"
    Set res("aggregation") = agg

    UI_Progress 80, "源数据缺项与校验"
    stage = "VD_SourceGaps"
    Set gaps = VD_SourceGaps(rows, rules, points)
    W2M_Trace "PL_Run: VD_SourceGaps returned"
    stats.Add "source_gaps", gaps

    stage = "VD_Validate"
    Set vdIssues = VD_Validate(meta, records, rows, rules, CFG_TemplateObject(templateId), points)
    W2M_Trace "PL_Run: VD_Validate returned"
    Set combined = New Collection
    For i = 1 To coder.Count
        combined.Add coder(i)
    Next i
    For i = 1 To vdIssues.Count
        combined.Add vdIssues(i)
    Next i
    Set res("issues") = combined

    UI_Progress 88, "整理追溯信息"
    stage = "VD_Trace"
    Set trace = VD_Trace(rows)
    W2M_Trace "PL_Run: VD_Trace returned"
    Set res("trace") = trace

    If Not ebom Is Nothing Then
        Dim auxCnt As Long
        stage = "EB_InsertAuxRows"
        Set rows = EB_InsertAuxRows(rows, rules, ebom, points, auxCnt)
        Set res("rows") = rows
        stats.Add "aux_rows", auxCnt
    End If

    res("ok") = True
    res("elapsedMs") = CLng((Timer - t0) * 1000)
    UI_Progress 100, "输出完成"
    Set PL_Run = res
    Exit Function
PLFail:
    W2M_Trace "PL_Run exception stage=" & stage & " num=" & CStr(Err.Number) & " desc=" & Err.Description
    res("ok") = False
    res("error") = "转换异常（" & stage & "）：" & Err.Description
    res("elapsedMs") = CLng((Timer - t0) * 1000)
    Set PL_Run = res
    Exit Function
FatalExit:
    res("ok") = False
    res("error") = ex
    Set errs = New Collection
    For i = 1 To allIssues.Count
        errs.Add allIssues(i)
    Next i
    Set res("issues") = errs
    res("elapsedMs") = CLng((Timer - t0) * 1000)
    PL_Run = res
    Exit Function
End Function

Private Function FileExists(ByVal p As String) As Boolean
    Dim fso As Object
    On Error GoTo NoFSO
    Set fso = CreateObject("Scripting.FileSystemObject")
    FileExists = fso.FileExists(p)
    Exit Function
NoFSO:
    FileExists = (Len(Dir$(p)) > 0)
End Function
