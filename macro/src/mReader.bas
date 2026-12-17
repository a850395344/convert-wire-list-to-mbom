Option Explicit

' wire2mbom 表格宏 · 线表读取（core/reader.py 的通用/固定模板纯 VBA 移植）
' 通过宿主 Application.Workbooks.Open(..., ReadOnly:=True) 只读打开源工作簿，读取 UsedRange.Value
' 为字符串网格，填充合并单元格后执行：多 Sheet 评分选表、表头扫描/别名映射、变体列探测、
' 元信息提取、数据行过滤与焊点方向标记。不弹 MsgBox，不修改源文件。
' 注：本机 WPS 中 mUtil.CellText 的数值分支实测会挂起，这里内置等价的安全转换 RD_CellText。

Private Const RD_NULL As String = "-"

Private gTpl As Object
Private gRules As Object
Private gAlias As Object          ' 字段 -> Collection(归一化精确别名)
Private gLoose As Object          ' 字段 -> Collection(去重非空宽松别名)
Private gGrid() As String         ' 当前工作表字符串网格（0-based，绝对行列：gGrid(r0,c0)=Cells(r0+1,c0+1)）
Private gNR As Long
Private gNC As Long

' ============================================================ 公开入口

Public Function RD_Read(ByVal srcPath As String, Optional ByVal templateId As String = "", Optional ByVal sheetNameArg As String = "", Optional ByVal allowPrompt As Boolean = False) As Object
    Dim res As Object, meta As Object, recs As Collection, variants As Variant
    Dim wb As Object, ws As Object, names() As String
    Dim oldSU As Boolean, oldEE As Boolean, oldDA As Boolean, stateSaved As Boolean
    Dim stage As String, errNum As Long, errDesc As String
    Dim chosen As Long, sheetName As String, sheetDirect As Boolean, cancelled As Boolean
    Dim i As Long, nSheets As Long

    Set res = NewDict()
    res("ok") = False
    res("cancelled") = False
    res("error") = ""
    Set meta = NewDict()
    Set res("meta") = meta
    variants = Array()
    res("variants") = variants
    res("variantCount") = 0&
    Set recs = New Collection
    Set res("records") = recs

    On Error GoTo Fail
    stage = "validate"
    If Len(srcPath) = 0 Then
        res("error") = "文件不存在：" & srcPath
        GoTo Clean
    End If
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(srcPath) Then
        res("error") = "文件不存在：" & srcPath
        GoTo Clean
    End If
    Dim ext As String
    ext = LCase$(RD_FileExt(srcPath))
    If ext <> "xlsx" And ext <> "xlsm" And ext <> "xls" Then
        res("error") = "不支持的文件类型：." & ext & "（只支持 .xls / .xlsx / .xlsm）"
        GoTo Clean
    End If

    Set gRules = CFG_RulesObject()
    Set gTpl = CFG_TemplateObject(templateId)
    RD_BuildAliases

    stage = "open"
    W2M_Trace "RD_Read: opening source read-only"
    oldSU = Application.ScreenUpdating
    oldEE = Application.EnableEvents
    oldDA = Application.DisplayAlerts
    stateSaved = True
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Set wb = Application.Workbooks.Open(srcPath, 0, True)
    W2M_Trace "RD_Read: opened"

    stage = "sheets"
    nSheets = wb.Worksheets.Count
    If nSheets <= 0 Then
        res("error") = "线表工作簿没有任何 Sheet：" & srcPath
        GoTo Clean
    End If
    ReDim names(0 To nSheets - 1)
    For i = 0 To nSheets - 1
        names(i) = CStr(wb.Worksheets(i + 1).Name)
    Next i

    stage = "select"
    sheetDirect = False
    sheetName = ""
    sheetNameArg = RD_Strip(sheetNameArg)
    If Len(sheetNameArg) > 0 Then
        For i = 0 To nSheets - 1
            If StrComp(names(i), sheetNameArg, vbTextCompare) = 0 Then
                chosen = i
                sheetName = names(i)
                sheetDirect = True
                Exit For
            End If
        Next i
        If Not sheetDirect Then
            res("error") = "找不到指定工作表「" & sheetNameArg & "」"
            GoTo Clean
        End If
    End If
    If Not sheetDirect Then
        If RD_SelectTemplateSheet(names, nSheets, chosen, sheetName, sheetDirect, res) Then
            ' 已经明确选定或已写入错误信息
        End If
    End If
    If Len(CStr(res("error"))) > 0 Then GoTo Clean
    If Not sheetDirect Then
        W2M_Trace "RD_Read: inspecting sheets"
        chosen = RD_InspectAndChoose(wb, names, nSheets)
        If allowPrompt And nSheets > 1 Then
            chosen = RD_PromptSheet(names, nSheets, chosen, cancelled)
            If cancelled Then
                res("cancelled") = True
                res("error") = "已取消选择工作表"
                GoTo Clean
            End If
        End If
        sheetName = names(chosen)
    End If
    W2M_Trace "RD_Read: chosen sheet index=" & CStr(chosen) & " name=" & sheetName

    stage = "read"
    Set ws = wb.Worksheets(chosen + 1)
    RD_LoadGrid ws, 0, True
    W2M_Trace "RD_Read: full grid loaded rows=" & CStr(gNR) & " cols=" & CStr(gNC)
    If gNR = 0 Or gNC = 0 Then
        res("error") = "线表内容为空：" & srcPath & "（Sheet：" & sheetName & "）"
        GoTo Clean
    End If

    Dim req As Variant
    req = RD_RequiredFields()
    Dim maxScan As Long, preferredIdx As Long, headerIdx As Long
    maxScan = RD_TplLong("max_header_scan", 60)
    preferredIdx = RD_HeaderIndex()
    Dim col As Object, raw As Object, found As Boolean
    found = RD_FindBestHeader(req, preferredIdx, maxScan, headerIdx, col)
    W2M_Trace "RD_Read: header found=" & CStr(found)
    If Not found Then
        res("error") = "模板与线表不匹配：Sheet「" & sheetName & "」前 " & CStr(maxScan) & " 行找不到有效表头（文件：" & srcPath & "）"
        GoTo Clean
    End If

    Dim missing As String, recognized As String, f As Variant
    missing = ""
    For Each f In req
        If Not col.Exists(CStr(f)) Then
            If Len(missing) > 0 Then missing = missing & "、"
            missing = missing & CStr(f)
        End If
    Next f
    If Len(missing) > 0 Then
        For Each f In col.Keys
            If Len(recognized) > 0 Then recognized = recognized & "、"
            recognized = recognized & CStr(f)
        Next f
        If Len(recognized) = 0 Then recognized = "无"
        res("error") = "模板与线表不匹配：Sheet「" & sheetName & "」第 " & CStr(headerIdx + 1) & " 行找不到列 " & missing & "。" & vbLf & "已识别列：" & recognized
        GoTo Clean
    End If

    stage = "variants"
    Dim variantIdx As Variant
    RD_VariantCols headerIdx + 1, col, variants, variantIdx
    W2M_Trace "RD_Read: variants done"
    Dim variantCount As Long
    variantCount = RD_ArrCount(variants)
    If variantCount = 0 And RD_RequireVariants() Then
        res("error") = "模板未定义配置列（variants.start_col/count）"
        GoTo Clean
    End If

    stage = "meta"
    Set meta = RD_ExtractMeta(headerIdx)
    W2M_Trace "RD_Read: meta extracted"
    meta("_sheet_index") = CStr(chosen)
    meta("_sheet_name") = sheetName
    meta("_header_row") = CStr(headerIdx + 1)
    If Len(RD_GetStr(meta, "图纸号")) = 0 And col.Exists("图纸号") Then
        Dim ci As Long, rr As Long
        ci = col("图纸号")
        For rr = headerIdx + 1 To gNR - 1
            If Len(gGrid(rr, ci - 1)) > 0 Then
                meta("图纸号") = gGrid(rr, ci - 1)
                Exit For
            End If
        Next rr
    End If

    stage = "records"
    Dim dataStart As Long, startRow As Long
    dataStart = RD_TplLong("data_start_row", 0) - 1
    If RD_TplBool("auto_detect", False) Or headerIdx <> RD_HeaderIndex() Then
        startRow = headerIdx + 1
    Else
        If dataStart > headerIdx Then
            startRow = dataStart
        Else
            startRow = headerIdx + 1
        End If
    End If
    Dim allowed As Object
    Set allowed = RD_AllowedMarks()
    Dim configCol As Long
    configCol = RD_ConfigColumn(col, headerIdx + 1)
    Dim hdrCircNorm As String
    If col.Exists("回路号") Then hdrCircNorm = RD_NormAlias(gGrid(headerIdx, col("回路号") - 1)) Else hdrCircNorm = ""

    Dim r0 As Long, fields As Object, k As Variant, val As Variant
    Dim anyVal As Boolean, circ As String, circNorm As String, pattern As String
    Dim lv As Variant, rv As Variant, hasLeft As Boolean, hasRight As Boolean
    Dim rec As Object, vi As Variant, code As String, cfgVal As String
    Dim circAliases As Collection
    Set circAliases = gAlias("回路号")

    For r0 = startRow To gNR - 1
        Set fields = NewDict()
        For Each k In col.Keys
            fields.Add CStr(k), gGrid(r0, col(k) - 1)
        Next k
        anyVal = False
        For Each val In fields.Items
            If Len(CStr(val)) > 0 And CStr(val) <> RD_NULL Then
                anyVal = True
                Exit For
            End If
        Next val
        If Not anyVal Then GoTo NextRow
        circ = CStr(fields("回路号"))
        circNorm = RD_NormAlias(circ)
        If Len(circNorm) > 0 Then
            If circNorm = hdrCircNorm Then GoTo NextRow
            If RD_ColContains(circAliases, circNorm) Then GoTo NextRow
        End If
        If (circ = "合计" Or circ = "总计") Then
            If Len(CStr(fields("左标号"))) = 0 And Len(CStr(fields("右标号"))) = 0 Then GoTo NextRow
        End If
        pattern = ""
        If IsArray(variantIdx) Then
            For Each vi In variantIdx
                If allowed.Exists(UCase$(gGrid(r0, CLng(vi)))) Then
                    pattern = pattern & "1"
                Else
                    pattern = pattern & "0"
                End If
            Next vi
        End If
        If fields.Exists("左孔位") Then lv = fields("左孔位") Else lv = ""
        If fields.Exists("右孔位") Then rv = fields("右孔位") Else rv = ""
        hasLeft = RL_IsRL(lv, gRules)
        hasRight = RL_IsRL(rv, gRules)
        Set rec = NewDict()
        rec.Add "fields", fields
        rec("src_row") = r0 + 1
        rec("variants") = variants
        rec("pattern") = pattern
        rec("left_weld") = hasLeft
        rec("right_weld") = hasRight
        If configCol > 0 Then cfgVal = gGrid(r0, configCol - 1) Else cfgVal = ""
        fields("_cfg") = cfgVal
        If Not (hasLeft Or hasRight) Then
            If fields.Exists("备注") Then code = RL_NoteWeldCode(CStr(fields("备注")), gRules) Else code = ""
            If Len(code) > 0 Then fields("_note_weld") = code
        End If
        recs.Add rec
NextRow:
    Next r0
    W2M_Trace "RD_Read: records loop done count=" & CStr(recs.Count)

    If recs.Count = 0 Then
        res("error") = "线表里没有解析到任何数据行（检查 header_row / data_start_row）"
        GoTo Clean
    End If

    Set res("meta") = meta
    res("variants") = variants
    res("variantCount") = variantCount
    res("error") = ""
    res("ok") = True

Clean:
    W2M_Trace "RD_Read: Clean reached ok=" & CStr(res("ok"))
    On Error Resume Next
    If stateSaved Then
        Application.DisplayAlerts = oldDA
        Application.EnableEvents = oldEE
        Application.ScreenUpdating = oldSU
    End If
    If Not wb Is Nothing Then
        wb.Close False
        Set wb = Nothing
    End If
    If res("ok") = False Then
        Do While recs.Count > 0
            recs.Remove 1
        Loop
        res("variants") = Array()
        res("variantCount") = 0&
        Set meta = NewDict()
        Set res("meta") = meta
    End If
    On Error GoTo 0
    Set RD_Read = res
    Exit Function

Fail:
    errNum = Err.Number
    errDesc = Err.Description
    W2M_Trace "RD_Read: Fail stage=" & stage & " num=" & CStr(errNum) & " desc=" & errDesc
    On Error Resume Next
    res("ok") = False
    If stage = "open" Then
        res("error") = "Excel 打开失败（可能被占用或损坏）：" & srcPath & vbLf & "（" & errDesc & "）"
    Else
        res("error") = "读取失败（" & errDesc & "）"
    End If
    Resume Clean
End Function

' ============================================================ 工作簿/工作表选择

Private Function RD_FileExt(ByVal p As String) As String
    Dim pos As Long
    pos = InStrRev(p, ".")
    If pos > 0 Then
        If InStr(pos, p, "\") = 0 And InStr(pos, p, "/") = 0 And InStr(pos, p, ":") = 0 Then
            RD_FileExt = Mid$(p, pos + 1)
        End If
    End If
End Function

' 返回 True 表示已直接选定（sheetDirect=True）或已报错。返回 False 表示走自动评分。
Private Function RD_SelectTemplateSheet(ByRef names() As String, ByVal nSheets As Long, ByRef chosen As Long, ByRef sheetName As String, ByRef sheetDirect As Boolean, ByVal res As Object) As Boolean
    Dim spec As Variant, vtype As Long, s As String, idx As Long, i As Long
    spec = Null
    If gTpl.Exists("sheet_index") Then spec = gTpl("sheet_index")
    If Not IsNull(spec) And Not IsEmpty(spec) Then
        vtype = VarType(spec)
        If vtype = vbLong Or vtype = vbInteger Or vtype = vbByte Or vtype = vbSingle Or vtype = vbDouble Or vtype = vbCurrency Or vtype = vbDecimal Then
            idx = CLng(spec)
            If idx < 0 Or idx >= nSheets Then
                res("error") = "Sheet 索引超出范围：" & CStr(idx) & "（共 " & CStr(nSheets) & " 个）"
                RD_SelectTemplateSheet = True
                Exit Function
            End If
            chosen = idx: sheetName = names(idx): sheetDirect = True
            RD_SelectTemplateSheet = True
            Exit Function
        ElseIf vtype = vbString Then
            s = CStr(spec)
            If LCase$(RD_Strip(s)) <> "" And LCase$(RD_Strip(s)) <> "auto" Then
                For i = 0 To nSheets - 1
                    If RD_Strip(names(i)) = RD_Strip(s) Or names(i) = s Then
                        chosen = i: sheetName = names(i): sheetDirect = True
                        RD_SelectTemplateSheet = True
                        Exit Function
                    End If
                Next i
                If RD_IsAsciiDigits(RD_Strip(s)) Then
                    idx = CLng(RD_Strip(s))
                    If idx >= 0 And idx < nSheets Then
                        chosen = idx: sheetName = names(idx): sheetDirect = True
                        RD_SelectTemplateSheet = True
                        Exit Function
                    End If
                End If
                res("error") = "找不到指定的 Sheet：" & s & "（可选：" & Join(names, "、") & "）"
                RD_SelectTemplateSheet = True
                Exit Function
            End If
        End If
    End If
    If nSheets = 1 Then
        chosen = 0: sheetName = names(0): sheetDirect = True
        RD_SelectTemplateSheet = True
        Exit Function
    End If
    RD_SelectTemplateSheet = False
End Function

Private Function RD_PromptSheet(ByRef names() As String, ByVal nSheets As Long, ByVal recIdx As Long, ByRef cancelled As Boolean) As Long
    Dim msg As String, i As Long, ans As String, idx As Long, oldScr As Boolean
    cancelled = False
    msg = "检测到该线表工作簿共有 " & CStr(nSheets) & " 个工作表，请输入要导入的工作表序号（或完整表名）：" & vbLf & vbLf
    For i = 0 To nSheets - 1
        msg = msg & CStr(i + 1) & ". " & names(i)
        If i = recIdx Then msg = msg & "  [推荐：检测到线表表头]"
        msg = msg & vbLf
    Next i
    msg = msg & vbLf & "提示：直接确定使用默认推荐序号，点击“取消”中止导入。"
    oldScr = Application.ScreenUpdating
    Application.ScreenUpdating = True
    Do
        ans = InputBox(msg, "选择线表工作表", CStr(recIdx + 1))
        If StrPtr(ans) = 0 Then
            cancelled = True
            Application.ScreenUpdating = oldScr
            Exit Function
        End If
        ans = RD_Strip(ans)
        If Len(ans) = 0 Then
            cancelled = True
            Application.ScreenUpdating = oldScr
            Exit Function
        End If
        If RD_IsAsciiDigits(ans) Then
            idx = CLng(Val(ans))
            If idx >= 1 And idx <= nSheets Then
                Application.ScreenUpdating = oldScr
                RD_PromptSheet = idx - 1
                Exit Function
            End If
        End If
        For i = 0 To nSheets - 1
            If StrComp(names(i), ans, vbTextCompare) = 0 Then
                Application.ScreenUpdating = oldScr
                RD_PromptSheet = i
                Exit Function
            End If
        Next i
        MsgBox "未找到序号或名称为“" & ans & "”的工作表，请输入 1~" & CStr(nSheets) & " 之间的序号或准确表名。", vbExclamation, "选择线表工作表"
    Loop
End Function

' 自动挑选 Sheet：对每个 Sheet 读取前 max_scan+25 行原始网格（不填合并）评分。
Private Function RD_InspectAndChoose(ByVal wb As Object, ByRef names() As String, ByVal nSheets As Long) As Long
    Dim req As Variant, maxScan As Long, preferredIdx As Long
    Dim idx As Long, ws As Object, found As Boolean, hIdx As Long, col As Object
    Dim reqHits As Long, reqTotal As Long, dataRows As Long, isDiff As Boolean, isAux As Boolean
    Dim sName As String, anyBest As Boolean, bestIdx As Long
    Dim best(0 To 5) As Long, cur(0 To 5) As Long
    Dim better As Boolean, j As Long, cap As Long
    req = RD_RequiredFields()
    reqTotal = RD_ArrCount(req)
    maxScan = RD_TplLong("max_header_scan", 60)
    preferredIdx = RD_TplLong("header_row", 1) - 1
    If preferredIdx < 0 Then preferredIdx = 0
    anyBest = False: bestIdx = 0
    For idx = 0 To nSheets - 1
        Set ws = wb.Worksheets(idx + 1)
        RD_LoadGrid ws, maxScan + 25, False
        W2M_Trace "Inspect: sheet idx=" & CStr(idx) & " loaded nr=" & CStr(gNR) & " nc=" & CStr(gNC)
        found = False
        If gNR > 0 And gNC > 0 Then
            found = RD_FindBestHeader(req, preferredIdx, maxScan, hIdx, col)
            W2M_Trace "Inspect: find header done found=" & CStr(found)
        End If
        If found Then
            sName = names(idx)
            reqHits = RD_ReqHits(req, col)
            dataRows = RD_CountDataRows(hIdx, col)
            isDiff = RD_IsDiffHeaderRow(hIdx)
            isAux = RD_IsAuxName(sName)
            If reqHits = reqTotal And dataRows > 0 And Not isDiff Then cur(0) = 1 Else cur(0) = 0
            If isDiff Or isAux Then cur(1) = 0 Else cur(1) = 1
            cur(2) = reqHits
            cur(3) = col.Count
            cap = dataRows
            If cap > 200 Then cap = 200
            cur(4) = cap
            cur(5) = -idx
            better = False
            If Not anyBest Then
                better = True
            Else
                For j = 0 To 5
                    If cur(j) > best(j) Then
                        better = True
                        Exit For
                    ElseIf cur(j) < best(j) Then
                        Exit For
                    End If
                Next j
            End If
            If better Then
                anyBest = True
                bestIdx = idx
                For j = 0 To 5
                    best(j) = cur(j)
                Next j
            End If
        End If
    Next idx
    RD_InspectAndChoose = bestIdx
End Function

' ============================================================ 网格读取与合并填充

' previewMax>0：只读到第 previewMax 行（用于选表预览，不填合并）；0：整个 UsedRange。
Private Sub RD_LoadGrid(ByVal ws As Object, ByVal previewMax As Long, ByVal doMerge As Boolean)
    Dim usedRngObj As Object, rng As Object, raw As Variant
    Dim baseR As Long, baseC As Long, uR As Long, uC As Long
    Dim lastR As Long, lastC As Long, readR As Long, i As Long, j As Long
    Dim lb1 As Long, lb2 As Long
    Set usedRngObj = ws.UsedRange
    baseR = usedRngObj.Row: baseC = usedRngObj.Column
    uR = usedRngObj.Rows.Count: uC = usedRngObj.Columns.Count
    lastR = baseR + uR - 1
    If previewMax > 0 Then
        If lastR > previewMax Then lastR = previewMax
    End If
    lastC = baseC + uC - 1
    W2M_Trace "RD_LoadGrid: used range rows=" & CStr(lastR) & " cols=" & CStr(lastC) & " preview=" & CStr(previewMax)
    gNR = lastR
    gNC = lastC
    If gNR <= 0 Or gNC <= 0 Then Exit Sub
    ReDim gGrid(0 To gNR - 1, 0 To gNC - 1) As String
    If baseR <= lastR Then
        readR = lastR - baseR + 1
        Set rng = ws.Range(ws.Cells(baseR, baseC), ws.Cells(lastR, lastC))
        raw = rng.Value
        W2M_Trace "RD_LoadGrid: raw values read"
        If IsArray(raw) Then
            lb1 = LBound(raw, 1): lb2 = LBound(raw, 2)
            For i = 0 To readR - 1
                If i < 8 Or (i Mod 25) = 0 Then W2M_Trace "RD_LoadGrid: converting row " & CStr(i)
                For j = 0 To uC - 1
                    If i < 8 Then W2M_Trace "  cell " & CStr(i) & "," & CStr(j) & " type=" & CStr(VarType(raw(lb1 + i, lb2 + j)))
                    gGrid(baseR - 1 + i, baseC - 1 + j) = RD_CellText(raw(lb1 + i, lb2 + j))
                    If i < 8 Then W2M_Trace "    ok len=" & CStr(Len(gGrid(baseR - 1 + i, baseC - 1 + j)))
                Next j
            Next i
        Else
            gGrid(baseR - 1, baseC - 1) = RD_CellText(raw)
        End If
        Set rng = Nothing
        raw = Empty
    End If
    If doMerge Then
        W2M_Trace "RD_LoadGrid: filling merges"
        RD_FillMerges ws, usedRngObj, baseR, baseC
        W2M_Trace "RD_LoadGrid: merges filled"
    End If
End Sub

' 合并单元格：把左上角文本填入区域内空白格。仅在真正含合并时才逐行/逐格检查。
Private Sub RD_FillMerges(ByVal ws As Object, ByVal ur As Object, ByVal baseR As Long, ByVal baseC As Long)
    Dim m As Variant, needScan As Boolean
    On Error Resume Next
    Err.Clear
    m = ur.MergeCells
    If Err.Number <> 0 Then
        needScan = True
    ElseIf VarType(m) = vbBoolean Then
        If CBool(m) Then needScan = True Else needScan = False
    Else
        needScan = True
    End If
    Err.Clear
    On Error GoTo 0
    If Not needScan Then Exit Sub

    Dim r As Long, c As Long, hasVal As Boolean, scanRow As Boolean, scanEnd As Long
    Dim rowRng As Object, rowM As Variant, dataM As Variant, cell As Object, cm As Variant, ma As Object
    Dim absRow As Long, absCol As Long, top As String
    Dim rr As Long, cc As Long, tr As Long, tc As Long, areaR As Long, areaC As Long
    scanEnd = gNR - 1
    If gNR > baseR + 60 Then
        On Error Resume Next
        Err.Clear
        dataM = ws.Range(ws.Cells(baseR + 60, baseC), ws.Cells(gNR, baseC + gNC - 1)).MergeCells
        If Err.Number = 0 And VarType(dataM) = vbBoolean Then
            If Not CBool(dataM) Then scanEnd = 59
        End If
        Err.Clear
        On Error GoTo 0
    End If
    For r = 0 To scanEnd
        hasVal = False
        For c = 0 To gNC - 1
            If Len(gGrid(r, c)) > 0 Then
                hasVal = True
                Exit For
            End If
        Next c
        If hasVal Then
            scanRow = True
            On Error Resume Next
            Err.Clear
            Set rowRng = ws.Range(ws.Cells(baseR + r, baseC), ws.Cells(baseR + r, baseC + gNC - 1))
            rowM = rowRng.MergeCells
            If Err.Number = 0 Then
                If VarType(rowM) = vbBoolean Then
                    If Not CBool(rowM) Then scanRow = False
                End If
            End If
            Err.Clear
            On Error GoTo 0
            If scanRow Then
                For c = 0 To gNC - 1
                    If Len(gGrid(r, c)) > 0 Then
                        absRow = baseR + r
                        absCol = baseC + c
                        On Error Resume Next
                        Err.Clear
                        Set cell = ws.Cells(absRow, absCol)
                        cm = cell.MergeCells
                        If Err.Number = 0 And VarType(cm) = vbBoolean Then
                            If CBool(cm) Then
                                Set ma = Nothing
                                Set ma = cell.MergeArea
                                If Err.Number = 0 And Not ma Is Nothing Then
                                    If ma.Row = absRow And ma.Column = absCol Then
                                        top = gGrid(r, c)
                                        areaR = ma.Rows.Count
                                        areaC = ma.Columns.Count
                                        For rr = 0 To areaR - 1
                                            tr = r + rr
                                            If tr >= 0 And tr < gNR Then
                                                For cc = 0 To areaC - 1
                                                    tc = c + cc
                                                    If tc >= 0 And tc < gNC Then
                                                        If Len(gGrid(tr, tc)) = 0 Then gGrid(tr, tc) = top
                                                    End If
                                                Next cc
                                            End If
                                        Next rr
                                    End If
                                End If
                            End If
                        End If
                        Err.Clear
                        On Error GoTo 0
                    End If
                Next c
            End If
        End If
    Next r
End Sub

' ============================================================ 单元格/文本工具

' ---- 本模块自带基础工具，不依赖本机 WPS 上会挂起的 mUtil.PyStrip / CellText / RegexReplace ----
Private Function RD_IsSpaceCode(ByVal code As Long) As Boolean
    If code >= 9 And code <= 13 Then RD_IsSpaceCode = True: Exit Function
    If code = 32 Or code = 133 Or code = 160 Or code = 5760 Or code = 12288 Then RD_IsSpaceCode = True: Exit Function
    If code >= 8192 And code <= 8202 Then RD_IsSpaceCode = True: Exit Function
    If code = 8232 Or code = 8233 Then RD_IsSpaceCode = True: Exit Function
    If code = 8239 Or code = 8287 Or code = 65279 Then RD_IsSpaceCode = True
End Function

Private Function RD_Strip(ByVal s As String) As String
    Dim a As Long, b As Long, code As Long
    a = 1
    b = Len(s)
    Do While a <= b
        code = AscW(Mid$(s, a, 1))
        If RD_IsSpaceCode(code) Then a = a + 1 Else Exit Do
    Loop
    Do While b >= a
        code = AscW(Mid$(s, b, 1))
        If RD_IsSpaceCode(code) Then b = b - 1 Else Exit Do
    Loop
    If b >= a Then RD_Strip = Mid$(s, a, b - a + 1)
End Function

Private Function RD_Truthy(ByVal v As Variant) As Boolean
    If IsObject(v) Then
        If v Is Nothing Then Exit Function
        If TypeName(v) = "Dictionary" Then
            RD_Truthy = (v.Count > 0)
            Exit Function
        End If
        RD_Truthy = True
        Exit Function
    End If
    If IsArray(v) Then
        On Error Resume Next
        RD_Truthy = (UBound(v) >= LBound(v))
        Exit Function
    End If
    If IsEmpty(v) Then Exit Function
    If IsNull(v) Then Exit Function
    Select Case VarType(v)
        Case vbBoolean: RD_Truthy = CBool(v)
        Case vbString: RD_Truthy = (Len(CStr(v)) > 0)
        Case vbDouble, vbSingle, vbLong, vbInteger, vbByte, vbCurrency, vbDecimal, 20: RD_Truthy = (CDbl(v) <> 0#)
        Case Else: RD_Truthy = True
    End Select
End Function

Private Function RD_RegexReplace(ByVal text As String, ByVal pattern As String, ByVal replacement As String) As String
    Dim rx As Object
    Set rx = CreateObject("VBScript.RegExp")
    rx.Global = True
    rx.IgnoreCase = False
    rx.pattern = pattern
    RD_RegexReplace = rx.Replace(text, replacement)
End Function

' 与 mUtil.CellText 目标一致，但避开本机 WPS 上会挂起的调用路径。
Private Function RD_CellText(ByVal v As Variant) As String
    Dim t As Long, d As Double
    If IsObject(v) Then Exit Function
    If IsArray(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    If IsNull(v) Then Exit Function
    t = VarType(v)
    If t = vbError Then Exit Function
    If t = vbBoolean Then
        If CBool(v) Then RD_CellText = "是" Else RD_CellText = "否"
        Exit Function
    End If
    If t = vbDate Then
        RD_CellText = Format$(v, "yyyy-mm-dd")
        Exit Function
    End If
    If t = vbDouble Or t = vbSingle Or t = vbCurrency Or t = vbDecimal Then
        d = CDbl(v)
        RD_CellText = SafeNumText(d)
        Exit Function
    End If
    If t = vbLong Or t = vbInteger Or t = vbByte Or t = 20 Then
        RD_CellText = CStr(v)
        Exit Function
    End If
    RD_CellText = RD_Strip(CStr(v))
End Function

' Python str() 的近似（模板/规则配置值用）。
Private Function RD_PyStr(ByVal v As Variant) As String
    Dim t As Long
    If IsObject(v) Then
        If v Is Nothing Then Exit Function
        RD_PyStr = CStr(v)
        Exit Function
    End If
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    t = VarType(v)
    If t = vbBoolean Then
        If CBool(v) Then RD_PyStr = "True" Else RD_PyStr = "False"
    ElseIf t = vbString Then
        RD_PyStr = CStr(v)
    ElseIf t = vbDouble Or t = vbSingle Or t = vbCurrency Or t = vbDecimal Then
        RD_PyStr = CStr(CDbl(v))
    Else
        RD_PyStr = CStr(v)
    End If
End Function

Private Function RD_NormHeader(ByVal s As Variant) As String
    Dim x As String
    x = RD_CellText(s)
    x = Replace(x, " ", "")
    x = Replace(x, ChrW(12288), "")
    x = Replace(x, vbCr, "")
    x = Replace(x, vbLf, "")
    x = Replace(x, vbTab, "")
    RD_NormHeader = x
End Function

Private Function RD_NormAlias(ByVal s As Variant) As String
    RD_NormAlias = LCase$(RD_NormHeader(s))
End Function

Private Function RD_NormLoose(ByVal s As Variant) As String
    Dim x As String, cleaned As String, outp As String, ch As String
    Dim i As Long, j As Long, code As Long, c2 As Long, opened As Boolean, closed As Boolean
    x = RD_CellText(s)
    x = Replace(x, ChrW(178), "2")
    x = Replace(x, ChrW(179), "3")
    ' Equivalent to removing bracketed groups [(（[【]... [)）]】], without RegExp for speed.
    i = 1
    Do While i <= Len(x)
        ch = Mid$(x, i, 1)
        code = AscW(ch) And &HFFFF&
        opened = (code = 40 Or code = 65288 Or code = 91 Or code = 12304)
        If opened Then
            closed = False
            j = i + 1
            Do While j <= Len(x)
                c2 = AscW(Mid$(x, j, 1)) And &HFFFF&
                If c2 = 41 Or c2 = 65289 Or c2 = 93 Or c2 = 12305 Then
                    closed = True
                    Exit Do
                End If
                j = j + 1
            Loop
            If closed Then
                i = j + 1
            Else
                cleaned = cleaned & ch
                i = i + 1
            End If
        Else
            cleaned = cleaned & ch
            i = i + 1
        End If
    Loop
    ' Equivalent to removing [\s\-_.:：,，;；*#`'"/\\]+
    For i = 1 To Len(cleaned)
        ch = Mid$(cleaned, i, 1)
        code = AscW(ch) And &HFFFF&
        Select Case code
            Case 9, 10, 11, 12, 13, 32, 45, 46, 58, 65306, 44, 65292, 59, 65307, 42, 35, 96, 39, 34, 47, 92, 95
                ' punctuation or ASCII whitespace: skip
            Case Else
                outp = outp & ch
        End Select
    Next i
    RD_NormLoose = LCase$(outp)
End Function

' 拆分双语/换行复合表头，保序去重。
Private Function RD_Segments(ByVal cell As Variant) As Collection
    Dim raw As String, parts As Collection, seps As Variant, si As Long
    Dim tmp As Variant, i As Long, s As String, seen As Object
    Set parts = New Collection
    Set seen = NewDict()
    raw = RD_Strip(RD_CellText(cell))
    If Len(raw) = 0 Then
        Set RD_Segments = parts
        Exit Function
    End If
    parts.Add raw: seen.Add raw, True
    seps = Array("/", "|", vbLf, "\")
    For si = LBound(seps) To UBound(seps)
        If InStr(raw, CStr(seps(si))) > 0 Then
            tmp = Split(raw, CStr(seps(si)))
            For i = LBound(tmp) To UBound(tmp)
                s = RD_Strip(CStr(tmp(i)))
                If Len(s) > 0 And Not seen.Exists(s) Then
                    parts.Add s: seen.Add s, True
                End If
            Next i
        End If
    Next si
    Set RD_Segments = parts
End Function

Private Function RD_ColContains(ByVal col As Collection, ByVal s As String) As Boolean
    Dim item As Variant
    If col Is Nothing Then Exit Function
    For Each item In col
        If StrComp(CStr(item), s, vbBinaryCompare) = 0 Then
            RD_ColContains = True
            Exit Function
        End If
    Next item
End Function

Private Function RD_StartsWith(ByVal s As String, ByVal pre As String) As Boolean
    If Len(pre) = 0 Then
        RD_StartsWith = True
    ElseIf Len(s) < Len(pre) Then
        RD_StartsWith = False
    Else
        RD_StartsWith = (StrComp(Left$(s, Len(pre)), pre, vbBinaryCompare) = 0)
    End If
End Function

Private Function RD_IsAsciiDigits(ByVal s As String) As Boolean
    Dim i As Long, c As Long
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1))
        If c < 48 Or c > 57 Then Exit Function
    Next i
    RD_IsAsciiDigits = True
End Function

' 数组元素个数（非数组/空数组返回 0）。
Private Function RD_ArrCount(ByVal arr As Variant) As Long
    On Error GoTo NoArr
    If Not IsArray(arr) Then Exit Function
    If UBound(arr) < LBound(arr) Then Exit Function
    RD_ArrCount = UBound(arr) - LBound(arr) + 1
    Exit Function
NoArr:
    RD_ArrCount = 0
End Function

Private Function RD_GetStr(ByVal d As Object, ByVal k As String) As String
    If d Is Nothing Then Exit Function
    If Not d.Exists(k) Then Exit Function
    RD_GetStr = RD_PyStr(d(k))
End Function

Private Function RD_TplLong(ByVal key As String, ByVal def As Long) As Long
    If gTpl.Exists(key) Then
        If Not IsNull(gTpl(key)) And Not IsEmpty(gTpl(key)) Then
            RD_TplLong = CLng(gTpl(key))
            Exit Function
        End If
    End If
    RD_TplLong = def
End Function

Private Function RD_TplBool(ByVal key As String, ByVal def As Boolean) As Boolean
    If gTpl.Exists(key) Then
        If Not IsNull(gTpl(key)) And Not IsEmpty(gTpl(key)) Then
            RD_TplBool = RD_Truthy(gTpl(key))
            Exit Function
        End If
    End If
    RD_TplBool = def
End Function

' ============================================================ 别名与列映射

Private Sub RD_BuildAliases()
    Dim fa As Variant, field As Variant, vals As Variant, a As Variant
    Dim ex As Collection, lo As Collection, seen As Object, s As String
    Set gAlias = NewDict()
    Set gLoose = NewDict()
    If Not gRules.Exists("field_aliases") Then Exit Sub
    If Not TypeName(gRules("field_aliases")) = "Dictionary" Then Exit Sub
    Set fa = gRules("field_aliases")
    For Each field In fa.Keys
        vals = fa(field)
        Set ex = New Collection
        Set lo = New Collection
        Set seen = NewDict()
        If IsArray(vals) Then
            For Each a In vals
                ex.Add RD_NormAlias(a)
                s = RD_NormLoose(a)
                If Len(s) > 0 And Not seen.Exists(s) Then
                    lo.Add s
                    seen.Add s, True
                End If
            Next a
        End If
        gAlias.Add CStr(field), ex
        gLoose.Add CStr(field), lo
    Next field
End Sub

' 返回 (标准字段 -> 1-based 列号) 与 (归一化表头 -> 1-based 列号，重复后者覆盖)。
Private Sub RD_MapColumns(ByVal hdrRow1 As Long, ByRef col As Object, ByRef raw As Object)
    Dim c As Long, h As String
    Set col = NewDict()
    Set raw = NewDict()
    For c = 1 To gNC
        h = RD_NormAlias(gGrid(hdrRow1 - 1, c - 1))
        If Len(h) > 0 Then raw(h) = c
    Next c
    Dim used As Object
    Set used = NewDict()
    Dim field As Variant, a As Variant, idx As Long
    ' 1. 精确别名匹配（按配置字段顺序、别名顺序）
    For Each field In gAlias.Keys
        For Each a In gAlias(field)
            If raw.Exists(CStr(a)) Then
                idx = raw(CStr(a))
                If Not used.Exists(idx) Then
                    col(CStr(field)) = idx
                    used(idx) = True
                    Exit For
                End If
            End If
        Next a
    Next field
    ' 2. 宽松/去括号单位/双语复合表头兜底
    ' Pre-normalize each header cell once; avoids repeated regex work for every field.
    Dim tagExact() As Variant, tagLoose() As Variant
    Dim segs As Collection, seg As Variant, matched As Boolean
    Dim exSet As Object, loSet As Object, aStr As String, sLoose As String
    ReDim tagExact(1 To gNC)
    ReDim tagLoose(1 To gNC)
    For c = 1 To gNC
        Set exSet = NewDict()
        Set loSet = NewDict()
        If Len(gGrid(hdrRow1 - 1, c - 1)) > 0 Then
            Set segs = RD_Segments(gGrid(hdrRow1 - 1, c - 1))
            For Each seg In segs
                aStr = RD_NormAlias(seg)
                If Len(aStr) > 0 Then exSet(aStr) = True
                sLoose = RD_NormLoose(seg)
                If Len(sLoose) > 0 Then loSet(sLoose) = True
            Next seg
        End If
        Set tagExact(c) = exSet
        Set tagLoose(c) = loSet
    Next c
    For Each field In gLoose.Keys
        If Not col.Exists(CStr(field)) Then
            For c = 1 To gNC
                If Not used.Exists(c) Then
                    matched = False
                    For Each a In gAlias(field)
                        If tagExact(c).Exists(CStr(a)) Then matched = True: Exit For
                    Next a
                    If Not matched Then
                        For Each a In gLoose(field)
                            If tagLoose(c).Exists(CStr(a)) Then matched = True: Exit For
                        Next a
                    End If
                    If matched Then
                        col(CStr(field)) = c
                        used(c) = True
                        Exit For
                    End If
                End If
            Next c
        End If
    Next field
End Sub

Private Function RD_ReqHits(ByVal req As Variant, ByVal col As Object) As Long
    Dim f As Variant, n As Long
    If IsArray(req) Then
        For Each f In req
            If col.Exists(CStr(f)) Then n = n + 1
        Next f
    End If
    RD_ReqHits = n
End Function

Private Function RD_RequiredFields() As Variant
    Dim n As Long
    If gTpl.Exists("required_fields") Then
        If IsArray(gTpl("required_fields")) Then
            If RD_ArrCount(gTpl("required_fields")) > 0 Then
                RD_RequiredFields = gTpl("required_fields")
                Exit Function
            End If
        End If
    End If
    RD_RequiredFields = Array("回路号")
End Function

Private Function RD_HeaderIndex() As Long
    Dim hr As Long
    hr = RD_TplLong("header_row", 1) - 1
    If hr >= 0 And hr < gNR Then
        RD_HeaderIndex = hr
    Else
        RD_HeaderIndex = 0
    End If
End Function

Private Function RD_IsDiffHeaderRow(ByVal hIdx As Long) As Boolean
    Dim c As Long, s As String
    For c = 0 To gNC - 1
        If Len(gGrid(hIdx, c)) > 0 Then
            s = RD_NormLoose(gGrid(hIdx, c))
            If s = "变更前" Or s = "变更后" Or s = "差异备注" Or s = "数据来源" Or s = "变更内容" Then
                RD_IsDiffHeaderRow = True
                Exit Function
            End If
        End If
    Next c
End Function

Private Function RD_IsAuxName(ByVal sname As String) As Boolean
    Dim aux As Variant, w As Variant
    aux = Array("变更", "差异", "删除", "目录", "封面", "说明", "版本", "记录")
    For Each w In aux
        If InStr(1, sname, CStr(w), vbBinaryCompare) > 0 Then
            RD_IsAuxName = True
            Exit Function
        End If
    Next w
End Function

Private Sub RD_ScoreHeaderRow(ByVal r0 As Long, ByVal req As Variant, ByRef reqHits As Long, ByRef totalHits As Long, ByRef isDiff As Boolean, ByRef col As Object)
    Dim c As Long, nonempty As Long, raw As Object, f As Variant
    nonempty = 0
    For c = 0 To gNC - 1
        If Len(gGrid(r0, c)) > 0 Then nonempty = nonempty + 1
    Next c
    If nonempty < 2 Then Exit Sub
    RD_MapColumns r0 + 1, col, raw
    If col.Count = 0 Then Exit Sub
    reqHits = RD_ReqHits(req, col)
    totalHits = col.Count
    isDiff = RD_IsDiffHeaderRow(r0)
End Sub

' header_idx 为 0-based；返回找到的最高分表头行（0-based）。
Private Function RD_FindBestHeader(ByVal req As Variant, ByVal preferredIdx As Long, ByVal maxScan As Long, ByRef outHIdx As Long, ByRef outCol As Object) As Boolean
    Dim col As Object, raw As Object, f As Variant
    Dim autoMode As Boolean, allReq As Boolean
    autoMode = RD_TplBool("auto_detect", False)
    If Not autoMode And preferredIdx >= 0 And preferredIdx < gNR Then
        RD_MapColumns preferredIdx + 1, col, raw
        allReq = True
        If IsArray(req) Then
            For Each f In req
                If Not col.Exists(CStr(f)) Then allReq = False: Exit For
            Next f
        End If
        If allReq And col.Count > 0 Then
            outHIdx = preferredIdx
            Set outCol = col
            RD_FindBestHeader = True
            Exit Function
        End If
    End If
    Dim limit As Long, r0 As Long, reqTotal As Long
    Dim found As Boolean, bestH As Long, bestCol As Object
    Dim reqHits As Long, totalHits As Long, isDiff As Boolean, dataRows As Long
    Dim full As Long, hasData As Long
    Dim bestFull As Long, bestReq As Long, bestTotal As Long, bestData As Long, bestR As Long
    Dim better As Boolean
    reqTotal = RD_ArrCount(req)
    limit = maxScan
    If limit > gNR Then limit = gNR
    found = False
    For r0 = 0 To limit - 1
        W2M_Trace "FindBestHeader: scoring row " & CStr(r0)
        Set col = Nothing
        reqHits = 0: totalHits = 0: isDiff = False
        RD_ScoreHeaderRow r0, req, reqHits, totalHits, isDiff, col
        W2M_Trace "FindBestHeader: scored row " & CStr(r0) & " hits=" & CStr(totalHits)
        If Not col Is Nothing Then
            If Not (totalHits < 2 And reqHits = 0) Then
                dataRows = RD_CountDataRows(r0, col)
                W2M_Trace "FindBestHeader: dataRows=" & CStr(dataRows)
                If reqHits = reqTotal Then full = 1 Else full = 0
                If dataRows > 0 Then hasData = 1 Else hasData = 0
                better = False
                If Not found Then
                    better = True
                ElseIf full > bestFull Then
                    better = True
                ElseIf full = bestFull Then
                    If reqHits > bestReq Then
                        better = True
                    ElseIf reqHits = bestReq Then
                        If totalHits > bestTotal Then
                            better = True
                        ElseIf totalHits = bestTotal Then
                            If hasData > bestData Then
                                better = True
                            ElseIf hasData = bestData Then
                                If r0 < bestR Then better = True
                            End If
                        End If
                    End If
                End If
                If better Then
                    found = True
                    bestH = r0
                    Set bestCol = col
                    bestFull = full: bestReq = reqHits: bestTotal = totalHits: bestData = hasData: bestR = r0
                End If
            End If
        End If
    Next r0
    If found Then
        outHIdx = bestH
        Set outCol = bestCol
        RD_FindBestHeader = True
    End If
End Function

Private Function RD_CountDataRows(ByVal hIdx As Long, ByVal col As Object) As Long
    Dim cCirc As Long, lastR As Long, r0 As Long, c As Long, n As Long
    Dim cv As String, v As String, count As Long
    cCirc = 0
    If col.Exists("回路号") Then cCirc = col("回路号")
    lastR = hIdx + 200
    If lastR > gNR Then lastR = gNR
    For r0 = hIdx + 1 To lastR - 1
        n = 0
        For c = 0 To gNC - 1
            v = gGrid(r0, c)
            If Len(v) > 0 And v <> RD_NULL Then n = n + 1
        Next c
        If n >= 2 Then
            If cCirc = 0 Then
                count = count + 1
            Else
                cv = gGrid(r0, cCirc - 1)
                If Len(cv) > 0 And cv <> RD_NULL Then count = count + 1
            End If
        End If
    Next r0
    RD_CountDataRows = count
End Function

' ============================================================ 变体列

Private Function RD_VariantsDict() As Object
    Dim d As Object
    Set d = NewDict()
    If gTpl.Exists("variants") Then
        If TypeName(gTpl("variants")) = "Dictionary" Then Set d = gTpl("variants")
    End If
    Set RD_VariantsDict = d
End Function

Private Function RD_AllowedMarks() As Object
    Dim v As Object, d As Object, mv As Variant, x As Variant, s As String
    Dim n As Long, base As String
    Set v = RD_VariantsDict()
    Set d = NewDict()
    If v.Exists("mark_values") Then
        mv = v("mark_values")
        n = RD_ArrCount(mv)
        If n > 0 Then
            For Each x In mv
                s = UCase$(RD_Strip(RD_PyStr(x)))
                If Len(s) > 0 Then d(s) = True
            Next x
            Set RD_AllowedMarks = d
            Exit Function
        End If
    End If
    base = "X"
    If v.Exists("mark_value") Then base = RD_Strip(RD_PyStr(v("mark_value")))
    base = UCase$(base)
    If Len(base) = 0 Then base = "X"
    d(base) = True
    Set RD_AllowedMarks = d
End Function

Private Function RD_RequireVariants() As Boolean
    Dim v As Object
    Set v = RD_VariantsDict()
    If v.Exists("require_variants") Then RD_RequireVariants = RD_Truthy(v("require_variants"))
End Function

' 未映射列是否像变体列：bit0=候选变体，bit1=出现正选标记。
' dataStart1 为 1-based 数据首行；对应 Python data_start（0-based row index）。
Private Function RD_LooksLikeVariant(ByVal col1 As Long, ByVal headerName As String, ByVal dataStart1 As Long, ByVal allowed As Object) As Long
    Dim hn As String, nonVar As Object, neutral As Object, r1 As Long, lastR As Long
    Dim val As String, up As String, hNorm As String
    Dim nonEmpty As Long, posMarks As Long, validMarks As Long, flags As Long
    hn = RD_NormLoose(headerName)
    If Len(hn) = 0 Then Exit Function
    Set nonVar = NewDict()
    Dim nv As Variant, x As Variant
    nv = Array("序号", "行号", "no", "index", "version", "版本", "版次", "状态", "变更", "变更前", "变更后", "变更内容", "差异", "差异备注", "数据来源", "颜色名", "颜色名称", "说明", "remark")
    For Each x In nv
        nonVar(CStr(x)) = True
    Next x
    If nonVar.Exists(hn) Then Exit Function
    If RD_StartsWith(hn, "变更") Or RD_StartsWith(hn, "差异") Then Exit Function
    Set neutral = NewDict()
    neutral("-") = True: neutral("0") = True: neutral("N") = True: neutral("NO") = True: neutral("否") = True: neutral("FALSE") = True
    hNorm = RD_NormHeader(headerName)
    lastR = dataStart1 + 299
    If lastR > gNR Then lastR = gNR
    For r1 = dataStart1 To lastR
        val = gGrid(r1 - 1, col1 - 1)
        If Len(val) > 0 And val <> RD_NULL Then
            up = UCase$(val)
            If allowed.Exists(up) Then
                nonEmpty = nonEmpty + 1
                posMarks = posMarks + 1
                validMarks = validMarks + 1
            ElseIf RD_NormHeader(val) = hNorm Then
                ' 分页重复表头，跳过
            Else
                nonEmpty = nonEmpty + 1
                If neutral.Exists(up) Then validMarks = validMarks + 1
            End If
        End If
    Next r1
    If nonEmpty = 0 Then
        RD_LooksLikeVariant = 1
        Exit Function
    End If
    flags = 0
    If posMarks > 0 Then
        If validMarks * 5 >= nonEmpty * 4 Then flags = flags Or 1
        flags = flags Or 2
    End If
    RD_LooksLikeVariant = flags
End Function

Private Sub RD_VariantCols(ByVal hdrRow1 As Long, ByVal col As Object, ByRef outVariants As Variant, ByRef outIdx As Variant)
    Dim v As Object, autoMode As Boolean, mapped As Object, c1 As Long, k As Variant, cv As Long
    Set v = RD_VariantsDict()
    Set mapped = NewDict()
    For Each k In col.Items
        cv = CLng(k)
        mapped(cv) = True
    Next k
    autoMode = RD_DictBool(v, "auto_detect", False) Or Not v.Exists("start_col") Or Not v.Exists("count")
    Dim start0 As Long, cnt As Long, end0 As Long, nCols As Long, j As Long, i0 As Long
    Dim overlap As Boolean, nm As String
    Dim tmpIdx() As Long, tmpNames() As String
    If Not autoMode Then
        start0 = RD_DictLong(v, "start_col", 1) - 1
        cnt = RD_DictLong(v, "count", 0)
        end0 = start0 + cnt - 1
        If end0 > gNC - 1 Then end0 = gNC - 1
        If cnt > 0 And start0 >= 0 And start0 <= end0 Then
            nCols = end0 - start0 + 1
            ReDim tmpIdx(0 To nCols - 1) As Long
            ReDim tmpNames(0 To nCols - 1) As String
            overlap = False
            For j = 0 To nCols - 1
                i0 = start0 + j
                tmpIdx(j) = i0
                If mapped.Exists(i0 + 1) Then overlap = True
                nm = RD_NormHeader(gGrid(hdrRow1 - 1, i0))
                If Len(nm) = 0 Then nm = "配置" & CStr(j + 1)
                tmpNames(j) = nm
            Next j
            If Not overlap Then
                outIdx = tmpIdx
                outVariants = tmpNames
                Exit Sub
            End If
        End If
    End If
    ' 自动探测
    Dim allowed As Object
    Set allowed = RD_AllowedMarks()
    Dim dataStart1 As Long
    dataStart1 = hdrRow1 + 1
    Dim anchor1 As Long, maxC As Long
    If col.Exists("配置") Then
        anchor1 = CLng(col("配置")) + 1
    Else
        maxC = 0
        For Each k In col.Items
            cv = CLng(k)
            If cv > maxC Then maxC = cv
        Next k
        anchor1 = maxC + 1
    End If
    Dim marked() As Long, nMarked As Long, blank As Object, hname As String, flags As Long
    Set blank = NewDict()
    nMarked = 0
    For c1 = 1 To gNC
        If Not mapped.Exists(c1) Then
            hname = RD_NormHeader(gGrid(hdrRow1 - 1, c1 - 1))
            If Len(hname) > 0 Then
                flags = RD_LooksLikeVariant(c1, hname, dataStart1, allowed)
                If (flags And 1) <> 0 Then
                    If (flags And 2) <> 0 Then
                        ReDim Preserve marked(0 To nMarked) As Long
                        marked(nMarked) = c1 - 1
                        nMarked = nMarked + 1
                    ElseIf c1 >= anchor1 Then
                        blank(c1 - 1) = hname
                    End If
                End If
            End If
        End If
    Next c1
    If nMarked = 0 Then
        outVariants = Array()
        outIdx = Array()
        Exit Sub
    End If
    Dim chosen As Object, minM As Long, maxM As Long, idx0 As Variant, cur As Long
    Set chosen = NewDict()
    minM = marked(0): maxM = marked(0)
    For j = 0 To nMarked - 1
        chosen(marked(j)) = True
        If marked(j) < minM Then minM = marked(j)
        If marked(j) > maxM Then maxM = marked(j)
    Next j
    For Each idx0 In blank.Keys
        If CLng(idx0) >= minM And CLng(idx0) <= maxM Then chosen(CLng(idx0)) = True
    Next idx0
    cur = maxM + 1
    Do While blank.Exists(cur)
        chosen(cur) = True
        cur = cur + 1
    Loop
    Dim finalIdx() As Long, finalNames() As String, nFinal As Long, w As Long
    nFinal = chosen.Count
    ReDim finalIdx(0 To nFinal - 1) As Long
    ReDim finalNames(0 To nFinal - 1) As String
    w = 0
    For i0 = 0 To gNC - 1
        If chosen.Exists(i0) Then
            finalIdx(w) = i0
            finalNames(w) = RD_NormHeader(gGrid(hdrRow1 - 1, i0))
            w = w + 1
        End If
    Next i0
    outIdx = finalIdx
    outVariants = finalNames
End Sub

Private Function RD_DictBool(ByVal d As Object, ByVal k As String, ByVal def As Boolean) As Boolean
    If d.Exists(k) Then
        If Not IsNull(d(k)) And Not IsEmpty(d(k)) Then
            RD_DictBool = RD_Truthy(d(k))
            Exit Function
        End If
    End If
    RD_DictBool = def
End Function

Private Function RD_DictLong(ByVal d As Object, ByVal k As String, ByVal def As Long) As Long
    If d.Exists(k) Then
        If Not IsNull(d(k)) And Not IsEmpty(d(k)) Then
            RD_DictLong = CLng(d(k))
            Exit Function
        End If
    End If
    RD_DictLong = def
End Function

' ============================================================ 元信息

Private Function RD_ExtractMeta(ByVal hIdx As Long) As Object
    Dim meta As Object, r0 As Long, c0 As Long, t As String
    Dim rules As Variant, rule As Variant, okRules As Boolean
    Set meta = NewDict()
    okRules = False
    If gTpl.Exists("meta_rules") Then
        If IsArray(gTpl("meta_rules")) Then
            rules = gTpl("meta_rules")
            If RD_ArrCount(rules) > 0 Then okRules = True
        End If
    End If
    If Not okRules Then Exit Function
    For r0 = 0 To hIdx - 1
        For c0 = 0 To gNC - 1
            t = gGrid(r0, c0)
            If Len(t) > 0 Then
                For Each rule In rules
                    If TypeName(rule) = "Dictionary" Then RD_MetaRule meta, rule, t, r0 + 1, c0
                Next rule
            End If
        Next c0
    Next r0
    Set RD_ExtractMeta = meta
End Function

Private Sub RD_MetaRule(ByVal meta As Object, ByVal rule As Object, ByVal t As String, ByVal r1 As Long, ByVal c0 As Long)
    Dim prefix As String, field As String, mode As String, s As String
    Dim parts As Variant, ln As Variant, pos As Long, val As String
    Dim inlineVal As String, c1 As Long, maxC As Long
    prefix = ""
    If rule.Exists("label_prefix") Then prefix = RD_PyStr(rule("label_prefix"))
    If Len(prefix) = 0 Then Exit Sub
    If rule.Exists("field") Then field = RD_PyStr(rule("field")) Else field = prefix
    If Len(RD_GetStr(meta, field)) > 0 Then Exit Sub
    mode = "right"
    If rule.Exists("value") Then mode = RD_PyStr(rule("value"))
    If mode = "same_cell_after_colon" Then
        s = Replace(t, vbCr, vbLf)
        parts = Split(s, vbLf)
        For Each ln In parts
            ln = RD_Strip(CStr(ln))
            If RD_StartsWith(ln, prefix) Then
                pos = InStrRev(ln, "：", -1, vbBinaryCompare)
                If pos > 0 Then
                    val = RD_Strip(Mid$(ln, pos + Len("：")))
                    If Len(val) > 0 Then meta(field) = val
                Else
                    pos = InStrRev(ln, ":", -1, vbBinaryCompare)
                    If pos > 0 Then
                        val = RD_Strip(Mid$(ln, pos + 1))
                        If Len(val) > 0 Then meta(field) = val
                    End If
                End If
                Exit For
            End If
        Next ln
    ElseIf RD_StartsWith(t, prefix) Then
        inlineVal = ""
        pos = InStr(1, t, "：", vbBinaryCompare)
        If pos > 0 Then
            inlineVal = RD_Strip(Mid$(t, pos + Len("：")))
        Else
            pos = InStr(1, t, ":", vbBinaryCompare)
            If pos > 0 Then inlineVal = RD_Strip(Mid$(t, pos + 1))
        End If
        If Len(inlineVal) > 0 Then
            meta(field) = inlineVal
            Exit Sub
        End If
        maxC = c0 + 6
        If maxC > gNC Then maxC = gNC
        For c1 = c0 + 2 To maxC
            val = gGrid(r1 - 1, c1 - 1)
            If Len(val) > 0 Then
                If Not (Right$(val, 1) = "：" Or Right$(val, 1) = ":") Then meta(field) = val
                Exit For
            End If
        Next c1
    End If
End Sub

' 配置列：优先标准字段映射（名称大小写敏感），否则按归一化表头匹配 name/配置/配置号。
Private Function RD_ConfigColumn(ByVal col As Object, ByVal hdrRow1 As Long) As Long
    Dim nm As String, field As Variant, c As Long, norm As Object, k As Variant, hk As String
    nm = "配置"
    If gTpl.Exists("config_column") Then
        nm = RD_PyStr(gTpl("config_column"))
        If Len(nm) = 0 Then nm = "配置"
    End If
    For Each field In gAlias.Keys
        If StrComp(CStr(field), nm, vbBinaryCompare) = 0 Then
            If col.Exists(CStr(field)) Then RD_ConfigColumn = CLng(col(CStr(field))) Else RD_ConfigColumn = 0
            Exit Function
        End If
    Next field
    Set norm = NewDict()
    For c = 1 To gNC
        norm(RD_NormHeader(gGrid(hdrRow1 - 1, c - 1))) = c
    Next c
    For Each k In Array(nm, "配置", "配置号")
        hk = RD_NormHeader(CStr(k))
        If norm.Exists(hk) Then
            RD_ConfigColumn = CLng(norm(hk))
            Exit Function
        End If
    Next k
    RD_ConfigColumn = 0
End Function
