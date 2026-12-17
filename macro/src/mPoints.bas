Option Explicit

' wire2mbom 表格宏 · 点位表
' 纯 VBA 移植 core/points.py 的 load_points：
'   PT_Load 读取点位表（压接线点位 / 搭铁线点位，或带「类型」列的单表）
' 成功返回 {ok:True, weld, ground, source, duplicates, duplicateCount, error:""}
' 失败返回 {ok:False, error:"中文错误...", weld:{}, ground:{}, duplicates:空}

Private Const PT_NULL As String = "-"

' 不直接依赖 mUtil.CellText：部分 WPS VBE 不认识 vbLongLong（会报“编译错误: 变量未定义”）。
' 模块内实现等价的安全文本化，不使用 Format$，也不引用 vbLongLong（VarType 20 用数字表示）。
Private Function PT_IsSpaceCode(ByVal code As Long) As Boolean
    If code >= 9 And code <= 13 Then PT_IsSpaceCode = True: Exit Function
    If code = 32 Or code = 133 Or code = 160 Or code = 5760 Or code = 12288 Then PT_IsSpaceCode = True: Exit Function
    If code >= 8192 And code <= 8202 Then PT_IsSpaceCode = True: Exit Function
    If code = 8232 Or code = 8233 Or code = 8239 Or code = 8287 Or code = 65279 Then PT_IsSpaceCode = True
End Function

' 近似 Python str.strip()：去首尾 ASCII/Unicode 常见空白。
Private Function PT_Strip(ByVal s As String) As String
    Dim a As Long, b As Long, code As Long
    a = 1
    b = Len(s)
    Do While a <= b
        code = AscW(Mid$(s, a, 1))
        If code < 0 Then code = code + 65536
        If PT_IsSpaceCode(code) Then a = a + 1 Else Exit Do
    Loop
    Do While b >= a
        code = AscW(Mid$(s, b, 1))
        If code < 0 Then code = code + 65536
        If PT_IsSpaceCode(code) Then b = b - 1 Else Exit Do
    Loop
    If b >= a Then PT_Strip = Mid$(s, a, b - a + 1)
End Function

' 安全的单元格值转文本（与 mUtil.CellText 约定同口径，不依赖 mUtil）。
Private Function PT_SafeText(ByVal v As Variant) As String
    Dim t As Long, d As Double, s As String
    If IsError(v) Then Exit Function
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    If IsArray(v) Then Exit Function
    If IsObject(v) Then Exit Function
    t = VarType(v)
    If t = vbBoolean Then
        If CBool(v) Then PT_SafeText = "是" Else PT_SafeText = "否"
        Exit Function
    End If
    If t = vbDate Then
        PT_SafeText = CStr(Year(v)) & "-" & Right$("0" & CStr(Month(v)), 2) & "-" & Right$("0" & CStr(Day(v)), 2)
        Exit Function
    End If
    If t = vbDouble Or t = vbSingle Or t = vbCurrency Or t = vbDecimal Then
        d = CDbl(v)
        If d = Fix(d) And Abs(d) < 1E+15 Then
            s = CStr(d)
            If InStr(1, s, ".", vbBinaryCompare) > 0 Then s = Left$(s, InStr(1, s, ".", vbBinaryCompare) - 1)
            PT_SafeText = s
        Else
            PT_SafeText = CStr(d)
        End If
        Exit Function
    End If
    If t = vbLong Or t = vbInteger Or t = vbByte Or t = 20 Then
        PT_SafeText = CStr(v)
        Exit Function
    End If
    PT_SafeText = PT_Strip(CStr(v))
End Function

' ---------------------------------------------------------------- 结果与基础工具
Private Function PT_Result(ByVal ok As Boolean, ByVal errText As String, ByVal source As String, ByVal weld As Object, ByVal ground As Object, ByVal dups As Collection) As Object
    Dim d As Object
    If weld Is Nothing Then Set weld = NewDict()
    If ground Is Nothing Then Set ground = NewDict()
    If dups Is Nothing Then Set dups = New Collection
    Set d = NewDict()
    d.Add "ok", ok
    d.Add "error", errText
    d.Add "weld", weld
    d.Add "ground", ground
    d.Add "duplicates", dups
    d.Add "duplicateCount", CLng(dups.Count)
    d.Add "source", source
    Set PT_Result = d
End Function

Private Function PT_Fail(ByVal msg As String, ByVal source As String) As Object
    Set PT_Fail = PT_Result(False, msg, source, Nothing, Nothing, Nothing)
End Function

' Python _norm(v): str(v or "").strip().replace(" ","").replace("\u3000","")（不改大小写）。
Private Function PT_Norm(ByVal v As Variant) As String
    Dim s As String
    If Not Truthy(v) Then Exit Function
    s = PT_SafeText(v)
    PT_Norm = Replace(Replace(s, " ", ""), ChrW(&H3000), "")
End Function

' 把已转文本的单元格按 Python _pick 的 str(row[a] or "").strip() 取出。
Private Function PT_CellStr(ByVal v As Variant) As String
    If Not Truthy(v) Then Exit Function
    If IsObject(v) Or IsArray(v) Then Exit Function
    PT_CellStr = PT_Strip(CStr(v))
End Function

' _pick(row, aliases)：按 alias 顺序，首个存在于行字典的键（即使值为空也采用）。
Private Function PT_Pick(ByVal row As Object, ByVal aliases As Variant) As String
    Dim i As Long, a As String
    If row Is Nothing Then Exit Function
    For i = LBound(aliases) To UBound(aliases)
        a = PT_Norm(CStr(aliases(i)))
        If row.Exists(a) Then
            PT_Pick = PT_CellStr(row(a))
            Exit Function
        End If
    Next i
End Function

' 点位编号别名（焊点/单表类型分支）。
Private Function PT_WeldAliases() As Object
    Dim d As Object
    Set d = NewDict()
    d.Add "code", Array("点位编号", "焊点代号", "点位", "编号", "焊点", "点号")
    d.Add "name", Array("点位名称", "名称", "描述", "说明")
    d.Add "dir", Array("方向", "焊点方向", "侧", "左右")
    d.Add "level", Array("看板级别", "看板号级别", "级别", "看板")
    d.Add "note", Array("备注", "备注说明")
    Set PT_WeldAliases = d
End Function

' 搭铁点别名。
Private Function PT_GroundAliases() As Object
    Dim d As Object
    Set d = NewDict()
    d.Add "code", Array("点位编号", "搭铁点", "搭铁点编号", "编号", "点位", "点号")
    d.Add "name", Array("点位名称", "名称", "描述", "说明")
    d.Add "gauge", Array("线径", "规格")
    d.Add "note", Array("备注", "备注说明")
    Set PT_GroundAliases = d
End Function

' _DIR_MAP
Private Function PT_DirMap() As Object
    Dim d As Object
    Set d = NewDict()
    d.Add "R", "R"
    d.Add "右", "R"
    d.Add "L", "L"
    d.Add "左", "L"
    d.Add "R&L", "R&L"
    d.Add "R/L", "R&L"
    d.Add "双", "R&L"
    d.Add "双向", "R&L"
    d.Add "RL", "R&L"
    Set PT_DirMap = d
End Function

' 在字典键中找首个包含 n1 或 n2 的键（按插入/表头顺序），无则 ""。
Private Function PT_FindKey(ByVal d As Object, ByVal n1 As String, ByVal n2 As String) As String
    Dim k As Variant
    If d Is Nothing Then Exit Function
    For Each k In d.Keys
        If InStr(1, CStr(k), n1, vbBinaryCompare) > 0 Or InStr(1, CStr(k), n2, vbBinaryCompare) > 0 Then
            PT_FindKey = CStr(k)
            Exit Function
        End If
    Next k
End Function

' 从行字典取某个表头键的归一化值（缺失为 ""）。
Private Function PT_RowNorm(ByVal row As Object, ByVal k As String) As String
    If row Is Nothing Then Exit Function
    If Len(k) = 0 Then Exit Function
    If Not row.Exists(k) Then Exit Function
    PT_RowNorm = PT_Norm(row(k))
End Function

' Python str.upper()（VBA UCase$ 对 ASCII/常用 Unicode 等价）。
Private Function PT_Upper(ByVal s As String) As String
    PT_Upper = UCase$(s)
End Function

' ---------------------------------------------------------------- 工作表读取
' 对应 points._sheet_rows(ws)：批量读取已用区域，找前 8 行表头，输出行字典集合。
' 表头键为 _norm(表头)（去 ASCII 空格/全角空格，不改大小写）；重复表头后者值覆盖、顺序不变。
Private Function PT_SheetRows(ByVal ws As Object) As Collection
    Dim out As Collection
    Dim ur As Object, vals As Variant
    Dim lastRow As Long, lastCol As Long, nRows As Long, nCols As Long
    Dim r As Long, c As Long
    Dim s As String, nrm As String, txt As String, nonempty As Long
    Dim strong As Boolean, found As Boolean, hdrIdx As Long
    Dim hdr() As String, cells() As String
    Dim hasData As Boolean, rw As Object, raw As Variant

    Set out = New Collection
    Set ur = ws.UsedRange
    lastRow = CLng(ur.Row) + CLng(ur.Rows.Count) - 1
    lastCol = CLng(ur.Column) + CLng(ur.Columns.Count) - 1
    If lastRow < 1 Then lastRow = 1
    If lastCol < 1 Then lastCol = 1
    ' 1x1 时 Range.Value 返回标量；扩一列空单元格保证二维数组。
    If lastRow = 1 And lastCol = 1 Then
        lastRow = 2
        lastCol = 2
    End If
    vals = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol)).Value
    If Not IsArray(vals) Then
        Set PT_SheetRows = out
        Exit Function
    End If
    nRows = UBound(vals, 1) - LBound(vals, 1) + 1
    nCols = UBound(vals, 2) - LBound(vals, 2) + 1
    If nRows < 1 Or nCols < 1 Then
        Set PT_SheetRows = out
        Exit Function
    End If

    ' 表头行：前 8 行，强关键字或（>=2 非空且含 点位/焊点）
    found = False
    hdrIdx = 0
    For r = 1 To nRows
        If r > 8 Then Exit For
        txt = ""
        nonempty = 0
        For c = 1 To nCols
            nrm = PT_Norm(vals(LBound(vals, 1) + r - 1, LBound(vals, 2) + c - 1))
            If Len(nrm) > 0 Then nonempty = nonempty + 1
            If c = 1 Then
                txt = nrm
            Else
                txt = txt & " " & nrm
            End If
        Next c
        strong = False
        If InStr(1, txt, "点位编号", vbBinaryCompare) > 0 Then strong = True
        If InStr(1, txt, "编号", vbBinaryCompare) > 0 Then strong = True
        If InStr(1, txt, "点号", vbBinaryCompare) > 0 Then strong = True
        If InStr(1, txt, "焊点代号", vbBinaryCompare) > 0 Then strong = True
        If strong Or (nonempty >= 2 And (InStr(1, txt, "点位", vbBinaryCompare) > 0 Or InStr(1, txt, "焊点", vbBinaryCompare) > 0)) Then
            found = True
            hdrIdx = r
            Exit For
        End If
    Next r
    If Not found Then
        Set PT_SheetRows = out
        Exit Function
    End If

    ReDim hdr(1 To nCols)
    For c = 1 To nCols
        hdr(c) = PT_Norm(vals(LBound(vals, 1) + hdrIdx - 1, LBound(vals, 2) + c - 1))
    Next c
    ReDim cells(1 To nCols)
    For r = hdrIdx + 1 To nRows
        hasData = False
        For c = 1 To nCols
            raw = vals(LBound(vals, 1) + r - 1, LBound(vals, 2) + c - 1)
            ' 网格统一为文本字符串；原始 0/False/空 按 Python 假值视为空。
            If Truthy(raw) Then
                s = PT_SafeText(raw)
            Else
                s = ""
            End If
            cells(c) = s
            nrm = Replace(Replace(s, " ", ""), ChrW(&H3000), "")
            If Len(nrm) > 0 Then hasData = True
        Next c
        If hasData Then
            Set rw = NewDict()
            For c = 1 To nCols
                If Len(hdr(c)) > 0 Then rw(hdr(c)) = cells(c)
            Next c
            out.Add rw
        End If
    Next r
    Set PT_SheetRows = out
End Function

' ================================================================ PT_Load
Public Function PT_Load(ByVal pathText As String) As Object
    Dim fso As Object, wb As Object, ws As Object, res As Object
    Dim weld As Object, ground As Object, dups As Collection
    Dim weldAliases As Object, groundAliases As Object, dirMap As Object
    Dim stage As String, fileName As String, wsName As String, mode As String
    Dim foundSheet As Boolean, rows As Collection, row As Object, rw As Object
    Dim first As Object, typeKey As String, levelKey As String, k As Variant
    Dim code As String, key As String, typ As String, d As String, mapped As String, lvl As String
    Dim item As Object
    Dim eDesc As String
    Dim oldAlerts As Boolean

    stage = "init"
    Set res = Nothing
    oldAlerts = True
    Set weld = NewDict()
    Set ground = NewDict()
    Set dups = New Collection
    On Error GoTo EH

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(pathText) Then
        Set PT_Load = PT_Fail("点位表不存在：" & pathText, pathText)
        Exit Function
    End If
    fileName = CStr(fso.GetFileName(pathText))
    If LCase$(CStr(fso.GetExtensionName(pathText))) = "xls" Then
        Set PT_Load = PT_Fail("点位表只支持 .xlsx。请在 Excel/WPS 里把这份表「另存为 .xlsx」后再上传。", pathText)
        Exit Function
    End If

    Set weldAliases = PT_WeldAliases()
    Set groundAliases = PT_GroundAliases()
    Set dirMap = PT_DirMap()

    ' 后台静默读取：临时关闭宿主提示，结束/异常时恢复原值。
    On Error Resume Next
    oldAlerts = CBool(Application.DisplayAlerts)
    Application.DisplayAlerts = False
    On Error GoTo EH
    stage = "open"
    Set wb = Application.Workbooks.Open(pathText, 0, True)
    stage = "read"
    If Not PT_IsOoxmlWorkbook(wb) Then
        Set res = PT_Fail("点位表打开失败：" & fileName & vbLf & "文件不是有效的 .xlsx 工作簿。", pathText)
        GoTo Done
    End If
    foundSheet = False

    For Each ws In wb.Worksheets
        wsName = CStr(ws.Name)
        If InStr(1, wsName, "搭铁", vbBinaryCompare) > 0 Then
            mode = "ground"
        ElseIf InStr(1, wsName, "压接", vbBinaryCompare) > 0 Or InStr(1, wsName, "焊点", vbBinaryCompare) > 0 Then
            mode = "weld"
        Else
            If InStr(1, wsName, "说明", vbBinaryCompare) > 0 Or InStr(1, wsName, "填写", vbBinaryCompare) > 0 Then
                GoTo NextSheet
            End If
            mode = "single"
        End If

        Set rows = PT_SheetRows(ws)

        If mode = "single" Then
            If rows.Count = 0 Then GoTo NextSheet
            Set first = rows(1)
            typeKey = PT_FindKey(first, "类型", "类型")
            If Len(typeKey) = 0 Then
                Set res = PT_Fail("点位表的这个页签无法区分压接点/搭铁点：请使用「下载模板」里的「压接线点位 / 搭铁线点位」两个页签，或增加『类型』列。程序不再按编号前缀猜搭铁。", pathText)
                GoTo Done
            End If
            levelKey = PT_FindKey(first, "看板", "级别")
            For Each row In rows
                code = PT_Pick(row, weldAliases("code"))
                If Len(code) > 0 Then
                    key = PT_Upper(code)
                    typ = PT_RowNorm(row, typeKey)
                    If InStr(1, typ, "搭铁", vbBinaryCompare) > 0 Or InStr(1, typ, "地", vbBinaryCompare) > 0 Then
                        Set item = NewDict()
                        item.Add "name", PT_Pick(row, groundAliases("name"))
                        item.Add "gauge", PT_Pick(row, groundAliases("gauge"))
                        item.Add "note", PT_Pick(row, groundAliases("note"))
                        Set ground(key) = item
                    Else
                        d = PT_Upper(PT_Pick(row, weldAliases("dir")))
                        If dirMap.Exists(d) Then mapped = CStr(dirMap(d)) Else mapped = d
                        lvl = PT_RowNorm(row, levelKey)
                        Set item = NewDict()
                        item.Add "name", PT_Pick(row, weldAliases("name"))
                        item.Add "dir", mapped
                        item.Add "level", lvl
                        item.Add "note", PT_Pick(row, weldAliases("note"))
                        Set weld(key) = item
                    End If
                End If
            Next row
            foundSheet = True
            GoTo NextSheet
        End If

        ' 两表模式：按页签名分压接/搭铁
        If rows.Count > 0 Then
            For Each row In rows
                If mode = "weld" Then
                    code = PT_Pick(row, weldAliases("code"))
                Else
                    code = PT_Pick(row, groundAliases("code"))
                End If
                If Len(code) > 0 Then
                    key = PT_Upper(code)
                    If mode = "weld" Then
                        If weld.Exists(key) Then dups.Add key
                        d = PT_Upper(PT_Pick(row, weldAliases("dir")))
                        If dirMap.Exists(d) Then mapped = CStr(dirMap(d)) Else mapped = d
                        levelKey = PT_FindKey(row, "看板", "级别")
                        lvl = PT_RowNorm(row, levelKey)
                        Set item = NewDict()
                        item.Add "name", PT_Pick(row, weldAliases("name"))
                        item.Add "dir", mapped
                        item.Add "level", lvl
                        item.Add "note", PT_Pick(row, weldAliases("note"))
                        Set weld(key) = item
                    Else
                        If ground.Exists(key) Then dups.Add key
                        Set item = NewDict()
                        item.Add "name", PT_Pick(row, groundAliases("name"))
                        item.Add "gauge", PT_Pick(row, groundAliases("gauge"))
                        item.Add "note", PT_Pick(row, groundAliases("note"))
                        Set ground(key) = item
                    End If
                End If
            Next row
            foundSheet = True
        End If
NextSheet:
    Next ws

Done:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
    Set wb = Nothing
    Application.DisplayAlerts = oldAlerts
    On Error GoTo 0
    If res Is Nothing Then
        If Not foundSheet Or (weld.Count = 0 And ground.Count = 0) Then
            Set res = PT_Fail("没有从点位表读到数据。请使用「下载模板」里的表头（压接线点位 / 搭铁线点位）。", pathText)
        Else
            Set res = PT_Result(True, "", pathText, weld, ground, dups)
        End If
    End If
    Set PT_Load = res
    Exit Function

EH:
    eDesc = Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
    Set wb = Nothing
    Application.DisplayAlerts = oldAlerts
    On Error GoTo 0
    If stage = "open" Then
        Set PT_Load = PT_Fail("点位表打开失败：" & fileName & vbLf & eDesc, pathText)
    Else
        Set PT_Load = PT_Fail("点位表读取失败：" & fileName & vbLf & eDesc, pathText)
    End If
End Function

' WPS 对扩展名为 .xlsx 的文本/CSV/旧二进制可能宽容打开；按实际 FileFormat 判定是否为 OOXML 工作簿。
Private Function PT_IsOoxmlWorkbook(ByVal wb As Object) As Boolean
    Dim ff As Long
    On Error Resume Next
    ff = CLng(wb.FileFormat)
    If Err.Number <> 0 Then Exit Function
    If ff = 51 Or ff = 52 Or ff = 53 Or ff = 54 Or ff = 55 Or ff = 61 Then PT_IsOoxmlWorkbook = True
End Function

' ---------------------------------------------------------------- 点位表模板导出
' 与桌面 Python 软件 core.points.write_template 字段一致的三页签模板：
' 「压接线点位」「搭铁线点位」表头 = 点位编号 / 备注；示例行可删可改。
' targetPath：用户选择或默认的完整保存路径（.xlsx）。保存成功返回 True。
Public Function PT_ExportTemplate(ByVal targetPath As String) As Boolean
    Dim wbT As Object, wsW As Object, wsG As Object, wsN As Object
    Dim oldAlerts As Boolean, oldScreen As Boolean
    On Error GoTo EH
    If Len(PyStrip(targetPath)) = 0 Then Exit Function
    oldAlerts = Application.DisplayAlerts
    oldScreen = Application.ScreenUpdating
    Application.DisplayAlerts = False
    Application.ScreenUpdating = False
    Set wbT = Application.Workbooks.Add
    Set wsW = wbT.Worksheets(1)
    wsW.Name = "压接线点位"
    PT_TemplatePointSheet wsW, "BDS018", "示例：BDS018 压接点，可删", "BDS137", ""
    Set wsG = wbT.Worksheets.Add(After:=wsW)
    wsG.Name = "搭铁线点位"
    PT_TemplatePointSheet wsG, "GB10", "示例：GB10 搭铁点，可删", "", ""
    Set wsN = wbT.Worksheets.Add(After:=wsG)
    wsN.Name = "填写说明"
    PT_TemplateNoteSheet wsN
    ' 51 = xlOpenXMLWorkbook（.xlsx）。覆盖已存在文件时不弹确认。
    wbT.SaveAs Filename:=targetPath, FileFormat:=51
    wbT.Close False
    Application.DisplayAlerts = oldAlerts
    Application.ScreenUpdating = oldScreen
    PT_ExportTemplate = True
    W2M_Trace "PT_ExportTemplate saved: " & targetPath
    Exit Function
EH:
    Dim eDesc As String
    eDesc = Err.Description
    On Error Resume Next
    If Not wbT Is Nothing Then wbT.Close False
    Application.DisplayAlerts = oldAlerts
    Application.ScreenUpdating = oldScreen
    On Error GoTo 0
    W2M_Trace "PT_ExportTemplate failed: " & eDesc
End Function

' 单页「点位」模板：表头 + 两行示例 + 冻结首行（示例行 2 为空则跳过）。
Private Sub PT_TemplatePointSheet(ByVal ws As Object, ByVal code1 As String, ByVal note1 As String, ByVal code2 As String, ByVal note2 As String)
    Dim headers As Variant, widths As Variant, c As Long
    headers = Array("点位编号", "备注")
    widths = Array(16#, 60#)
    For c = LBound(headers) To UBound(headers)
        ws.Cells(1, c + 1).NumberFormat = "@"
        ws.Cells(1, c + 1).Value = headers(c)
        ws.Cells(1, c + 1).Interior.Color = RGB(232, 246, 239)
        ws.Cells(1, c + 1).Font.Bold = True
        ws.Cells(1, c + 1).HorizontalAlignment = -4108
        ws.Columns(c + 1).ColumnWidth = widths(c)
    Next c
    If Len(code1) > 0 Then
        ws.Cells(2, 1).NumberFormat = "@"
        ws.Cells(2, 1).Value = code1
        ws.Cells(2, 2).NumberFormat = "@"
        ws.Cells(2, 2).Value = note1
    End If
    If Len(code2) > 0 Then
        ws.Cells(3, 1).NumberFormat = "@"
        ws.Cells(3, 1).Value = code2
        ws.Cells(3, 2).NumberFormat = "@"
        ws.Cells(3, 2).Value = note2
    End If
    On Error Resume Next
    ws.Activate
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True
    On Error GoTo 0
End Sub

' 「填写说明」模板页：与桌面软件同文案。
Private Sub PT_TemplateNoteSheet(ByVal ws As Object)
    Dim lines As Variant, i As Long
    lines = Array( _
        "点位表填写说明", _
        "", _
        "1. 「压接线点位」：填点位编号（如 BDS018）、备注（可选）。", _
        "2. 「搭铁线点位」：填点位编号（如 GB10/GB04）、备注（可选）。", _
        "3. 方向/看板级别不在这张表里填：方向由源表孔位 R/L 判断，看板级别按现有规则自动判断。", _
        "4. 填了的会优先使用；点位表不修改线表，只用于识别。", _
        "5. 示例行可删可改；点位编号必填，其它列可空。")
    For i = LBound(lines) To UBound(lines)
        ws.Cells(i + 1, 1).NumberFormat = "@"
        ws.Cells(i + 1, 1).Value = lines(i)
        If i = LBound(lines) Then
            ws.Cells(i + 1, 1).Font.Bold = True
            ws.Cells(i + 1, 1).Font.Size = 14
        ElseIf Len(lines(i)) > 0 Then
            ws.Cells(i + 1, 1).Font.Color = RGB(143, 149, 158)
        End If
    Next i
    ws.Columns(1).ColumnWidth = 110#
End Sub
