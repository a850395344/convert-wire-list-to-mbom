param([string]$WorkbookPath)
$ErrorActionPreference = 'Stop'
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$wb = $null
try {
    $wb = $xl.Workbooks.Open($WorkbookPath, 0, $false)
    $ws = $wb.Worksheets.Item(1)
    foreach ($old in @('btnPickWirelist','btnPickEbom','btnPickPoints','btnClearSelections','btnGenerateMbom','btnExtractByConfig','btnCheckUpdate','btnDownloadPointsTpl','btnChangelog','btnPasteWirelist','btnPasteEbom')) {
        for ($i = $ws.Shapes.Count; $i -ge 1; $i--) {
            $sh = $ws.Shapes.Item($i)
            if ($sh.Name -eq $old) { $sh.Delete() }
        }
    }
    function Add-Button([string]$name, [string]$caption, [string]$addr, [double]$width, [double]$height, [int]$fillRgb, [int]$lineVisible, [int]$lineRgb, [double]$lineWeight, [int]$textRgb, [double]$fontSize, [bool]$bold, [string]$action, [bool]$rightAlign) {
        $rng = $ws.Range($addr)
        $w = [double]$width
        $h = [double]$height
        if ($rightAlign) { $left = [double]$rng.Left + [double]$rng.Width - $w - 4.0 }
        else { $left = [double]$rng.Left + ([double]$rng.Width - $w) / 2.0 }
        $top = [double]$rng.Top + ([double]$rng.Height - $h) / 2.0
        $shape = $ws.Shapes.AddShape(5, $left, $top, $w, $h)
        $shape.Name = $name
        $shape.Placement = 2
        $shape.Fill.Solid()
        $shape.Fill.ForeColor.RGB = $fillRgb
        $shape.Line.Visible = $lineVisible
        if ($lineVisible -ne 0) { $shape.Line.ForeColor.RGB = $lineRgb; $shape.Line.Weight = $lineWeight }
        try { $shape.Adjustments.Item(1) = 0.14 } catch {}
        try {
            $shape.TextFrame2.TextRange.Text = $caption
            $shape.TextFrame2.TextRange.Font.Name = 'Microsoft YaHei'
            $shape.TextFrame2.TextRange.Font.Size = $fontSize
            if ($bold) { $shape.TextFrame2.TextRange.Font.Bold = -1 } else { $shape.TextFrame2.TextRange.Font.Bold = 0 }
            $shape.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = $textRgb
            try { $shape.TextFrame2.TextRange.ParagraphFormat.Alignment = 2 } catch { Write-Output ('alignWarn: ' + $_.Exception.Message) }
            try { $shape.TextFrame2.VerticalAnchor = 3 } catch { Write-Output ('vWarn: ' + $_.Exception.Message) }
            try { $shape.TextFrame2.MarginLeft = 4; $shape.TextFrame2.MarginRight = 4; $shape.TextFrame2.MarginTop = 1; $shape.TextFrame2.MarginBottom = 1 } catch { Write-Output ('marginWarn: ' + $_.Exception.Message) }
        } catch { Write-Output ('textWarn: ' + $_.Exception.Message) }
        $shape.OnAction = $action
        Write-Output ("shape={0} action={1} left={2:N1} top={3:N1} w={4:N1} h={5:N1}" -f $shape.Name, $shape.OnAction, $shape.Left, $shape.Top, $shape.Width, $shape.Height)
    }
    # BGR integer RGB values matching Executive Slate-Navy business tokens
    $primaryFill   = 6240798   # #1E3A5F
    $whiteFill     = 16777215  # #FFFFFF
    $softFill      = 16183787  # #EBF1F6
    $primaryText   = 3877150   # #1E293B
    $secondaryText = 6903111   # #475569
    $strongLine    = 14800331  # #CBD5E1

    function TextOf([int[]]$codes) { -join ($codes | ForEach-Object { [char]$_ }) }
    $capClear     = TextOf @(0x6E05,0x9664,0x5DF2,0x9009)
    $capWire      = (TextOf @(0x9009,0x62E9,0x7EBF,0x8868)) + [char]0x2026
    $capEbom      = (TextOf @(0x9009,0x62E9)) + ' EBOM' + [char]0x2026
    $capPoints    = (TextOf @(0x9009,0x62E9,0x70B9,0x4F4D,0x8868)) + [char]0x2026
    $capPointsTpl = TextOf @(0x4E0B,0x8F7D,0x70B9,0x4F4D,0x8868,0x6A21,0x677F)
    $capPasteWire = TextOf @(0x7C98,0x8D34,0x7EBF,0x8868,0x5E76,0x751F,0x6210)
    $capPasteEbom = (TextOf @(0x7C98,0x8D34)) + ' EBOM'
    $capGenerate  = (TextOf @(0x751F,0x6210)) + ' MBOM'
    $capExtract   = (TextOf @(0x77E9,0x9635)) + 'MBOM' + (TextOf @(0x8F6C,0x6A2A,0x7248)) + 'MBOM'
    $capUpdate    = TextOf @(0x68C0,0x67E5,0x66F4,0x65B0)

    # 3-tier button hierarchy:
    # Tier 1 (Solid Primary): btnGenerateMbom
    # Tier 2 (Soft Teal Highlighted Secondary): btnPickWirelist, btnPasteWirelist
    # Tier 3 (Clean White Outlined Secondary): btnPickEbom, btnPickPoints, btnDownloadPointsTpl, btnPasteEbom, btnClearSelections
    Add-Button 'btnClearSelections'   $capClear     'K6:L6'   86.0  19.0 $whiteFill   1 $strongLine  0.75 $secondaryText  9.0  $false 'W2M_ClearSelections'       $true
    Add-Button 'btnPickWirelist'      $capWire      'K8:L10'  136.0 28.0 $softFill    1 $primaryFill 1.0  $primaryFill    10.0 $true  'W2M_PickWirelist'          $false
    Add-Button 'btnPickEbom'          $capEbom      'K12:L14' 136.0 28.0 $whiteFill   1 $strongLine  0.75 $primaryText    10.0 $true  'W2M_PickEbom'              $false
    Add-Button 'btnDownloadPointsTpl' $capPointsTpl 'I16:J18' 116.0 28.0 $whiteFill   1 $strongLine  0.75 $secondaryText  9.5  $false 'W2M_DownloadPointsTpl'     $false
    Add-Button 'btnPickPoints'        $capPoints    'K16:L18' 136.0 28.0 $whiteFill   1 $strongLine  0.75 $primaryText    10.0 $true  'W2M_PickPoints'            $false
    Add-Button 'btnPasteWirelist'     $capPasteWire 'F23:G25' 118.0 28.0 $softFill    1 $primaryFill 1.0  $primaryFill    9.5  $true  'W2M_PasteWirelist'         $false
    Add-Button 'btnPasteEbom'         $capPasteEbom 'K23:L25' 136.0 28.0 $whiteFill   1 $strongLine  0.75 $primaryText    10.0 $true  'W2M_PasteEbom'             $false
    Add-Button 'btnGenerateMbom'      $capGenerate  'C36:D37' 200.0 36.0 $primaryFill 0 0            0.0  $whiteFill      13.5 $true  'W2M_Generate'              $false
    Add-Button 'btnExtractByConfig'   $capExtract   'K36:L37' 154.0 28.0 $whiteFill   1 $strongLine  0.75 $primaryText    9.0  $true  'W2M_MatrixMbomToHorizMbom'   $false
    Add-Button 'btnCheckUpdate'       $capUpdate    'K47:L47' 86.0  19.0 $whiteFill   1 $strongLine  0.75 $primaryText    9.0  $false 'W2M_CheckUpdate'           $true

    $wb.Save()
    Write-Output ('shapes=' + $ws.Shapes.Count)
}
catch { Write-Output ('SHAPES_ERROR: ' + $_.Exception.Message); exit 1 }
finally {
    if ($wb) { try { $wb.Close($false) | Out-Null } catch {} }
    if ($xl) { try { $xl.Quit() | Out-Null } catch {}; [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
}
Write-Output 'SHAPES_OK'
