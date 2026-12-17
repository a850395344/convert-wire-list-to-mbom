param([string]$BaseWorkbook,[string]$OutXlsm,[string]$SourceDir)
$ErrorActionPreference = 'Stop'
if (Test-Path -LiteralPath $OutXlsm) { Remove-Item -LiteralPath $OutXlsm -Force }
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$wb = $null
try {
    $wb = $xl.Workbooks.Open($BaseWorkbook, 0, $false)
    $vbp = $wb.VBProject
    for ($i = $vbp.VBComponents.Count; $i -ge 1; $i--) {
        $comp = $vbp.VBComponents.Item($i)
        if ($comp.Type -eq 1) { $vbp.VBComponents.Remove($comp) }
    }
    $files = Get-ChildItem -LiteralPath $SourceDir -Filter '*.bas' | Sort-Object Name
    foreach ($f in $files) {
        $code = [System.IO.File]::ReadAllText($f.FullName, [System.Text.Encoding]::UTF8)
        $code = ($code -replace "`r`n", "`n") -replace "`r", "`n"
        $code = $code -replace "`n", "`r`n"
        $ival = $vbp.VBComponents.Add(1)
        $modName = [System.IO.Path]::GetFileNameWithoutExtension($f.Name)
        $ival.Name = $modName
        $ival.CodeModule.AddFromString($code)
        Write-Output ("module={0} lines={1}" -f $ival.Name, $ival.CodeModule.CountOfLines)
    }
    $startup = Join-Path $SourceDir 'ThisWorkbook.vba.txt'
    if (Test-Path -LiteralPath $startup) {
        $code = [System.IO.File]::ReadAllText($startup, [System.Text.Encoding]::UTF8)
        $code = ($code -replace "`r`n", "`n") -replace "`n", "`r`n"
        $wb.VBProject.VBComponents.Item('ThisWorkbook').CodeModule.AddFromString($code)
    }
    $wb.SaveAs($OutXlsm, 52)
}
catch { Write-Output ("BUILD_ERROR: " + $_.Exception.Message); exit 1 }
finally {
    if ($wb) { try { $wb.Close($false) | Out-Null } catch {} }
    if ($xl) { try { $xl.Quit() | Out-Null } catch {}; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
}
Write-Output 'BUILD_OK'
