param(
    [string]$WorkbookPath,
    [string]$SourcePath,
    [string]$EbomPath = '',
    [string]$PointsPath = '',
    [string]$ProjectName = '',
    [switch]$RefreshPreview
)
$ErrorActionPreference = 'Stop'
$xl = $null
$wb = $null
try {
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    $wb = $xl.Workbooks.Open($WorkbookPath, 0, $false)
    $result = $xl.Run('W2M_TestGenerate', $SourcePath, $EbomPath, $PointsPath, $ProjectName, [bool]$RefreshPreview)
    Write-Output ('RESULT=' + $result)
    $wb.Save()
    Write-Output 'SAVED'
}
catch { Write-Output ('RUN_ERROR: ' + $_.Exception.Message); exit 1 }
finally {
    if ($wb) { try { $wb.Close($false) | Out-Null } catch {} }
    if ($xl) { try { $xl.Quit() | Out-Null } catch {}; [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
}
