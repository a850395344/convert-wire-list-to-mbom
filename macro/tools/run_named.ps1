param([string]$WorkbookPath,[string]$MacroName,[string]$Arg1='',[string]$Arg2='',[string]$Arg3='',[string]$Arg4='')
$ErrorActionPreference = 'Stop'
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$wb = $null
try {
    $wb = $xl.Workbooks.Open($WorkbookPath, 0, $false)
    $res = $xl.Run($MacroName, $Arg1, $Arg2, $Arg3, $Arg4)
    Write-Output ('RESULT=' + [string]$res)
}
catch { Write-Output ('PROBE_ERROR: ' + $_.Exception.Message); exit 1 }
finally {
    if ($wb) { try { $wb.Close($false) | Out-Null } catch {} }
    if ($xl) { try { $xl.Quit() | Out-Null } catch {}; [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
}
