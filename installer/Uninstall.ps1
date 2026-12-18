<#
    Workbook Tabs for Excel - uninstaller (current user).
    Normally started by double-clicking Uninstall.cmd.
#>
$ErrorActionPreference = 'Stop'

$ProgId = 'WorkbookTabs.Connect'
$Clsid  = '{CC654D52-4670-4117-97E4-ED048A962179}'
$Target = Join-Path $env:LOCALAPPDATA 'WorkbookTabs'
$HKCU   = [Microsoft.Win32.Registry]::CurrentUser

function Say([string]$Text, [string]$Color = 'Gray') { Write-Host $Text -ForegroundColor $Color }

Say ''
Say '  Workbook Tabs for Excel - uninstall' 'Cyan'
Say ''

while (Get-Process -Name 'EXCEL' -ErrorAction SilentlyContinue) {
    Say '  Excel is running. Save your work and close all Excel windows,' 'Yellow'
    $null = Read-Host '  then press Enter to continue (Ctrl+C cancels)'
}

foreach ($view in @('Registry64', 'Registry32')) {
    $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $view)
    $base.DeleteSubKeyTree("Software\Classes\CLSID\$Clsid", $false)
    $base.Close()
}
$HKCU.DeleteSubKeyTree("Software\Classes\$ProgId", $false)
$HKCU.DeleteSubKeyTree("Software\Microsoft\Office\Excel\Addins\$ProgId", $false)
foreach ($ver in @('16.0', '15.0')) {
    $k = $HKCU.OpenSubKey("Software\Microsoft\Office\$ver\Excel\Resiliency\DoNotDisableAddinList", $true)
    if ($k) { $k.DeleteValue($ProgId, $false); $k.Close() }
}
$HKCU.DeleteSubKeyTree('Software\WorkbookTabs', $false)  # settings

if (Test-Path -LiteralPath $Target) {
    try {
        Remove-Item -LiteralPath $Target -Recurse -Force
    } catch {
        Say "  Could not delete $Target (is Excel still running?). You can delete the folder by hand." 'Yellow'
    }
}

Say '  Uninstalled. Excel will start without workbook tabs.' 'Green'
Say ''
