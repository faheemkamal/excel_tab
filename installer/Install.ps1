<#
    Workbook Tabs for Excel - installer.
    Installs for the current Windows user only; no administrator rights are needed.
    Normally started by double-clicking Install.cmd.
#>
$ErrorActionPreference = 'Stop'

$Name   = 'Workbook Tabs for Excel'
$ProgId = 'WorkbookTabs.Connect'
$Clsid  = '{CC654D52-4670-4117-97E4-ED048A962179}'
$Here   = Split-Path -Parent $MyInvocation.MyCommand.Path
$Target = Join-Path $env:LOCALAPPDATA 'WorkbookTabs'
$HKCU   = [Microsoft.Win32.Registry]::CurrentUser

function Say([string]$Text, [string]$Color = 'Gray') { Write-Host $Text -ForegroundColor $Color }

Say ''
Say "  $Name - setup" 'Cyan'
Say ''

# 1. The add-in files must sit next to this script.
$src64 = Join-Path $Here 'WorkbookTabs64.dll'
$src32 = Join-Path $Here 'WorkbookTabs32.dll'
foreach ($f in @($src64, $src32)) {
    if (-not (Test-Path $f)) { throw "Missing file: $f`nExtract the whole zip file first, then run Install.cmd from the extracted folder." }
}

# 2. Excel keeps the add-in loaded while it runs, so it has to be closed.
while (Get-Process -Name 'EXCEL' -ErrorAction SilentlyContinue) {
    Say '  Excel is running. Save your work and close all Excel windows,' 'Yellow'
    $null = Read-Host '  then press Enter to continue (Ctrl+C cancels)'
}

# 3. Another tab add-in (e.g. Office Tab) would draw a second tab bar.
$conflicts = @{}
$places = @(
    @{ Hive = 'CurrentUser';  Path = 'Software\Microsoft\Office\Excel\Addins' },
    @{ Hive = 'LocalMachine'; Path = 'Software\Microsoft\Office\Excel\Addins' },
    @{ Hive = 'LocalMachine'; Path = 'Software\Microsoft\Office\ClickToRun\REGISTRY\MACHINE\Software\Microsoft\Office\Excel\Addins' },
    @{ Hive = 'LocalMachine'; Path = 'Software\Microsoft\Office\ClickToRun\REGISTRY\MACHINE\Software\Wow6432Node\Microsoft\Office\Excel\Addins' }
)
foreach ($place in $places) {
    foreach ($view in @('Registry64', 'Registry32')) {
        try { $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey($place.Hive, $view) } catch { continue }
        $addins = $base.OpenSubKey($place.Path)
        if ($addins) {
            foreach ($sub in $addins.GetSubKeyNames()) {
                if ($sub -eq $ProgId) { continue }
                $k = $addins.OpenSubKey($sub)
                if (-not $k) { continue }
                $friendly = [string]$k.GetValue('FriendlyName')
                $text = "$sub $friendly " + [string]$k.GetValue('Description')
                $load = $k.GetValue('LoadBehavior')
                if ($text -match 'Office ?Tab|ExtendOffice|Tabs? for (Excel|Office)' -and @(1, 3, 9, 16) -contains $load) {
                    $conflicts["$($place.Hive)|$sub"] = [pscustomobject]@{ Hive = $place.Hive; Key = $sub; Name = $(if ($friendly) { $friendly } else { $sub }) }
                }
                $k.Close()
            }
            $addins.Close()
        }
        $base.Close()
    }
}
if ($conflicts.Count -gt 0) {
    Say '  Another tab add-in for Excel is installed and switched on:' 'Yellow'
    foreach ($c in $conflicts.Values) { Say "    - $($c.Name)" 'Yellow' }
    Say '  Running two tab add-ins at the same time gives you two tab bars.' 'Yellow'
    $mine = @($conflicts.Values | Where-Object { $_.Hive -eq 'CurrentUser' })
    if ($mine.Count -gt 0) {
        $answer = Read-Host '  Switch it off for your account? (It stays installed; you can switch it back on in Excel under File > Options > Add-ins > COM Add-ins.) [Y/n]'
        if ($answer -notmatch '^\s*(n|no)\s*$') {
            foreach ($c in $mine) {
                $k = $HKCU.OpenSubKey("Software\Microsoft\Office\Excel\Addins\$($c.Key)", $true)
                if ($k) { $k.SetValue('LoadBehavior', 2, [Microsoft.Win32.RegistryValueKind]::DWord); $k.Close() }
            }
            Say '  Switched off.' 'Green'
        }
    }
    if (@($conflicts.Values | Where-Object { $_.Hive -eq 'LocalMachine' }).Count -gt 0) {
        Say '  It is installed for all users, so this setup cannot switch it off. Uninstall it under' 'Yellow'
        Say '  Settings > Apps, or untick it in Excel: File > Options > Add-ins > Manage: COM Add-ins > Go.' 'Yellow'
    }
    Say ''
}

# 4. Copy the add-in to %LOCALAPPDATA%\WorkbookTabs (so the download folder can be deleted).
New-Item -ItemType Directory -Force -Path $Target | Out-Null
$dst64 = Join-Path $Target 'WorkbookTabs64.dll'
$dst32 = Join-Path $Target 'WorkbookTabs32.dll'
try {
    Copy-Item -LiteralPath $src64 -Destination $dst64 -Force
    Copy-Item -LiteralPath $src32 -Destination $dst32 -Force
} catch {
    throw "Could not copy the add-in to $Target. Close Excel completely and run the setup again.`n$($_.Exception.Message)"
}
Get-ChildItem -LiteralPath $Target -Filter '*.dll' | Unblock-File -ErrorAction SilentlyContinue

# 5. Register the COM add-in for this user. 64-bit Office reads the 64-bit registry view and
#    32-bit Office the 32-bit view, so each view points at the DLL of matching bitness.
function Register-Clsid([Microsoft.Win32.RegistryView]$View, [string]$Dll) {
    $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $View)
    try {
        $k = $base.CreateSubKey("Software\Classes\CLSID\$Clsid")
        $k.SetValue('', $Name)
        $s = $k.CreateSubKey('InprocServer32')
        $s.SetValue('', $Dll)
        $s.SetValue('ThreadingModel', 'Apartment')
        $s.Close()
        $p = $k.CreateSubKey('ProgID')
        $p.SetValue('', $ProgId)
        $p.Close()
        $k.Close()
    } finally {
        $base.Close()
    }
}
if ([Environment]::Is64BitOperatingSystem) {
    Register-Clsid ([Microsoft.Win32.RegistryView]::Registry64) $dst64
}
Register-Clsid ([Microsoft.Win32.RegistryView]::Registry32) $dst32

$k = $HKCU.CreateSubKey("Software\Classes\$ProgId")
$k.SetValue('', $Name)
$c = $k.CreateSubKey('CLSID')
$c.SetValue('', $Clsid)
$c.Close()
$k.Close()

# Tell Excel to load the add-in at every start.
$k = $HKCU.CreateSubKey("Software\Microsoft\Office\Excel\Addins\$ProgId")
$k.SetValue('FriendlyName', $Name)
$k.SetValue('Description', 'Shows every open workbook as a tab above the grid.')
$k.SetValue('LoadBehavior', 3, [Microsoft.Win32.RegistryValueKind]::DWord)
$k.Close()

# Ask Office not to switch the add-in off on its own (it loads in a few milliseconds).
foreach ($ver in @('16.0', '15.0')) {
    $excelKey = $HKCU.OpenSubKey("Software\Microsoft\Office\$ver\Excel")
    if ($excelKey) {
        $excelKey.Close()
        $k = $HKCU.CreateSubKey("Software\Microsoft\Office\$ver\Excel\Resiliency\DoNotDisableAddinList")
        $k.SetValue($ProgId, 1, [Microsoft.Win32.RegistryValueKind]::DWord)
        $k.Close()
    }
}

Say '  Installed.' 'Green'
Say ''
Say '  Start Excel: every open workbook now gets a tab above the grid.'
Say '  - Click a tab to switch, middle-click (or x) to close, drag to reorder.'
Say '  - Right-click a tab for Close Others, Save All, Copy Path, Open Folder, options...'
Say '  - Turn the tabs on/off: View tab > Workbook Tabs group.'
Say ''
Say "  Files: $Target"
Say ''
