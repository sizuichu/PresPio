param(
    [ValidateSet('Install','Uninstall')][string]$Action = 'Install',
    [ValidateSet('win-x64','win-x86')][string]$Runtime = 'win-x64',
    [string]$Directory = "$PSScriptRoot\bin\Release\net10.0-windows\$Runtime"
)
$ErrorActionPreference = 'Stop'
if (!$PSBoundParameters.ContainsKey("Directory") -and (Test-Path -LiteralPath "$PSScriptRoot\iDesk plus.comhost.dll")) {
    $Directory = $PSScriptRoot
}
$hostPath = [IO.Path]::GetFullPath((Join-Path $Directory 'iDesk plus.comhost.dll'))
$view = if ($Runtime -eq 'win-x64') { 'Registry64' } else { 'Registry32' }
$root = [Microsoft.Win32.RegistryKey]::OpenBaseKey('CurrentUser', $view)
$classes = @{
    'iDeskPlus.PowerPoint' = '{BFBF765A-8544-4468-8604-25432174A608}'
    'iDeskPlus.Pane' = '{8584B783-1824-4B5F-96AE-8EEF0981B1A2}'
}
$office = 'Software\Microsoft\Office\PowerPoint\Addins\iDeskPlus.PowerPoint'
if ($Action -eq 'Install' -and !(Test-Path -LiteralPath $hostPath)) { throw "Missing $hostPath" }
foreach ($name in $classes.Keys) {
    $id = $classes[$name]
    $cls = "Software\Classes\CLSID\$id"
    $prog = "Software\Classes\$name"
    if ($Action -eq 'Install') {
        $key = $root.CreateSubKey("$cls\InprocServer32")
        $key.SetValue('', $hostPath)
        $key.SetValue('ThreadingModel', 'Both')
        $key.Dispose()
        $root.CreateSubKey("$cls\ProgID").SetValue('', $name)
        $root.CreateSubKey("$prog\CLSID").SetValue('', $id)
        if ($name -eq 'iDeskPlus.Pane') { $root.CreateSubKey("$cls\Control").Dispose() }
    } else {
        $root.DeleteSubKeyTree($cls, $false)
        $root.DeleteSubKeyTree($prog, $false)
    }
}
if ($Action -eq 'Install') {
    $key = $root.CreateSubKey($office)
    $key.SetValue('FriendlyName','iDesk plus')
    $key.SetValue('Description','iDesk plus for PowerPoint')
    $key.SetValue('LoadBehavior',3,'DWord')
    $key.Dispose()
} else { $root.DeleteSubKeyTree($office, $false) }
$root.Dispose()

