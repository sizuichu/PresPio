$ErrorActionPreference = 'Stop'
if (Get-Process POWERPNT -ErrorAction SilentlyContinue) { throw 'Close PowerPoint before testing' }
foreach ($path in 'Software\Microsoft\Office\PowerPoint\Addins\iDeskPlus.PowerPoint','Software\Classes\iDeskPlus.PowerPoint','Software\Classes\iDeskPlus.Pane','Software\Classes\CLSID\{BFBF765A-8544-4468-8604-25432174A608}','Software\Classes\CLSID\{8584B783-1824-4B5F-96AE-8EEF0981B1A2}') {
    if (Test-Path "HKCU:\$path") { throw "Already installed $path" }
}
try {
    & "$PSScriptRoot\..\Register.ps1" -Directory "$PSScriptRoot\..\bin\Debug\net10.0-windows\win-x64"
    Get-ItemProperty HKCU:\Software\Microsoft\Office\PowerPoint\Addins\iDeskPlus.PowerPoint | Select-Object FriendlyName,LoadBehavior | Out-String
    $probe = New-Object -ComObject iDeskPlus.PowerPoint
    'COM activation OK'
    $env:IDESK_TEST_PANE = "1"
    $process = Start-Process -FilePath "$env:ProgramFiles\Microsoft Office\root\Office16\POWERPNT.EXE" -ArgumentList "/N" -WindowStyle Hidden -PassThru
    Start-Sleep -Seconds 5
    $app = [Runtime.InteropServices.Marshal]::GetActiveObject("PowerPoint.Application")
    "PowerPoint $($app.Version) $($app.Caption) AddIns $($app.COMAddIns.Count)"
    $doc = if ($app.Presentations.Count -eq 0) { $app.Presentations.Add() } else { $app.ActivePresentation }
    $app.COMAddIns.Update()
    foreach ($entry in $app.COMAddIns) { "$($entry.ProgId) $($entry.Connect)" }
    $addin = $app.COMAddIns.Item("iDeskPlus.PowerPoint")
    "Connected = $($addin.Connect)"
    if (!$addin.Connect) { $addin.Connect = $true }
    Add-Type -AssemblyName UIAutomationClient
    Start-Sleep -Seconds 2
    $app.Visible = -1
    $app.ActiveWindow.Activate()
    $app.WindowState = 3
    $process.Refresh()
    $root = [System.Windows.Automation.AutomationElement]::RootElement.FindFirst([System.Windows.Automation.TreeScope]::Children, (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ProcessIdProperty,$process.Id)))
    $root.Current.ClassName
    $condition = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::NameProperty,'iDesk plus')
    $tab = $root.FindFirst([System.Windows.Automation.TreeScope]::Descendants,$condition)
    if (!$tab) { $root.FindAll([System.Windows.Automation.TreeScope]::Descendants,[System.Windows.Automation.Condition]::TrueCondition) | ForEach-Object { if ($_.Current.ControlType.ProgrammaticName -eq "ControlType.TabItem") { $_.Current.Name } }; throw 'Ribbon tab not found' }
    $tab.Current.ControlType.ProgrammaticName
    $tab.GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern).Select()
    Start-Sleep -Milliseconds 800
    $root.FindAll([System.Windows.Automation.TreeScope]::Descendants,[System.Windows.Automation.Condition]::TrueCondition) | ForEach-Object { if ($_.Current.ControlType.ProgrammaticName -eq 'ControlType.Group') { $_.Current.Name } }
    function Find-OfficeControl([string]$name) {
        $filter = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::NameProperty,$name)
        $root.FindFirst([System.Windows.Automation.TreeScope]::Descendants,$filter)
    }
    Start-Sleep -Seconds 1
    foreach ($menu in '位置工具','尺寸增强','智能裁剪','增强粘贴','格式同步') {
        if (!(Find-OfficeControl $menu)) { throw "找不到菜单 $menu" }
        "$menu OK"
    }
    if (!(Find-OfficeControl '颜色助手')) {
        Get-Content "$env:TEMP\idesk-pane-test.log" -Encoding UTF8 -ErrorAction SilentlyContinue
        throw 'Color pane not found'
    }
    'Color pane OK'

} finally {
    $env:IDESK_TEST_PANE = $null
    if ($doc -and $doc.Path -eq "" -and $doc.Saved) { $doc.Close() }
    if ($app -and $app.Presentations.Count -eq 0) { $app.Quit() }
    & "$PSScriptRoot\..\Register.ps1" Uninstall
}
