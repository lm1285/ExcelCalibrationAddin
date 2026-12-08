param([string]$OutputDirectory = 'outputs/confirmed-requirements-2026-10-24/excel-probe')
$ErrorActionPreference = 'Stop'
$workspaceDirectory = Split-Path -Parent $PSScriptRoot
Set-Location -LiteralPath $workspaceDirectory
$outputPath = [IO.Path]::GetFullPath((Join-Path $workspaceDirectory $OutputDirectory))
New-Item -ItemType Directory -Path $outputPath -Force | Out-Null
$hostBin = Join-Path $workspaceDirectory 'src/ExcelCalibrationAddin.Host/bin/Debug/net48'
$references = @('ExcelCalibrationAddin.Contracts.dll','ExcelCalibrationAddin.Core.dll','ExcelCalibrationAddin.Host.dll','Newtonsoft.Json.dll') | ForEach-Object { Join-Path $hostBin $_ }
foreach ($assembly in $references) { [Reflection.Assembly]::LoadFrom($assembly) | Out-Null }
Add-Type -Path (Join-Path $PSScriptRoot 'ExcelConfirmedRequirementsProbe.cs') -ReferencedAssemblies ($references + @('Microsoft.CSharp','System.Core'))
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class ExcelProbeWindow {
 [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);
}
'@
$existingExcelIds = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$excel = $null
$workbook = $null
$ownedExcel = $false
$messages = [System.Collections.Generic.List[string]]::new()
try {
    $excel = New-Object -ComObject Excel.Application
    [uint32]$probeProcessId = 0
    [ExcelProbeWindow]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$probeProcessId) | Out-Null
    if ($probeProcessId -eq 0 -or $existingExcelIds -contains [int]$probeProcessId) { throw 'Excel COM returned an existing user process; probe aborted without closing it.' }
    $ownedExcel = $true
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AutomationSecurity = 3
    $copyPath = Join-Path $outputPath '傅立叶_生成验证副本.xlsx'
    Copy-Item -LiteralPath (Join-Path $workspaceDirectory '问题需求及实例/傅立叶模板.xlsx') -Destination $copyPath -Force
    $workbook = $excel.Workbooks.Open($copyPath, 0, $false)
    $messages.Add("Excel version=$($excel.Version); probe process=$probeProcessId; existing processes=$($existingExcelIds -join ',')")
    $messages.Add([ExcelConfirmedRequirementsProbe]::Fourier($workbook, (Join-Path $outputPath 'audit')))
    $workbook.Save()
    $messages.Add([ExcelConfirmedRequirementsProbe]::DirectLimitAndRecovery($workbook))
    $messages.Add([ExcelConfirmedRequirementsProbe]::PrecisionAndLowerLimit($workbook))
    $messages.Add([ExcelConfirmedRequirementsProbe]::FaultInjection($workbook))
    $vstoAssembly = [Reflection.Assembly]::LoadFrom((Join-Path $workspaceDirectory 'src/ExcelCalibrationAddin.Vsto/bin/Debug/ExcelStandaloneComAddin.Vsto.dll'))
    $scopeType = $vstoAssembly.GetType('ExcelCalibrationAddin.Vsto.ExcelGenerationPerformanceScope', $true)
    $beforeScope = @($excel.ScreenUpdating, $excel.EnableEvents, $excel.DisplayAlerts, $excel.Calculation)
    $scope = $scopeType.GetConstructors()[0].Invoke(@($excel.PSObject.BaseObject, $null))
    try {
        if ($excel.ScreenUpdating -or $excel.EnableEvents -or $excel.DisplayAlerts -or [int]$excel.Calculation -ne -4135) { throw 'Excel performance state not applied' }
    } finally { $scope.Dispose() }
    $afterScope = @($excel.ScreenUpdating, $excel.EnableEvents, $excel.DisplayAlerts, $excel.Calculation)
    for ($propertyIndex=0; $propertyIndex -lt 4; $propertyIndex++) {
        if ($beforeScope[$propertyIndex] -ne $afterScope[$propertyIndex]) { throw "Excel application state not restored: index=$propertyIndex" }
    }
    $messages.Add('PASS: built VSTO performance scope restores calculation/events/alerts/screen updating')
    # Recovery fixture intentionally contains a formula error; do not save that fixture.
} catch {
    $messages.Add('FAIL: ' + $_.Exception.ToString())
    throw
} finally {
    if ($ownedExcel) {
        if ($null -ne $workbook) { $workbook.Close($false) }
        $excel.Quit()
        if ($null -ne $workbook) { [Runtime.InteropServices.Marshal]::FinalReleaseComObject($workbook) | Out-Null }
        [Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) | Out-Null
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
        $probeProcess = Get-Process -Id $probeProcessId -ErrorAction SilentlyContinue
        if ($null -ne $probeProcess -and -not $probeProcess.WaitForExit(2000)) {
            # Hidden probe instance only: its exact PID was verified before any
            # workbook was opened. Never terminate an existing user process.
            if ($existingExcelIds -notcontains [int]$probeProcessId) { Stop-Process -Id $probeProcessId -Force }
        }
    }
    $messages | Set-Content -LiteralPath (Join-Path $outputPath 'excel-probe.txt') -Encoding UTF8
    $messages | Write-Output
}
