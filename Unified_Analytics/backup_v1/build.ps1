# Builds Unified_Analytics.xlsm from the VBA sources in .\src
# Requires: Excel + "Trust access to the VBA project object model" enabled.
param(
    [string]$Out = (Join-Path $PSScriptRoot "..\Unified_Analytics.xlsm")
)
$ErrorActionPreference = "Stop"
$Out = [System.IO.Path]::GetFullPath($Out)
$src = Join-Path $PSScriptRoot "src"

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Add()
    while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets($wb.Worksheets.Count).Delete() }
    $wb.Worksheets(1).Name = "Home"
    $c = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets($wb.Worksheets.Count)); $c.Name = "Config"
    $c.Range("A1:B1").Value2 = [object[]]@("Key", "Value")

    $proj = $wb.VBProject
    # standard modules and classes
    foreach ($f in (Get-ChildItem $src -Include *.bas, *.cls -Recurse | Sort-Object Name)) {
        $name = [System.IO.Path]::GetFileNameWithoutExtension($f.Name)
        $isClass = ($f.Extension -eq ".cls")
        $comp = $proj.VBComponents.Add($(if ($isClass) { 2 } else { 1 }))
        $comp.Name = $name
        $lines = Get-Content $f.FullName -Encoding UTF8 | Where-Object { $_ -notmatch '^Attribute VB_' }
        $comp.CodeModule.AddFromString(($lines -join "`r`n"))
        Write-Host "  + $name"
    }
    # forms (optional script)
    $formsScript = Join-Path $PSScriptRoot "forms.ps1"
    if (Test-Path $formsScript) { . $formsScript; Add-AppForms $wb }

    # run one-time workbook setup (Home sheet etc.)
    try { $xl.Run("modMain.SetupWorkbook") } catch { Write-Host "SetupWorkbook skipped: $($_.Exception.Message)" }

    # Compile all VBA before saving. Do not remove: when Excel compiles on demand it can
    # close itself part-way through a run on text-heavy files.
    # (A compile error opens a hidden dialog here; run the VBE's Compile by hand to see it.)
    $btn = $xl.VBE.CommandBars.FindControl(1, 578)
    if ($btn.Enabled) { $btn.Execute() }
    if ($btn.Enabled) { throw "The VBA project did not compile." }
    Write-Host "Compiled VBA"

    if (Test-Path $Out) { Remove-Item $Out -Force }
    $wb.SaveAs($Out, 52)
    Write-Host "Saved $Out"
    $wb.Close($false)
}
finally {
    $xl.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    Remove-Variable xl, wb, c, proj, comp, btn -ErrorAction SilentlyContinue
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
