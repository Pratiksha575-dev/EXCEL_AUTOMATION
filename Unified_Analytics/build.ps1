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
    # A compile error opens a modal box: a helper job reads it and closes it, then the
    # selected line in the editor says where the problem is.
    Add-Type -Name Win -Namespace UAB -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);'
    $xlPid = [uint32]0
    [void][UAB.Win]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
    $watch = Start-Job -ArgumentList $xlPid -ScriptBlock {
        param($id)
        Add-Type @"
using System; using System.Text; using System.Collections.Generic; using System.Runtime.InteropServices;
public static class Dlg {
 delegate bool P(IntPtr h, IntPtr l);
 [DllImport("user32.dll")] static extern bool EnumWindows(P p, IntPtr l);
 [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr h, P p, IntPtr l);
 [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
 [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
 [DllImport("user32.dll")] static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
 [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
 [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
 public static string CloseDialog(uint target){ var r=new List<string>();
  EnumWindows((h,l)=>{ uint pid; GetWindowThreadProcessId(h,out pid); var c=new StringBuilder(100); GetClassName(h,c,100);
   if(pid==target && IsWindowVisible(h) && c.ToString()=="#32770"){
    EnumChildWindows(h,(k,m)=>{ var s=new StringBuilder(600); GetWindowText(k,s,600); if(s.Length>0) r.Add(s.ToString()); return true;},IntPtr.Zero);
    PostMessage(h,0x0010,IntPtr.Zero,IntPtr.Zero); } return true;},IntPtr.Zero);
  return string.Join(" ", r.ToArray()); }
}
"@
        $end = (Get-Date).AddSeconds(240)
        while ((Get-Date) -lt $end) {
            Start-Sleep 2
            if (-not (Get-Process -Id $id -ErrorAction SilentlyContinue)) { return }
            $d = [Dlg]::CloseDialog($id)
            if ($d) { $d }
        }
    }
    $btn = $xl.VBE.CommandBars.FindControl(1, 578)
    if ($btn.Enabled) { $btn.Execute() }
    $failed = $btn.Enabled
    if ($failed) { Start-Sleep 4 }
    $msg = (Receive-Job $watch) -join " "
    Stop-Job $watch; Remove-Job $watch -Force
    if ($failed) {
        $pane = $xl.VBE.ActiveCodePane
        $l1 = 0; $c1 = 0; $l2 = 0; $c2 = 0
        $pane.GetSelection([ref]$l1, [ref]$c1, [ref]$l2, [ref]$c2)
        $mod = $pane.CodeModule
        throw "The VBA project did not compile. $msg  [$($mod.Name) line $l1 : $($mod.Lines($l1, 1).Trim())]"
    }
    Write-Host "Compiled VBA"

    if (Test-Path $Out) { Remove-Item $Out -Force }
    $wb.SaveAs($Out, 52)
    Write-Host "Saved $Out"
    $wb.Close($false)
}
finally {
    $xl.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    Remove-Variable xl, wb, c, proj, comp, btn, pane, mod, watch -ErrorAction SilentlyContinue
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
