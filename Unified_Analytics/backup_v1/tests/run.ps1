# Opens the built workbook headless and runs macros.  Usage:
#   .\run.ps1 -Calls @("modMain.CmdImport|C:\path\file.csv") [-Keep]
# Each call = "Macro|arg1|arg2". Prints elapsed time per call and any error.
param(
    [string]$Book = (Join-Path $PSScriptRoot "..\..\Unified_Analytics.xlsm"),
    [string[]]$Calls,
    [string]$SaveAs = "",
    [int]$TimeoutSec = 300
)
$Book = [System.IO.Path]::GetFullPath($Book)
# Watchdog: a VBA compile error opens a hidden modal dialog and would hang forever.
# It can only end the Excel instance started here, never one the user has open.
Add-Type -Name Win -Namespace UA -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);'
$xl = New-Object -ComObject Excel.Application
$xlPid = [uint32]0
[void][UA.Win]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
Write-Host "test Excel pid $xlPid"
$xlProc = Get-Process -Id $xlPid; $null = $xlProc.Handle     # keeps the exit code readable
# Also reports the text of any VBA / Excel error window, then ends that instance at once.
$watch = Start-Job -ScriptBlock {
    param($sec, $id)
    Add-Type @"
using System; using System.Text; using System.Collections.Generic; using System.Runtime.InteropServices;
public static class WinList {
 delegate bool P(IntPtr h, IntPtr l);
 [DllImport("user32.dll")] static extern bool EnumWindows(P p, IntPtr l);
 [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr h, P p, IntPtr l);
 [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
 [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
 [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
 [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
 public static string Dialog(uint target){ var r=new List<string>();
  EnumWindows((h,l)=>{ uint pid; GetWindowThreadProcessId(h,out pid); var c=new StringBuilder(100); GetClassName(h,c,100);
   if(pid==target && IsWindowVisible(h) && c.ToString()=="#32770"){ var t=new StringBuilder(300); GetWindowText(h,t,300); r.Add(t.ToString());
    EnumChildWindows(h,(k,m)=>{ var s=new StringBuilder(600); GetWindowText(k,s,600); if(s.Length>0) r.Add(s.ToString()); return true;},IntPtr.Zero);} return true;},IntPtr.Zero);
  return string.Join(" | ", r.ToArray()); }
}
"@
    $end = (Get-Date).AddSeconds($sec); $seen = 0
    while ((Get-Date) -lt $end) {
        Start-Sleep 3
        if (-not (Get-Process -Id $id -ErrorAction SilentlyContinue)) { return }
        $d = [WinList]::Dialog($id)
        if ($d) { $seen++ } else { $seen = 0 }
        if ($seen -ge 2) { "ERROR WINDOW: $d"; break }
    }
    if ($seen -lt 2) { "TIMEOUT after $sec s" }
    Stop-Process -Id $id -Force -ErrorAction SilentlyContinue
} -ArgumentList $TimeoutSec, $xlPid
$xl.Visible = $false
$xl.DisplayAlerts = $false
$xl.AutomationSecurity = 1
try {
    $wb = $xl.Workbooks.Open($Book)
    $xl.Run("modMain.CmdSilent", $true)
    foreach ($call in $Calls) {
        $parts = $call.Split("|")
        $sw = [Diagnostics.Stopwatch]::StartNew()
        try {
            switch ($parts.Count) {
                1 { [void]$xl.Run($parts[0]) }
                2 { [void]$xl.Run($parts[0], $parts[1]) }
                3 { [void]$xl.Run($parts[0], $parts[1], $parts[2]) }
                4 { [void]$xl.Run($parts[0], $parts[1], $parts[2], $parts[3]) }
            }
            Write-Host ("OK   {0}  ({1:n1}s)" -f $call, $sw.Elapsed.TotalSeconds)
        } catch {
            Write-Host ("FAIL {0}: {1}" -f $call, $_.Exception.Message)
        }
    }
    Write-Host ("STEP macros done " + (Get-Date -Format "HH:mm:ss"))
    # dump the Log sheet tail
    try {
        $log = $wb.Worksheets("Log"); $last = $log.Cells($log.Rows.Count, 1).End(-4162).Row
        $from = [Math]::Max(2, $last - 12)
        for ($r = $from; $r -le $last; $r++) { Write-Host ("  LOG " + $log.Cells($r, 2).Value2) }
    } catch {}
    Write-Host ("STEP log read " + (Get-Date -Format "HH:mm:ss"))
    # The app turns Excel's prompts back on when it finishes, so silence them again here:
    # otherwise saving over an existing file waits on a hidden "replace it?" question.
    if ($SaveAs -ne "") { $xl.DisplayAlerts = $false; $wb.SaveAs([System.IO.Path]::GetFullPath($SaveAs), 52) }
    Write-Host ("STEP saved " + (Get-Date -Format "HH:mm:ss"))
    $wb.Close($false)
    Write-Host ("STEP closed " + (Get-Date -Format "HH:mm:ss"))
}
finally {
    if ($xlProc.HasExited) { Write-Host ("ERROR Excel exit code 0x{0:X8}" -f $xlProc.ExitCode) }
    Receive-Job $watch -ErrorAction SilentlyContinue | ForEach-Object { Write-Host $_ }
    Stop-Job $watch -ErrorAction SilentlyContinue; Remove-Job $watch -Force -ErrorAction SilentlyContinue
    try { $xl.Quit(); [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) } catch { Write-Host "Excel was terminated (timeout or compile-error dialog?)" }
    Remove-Variable xl, wb, log -ErrorAction SilentlyContinue; [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    Start-Sleep 3; Get-Process -Id $xlPid -ErrorAction SilentlyContinue | Where-Object ProcessName -eq 'EXCEL' | Stop-Process -Force   # only the instance started here
}
