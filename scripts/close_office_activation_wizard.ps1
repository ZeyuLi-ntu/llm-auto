param(
    [Parameter(Mandatory=$true)][string]$StopPath,
    [Parameter(Mandatory=$true)][string]$ReadyPath,
    [Parameter(Mandatory=$true)][string]$LogPath
)
$ErrorActionPreference='Stop'
Add-Type @'
using System;
using System.Text;
using System.Runtime.InteropServices;
public static class OfficeActivationWindow {
    [DllImport("user32.dll", CharSet=CharSet.Unicode)]
    public static extern IntPtr FindWindow(string className, string windowName);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)]
    public static extern IntPtr FindWindowEx(IntPtr parent, IntPtr childAfter, string className, string windowName);
    [DllImport("user32.dll")]
    public static extern bool PostMessage(IntPtr window, uint message, IntPtr wParam, IntPtr lParam);
    public static bool CloseIfPresent() {
        IntPtr dialog=FindWindow(null, "Microsoft Office Activation Wizard");
        if (dialog==IntPtr.Zero) return false;
        IntPtr button=FindWindowEx(dialog, IntPtr.Zero, "Button", "Close");
        if (button!=IntPtr.Zero) PostMessage(button, 0x00F5, IntPtr.Zero, IntPtr.Zero); // BM_CLICK
        PostMessage(dialog, 0x0010, IntPtr.Zero, IntPtr.Zero); // WM_CLOSE fallback
        return true;
    }
}
'@
Set-Content -LiteralPath $ReadyPath -Value 'ready' -Encoding ASCII
$deadline=(Get-Date).AddHours(2)
$lastClick=[datetime]::MinValue
while(-not (Test-Path -LiteralPath $StopPath) -and (Get-Date) -lt $deadline){
    if((Get-Date)-$lastClick -ge [timespan]::FromSeconds(2)){
        if([OfficeActivationWindow]::CloseIfPresent()){
            Add-Content -LiteralPath $LogPath -Value ((Get-Date -Format o)+' Office Activation Wizard: Close') -Encoding UTF8
            $lastClick=Get-Date
        }
    }
    Start-Sleep -Milliseconds 500
}
