param()
$target = $env:OFFICE_TARGET
if (-not $target) { exit 1 }
$dir = (Split-Path -Parent $target).TrimEnd('\')

Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class WinRaise {
  [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
  [DllImport("user32.dll")] public static extern bool BringWindowToTop(IntPtr hWnd);
  [DllImport("user32.dll")] public static extern bool IsIconic(IntPtr hWnd);
  [DllImport("user32.dll")] public static extern bool IsZoomed(IntPtr hWnd);

  public static void PopToFront(IntPtr hWnd) {
    bool wasMax = IsZoomed(hWnd);
    if (!IsIconic(hWnd)) {
      ShowWindow(hWnd, 6); // SW_MINIMIZE
    }
    ShowWindow(hWnd, wasMax ? 3 : 9); // SW_SHOWMAXIMIZED or SW_RESTORE
    BringWindowToTop(hWnd);
    SetForegroundWindow(hWnd);
  }
}
"@

$wsh = New-Object -ComObject WScript.Shell
$shell = New-Object -ComObject Shell.Application
for ($i = 0; $i -lt 25; $i++) {
  Start-Sleep -Milliseconds 120
  $win = $shell.Windows() | Where-Object {
    try {
      $p = $_.Document.Folder.Self.Path
      $p -and ($p.TrimEnd('\') -ieq $dir)
    } catch { $false }
  } | Select-Object -Last 1
  if ($win) {
    $hwnd = [IntPtr]$win.HWND
    [WinRaise]::PopToFront($hwnd)
    try { [void]$wsh.AppActivate($win.LocationName) } catch {}
    break
  }
}
