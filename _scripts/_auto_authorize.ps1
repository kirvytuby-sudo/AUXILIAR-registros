# _auto_authorize.ps1 — Clicks "Autorizar el ecosistema git" in Chrome

Add-Type @"
using System;
using System.Runtime.InteropServices;
using System.Drawing;
public class WinHelper {
    [DllImport("user32.dll")]
    public static extern bool SetForegroundWindow(IntPtr hWnd);
    [DllImport("user32.dll")]
    public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
    [DllImport("user32.dll")]
    public static extern void mouse_event(uint dwFlags, uint dx, uint dy, uint cButtons, UIntPtr dwExtraInfo);
    [DllImport("user32.dll")]
    public static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);
    [StructLayout(LayoutKind.Sequential)]
    public struct RECT { public int Left, Top, Right, Bottom; }
}
"@

Add-Type -AssemblyName System.Windows.Forms

function Click-At($x, $y) {
    [System.Windows.Forms.Cursor]::Position = [System.Drawing.Point]::new($x, $y)
    Start-Sleep -Milliseconds 300
    [WinHelper]::mouse_event(0x02, 0, 0, 0, [UIntPtr]::Zero)
    Start-Sleep -Milliseconds 100
    [WinHelper]::mouse_event(0x04, 0, 0, 0, [UIntPtr]::Zero)
}

# List ALL Chrome windows with handles
Write-Host "=== Chrome windows ===" -ForegroundColor Yellow
$allChromes = Get-Process chrome -ErrorAction SilentlyContinue |
              Where-Object { $_.MainWindowHandle -ne 0 -and $_.MainWindowTitle -ne "" }
foreach ($c in $allChromes) {
    Write-Host "  PID=$($c.Id)  Title='$($c.MainWindowTitle)'"
}

# Target: the Chrome window that has the GitHub "Autorizar" or "Confirmar" tab
# (The MCP tab navigated to PAT settings so the active tab may say "Confirmar acceso")
$proc = $allChromes | Where-Object { $_.MainWindowTitle -like "*GitHub*" -or $_.MainWindowTitle -like "*Confirmar*" -or $_.MainWindowTitle -like "*Autorizar*" } | Select-Object -First 1
if (-not $proc) {
    # Fallback: take whichever Chrome window whose rect starts lower on screen (our windowed one, not the maximized one)
    $proc = $allChromes | Sort-Object {
        $r = New-Object WinHelper+RECT
        [WinHelper]::GetWindowRect($_.MainWindowHandle, [ref]$r) | Out-Null
        $r.Top   # prefer the one with the larger Top value (windowed, not maximized)
    } -Descending | Select-Object -First 1
}

if (-not $proc) {
    Write-Host "No suitable Chrome window found." -ForegroundColor Red
    pause; exit
}

Write-Host "Targeting: '$($proc.MainWindowTitle)' (PID $($proc.Id))" -ForegroundColor Cyan
[WinHelper]::ShowWindow($proc.MainWindowHandle, 9) | Out-Null
[WinHelper]::SetForegroundWindow($proc.MainWindowHandle) | Out-Null
Start-Sleep -Milliseconds 1000

$rect = New-Object WinHelper+RECT
[WinHelper]::GetWindowRect($proc.MainWindowHandle, [ref]$rect) | Out-Null
Write-Host "Rect: L=$($rect.Left) T=$($rect.Top) R=$($rect.Right) B=$($rect.Bottom)"

$W = $rect.Right  - $rect.Left
$H = $rect.Bottom - $rect.Top

# --- Step 1: click the "Autorizar la aplicación" tab ---
# Chrome tab bar height is ~40px from window top; tabs are at y = Top + 20
# The Autorizar tab is the 6th tab out of 7, roughly at 78% of the tab bar width
$tabX = $rect.Left + [int]($W * 0.78)
$tabY = $rect.Top  + 20
Write-Host "Clicking tab at ($tabX, $tabY)"
Click-At $tabX $tabY
Start-Sleep -Milliseconds 1800

# --- Step 2: click "Autorizar el ecosistema git" green button ---
# Chrome toolbar height ~100px; the button is at ~55% of content width, ~80% of content height
$contentH = $H - 100
$btnX = $rect.Left + [int]($W * 0.55)
$btnY = $rect.Top  + 100 + [int]($contentH * 0.80)
Write-Host "Clicking Authorize button at ($btnX, $btnY)"
Click-At $btnX $btnY
Start-Sleep -Milliseconds 2000

Write-Host "`n=== Done! Git push should complete now. ===" -ForegroundColor Green
pause
