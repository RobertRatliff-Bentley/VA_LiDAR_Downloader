param([int]$Seconds = 60, [string]$Log = "$env:TEMP\vba_watch.log", [switch]$ClickAll,
      [string[]]$Prefer = @('&End', 'End', 'OK', '&No', 'No'), [string]$NoPattern = '', [switch]$DebugErrors)
# Watches the running MicroStation for VBA compile/run-time error dialogs, logs their text and dismisses them.
Add-Type @"
using System; using System.Text; using System.Runtime.InteropServices; using System.Collections.Generic;
public class VbaWatch {
  public delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc p, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr h, EnumProc p, IntPtr l);
  [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
  public static string Text(IntPtr h){ var s=new StringBuilder(4096); GetWindowText(h,s,4096); return s.ToString(); }
  public static string Cls(IntPtr h){ var s=new StringBuilder(256); GetClassName(h,s,256); return s.ToString(); }
  public static List<IntPtr> Tops(uint pid){ var r=new List<IntPtr>(); EnumWindows((h,l)=>{ uint p; GetWindowThreadProcessId(h,out p); if(p==pid && IsWindowVisible(h)) r.Add(h); return true; }, IntPtr.Zero); return r; }
  public static List<IntPtr> Kids(IntPtr h){ var r=new List<IntPtr>(); EnumChildWindows(h,(c,l)=>{ r.Add(c); return true; }, IntPtr.Zero); return r; }
}
"@
$ms = Get-Process microstation -ErrorAction SilentlyContinue | Select-Object -First 1
if (-not $ms) { "no microstation" | Out-File $Log; exit }
$until = (Get-Date).AddSeconds($Seconds)
$seen = @{}
while ((Get-Date) -lt $until) {
    foreach ($h in [VbaWatch]::Tops([uint32]$ms.Id)) {
        if ([VbaWatch]::Cls($h) -ne '#32770') { continue }
        $title = [VbaWatch]::Text($h)
        $kids = [VbaWatch]::Kids($h)
        $texts = @(); $buttons = @{}
        foreach ($k in $kids) {
            $c = [VbaWatch]::Cls($k); $t = [VbaWatch]::Text($k)
            if ($c -eq 'Button') { $buttons[$t] = $k } elseif ($t) { $texts += $t }
        }
        $key = "$h|$title|$($texts -join ' / ')"
        $isVba = $title -eq 'Microsoft Visual Basic for Applications' -or $title -eq 'Microsoft Visual Basic'
        if (-not $seen.ContainsKey($key)) {
            $seen[$key] = 1
            "[{0:HH:mm:ss}] DIALOG '{1}': {2} | buttons: {3}" -f (Get-Date), $title, ($texts -join ' / '), ($buttons.Keys -join ',') | Add-Content $Log
        }
        if ($isVba -or $ClickAll) {
            $order = $Prefer
            if ($isVba) { $order = if ($DebugErrors) { @('&Debug', '&End', 'End', 'OK') } else { @('&End', 'End', 'OK') } }
            elseif ($NoPattern -and (($texts -join ' ') -match $NoPattern)) { $order = '&No', 'No' }
            foreach ($name in $order) {
                if ($buttons.ContainsKey($name)) { [void][VbaWatch]::PostMessage($buttons[$name], 0x00F5, [IntPtr]::Zero, [IntPtr]::Zero); break }
            }
        }
    }
    Start-Sleep -Milliseconds 300
}
