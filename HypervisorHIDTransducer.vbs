' 剪贴板 -> 虚拟机 自动打字 (单文件)
' 下面以 '> 开头的行是内嵌的 PowerShell, 不要删
Option Explicit
Dim fso, sh, src, dst, line, ps1
Set fso = CreateObject("Scripting.FileSystemObject")
Set sh = CreateObject("WScript.Shell")
ps1 = fso.GetSpecialFolder(2) & "\vm_type.ps1"
Set src = fso.OpenTextFile(WScript.ScriptFullName, 1)
Set dst = fso.CreateTextFile(ps1, True, True)
Do Until src.AtEndOfStream
    line = src.ReadLine
    If Left(line, 2) = "'>" Then dst.WriteLine Mid(line, 3)
Loop
src.Close
dst.Close
sh.Run "powershell -NoProfile -STA -ExecutionPolicy Bypass -File """ & ps1 & """", 0, False

'>$delay = 30    # 每个字符间隔(毫秒), 漏字就改成 60 或 100
'>Add-Type -AssemblyName System.Windows.Forms
'>Add-Type -Name K -Namespace W -MemberDefinition @'
'>[DllImport("user32.dll")] public static extern void keybd_event(byte vk, byte scan, uint flags, UIntPtr extra);
'>[DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern short VkKeyScan(char c);
'>[DllImport("user32.dll")] public static extern uint MapVirtualKey(uint code, uint type);
'>[DllImport("user32.dll")] public static extern short GetAsyncKeyState(int vk);
'>[DllImport("user32.dll")] public static extern short GetKeyState(int vk);
'>[DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
'>'@
'>function Msg($t) { [void](New-Object -ComObject WScript.Shell).Popup($t, 0, "自动打字", 64 + 4096) }
'>function Down($vk) { [W.K]::keybd_event($vk, [W.K]::MapVirtualKey($vk, 0), 0, [UIntPtr]::Zero) }
'>function Up($vk)   { [W.K]::keybd_event($vk, [W.K]::MapVirtualKey($vk, 0), 2, [UIntPtr]::Zero) }
'>function Pressed { ([W.K]::GetAsyncKeyState(1) -band 0x8000) -ne 0 }
'>
'>$text = [Windows.Forms.Clipboard]::GetText().Replace("`r`n", "`n")
'>if (-not $text) { Msg "剪贴板里没有文字"; exit }
'>Msg "共 $($text.Length) 个字符。`n点确定后, 用鼠标左键点一下虚拟机里要输入的位置。`n想中途停止: 切换到别的窗口。"
'>
'>while (Pressed) { Start-Sleep -Milliseconds 20 }
'>while (-not (Pressed)) { Start-Sleep -Milliseconds 20 }
'>while (Pressed) { Start-Sleep -Milliseconds 20 }
'>Start-Sleep -Milliseconds 800
'>
'>$win = [W.K]::GetForegroundWindow()
'>$caps = ([W.K]::GetKeyState(0x14) -band 1) -ne 0
'>$skip = 0
'>foreach ($c in $text.ToCharArray()) {
'>    if ([W.K]::GetForegroundWindow() -ne $win) { Msg "窗口已切换, 停止输入"; exit }
'>    $shift = $false
'>    if ($c -eq "`n") { $vk = 0x0D }
'>    elseif ($c -eq "`t") { $vk = 0x09 }
'>    elseif ([int]$c -ge 32 -and [int]$c -le 126) {
'>        $r = [W.K]::VkKeyScan($c)
'>        $vk = $r -band 0xFF
'>        $shift = ($r -band 0x100) -ne 0
'>        if ($caps -and [char]::IsLetter($c)) { $shift = -not $shift }
'>    }
'>    else { $skip++; continue }
'>    if ($shift) { Down 0x10; Start-Sleep -Milliseconds 10 }
'>    Down $vk
'>    Start-Sleep -Milliseconds 10
'>    Up $vk
'>    if ($shift) { Start-Sleep -Milliseconds 10; Up 0x10 }
'>    Start-Sleep -Milliseconds $delay
'>}
'>if ($skip) { Msg "完成, 但跳过了 $skip 个无法用键盘直接打出的字符(中文、全角符号等)" }