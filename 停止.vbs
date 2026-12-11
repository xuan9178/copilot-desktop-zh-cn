Option Explicit
Dim fso, sh, base, pidFile, pid
Set fso = CreateObject("Scripting.FileSystemObject")
Set sh = CreateObject("WScript.Shell")
base = fso.GetParentFolderName(WScript.ScriptFullName)
pidFile = base & "\injector.pid"

' 1. Mark paused so the watcher will not restart it
fso.CreateTextFile(base & "\paused.flag", True).Close

' 2. Switch the current page back to English
sh.Run "cmd /c node src\cli.js restore", 0, True

' 3. Stop the injector process
If fso.FileExists(pidFile) Then
  pid = Trim(fso.OpenTextFile(pidFile, 1).ReadAll)
  If pid <> "" Then sh.Run "taskkill /PID " & pid & " /F", 0, False
  fso.DeleteFile pidFile, True
End If

MsgBox "Stopped. Refresh Copilot to switch back to English.", 64, "GitHub Copilot ZH"
