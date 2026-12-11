Option Explicit
Dim fso, sh, base
Set fso = CreateObject("Scripting.FileSystemObject")
Set sh = CreateObject("WScript.Shell")
base = fso.GetParentFolderName(WScript.ScriptFullName)
sh.CurrentDirectory = base

If fso.FileExists(base & "\paused.flag") Then fso.DeleteFile base & "\paused.flag", True
sh.Run "cmd /c node src\cli.js start", 0, False
MsgBox "Started. Copilot will switch to Chinese in a few seconds.", 64, "GitHub Copilot ZH"
