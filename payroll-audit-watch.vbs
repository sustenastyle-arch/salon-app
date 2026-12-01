' Run by Task Scheduler every 10 minutes. Starts payroll-audit.bat --when-locked with no console
' window: it does nothing until the 15th / month-end day is locked, then runs the audit once.
Set sh = CreateObject("WScript.Shell")
dir = CreateObject("Scripting.FileSystemObject").GetParentFolderName(WScript.ScriptFullName)
sh.CurrentDirectory = dir
sh.Run "cmd.exe /c """ & dir & "\payroll-audit.bat"" --when-locked", 0, False
