Set WshShell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
curDir = fso.GetParentFolderName(WScript.ScriptFullName)
WshShell.CurrentDirectory = curDir
pyPath = curDir & "\runtime\pythonw.exe"
appPath = curDir & "\app.py"
WshShell.Run """" & pyPath & """ """ & appPath & """", 0, False
