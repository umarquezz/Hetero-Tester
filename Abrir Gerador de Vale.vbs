Dim sDir, sPy
sDir = CreateObject("Scripting.FileSystemObject").GetParentFolderName(WScript.ScriptFullName)
sPy  = sDir & "\gerador_vale.py"
CreateObject("WScript.Shell").Run "pythonw """ & sPy & """", 0, False
