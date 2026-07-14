Dim sDir, sPy
sDir = CreateObject("Scripting.FileSystemObject").GetParentFolderName(WScript.ScriptFullName)
sPy  = sDir & "\valegen.py"
CreateObject("WScript.Shell").Run "pythonw """ & sPy & """", 0, False
