Set fso = CreateObject("Scripting.FileSystemObject")
Set WshShell = CreateObject("WScript.Shell")

scriptDir = fso.GetParentFolderName(WScript.ScriptFullName)
mainScript = fso.BuildPath(scriptDir, "main.pyw")

pythonwExe = "pythonw.exe"
venvPythonw = fso.BuildPath(scriptDir, ".venv\Scripts\pythonw.exe")
If fso.FileExists(venvPythonw) Then
    pythonwExe = venvPythonw
End If

WshShell.CurrentDirectory = scriptDir
WshShell.Run """" & pythonwExe & """ """ & mainScript & """", 0, False
