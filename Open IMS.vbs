Option Explicit
Dim fso, shell, launcherPath
Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")
launcherPath = fso.BuildPath(fso.GetParentFolderName(WScript.ScriptFullName), "Start IMS.cmd")
If Not fso.FileExists(launcherPath) Then
    MsgBox "Start IMS.cmd was not found. Extract the complete portable release folder first.", vbExclamation, "IMS Modern"
    WScript.Quit 1
End If
Dim commandLine
commandLine = "cmd.exe /c " & Chr(34) & launcherPath & Chr(34)
shell.Run commandLine, 0, False
