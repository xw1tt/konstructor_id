' Konstruktor ID: starts the server without a window. Log: %LOCALAPPDATA%\KonstruktorID\server.log
Option Explicit
Dim fso, sh, dir, dataDir, cmd
Set fso = CreateObject("Scripting.FileSystemObject")
Set sh = CreateObject("WScript.Shell")
dir = fso.GetParentFolderName(WScript.ScriptFullName)
dataDir = sh.ExpandEnvironmentStrings("%LOCALAPPDATA%") & "\KonstruktorID"
If Not fso.FolderExists(dataDir) Then fso.CreateFolder dataDir
' 0.52.14: the previous start log is kept as server.prev.log (it used to be overwritten on every start).
On Error Resume Next
If fso.FileExists(dataDir & "\server.log") Then fso.CopyFile dataDir & "\server.log", dataDir & "\server.prev.log", True
On Error GoTo 0
sh.Environment("PROCESS")("IDK_ADDIN_DIR") = dir & "\addin"
sh.CurrentDirectory = dir
cmd = "cmd /c """"" & dir & "\node\node.exe"" """ & dir & "\app\server.mjs"" > """ & dataDir & "\server.log"" 2>&1"""
sh.Run cmd, 0, False
