' Runs the indexer (node app\mirror.mjs) without flashing a window. Used by the scheduled task from install.ps1.
Set sh = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
base = fso.GetParentFolderName(fso.GetParentFolderName(WScript.ScriptFullName))
sh.CurrentDirectory = base
If Not fso.FolderExists(base & "\data\cache") Then fso.CreateFolder(base & "\data") : fso.CreateFolder(base & "\data\cache")
sh.Run "cmd /c node app\mirror.mjs >> data\cache\index-log.txt 2>&1", 0, True
