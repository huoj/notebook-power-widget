' Launch the power widget with no console window.
' Run this file with wscript.exe. Paths resolve from this file's own folder,
' so the whole directory can be moved or cloned anywhere.
Set fso = CreateObject("Scripting.FileSystemObject")
dir = fso.GetParentFolderName(WScript.ScriptFullName)
Set sh = CreateObject("WScript.Shell")
sh.Run "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File """ & dir & "\PowerWidget.ps1""", 0, False