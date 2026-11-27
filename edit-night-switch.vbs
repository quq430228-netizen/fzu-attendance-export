Dim shell, files, folder, command, quote
Set shell = CreateObject("WScript.Shell")
Set files = CreateObject("Scripting.FileSystemObject")
folder = files.GetParentFolderName(WScript.ScriptFullName)
quote = Chr(34)
command = quote & shell.ExpandEnvironmentStrings("%SystemRoot%") & "\System32\WindowsPowerShell\v1.0\powershell.exe" & quote & " -NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File " & quote & files.BuildPath(folder, "edit-night-switch.ps1") & quote
WScript.Quit shell.Run(command, 0, True)
