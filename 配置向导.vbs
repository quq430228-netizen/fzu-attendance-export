Dim shell, files, folder, command, quote, scriptName
Set shell = CreateObject("WScript.Shell")
Set files = CreateObject("Scripting.FileSystemObject")
folder = files.GetParentFolderName(WScript.ScriptFullName)
scriptName = files.GetBaseName(WScript.ScriptFullName)
quote = Chr(34)
command = quote & shell.ExpandEnvironmentStrings("%SystemRoot%") & "\System32\WindowsPowerShell\v1.0\powershell.exe" & quote & " -NoProfile -ExecutionPolicy Bypass -File " & quote & files.BuildPath(folder, scriptName & ".ps1") & quote
shell.Run command, 1, False
