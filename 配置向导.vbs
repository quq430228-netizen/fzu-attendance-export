Dim shell, files, folder, command, quote
Set shell = CreateObject("WScript.Shell")
Set files = CreateObject("Scripting.FileSystemObject")
folder = files.GetParentFolderName(WScript.ScriptFullName)
quote = Chr(34)
command = quote & shell.ExpandEnvironmentStrings("%SystemRoot%") & "\System32\WindowsPowerShell\v1.0\powershell.exe" & quote & " -NoProfile -ExecutionPolicy Bypass -File " & quote & files.BuildPath(folder, "配置向导.ps1") & quote
shell.Run command, 1, False
