' Lanza abrir-d365.js sin ventana de consola. Windows lo llama con el enlace d365://... como argumento (ver registrar-enlace.ps1).
Set sh = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
carpeta = fso.GetParentFolderName(WScript.ScriptFullName)
nodeExe = sh.ExpandEnvironmentStrings("%USERPROFILE%") & "\herramientas\node-v26.13.0-win-x64\node.exe"
If Not fso.FileExists(nodeExe) Then nodeExe = "node"
sh.CurrentDirectory = carpeta
sh.Run """" & nodeExe & """ """ & carpeta & "\abrir-d365.js"" """ & WScript.Arguments(0) & """", 0, False
