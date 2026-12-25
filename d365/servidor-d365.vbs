' Arranca servidor-d365.js sin ventana de consola (lo llama la tarea «Servidor D365 local» al iniciar sesión).
Set sh = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
carpeta = fso.GetParentFolderName(WScript.ScriptFullName)
nodeExe = sh.ExpandEnvironmentStrings("%USERPROFILE%") & "\herramientas\node-v26.13.0-win-x64\node.exe"
If Not fso.FileExists(nodeExe) Then nodeExe = "node"
sh.CurrentDirectory = carpeta
sh.Run """" & nodeExe & """ """ & carpeta & "\servidor-d365.js""", 0, False
