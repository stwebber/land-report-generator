Set ws = CreateObject("WScript.Shell")
currentDir = CreateObject("Scripting.FileSystemObject").GetParentFolderName(WScript.ScriptFullName)
ws.CurrentDirectory = currentDir
pythonwPath = "C:\Users\jim66\AppData\Local\Programs\Python\Python311\pythonw.exe"
ws.Run """" & pythonwPath & """ app.py", 0, False
