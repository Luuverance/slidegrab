Option Explicit
Dim shell, files, python
Set shell = CreateObject("WScript.Shell")
Set files = CreateObject("Scripting.FileSystemObject")
shell.CurrentDirectory = files.GetParentFolderName(WScript.ScriptFullName)
python = ".venv\Scripts\pythonw.exe"

If files.FileExists(python) Then
    shell.Run python & " screenshot_studio.py", 1, False
Else
    MsgBox "Run setup.cmd first.", 48, "SlideGrab"
End If
