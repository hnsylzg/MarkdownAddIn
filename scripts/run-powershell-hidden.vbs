' Runs a PowerShell script without showing a console window.
' Usage: wscript.exe //B //Nologo run-powershell-hidden.vbs <script.ps1> [args...]
If WScript.Arguments.Count = 0 Then WScript.Quit 1
command = "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File """ & WScript.Arguments(0) & """"
For i = 1 To WScript.Arguments.Count - 1
  command = command & " " & WScript.Arguments(i)
Next
Set shell = CreateObject("WScript.Shell")
shell.Run command, 0, True
