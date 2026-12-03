' Run-Hidden.vbs
' Launches a PowerShell script from this folder with no console window at all.
'
'   wscript.exe //nologo Run-Hidden.vbs Watch-SDS.ps1
'   wscript.exe //nologo Run-Hidden.vbs sds-bot.ps1 -IncludeFailed
'
' Task Scheduler calls this instead of powershell.exe so nothing flashes on screen.
' The second argument onwards is passed straight to the script.
Option Explicit

Dim sh, fso, here, i, cmd, script

If WScript.Arguments.Count = 0 Then
    WScript.Quit 1
End If

Set sh = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
here = fso.GetParentFolderName(WScript.ScriptFullName)
script = WScript.Arguments(0)

cmd = "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File """ & here & "\" & script & """"
For i = 1 To WScript.Arguments.Count - 1
    cmd = cmd & " " & WScript.Arguments(i)
Next

' 0 = hidden window, False = do not wait for it to finish
sh.Run cmd, 0, False
