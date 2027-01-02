' Finance Database System - 1-click launcher (hidden server + open browser)
' Double-click: the localhost server starts with NO window, then your
' default browser opens http://localhost:8000/
' No administrator password is ever needed: on a brand-new PC without
' Python 3, this hands over to AdibaFinance.bat, which downloads a
' portable Python into the .python-embed folder next to this script
' (no installer, no winget, nothing installed system-wide), then starts
' the site. Any older server on port 8000 is stopped first, so the
' latest code always runs (a stale hidden server would keep old data).
Option Explicit
Dim sh, fso, docsDir, launched, portablePyW, portablePy
Set sh = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
docsDir = fso.GetParentFolderName(WScript.ScriptFullName)
sh.CurrentDirectory = docsDir
launched = False

' Restart fresh: kill any older server still holding port 8000, or the
' new process exits on "address in use" and the OLD code keeps serving.
On Error Resume Next
sh.Run "cmd /c for /f ""tokens=5"" %a in ('netstat -ano ^| findstr :8000 ^| findstr LISTENING') do taskkill /PID %a /F >nul 2>&1", 0, True
On Error Goto 0
WScript.Sleep 800

' Start hidden, trying in order: pyw (py launcher), pythonw (Python on
' PATH), then the portable Python in .python-embed (downloaded earlier
' by AdibaFinance.bat on a PC that had no Python - no admin needed).
On Error Resume Next
sh.Run "pyw -3 server.py", 0, False
If Err.Number = 0 Then launched = True
If Not launched Then
    Err.Clear
    sh.Run "pythonw server.py", 0, False
    If Err.Number = 0 Then launched = True
End If
If Not launched Then
    Err.Clear
    portablePyW = docsDir & "\.python-embed\pythonw.exe"
    portablePy = docsDir & "\.python-embed\python.exe"
    If fso.FileExists(portablePyW) Then
        sh.Run """" & portablePyW & """ server.py", 0, False
        If Err.Number = 0 Then launched = True
    ElseIf fso.FileExists(portablePy) Then
        sh.Run """" & portablePy & """ server.py", 0, False
        If Err.Number = 0 Then launched = True
    End If
End If
On Error Goto 0

If launched Then
    ' Give the server a moment to start, then open the browser
    WScript.Sleep 1200
    sh.Run "http://localhost:8000/"
Else
    ' No Python found anywhere: run the bootstrap (visible window shows
    ' the one-time portable download; still no admin prompt).
    sh.Run "cmd /c AdibaFinance.bat", 1, False
End If
