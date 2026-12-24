' OZON workbench silent launcher
' Double-click: start service (hidden, reuse if running) -> open page in Chrome
Set fso = CreateObject("Scripting.FileSystemObject")
Set sh = CreateObject("WScript.Shell")
dir = fso.GetParentFolderName(WScript.ScriptFullName)
sh.CurrentDirectory = dir

Set http = CreateObject("MSXML2.XMLHTTP")
running = False
On Error Resume Next
http.open "GET", "http://127.0.0.1:8765/api/version", False
http.send
If Err.Number = 0 And http.status = 200 Then running = True
On Error GoTo 0

If Not running Then
    sh.Run "pythonw """ & dir & "\server.py""", 0, False
    For i = 1 To 40
        WScript.Sleep 500
        Err.Clear
        On Error Resume Next
        http.open "GET", "http://127.0.0.1:8765/api/version", False
        http.send
        If Err.Number = 0 And http.status = 200 Then
            On Error GoTo 0
            Exit For
        End If
        On Error GoTo 0
    Next
End If

' server.py --open : waits until ready then opens Chrome (verified)
sh.Run "pythonw """ & dir & "\server.py"" --open", 0, False