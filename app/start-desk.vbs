' Desk shortcut: starts the local model runner (Ollama) and the desk server if they aren't running, then opens the page.
' Arguments (set by install.ps1): <port> <path to pythonw.exe>
Set sh = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
app = fso.GetParentFolderName(WScript.ScriptFullName)
port = "8765" : pyw = "pythonw.exe"
If WScript.Arguments.Count > 0 Then port = WScript.Arguments(0)
If WScript.Arguments.Count > 1 Then pyw = WScript.Arguments(1)

Function Up(url)
  On Error Resume Next
  Set x = CreateObject("MSXML2.ServerXMLHTTP.6.0")
  x.setTimeouts 1000, 1000, 1000, 1000
  x.Open "GET", url, False
  x.Send
  Up = (Err.Number = 0 And x.Status = 200)
End Function

ollama = sh.ExpandEnvironmentStrings("%LOCALAPPDATA%") & "\Programs\Ollama\ollama.exe"
If fso.FileExists(ollama) And Not Up("http://127.0.0.1:11434/api/tags") Then sh.Run """" & ollama & """ serve", 0, False

If Not Up("http://127.0.0.1:" & port & "/status") Then
  sh.CurrentDirectory = app
  sh.Run """" & pyw & """ server.py", 0, False
  For i = 1 To 20
    WScript.Sleep 500
    If Up("http://127.0.0.1:" & port & "/status") Then Exit For
  Next
End If
sh.Run "http://localhost:" & port & "/"
