Option Explicit

Dim shell, fso, scriptDir, batPath, url, isReady, attempts
Set shell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")

scriptDir = fso.GetParentFolderName(WScript.ScriptFullName)
batPath = fso.BuildPath(scriptDir, "start-server.bat")
url = "http://localhost:3000"

Function IsServerUp(targetUrl)
  On Error Resume Next
  Dim http
  Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
  http.SetTimeouts 400, 400, 400, 800
  http.Open "GET", targetUrl & "/login", False
  http.Send
  If Err.Number = 0 And http.Status >= 200 And http.Status < 500 Then
    IsServerUp = True
  Else
    IsServerUp = False
  End If
  Err.Clear
  On Error GoTo 0
End Function

Function FindAppBrowser()
  Dim candidates(5), pf86, pf, localApp, i
  pf86 = shell.ExpandEnvironmentStrings("%ProgramFiles(x86)%")
  pf = shell.ExpandEnvironmentStrings("%ProgramFiles%")
  localApp = shell.ExpandEnvironmentStrings("%LOCALAPPDATA%")

  candidates(0) = pf86 & "\Microsoft\Edge\Application\msedge.exe"
  candidates(1) = pf & "\Microsoft\Edge\Application\msedge.exe"
  candidates(2) = pf & "\Google\Chrome\Application\chrome.exe"
  candidates(3) = pf86 & "\Google\Chrome\Application\chrome.exe"
  candidates(4) = localApp & "\Google\Chrome\Application\chrome.exe"
  candidates(5) = localApp & "\Microsoft\Edge\Application\msedge.exe"

  For i = 0 To UBound(candidates)
    If fso.FileExists(candidates(i)) Then
      FindAppBrowser = candidates(i)
      Exit Function
    End If
  Next
  FindAppBrowser = ""
End Function

isReady = IsServerUp(url)

If Not isReady Then
  If fso.FileExists(batPath) Then
    shell.Run "cmd.exe /c """ & batPath & """", 0, False
  End If

  For attempts = 1 To 50
    WScript.Sleep 500
    If IsServerUp(url) Then
      isReady = True
      Exit For
    End If
  Next
End If

Dim browserExe
browserExe = FindAppBrowser()

If browserExe <> "" Then
  shell.Run """" & browserExe & """ --app=" & url & " --window-size=1440,920", 1, False
Else
  shell.Run url, 1, False
End If
