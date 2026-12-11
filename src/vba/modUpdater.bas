Attribute VB_Name = "modUpdater"
Option Explicit

' ==============================================================================
'  ERZYSH GITHUB RELEASES AUTO-UPDATER
'  Connects to https://github.com/Rilaptra/msword-addins.git
'  Checks latest tag, compares semver, and updates the .dotm template automatically.
'  Secured: Exclusive to Owner (Rilaptra) or Pro License.
' ==============================================================================

Private Const GITHUB_API_URL As String = "https://api.github.com/repos/Rilaptra/msword-addins/releases/latest"
Private Const UPDATE_TTL_SECONDS As Long = 86400

Private m_WinHttp As Object

Private Function GetWinHttp(Optional ByVal receiveTimeoutMs As Long = 5000) As Object
    If m_WinHttp Is Nothing Then
        Set m_WinHttp = CreateObject("WinHttp.WinHttpRequest.5.1")
    End If
    m_WinHttp.SetTimeouts 3000, 3000, 5000, receiveTimeoutMs
    Set GetWinHttp = m_WinHttp
End Function

Sub CekUpdateGitHubManual()
    If Not CheckFeatureAccess("GitHub Auto-Updater") Then Exit Sub
    CatatMacroTerakhir "CekUpdateGitHubManual"
    
    LakukanPengecekanUpdate False
End Sub

Sub CekUpdateGitHubSilent()
    ' Called silently on Word startup (deferred via Application.OnTime)
    If Not IsPremiumActive() Then Exit Sub
    
    ' 24-hour TTL cache: 0 network calls unless 86400s elapsed
    Dim lastCheckStr As String
    Dim nowSec As Long
    lastCheckStr = GetSettingCached("Updater", "LastUpdateCheck", "0")
    nowSec = DateDiff("s", #1/1/2020#, Now)
    If Val(lastCheckStr) > 0 Then
        If (CDbl(nowSec) - Val(lastCheckStr)) < CDbl(UPDATE_TTL_SECONDS) Then Exit Sub
    End If
    
    SaveSettingCached "Updater", "LastUpdateCheck", CStr(nowSec)
    LakukanPengecekanUpdate True
End Sub

Private Sub LakukanPengecekanUpdate(ByVal isSilent As Boolean)
    On Error GoTo HandleErr
    
    If Not isSilent Then
        UpdateFastStatus "Memeriksa rilis terbaru di GitHub...", True
    End If
    
    Dim http As Object
    Set http = GetWinHttp(5000)
    http.Option(6) = True
    http.Open "GET", GITHUB_API_URL, False
    http.setRequestHeader "User-Agent", "Erzysh-VBA-Updater/1.0 (Windows NT 10.0)"
    http.setRequestHeader "Accept", "application/vnd.github.v3+json"
    http.send
    
    If Not isSilent Then UpdateFastStatus "", True
    
    If http.Status = 404 Then
        If Not isSilent Then
            MsgBox "Belum ada rilis resmi (Release Tag) yang dipublikasikan di repo GitHub:" & vbCrLf & _
                   "https://github.com/Rilaptra/msword-addins", vbInformation, "Info Rilis"
        End If
        Exit Sub
    ElseIf http.Status <> 200 Then
        If Not isSilent Then
            MsgBox "Gagal memeriksa update: HTTP " & http.Status, vbExclamation, "Koneksi Gagal"
        End If
        Exit Sub
    End If
    
    Dim jsonResp As String
    jsonResp = http.responseText
    
    Dim tagName As String, releaseName As String, releaseBody As String, downloadUrl As String
    tagName = ExtractJsonField(jsonResp, "tag_name")
    releaseName = ExtractJsonField(jsonResp, "name")
    releaseBody = ExtractJsonField(jsonResp, "body")
    downloadUrl = ExtractDotmDownloadUrl(jsonResp)
    
    Dim remoteVer As String, currentVer As String
    remoteVer = CleanVersion(tagName)
    currentVer = CleanVersion(ERZYSH_VERSION)
    
    If IsVersionNewer(remoteVer, currentVer) Then
        Dim msg As String
        msg = "[UPDATE] PEMBARUAN TERSEDIA!" & vbCrLf & vbCrLf & _
              "Versi Anda   : v" & currentVer & vbCrLf & _
              "Versi Terbaru: v" & remoteVer & " (" & releaseName & ")" & vbCrLf & vbCrLf & _
              "Catatan Rilis (Changelog):" & vbCrLf & _
              Left$(releaseBody, 400) & IIf(Len(releaseBody) > 400, "...", "") & vbCrLf & vbCrLf & _
              "Apakah Anda ingin mengunduh dan memasang update ini sekarang?"
              
        If MsgBox(msg, vbQuestion + vbYesNo, "Erzysh Auto-Updater") = vbYes Then
            PasangUpdateBaru downloadUrl, remoteVer
        End If
    Else
        If Not isSilent Then
            MsgBox "Erzysh VBA Tools sudah menggunakan versi terbaru (v" & currentVer & ").", vbInformation, "Sudah Versi Terbaru"
        End If
    End If
    Exit Sub

HandleErr:
    Set m_WinHttp = Nothing
    If Not isSilent Then
        UpdateFastStatus "", True
        MsgBox "Gagal menghubungi GitHub: " & Err.Description, vbCritical, "Error Updater"
    End If
End Sub

Private Sub PasangUpdateBaru(ByVal downloadUrl As String, ByVal newVersion As String)
    On Error GoTo FailUpdate
    
    If Len(Trim$(downloadUrl)) = 0 Then
        ' Fallback to repository direct releases URL if no asset attached
        downloadUrl = "https://github.com/Rilaptra/msword-addins/releases/latest"
        Dim wshOpen As Object
        Set wshOpen = CreateObject("WScript.Shell")
        wshOpen.Run downloadUrl
        MsgBox "Silakan unduh file 'ErzyshVBATools.dotm' dari halaman rilis GitHub yang terbuka.", vbInformation, "Unduh Manual"
        Exit Sub
    End If
    
    UpdateFastStatus "Mengunduh pembaruan Erzysh v" & newVersion & "...", True
    
    ' Target template file in STARTUP folder
    Dim fso As Object, wsh As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set wsh = CreateObject("WScript.Shell")
    
    Dim appDataDir As String
    appDataDir = Environ$("APPDATA") & "\Microsoft\Word\STARTUP"
    If Not fso.FolderExists(appDataDir) Then fso.CreateFolder appDataDir
    
    Dim targetFile As String
    targetFile = appDataDir & "\ErzyshVBATools.dotm"
    
    Dim tempFile As String
    tempFile = Environ$("TEMP") & "\ErzyshVBATools_update_" & newVersion & ".dotm"
    
    ' Download file binary via reusable WinHttp with redirect support (WinHttpRequestOption_EnableRedirects = 6)
    Dim winHttp As Object
    Set winHttp = GetWinHttp(30000)
    winHttp.Option(6) = True ' Auto-follow redirects across domains to AWS S3
    winHttp.Open "GET", downloadUrl, False
    winHttp.setRequestHeader "User-Agent", "Erzysh-VBA-Updater/1.0"
    winHttp.send
    
    If winHttp.Status <> 200 Then
        UpdateFastStatus "", True
        MsgBox "Gagal mengunduh file pembaruan: HTTP " & winHttp.Status, vbCritical, "Download Error"
        Exit Sub
    End If
    
    Dim strm As Object
    Set strm = CreateObject("ADODB.Stream")
    strm.Type = 1 ' adTypeBinary
    strm.Open
    strm.Write winHttp.responseBody
    strm.SaveToFile tempFile, 2 ' adSaveCreateOverWrite
    strm.Close
    
    ' Create a staging updater script with retry loop to wait until Word releases file lock
    Dim vbsScript As String
    Dim scriptPath As String
    scriptPath = Environ$("TEMP") & "\erzysh_apply_update.vbs"
    
    vbsScript = "Dim fso, attempts, success" & vbCrLf & _
                "Set fso = CreateObject(""Scripting.FileSystemObject"")" & vbCrLf & _
                "success = False" & vbCrLf & _
                "For attempts = 1 To 30" & vbCrLf & _
                "  WScript.Sleep 500" & vbCrLf & _
                "  Err.Clear" & vbCrLf & _
                "  On Error Resume Next" & vbCrLf & _
                "  fso.CopyFile """ & tempFile & """, """ & targetFile & """, True" & vbCrLf & _
                "  If Err.Number = 0 Then" & vbCrLf & _
                "    success = True" & vbCrLf & _
                "    Exit For" & vbCrLf & _
                "  End If" & vbCrLf & _
                "Next" & vbCrLf & _
                "If success Then" & vbCrLf & _
                "  MsgBox ""Pembaruan Erzysh VBA Tools v" & newVersion & " berhasil dipasang!"" & vbCrLf & ""Silakan buka Word kembali."", vbInformation, ""Update Sukses""" & vbCrLf & _
                "Else" & vbCrLf & _
                "  MsgBox ""Gagal menyalin file update setelah menunggu: "" & Err.Description, vbCritical, ""Update Gagal""" & vbCrLf & _
                "End If"
                
    Dim scriptFile As Object
    Set scriptFile = fso.CreateTextFile(scriptPath, True)
    scriptFile.Write vbsScript
    scriptFile.Close
    
    UpdateFastStatus "", True
    
    MsgBox "File pembaruan v" & newVersion & " sudah siap." & vbCrLf & vbCrLf & _
           "Word akan ditutup sebentar untuk menerapkan file add-in baru." & vbCrLf & _
           "Klik OK untuk melanjutkan.", vbInformation, "Pemasangan Update"
           
    wsh.Run "wscript.exe """ & scriptPath & """", 0, False
    Application.Quit wdPromptToSaveChanges
    Exit Sub

FailUpdate:
    Set m_WinHttp = Nothing
    UpdateFastStatus "", True
    MsgBox "Terjadi kendala saat update: " & Err.Description, vbCritical, "Update Gagal"
End Sub

' ==============================================================================
' VERSION & JSON PARSING HELPERS
' ==============================================================================
Public Function CleanVersion(ByVal ver As String) As String
    ver = Trim$(ver)
    If Left$(ver, 1) = "v" Or Left$(ver, 1) = "V" Then
        ver = Mid$(ver, 2)
    End If
    CleanVersion = ver
End Function

Public Function IsVersionNewer(ByVal remoteVer As String, ByVal currentVer As String) As Boolean
    Dim rParts As Variant, cParts As Variant
    rParts = Split(remoteVer, ".")
    cParts = Split(currentVer, ".")
    
    Dim i As Long
    For i = 0 To 2
        Dim rNum As Long, cNum As Long
        If i <= UBound(rParts) Then rNum = Val(rParts(i)) Else rNum = 0
        If i <= UBound(cParts) Then cNum = Val(cParts(i)) Else cNum = 0
        
        If rNum > cNum Then
            IsVersionNewer = True
            Exit Function
        ElseIf rNum < cNum Then
            IsVersionNewer = False
            Exit Function
        End If
    Next i
    
    IsVersionNewer = False
End Function

Private Function ExtractJsonField(ByVal json As String, ByVal fieldName As String) As String
    Dim p1 As Long, p2 As Long
    Dim pattern As String
    pattern = """" & fieldName & """:"
    
    p1 = InStr(json, pattern)
    If p1 = 0 Then Exit Function
    
    p1 = p1 + Len(pattern)
    Do While Mid$(json, p1, 1) = " " Or Mid$(json, p1, 1) = vbTab
        p1 = p1 + 1
    Loop
    
    If Mid$(json, p1, 1) = """" Then
        p1 = p1 + 1
        p2 = InStr(p1, json, """")
        If p2 > p1 Then
            ExtractJsonField = Mid$(json, p1, p2 - p1)
        End If
    End If
End Function

Private Function ExtractDotmDownloadUrl(ByVal json As String) As String
    Dim p1 As Long, p2 As Long, pAsset As Long
    ' Look for ErzyshVBATools.dotm or any .dotm in assets
    pAsset = InStr(1, json, "ErzyshVBATools.dotm", vbTextCompare)
    If pAsset = 0 Then
        pAsset = InStr(1, json, ".dotm", vbTextCompare)
    End If
    
    If pAsset > 0 Then
        ' Search backward or forward for browser_download_url
        p1 = InStr(pAsset, json, """browser_download_url"":")
        If p1 = 0 Then
            p1 = InStr(1, json, """browser_download_url"":")
        End If
    Else
        p1 = InStr(1, json, """browser_download_url"":")
    End If
    
    If p1 = 0 Then Exit Function
    
    p1 = InStr(p1, json, "http")
    p2 = InStr(p1, json, """")
    If p2 > p1 Then
        ExtractDotmDownloadUrl = Mid$(json, p1, p2 - p1)
    End If
End Function
