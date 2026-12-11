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
    
    If LakukanPengecekanUpdate(True) Then
        SaveSettingCached "Updater", "LastUpdateCheck", CStr(nowSec)
    End If
End Sub

Private Function LakukanPengecekanUpdate(ByVal isSilent As Boolean) As Boolean
    On Error GoTo HandleErr
    LakukanPengecekanUpdate = False
    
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
        Exit Function
    ElseIf http.Status <> 200 Then
        If Not isSilent Then
            MsgBox "Gagal memeriksa update: HTTP " & http.Status, vbExclamation, "Koneksi Gagal"
        End If
        Exit Function
    End If
    
    Dim jsonResp As String
    jsonResp = http.responseText
    LakukanPengecekanUpdate = True
    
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
    Exit Function

HandleErr:
    LakukanPengecekanUpdate = False
    Set m_WinHttp = Nothing
    If Not isSilent Then
        UpdateFastStatus "", True
        MsgBox "Gagal menghubungi GitHub: " & Err.Description, vbCritical, "Error Updater"
    End If
End Function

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
    On Error Resume Next
    appDataDir = Trim$(Application.StartupPath)
    On Error GoTo FailUpdate
    If Len(appDataDir) = 0 Then
        appDataDir = Environ$("APPDATA") & "\Microsoft\Word\STARTUP"
    End If
    If Right$(appDataDir, 1) = "\" Then
        appDataDir = Left$(appDataDir, Len(appDataDir) - 1)
    End If
    EnsureFolderRecursive fso, appDataDir
    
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
    
    Dim rawBytes As Variant
    rawBytes = winHttp.responseBody
    If Not IsArray(rawBytes) Then
        UpdateFastStatus "", True
        MsgBox "File pembaruan yang diunduh kosong atau tidak valid.", vbCritical, "Download Error"
        Exit Sub
    End If
    If (UBound(rawBytes) - LBound(rawBytes) + 1) < 4 Then
        UpdateFastStatus "", True
        MsgBox "File pembaruan yang diunduh terlalu kecil atau rusak.", vbCritical, "Download Error"
        Exit Sub
    End If
    If rawBytes(LBound(rawBytes)) <> &H50 Or rawBytes(LBound(rawBytes) + 1) <> &H4B Then
        UpdateFastStatus "", True
        MsgBox "File pembaruan bukan arsip .dotm (OpenXML ZIP) yang valid.", vbCritical, "Download Error"
        Exit Sub
    End If
    
    Dim strm As Object
    Set strm = CreateObject("ADODB.Stream")
    strm.Type = 1 ' adTypeBinary
    strm.Open
    strm.Write rawBytes
    strm.SaveToFile tempFile, 2 ' adSaveCreateOverWrite
    strm.Close
    
    ' Create a staging updater script with retry loop (up to 60s) to wait until Word releases file lock
    Dim vbsScript As String
    Dim scriptPath As String
    scriptPath = Environ$("TEMP") & "\erzysh_apply_update.vbs"
    
    vbsScript = "Dim fso, sh, attempts, success" & vbCrLf & _
                "Set fso = CreateObject(""Scripting.FileSystemObject"")" & vbCrLf & _
                "success = False" & vbCrLf & _
                "For attempts = 1 To 120" & vbCrLf & _
                "  WScript.Sleep 500" & vbCrLf & _
                "  Err.Clear" & vbCrLf & _
                "  On Error Resume Next" & vbCrLf & _
                "  fso.CopyFile """ & tempFile & """, """ & targetFile & """, True" & vbCrLf & _
                "  If Err.Number = 0 Then" & vbCrLf & _
                "    success = True" & vbCrLf & _
                "    Exit For" & vbCrLf & _
                "  End If" & vbCrLf & _
                "Next" & vbCrLf & _
                "On Error Resume Next" & vbCrLf & _
                "If success Then" & vbCrLf & _
                "  fso.DeleteFile """ & tempFile & """, True" & vbCrLf & _
                "  Set sh = CreateObject(""WScript.Shell"")" & vbCrLf & _
                "  sh.Run ""winword.exe"", 1, False" & vbCrLf & _
                "  MsgBox ""Pembaruan Erzysh VBA Tools v" & newVersion & " berhasil dipasang!"" & vbCrLf & ""Microsoft Word sedang dibuka kembali."", vbInformation, ""Update Sukses""" & vbCrLf & _
                "Else" & vbCrLf & _
                "  MsgBox ""Gagal menyalin file update setelah menunggu 60 detik: "" & Err.Description, vbCritical, ""Update Gagal""" & vbCrLf & _
                "End If" & vbCrLf & _
                "fso.DeleteFile WScript.ScriptFullName, True"
                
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

Private Sub EnsureFolderRecursive(ByVal fso As Object, ByVal folderPath As String)
    If Len(folderPath) = 0 Then Exit Sub
    If fso.FolderExists(folderPath) Then Exit Sub
    Dim parentPath As String
    parentPath = fso.GetParentFolderName(folderPath)
    If Len(parentPath) > 0 And Not fso.FolderExists(parentPath) Then
        EnsureFolderRecursive fso, parentPath
    End If
    fso.CreateFolder folderPath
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
    Dim dashPos As Long
    dashPos = InStr(remoteVer, "-")
    If dashPos > 0 Then remoteVer = Left$(remoteVer, dashPos - 1)
    dashPos = InStr(currentVer, "-")
    If dashPos > 0 Then currentVer = Left$(currentVer, dashPos - 1)
    
    Dim rParts As Variant, cParts As Variant
    rParts = Split(remoteVer, ".")
    cParts = Split(currentVer, ".")
    
    Dim i As Long
    Dim rNum As Long, cNum As Long
    For i = 0 To 2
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

Private Function ParseJsonStringAt(ByVal json As String, ByVal quotePos As Long) As String
    If quotePos <= 0 Or quotePos > Len(json) Then Exit Function
    If Mid$(json, quotePos, 1) <> """" Then Exit Function
    
    Dim i As Long, n As Long
    Dim ch As String, nextCh As String
    Dim res As String
    
    n = Len(json)
    i = quotePos + 1
    Do While i <= n
        ch = Mid$(json, i, 1)
        If ch = "\" Then
            If i < n Then
                nextCh = Mid$(json, i + 1, 1)
                Select Case nextCh
                    Case """": res = res & """"
                    Case "\": res = res & "\"
                    Case "/": res = res & "/"
                    Case "n": res = res & vbLf
                    Case "r": res = res & vbCr
                    Case "t": res = res & vbTab
                    Case Else: res = res & nextCh
                End Select
                i = i + 2
            Else
                i = i + 1
            End If
        ElseIf ch = """" Then
            Exit Do
        Else
            res = res & ch
            i = i + 1
        End If
    Loop
    
    ParseJsonStringAt = res
End Function

Private Function ExtractJsonField(ByVal json As String, ByVal fieldName As String) As String
    Dim p1 As Long, n As Long
    Dim pattern As String
    Dim ch As String
    pattern = """" & fieldName & """:"
    
    p1 = InStr(json, pattern)
    If p1 = 0 Then Exit Function
    
    p1 = p1 + Len(pattern)
    n = Len(json)
    Do While p1 <= n
        ch = Mid$(json, p1, 1)
        If ch = " " Or ch = vbTab Or ch = vbCr Or ch = vbLf Then
            p1 = p1 + 1
        Else
            Exit Do
        End If
    Loop
    
    If p1 <= n Then
        If Mid$(json, p1, 1) = """" Then
            ExtractJsonField = ParseJsonStringAt(json, p1)
        End If
    End If
End Function

Private Function ExtractDotmDownloadUrl(ByVal json As String) As String
    Dim pAssets As Long, pArrStart As Long, pArrEnd As Long
    Dim n As Long, i As Long, depth As Long
    Dim inStrFlag As Boolean
    Dim ch As String
    
    pAssets = InStr(1, json, """assets"":", vbBinaryCompare)
    If pAssets = 0 Then Exit Function
    
    pArrStart = InStr(pAssets, json, "[")
    If pArrStart = 0 Then Exit Function
    
    n = Len(json)
    depth = 0
    inStrFlag = False
    pArrEnd = 0
    i = pArrStart
    Do While i <= n
        ch = Mid$(json, i, 1)
        If inStrFlag Then
            If ch = "\" Then
                i = i + 2
            ElseIf ch = """" Then
                inStrFlag = False
                i = i + 1
            Else
                i = i + 1
            End If
        Else
            If ch = """" Then
                inStrFlag = True
            ElseIf ch = "[" Then
                depth = depth + 1
            ElseIf ch = "]" Then
                depth = depth - 1
                If depth = 0 Then
                    pArrEnd = i
                    Exit Do
                End If
            End If
            i = i + 1
        End If
    Loop
    
    If pArrEnd <= pArrStart Then Exit Function
    
    Dim assetsJson As String
    assetsJson = Mid$(json, pArrStart, pArrEnd - pArrStart + 1)
    
    Dim searchPos As Long, pUrlKey As Long, pValQuote As Long
    Dim candidateUrl As String, fallbackUrl As String
    Dim aLen As Long
    aLen = Len(assetsJson)
    searchPos = 1
    
    Do
        pUrlKey = InStr(searchPos, assetsJson, """browser_download_url"":", vbBinaryCompare)
        If pUrlKey = 0 Then Exit Do
        
        pValQuote = pUrlKey + Len("""browser_download_url"":")
        Do While pValQuote <= aLen
            ch = Mid$(assetsJson, pValQuote, 1)
            If ch = " " Or ch = vbTab Or ch = vbCr Or ch = vbLf Then
                pValQuote = pValQuote + 1
            Else
                Exit Do
            End If
        Loop
        
        If pValQuote <= aLen Then
            If Mid$(assetsJson, pValQuote, 1) = """" Then
                candidateUrl = ParseJsonStringAt(assetsJson, pValQuote)
                If LCase$(Right$(candidateUrl, 5)) = ".dotm" Then
                    If InStr(1, candidateUrl, "ErzyshVBATools.dotm", vbTextCompare) > 0 Then
                        ExtractDotmDownloadUrl = candidateUrl
                        Exit Function
                    ElseIf Len(fallbackUrl) = 0 Then
                        fallbackUrl = candidateUrl
                    End If
                End If
            End If
        End If
        
        searchPos = pValQuote + 1
    Loop
    
    ExtractDotmDownloadUrl = fallbackUrl
End Function
